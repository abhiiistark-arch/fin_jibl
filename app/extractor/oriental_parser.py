"""
Oriental Insurance broker commission PDF extraction.

Pipeline:
  1. Text PDFs: use embedded word positions (no OCR).
  2. Scanned PDFs: light probe → locate table bbox → OCR only the cropped table.
  3. Build a virtual column/row grid from the 14-column header.
  4. Assign tokens to grid cells, then group rows into policy records (TP/OD).
"""

from __future__ import annotations

import json
import logging
import os
import re
import tempfile
import threading
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Sequence

import pymupdf

from app.extractor.pdf_parser import ParsedTableResult
from app.utils.cleaner import clean_cell_string, normalize_header
from app.utils.parallel import run_parallel_map

logger = logging.getLogger(__name__)

_CONFIG_PATH = Path(__file__).resolve().parent.parent / "config" / "pdf_insurers.json"

SOURCE_FILE_KEY = "__source_file__"
MERGE_GROUP_KEY = "__merge_group__"

_POLICY_RE = re.compile(r"\d{4,}/\d{2}/\d{4}/\d+")
_INSTL_INSURED_COLLN_RE = re.compile(r"^(\d+)\s+(.+?)\s+(\d{10})\s*$")
_COLLN_NUMBER_RE = re.compile(r"\b(\d{10})\b")
_AMOUNT_RE = re.compile(r"^[\d,]+\.\d{2}$")
_DATE_RE = re.compile(r"^\d{2}/\d{2}/\d{4}$")
_CVR_TYPES = frozenset({"TP", "OD"})

_FOOTER_PATTERNS = re.compile(
    r"(department\s*total|grand\s*total|cumulative|gross\s*commission|"
    r"gross\s*payable|less\s*:\s*income\s*tax|income\s*tax\s*\(current\))",
    re.IGNORECASE,
)

_OFFICE_ROW_RE = re.compile(r"^office\s*[:：]", re.IGNORECASE)

ORIENTAL_SCHEMA_LABELS: tuple[str, ...] = (
    "Dept Description",
    "Prod. Code Description",
    "Pol.Type",
    "Policy No.",
    "Instl No.",
    "Insured Name",
    "Colln. No.",
    "Cvr. Type",
    "Premium / Ref. Premium (Rs.)",
    "Comm. Rate",
    "Comm. / Ref. Comm. (Rs.)",
    "Policy Expiry Date",
    "Bank Fin.",
    "GST Exempt/ Non-Exempt",
)

_HEADER_ALIASES: dict[str, str] = {
    "dept": "Dept Description",
    "deptdescription": "Dept Description",
    "prodcode": "Prod. Code Description",
    "prodcodedescription": "Prod. Code Description",
    "poltype": "Pol.Type",
    "poltypepolicyno": "Pol.Type",
    "policyno": "Policy No.",
    "instl": "Instl No.",
    "instlno": "Instl No.",
    "insuredname": "Insured Name",
    "instlinsuredname": "Insured Name",
    "colinno": "Colln. No.",
    "collnno": "Colln. No.",
    "cvrtype": "Cvr. Type",
    "cvr": "Cvr. Type",
    "premium": "Premium / Ref. Premium (Rs.)",
    "refpremium": "Premium / Ref. Premium (Rs.)",
    "premiumrefpremium": "Premium / Ref. Premium (Rs.)",
    "commrate": "Comm. Rate",
    "rate": "Comm. Rate",
    "comm": "Comm. / Ref. Comm. (Rs.)",
    "refcomm": "Comm. / Ref. Comm. (Rs.)",
    "commrefcomm": "Comm. / Ref. Comm. (Rs.)",
    "policyexpirydate": "Policy Expiry Date",
    "policyexpiry": "Policy Expiry Date",
    "bankfin": "Bank Fin.",
    "gstexempt": "GST Exempt/ Non-Exempt",
    "gstexemptnonexempt": "GST Exempt/ Non-Exempt",
    "nonexempt": "GST Exempt/ Non-Exempt",
}

_OCR_THREAD_LOCAL = threading.local()
_MIN_PDF_WORDS_FOR_NATIVE = 25
_MIN_PROBE_WORDS = 8
_PROBE_DPI = 120
_OCR_DPI = 200
_CROP_PAD_PDF = 6.0
_ROW_Y_TOLERANCE = 11.0

# Columns whose text may span multiple visual lines within one policy record.
_MULTILINE_MERGE_COLUMNS = frozenset(
    {
        "Dept Description",
        "Prod. Code Description",
        "Pol.Type",
        "Policy No.",
        "Instl No.",
        "Insured Name",
        "Policy Expiry Date",
        "Bank Fin.",
        "GST Exempt/ Non-Exempt",
    }
)


@dataclass(frozen=True)
class TextToken:
    text: str
    x0: float
    y0: float
    x1: float
    y1: float

    @property
    def yc(self) -> float:
        return (self.y0 + self.y1) / 2

    @property
    def xc(self) -> float:
        return (self.x0 + self.x1) / 2


@dataclass(frozen=True)
class TableRegionBBox:
    """Table bounds in PDF points (origin top-left)."""

    x0: float
    y0: float
    x1: float
    y1: float


@dataclass
class TableGrid:
    """Virtual grid anchored on the detected commission table."""

    page_width: float
    region_y0: float
    region_y1: float
    columns: list[tuple[str, float, float]] = field(default_factory=list)
    row_bands: list[tuple[float, float]] = field(default_factory=list)

    def col_index_for_x(self, xc: float) -> int | None:
        for i, (_label, x0, x1) in enumerate(self.columns):
            if x0 <= xc < x1:
                return i
        return None

    def row_index_for_y(self, yc: float) -> int | None:
        for i, (y0, y1) in enumerate(self.row_bands):
            if y0 <= yc < y1:
                return i
        return None


def _load_oriental_config() -> dict[str, Any]:
    with _CONFIG_PATH.open("r", encoding="utf-8") as fh:
        return dict(json.load(fh).get("oriental", {}))


def _get_ocr_engine() -> Any:
    """One RapidOCR instance per thread (safe for parallel page OCR)."""
    engine = getattr(_OCR_THREAD_LOCAL, "engine", None)
    if engine is not None:
        return engine
    try:
        from rapidocr_onnxruntime import RapidOCR

        engine = RapidOCR()
    except ImportError as exc:
        raise RuntimeError(
            "Oriental PDF OCR requires rapidocr-onnxruntime. "
            "Install with: pip install rapidocr-onnxruntime"
        ) from exc
    _OCR_THREAD_LOCAL.engine = engine
    return engine


def _tokens_from_pdf_words(page: pymupdf.Page) -> list[TextToken]:
    words = page.get_text("words") or []
    tokens: list[TextToken] = []
    for w in words:
        if len(w) < 5:
            continue
        text = clean_cell_string(str(w[4]))
        if not text:
            continue
        tokens.append(
            TextToken(text=text, x0=float(w[0]), y0=float(w[1]), x1=float(w[2]), y1=float(w[3]))
        )
    return tokens


def _tokens_from_ocr_image(
    image_path: Path,
    offset_x: float = 0.0,
    offset_y: float = 0.0,
) -> list[TextToken]:
    engine = _get_ocr_engine()
    result, _ = engine(str(image_path))
    tokens: list[TextToken] = []
    for item in result or []:
        box, text, _score = item
        if not text or not str(text).strip():
            continue
        xs = [p[0] for p in box]
        ys = [p[1] for p in box]
        tokens.append(
            TextToken(
                text=str(text).strip(),
                x0=float(min(xs)) + offset_x,
                y0=float(min(ys)) + offset_y,
                x1=float(max(xs)) + offset_x,
                y1=float(max(ys)) + offset_y,
            )
        )
    return tokens


def _scale_tokens(tokens: Sequence[TextToken], factor: float) -> list[TextToken]:
    if factor == 1.0:
        return list(tokens)
    return [
        TextToken(
            text=t.text,
            x0=t.x0 * factor,
            y0=t.y0 * factor,
            x1=t.x1 * factor,
            y1=t.y1 * factor,
        )
        for t in tokens
    ]


def _render_page_to_pixmap(
    page: pymupdf.Page, dpi: int, clip: pymupdf.Rect | None = None
) -> tuple[Path, float, float]:
    scale = dpi / 72.0
    mat = pymupdf.Matrix(scale, scale)
    pix = page.get_pixmap(matrix=mat, clip=clip, alpha=False)
    fd, path = tempfile.mkstemp(suffix=".png")
    os.close(fd)
    out = Path(path)
    pix.save(str(out))
    return out, float(pix.width), float(pix.height)


def _probe_table_region(
    page: pymupdf.Page, native: list[TextToken]
) -> TableRegionBBox:
    """
    Light pass: PDF words and/or low-DPI OCR to find the commission table bbox.
    """
    page_rect = page.rect
    probe_scale = _PROBE_DPI / 72.0
    page_w_px = float(page_rect.width) * probe_scale
    page_h_px = float(page_rect.height) * probe_scale

    probe_tokens: list[TextToken]
    img_path: Path | None = None

    if len(native) >= _MIN_PROBE_WORDS:
        probe_tokens = _scale_tokens(native, probe_scale)
        logger.debug("Oriental probe: using %d native PDF words", len(native))
    else:
        try:
            img_path, page_w_px, page_h_px = _render_page_to_pixmap(page, _PROBE_DPI)
            probe_tokens = _tokens_from_ocr_image(img_path)
            logger.debug("Oriental probe: low-DPI full-page OCR (%d tokens)", len(probe_tokens))
        finally:
            if img_path is not None:
                try:
                    img_path.unlink(missing_ok=True)
                except OSError:
                    pass

    located = _locate_table(probe_tokens, page_w_px)
    if located is not None:
        grid, body_clusters = located
        all_table = [
            t
            for t in probe_tokens
            if grid.region_y0 - _ROW_Y_TOLERANCE * 2 <= t.yc <= grid.region_y1 + _ROW_Y_TOLERANCE
        ]

        if all_table:
            x0 = min(t.x0 for t in all_table)
            x1 = max(t.x1 for t in all_table)
            y0 = grid.region_y0
            y1 = grid.region_y1
        else:
            x0, y0, x1, y1 = 0.0, grid.region_y0, page_w_px, grid.region_y1
    else:
        logger.debug("Oriental probe: header not found, using layout heuristic")
        x0 = 0.0
        x1 = page_w_px
        y0 = page_h_px * 0.32
        y1 = page_h_px * 0.94

    pad_px = _CROP_PAD_PDF * probe_scale
    x0 = max(0.0, x0 - pad_px)
    y0 = max(0.0, y0 - pad_px)
    x1 = min(page_w_px, x1 + pad_px)
    y1 = min(page_h_px, y1 + pad_px)

    return TableRegionBBox(
        x0=x0 / probe_scale,
        y0=y0 / probe_scale,
        x1=x1 / probe_scale,
        y1=y1 / probe_scale,
    )


def _ocr_table_crop(
    page: pymupdf.Page, region: TableRegionBBox, dpi: int = _OCR_DPI
) -> tuple[list[TextToken], float]:
    """High-DPI OCR on the clipped table region; tokens returned in full-page pixel space."""
    page_rect = page.rect
    clip = pymupdf.Rect(
        max(page_rect.x0, region.x0),
        max(page_rect.y0, region.y0),
        min(page_rect.x1, region.x1),
        min(page_rect.y1, region.y1),
    )
    if clip.is_empty or clip.width < 20 or clip.height < 20:
        clip = page_rect

    ocr_scale = dpi / 72.0
    offset_x = clip.x0 * ocr_scale
    offset_y = clip.y0 * ocr_scale

    img_path: Path | None = None
    try:
        img_path, crop_w, _crop_h = _render_page_to_pixmap(page, dpi, clip=clip)
        tokens = _tokens_from_ocr_image(img_path, offset_x=offset_x, offset_y=offset_y)
        page_width_px = float(page_rect.width) * ocr_scale
        logger.debug(
            "Oriental crop OCR: clip=%.0f,%.0f,%.0f,%.0f tokens=%d",
            clip.x0,
            clip.y0,
            clip.x1,
            clip.y1,
            len(tokens),
        )
        return tokens, page_width_px
    finally:
        if img_path is not None:
            try:
                img_path.unlink(missing_ok=True)
            except OSError:
                pass


def _page_tokens_scanned(page: pymupdf.Page, dpi: int = _OCR_DPI) -> tuple[list[TextToken], float, str]:
    """Probe for table region, then OCR only that crop at high resolution."""
    native = _tokens_from_pdf_words(page)
    region = _probe_table_region(page, native)
    tokens, page_width = _ocr_table_crop(page, region, dpi=dpi)
    if len(tokens) < _MIN_PROBE_WORDS:
        logger.warning("Oriental crop OCR returned few tokens; retrying full page")
        img_path: Path | None = None
        try:
            img_path, page_width, _ = _render_page_to_pixmap(page, dpi)
            tokens = _tokens_from_ocr_image(img_path)
        finally:
            if img_path is not None:
                try:
                    img_path.unlink(missing_ok=True)
                except OSError:
                    pass
        return tokens, page_width, "ocr_full_fallback"
    return tokens, page_width, "ocr_crop"


def _page_tokens(
    page: pymupdf.Page, dpi: int = _OCR_DPI
) -> tuple[list[TextToken], float, str]:
    """
    Prefer embedded PDF word positions (accurate grid alignment).
    Scanned pages: light probe → crop → high-DPI table OCR only.
    """
    native = _tokens_from_pdf_words(page)
    if len(native) >= _MIN_PDF_WORDS_FOR_NATIVE:
        ocr_scale = dpi / 72.0
        return _scale_tokens(native, ocr_scale), float(page.rect.width) * ocr_scale, "pdf_words"

    return _page_tokens_scanned(page, dpi=dpi)


def _cluster_token_rows(
    tokens: Sequence[TextToken], y_tolerance: float = _ROW_Y_TOLERANCE
) -> list[list[TextToken]]:
    if not tokens:
        return []
    sorted_tokens = sorted(tokens, key=lambda t: (t.yc, t.x0))
    rows: list[list[TextToken]] = []
    current: list[TextToken] = [sorted_tokens[0]]
    current_y = sorted_tokens[0].yc

    for tok in sorted_tokens[1:]:
        if abs(tok.yc - current_y) <= y_tolerance:
            current.append(tok)
        else:
            rows.append(sorted(current, key=lambda t: t.x0))
            current = [tok]
            current_y = tok.yc
    if current:
        rows.append(sorted(current, key=lambda t: t.x0))
    return rows


def _row_text(row: Sequence[TextToken]) -> str:
    return " ".join(t.text for t in row)


def _is_header_band_row(row: Sequence[TextToken]) -> bool:
    text = normalize_header(_row_text(row))
    hits = sum(
        1
        for key in ("dept", "prodcode", "policyno", "premium", "insuredname", "cvr")
        if key in text
    )
    return hits >= 2


def _is_table_body_marker_row(row: Sequence[TextToken]) -> bool:
    text = _row_text(row)
    if _OFFICE_ROW_RE.search(text):
        return True
    if _POLICY_RE.search(text):
        return True
    if normalize_header(text).startswith("31motor") or text.strip().startswith("31-"):
        return True
    return False


def _header_label_for_token(tok: TextToken) -> str | None:
    norm = normalize_header(tok.text)
    if norm in _HEADER_ALIASES:
        return _HEADER_ALIASES[norm]
    for key, label in _HEADER_ALIASES.items():
        if key in norm and len(key) >= 4:
            return label
    return None


def _fallback_column_bounds(page_width: float) -> list[tuple[str, float, float]]:
    ratios = [
        ("Dept Description", 0.0, 0.095),
        ("Prod. Code Description", 0.095, 0.228),
        ("Pol.Type", 0.228, 0.275),
        ("Policy No.", 0.275, 0.38),
        ("Instl No.", 0.38, 0.405),
        ("Insured Name", 0.405, 0.512),
        ("Colln. No.", 0.512, 0.552),
        ("Cvr. Type", 0.552, 0.598),
        ("Premium / Ref. Premium (Rs.)", 0.625, 0.695),
        ("Comm. Rate", 0.695, 0.765),
        ("Comm. / Ref. Comm. (Rs.)", 0.765, 0.805),
        ("Policy Expiry Date", 0.805, 0.865),
        ("Bank Fin.", 0.865, 0.945),
        ("GST Exempt/ Non-Exempt", 0.945, 1.0),
    ]
    return [(label, page_width * a, page_width * b) for label, a, b in ratios]


def _build_column_grid(
    header_rows: list[list[TextToken]], page_width: float
) -> list[tuple[str, float, float]]:
    label_x: dict[str, list[float]] = {label: [] for label in ORIENTAL_SCHEMA_LABELS}
    for row in header_rows:
        for tok in row:
            label = _header_label_for_token(tok)
            if label:
                label_x[label].append(tok.xc)

    centers: list[tuple[str, float]] = []
    for label in ORIENTAL_SCHEMA_LABELS:
        xs = label_x.get(label) or []
        if xs:
            centers.append((label, sum(xs) / len(xs)))

    if len(centers) < 8:
        return _fallback_column_bounds(page_width)

    centers.sort(key=lambda x: x[1])
    bounds: list[tuple[str, float, float]] = []
    for i, (label, xc) in enumerate(centers):
        left = 0.0 if i == 0 else (centers[i - 1][1] + xc) / 2
        right = page_width if i == len(centers) - 1 else (xc + centers[i + 1][1]) / 2
        bounds.append((label, left, right))
    return bounds


def _build_row_bands(
    body_tokens: Sequence[TextToken], y_tolerance: float = _ROW_Y_TOLERANCE
) -> list[tuple[float, float]]:
    """Horizontal grid lines: one band per visual table row in the body region."""
    if not body_tokens:
        return []

    row_clusters = _cluster_token_rows(body_tokens, y_tolerance=y_tolerance)
    bands: list[tuple[float, float]] = []
    half_tol = y_tolerance / 2.0

    for cluster in row_clusters:
        ys = [t.yc for t in cluster]
        mid = sum(ys) / len(ys)
        bands.append((mid - half_tol, mid + half_tol))

    if len(bands) < 2:
        return bands

    merged: list[tuple[float, float]] = [bands[0]]
    for y0, y1 in bands[1:]:
        prev_y0, prev_y1 = merged[-1]
        if y0 <= prev_y1:
            merged[-1] = (prev_y0, max(prev_y1, y1))
        else:
            merged.append((y0, y1))
    return merged


def _locate_table(
    tokens: Sequence[TextToken], page_width: float
) -> tuple[TableGrid, list[list[TextToken]]] | None:
    """
    Find the commission table on the page and return the grid plus coarse body rows
    (used only to seed row bands before cell assignment).
    """
    all_rows = _cluster_token_rows(tokens)
    if not all_rows:
        return None

    header_indices = [i for i, row in enumerate(all_rows) if _is_header_band_row(row)]
    if not header_indices:
        return None

    first_hdr = header_indices[0]
    last_hdr = header_indices[-1]
    header_rows = all_rows[first_hdr : last_hdr + 1]

    region_y0 = min(t.y0 for row in header_rows for t in row)
    region_y1 = max(t.y1 for row in all_rows for t in row)

    columns = _build_column_grid(header_rows, page_width)

    body_start = last_hdr + 1
    while body_start < len(all_rows) and not _is_table_body_marker_row(all_rows[body_start]):
        body_start += 1

    body_row_clusters: list[list[TextToken]] = []
    for row in all_rows[body_start:]:
        if _FOOTER_PATTERNS.search(_row_text(row)):
            region_y1 = min(region_y1, min(t.y0 for t in row) - 1)
            break
        body_row_clusters.append(row)

    body_tokens = [t for row in body_row_clusters for t in row]
    if body_tokens:
        region_y1 = min(region_y1, max(t.y1 for t in body_tokens) + _ROW_Y_TOLERANCE)

    grid = TableGrid(
        page_width=page_width,
        region_y0=region_y0,
        region_y1=region_y1,
        columns=columns,
        row_bands=_build_row_bands(body_tokens),
    )
    return grid, body_row_clusters


def _tokens_in_table_body(tokens: Sequence[TextToken], grid: TableGrid) -> list[TextToken]:
    return [t for t in tokens if grid.region_y0 <= t.yc <= grid.region_y1 + _ROW_Y_TOLERANCE]


def _populate_grid(grid: TableGrid, body_tokens: Sequence[TextToken]) -> list[dict[str, str]]:
    """
    Assign every body token to exactly one grid cell (row × column),
    then collapse each cell to a single string.
    """
    n_rows = len(grid.row_bands)
    if n_rows == 0 or not grid.columns:
        return []

    n_cols = len(grid.columns)
    cells: list[list[list[tuple[float, float, str]]]] = [
        [[] for _ in range(n_cols)] for _ in range(n_rows)
    ]

    cvr_col_idx = next(
        (i for i, (label, _x0, _x1) in enumerate(grid.columns) if label == "Cvr. Type"),
        None,
    )

    for tok in body_tokens:
        ri = grid.row_index_for_y(tok.yc)
        if ri is None:
            continue
        if _is_cvr_type_token(tok.text) and cvr_col_idx is not None:
            ci = cvr_col_idx
        else:
            ci = grid.col_index_for_x(tok.xc)
        if ci is None:
            continue
        cells[ri][ci].append((tok.y0, tok.x0, tok.text))

    col_labels = [c[0] for c in grid.columns]
    col_index = {label: i for i, label in enumerate(col_labels)}
    cvr_ci = col_index.get("Cvr. Type")

    row_dicts: list[dict[str, str]] = []
    for ri in range(n_rows):
        row_dict: dict[str, str] = {}
        for ci, label in enumerate(col_labels):
            parts = sorted(cells[ri][ci], key=lambda p: (p[0], p[1]))
            texts = [t for _, _, t in parts]
            if label == "Insured Name":
                cvr_tokens = [t for t in texts if _is_cvr_type_token(t)]
                name_tokens = [
                    t for t in texts if not _is_colln_number(t) and not _is_cvr_type_token(t)
                ]
                row_dict[label] = clean_cell_string(" ".join(name_tokens))
                colln_tokens = [t for t in texts if _is_colln_number(t)]
                if colln_tokens:
                    row_dict["Colln. No."] = _dedupe_colln_field(" ".join(colln_tokens))
                if cvr_tokens and cvr_ci is not None:
                    existing = clean_cell_string(row_dict.get("Cvr. Type", ""))
                    row_dict["Cvr. Type"] = clean_cell_string(
                        f"{existing} {' '.join(cvr_tokens)}".strip()
                    )
            else:
                row_dict[label] = clean_cell_string(" ".join(texts))
        if any(row_dict.values()):
            row_dicts.append(_normalize_assigned_row(row_dict))
    return row_dicts


def _is_colln_number(text: str) -> bool:
    s = clean_cell_string(text).replace(" ", "")
    return len(s) == 10 and s.isdigit()


def _is_cvr_type_token(text: str) -> bool:
    return clean_cell_string(text).upper() in _CVR_TYPES


def _is_insured_name_fragment(text: str) -> bool:
    """True when text is a plausible name fragment (not colln / coverage code)."""
    s = clean_cell_string(text)
    if not s:
        return False
    if _is_cvr_type_token(s):
        return False
    if _is_colln_number(s):
        return False
    return True


def _strip_non_name_tokens(text: str) -> str:
    """Remove collection numbers and TP/OD codes from insured-name text."""
    parts = clean_cell_string(text).split()
    kept = [
        p
        for p in parts
        if not _is_colln_number(p) and not _is_cvr_type_token(p)
    ]
    return clean_cell_string(" ".join(kept))


def _first_colln_number(text: str) -> str:
    for match in _COLLN_NUMBER_RE.finditer(clean_cell_string(text)):
        return match.group(1)
    return ""


def _strip_colln_tokens(text: str) -> str:
    """Remove 10-digit collection numbers mistakenly read into name cells."""
    return _strip_non_name_tokens(text)


def _dedupe_colln_field(text: str) -> str:
    nums = _COLLN_NUMBER_RE.findall(clean_cell_string(text))
    if not nums:
        return clean_cell_string(text)
    return nums[0]


def _separate_insured_colln_fields(row_dict: dict[str, str]) -> dict[str, str]:
    """
    Keep Colln. No. in its own column; strip collection numbers from Insured Name.
    """
    out = dict(row_dict)
    colln = _dedupe_colln_field(out.get("Colln. No.", ""))
    if not colln:
        colln = _first_colln_number(out.get("Colln. No.", ""))

    insured_raw = _strip_non_name_tokens(out.get("Insured Name", ""))
    colln_in_insured = _first_colln_number(out.get("Insured Name", ""))
    if colln_in_insured and not colln:
        colln = colln_in_insured
    insured_raw = _strip_colln_tokens(insured_raw)

    instl_existing = clean_cell_string(out.get("Instl No.", ""))
    instl, insured, parsed_colln = _parse_insured_bundle(insured_raw)
    if parsed_colln and not colln:
        colln = parsed_colln
        insured = _strip_colln_tokens(insured)

    if insured:
        out["Insured Name"] = insured
    elif insured_raw:
        out["Insured Name"] = insured_raw

    if instl:
        out["Instl No."] = instl
    elif instl_existing:
        out["Instl No."] = instl_existing

    if colln:
        out["Colln. No."] = colln
    else:
        out["Colln. No."] = ""

    return out


def _normalize_assigned_row(row_dict: dict[str, str]) -> dict[str, str]:
    out = _separate_insured_colln_fields(row_dict)

    prem = out.get("Premium / Ref. Premium (Rs.)", "")
    if prem:
        amounts = re.findall(r"[\d,]+\.\d{2}", prem)
        if amounts:
            out["Premium / Ref. Premium (Rs.)"] = amounts[0]
            if len(amounts) > 1 and not out.get("Comm. Rate"):
                out["Comm. Rate"] = amounts[1]

    pol_cell = out.get("Policy No.", "")
    if not _extract_policy_number(pol_cell):
        for label, val in list(out.items()):
            if label == "Policy No.":
                continue
            found = _extract_policy_number(val)
            if found:
                out["Policy No."] = found
                if label not in ("Insured Name", "Colln. No.") and val == found:
                    out[label] = ""
                break

    bank = out.get("Bank Fin.", "")
    if bank and "non" in bank.lower() and "exempt" in bank.lower():
        parts = re.split(r"\s+Non-?\s*$", bank, flags=re.IGNORECASE)
        out["Bank Fin."] = clean_cell_string(parts[0]) if parts else bank

    gst = out.get("GST Exempt/ Non-Exempt", "")
    if gst.lower().startswith("non"):
        out["GST Exempt/ Non-Exempt"] = "Non-Exempt" if "exempt" in gst.lower() else gst

    return out


def _extract_policy_number(text: str) -> str:
    m = _POLICY_RE.search(text.replace(" ", ""))
    if m:
        return m.group(0)
    m = _POLICY_RE.search(text)
    return m.group(0) if m else ""


def _parse_insured_bundle(bundle: str) -> tuple[str, str, str]:
    s = _strip_colln_tokens(clean_cell_string(bundle))
    if not s:
        return "", "", ""

    colln = _first_colln_number(s)
    if colln:
        s = _strip_colln_tokens(s)

    m = _INSTL_INSURED_COLLN_RE.match(s)
    if m:
        return m.group(1), m.group(2).strip(), m.group(3)
    m2 = re.match(r"^(\d+)\s+(.+)$", s)
    if m2:
        tail = m2.group(2).strip()
        if _is_colln_number(tail):
            return m2.group(1), "", tail
        return m2.group(1), tail, colln
    return "", s, colln


def _split_comm_and_date(cell: str) -> tuple[str, str]:
    s = clean_cell_string(cell)
    if not s:
        return "", ""
    comm_parts: list[str] = []
    date = ""
    for p in s.split():
        if _DATE_RE.match(p):
            date = p
        elif re.match(r"^[\d,]+\.\d{2}$", p):
            comm_parts.append(p)
    if not date:
        dm = re.search(r"\d{2}/\d{2}/\d{4}", s)
        if dm:
            date = dm.group(0)
            s = s.replace(date, "").strip()
            comm_parts = [s] if s else []
    comm = comm_parts[0] if comm_parts else ""
    if not comm:
        am = re.search(r"[\d,]+\.\d{2}", s)
        if am and am.group(0) != date:
            comm = am.group(0)
    return comm, date


def _is_footer_row(row_dict: dict[str, str]) -> bool:
    return bool(_FOOTER_PATTERNS.search(" ".join(row_dict.values())))


def _is_office_row(row_dict: dict[str, str]) -> bool:
    return bool(_OFFICE_ROW_RE.search(" ".join(row_dict.values())))


def _get_policy_from_row(row_dict: dict[str, str]) -> str:
    pol = _extract_policy_number(row_dict.get("Policy No.", ""))
    if pol:
        return pol
    for val in row_dict.values():
        found = _extract_policy_number(val)
        if found:
            return found
    return ""


def _row_has_premium_data(row_dict: dict[str, str]) -> bool:
    return bool(
        row_dict.get("Premium / Ref. Premium (Rs.)", "")
        or row_dict.get("Comm. / Ref. Comm. (Rs.)", "")
    )


def _normalize_pol_type(raw: str) -> str:
    s = clean_cell_string(raw).upper()
    if "RENEW" in s:
        return "RENEW"
    if "NEW" in s:
        return "NEW"
    return s


def _merge_cell_text(base: str, extra: str) -> str:
    """Join multi-line cell fragments without duplicating content."""
    a, b = clean_cell_string(base), clean_cell_string(extra)
    if not b:
        return a
    if not a:
        return b
    if b.upper() in a.upper():
        return a
    if a.upper() in b.upper():
        return b
    return f"{a} {b}".strip()


def _merge_product_description(base: str, extra: str) -> str:
    return _merge_cell_text(base, extra)


def _is_grid_continuation_row(row_dict: dict[str, str]) -> bool:
    """
    Visual row that continues the previous record (e.g. insured name line 2: 'CO.').
    """
    if _is_office_row(row_dict) or _is_footer_row(row_dict):
        return False
    if _get_policy_from_row(row_dict):
        return False
    if _row_has_premium_data(row_dict):
        return False
    cvr = clean_cell_string(row_dict.get("Cvr. Type", "")).upper()
    if cvr in _CVR_TYPES:
        return False
    insured_only = clean_cell_string(row_dict.get("Insured Name", ""))
    if insured_only and not _is_insured_name_fragment(insured_only):
        return False
    return any(
        clean_cell_string(row_dict.get(col, ""))
        for col in _MULTILINE_MERGE_COLUMNS
        if col != "Insured Name" or _is_insured_name_fragment(row_dict.get(col, ""))
    )


def _merge_multiline_grid_rows(rows: list[dict[str, str]]) -> list[dict[str, str]]:
    """Merge continuation lines into the previous grid row so each cell is complete."""
    if not rows:
        return []
    merged: list[dict[str, str]] = []
    for row in rows:
        if merged and _is_grid_continuation_row(row):
            prev = merged[-1]
            for col in _MULTILINE_MERGE_COLUMNS:
                fragment = clean_cell_string(row.get(col, ""))
                if not fragment:
                    continue
                if col == "Insured Name" and not _is_insured_name_fragment(fragment):
                    continue
                prev[col] = _merge_cell_text(prev.get(col, ""), fragment)
            stray_cvr = clean_cell_string(row.get("Cvr. Type", "")).upper()
            if stray_cvr in _CVR_TYPES and stray_cvr not in clean_cell_string(
                prev.get("Cvr. Type", "")
            ).upper():
                prev["Cvr. Type"] = stray_cvr
            stray_colln = _first_colln_number(row.get("Colln. No.", ""))
            if stray_colln and not _first_colln_number(prev.get("Colln. No.", "")):
                prev["Colln. No."] = stray_colln
            merged[-1] = _normalize_assigned_row(prev)
        else:
            merged.append(dict(row))
    return merged


def finalize_oriental_extracted_rows(
    rows: list[dict[str, object]],
) -> list[dict[str, object]]:
    """Ensure insured name and collection number stay in separate fields."""
    finalized: list[dict[str, object]] = []
    for row in rows:
        str_row = {str(k): str(v) if v is not None else "" for k, v in row.items()}
        finalized.append(_separate_insured_colln_fields(str_row))
    return finalized


@dataclass
class _PolicyAnchor:
    dept: str = ""
    product: str = ""
    pol_type: str = ""
    policy_no: str = ""
    instl_no: str = ""
    insured_name: str = ""
    colln_no: str = ""
    expiry_date: str = ""
    bank_fin: str = ""
    gst: str = ""
    coverages: list[dict[str, str]] | None = None

    def __post_init__(self) -> None:
        if self.coverages is None:
            self.coverages = []


def _append_coverage(anchor: _PolicyAnchor, row_dict: dict[str, str], inferred: str = "") -> None:
    cvr = clean_cell_string(row_dict.get("Cvr. Type", "")).upper()
    if cvr not in _CVR_TYPES:
        cvr = inferred.upper() if inferred else ""
    prem = row_dict.get("Premium / Ref. Premium (Rs.)", "")
    comm_raw = row_dict.get("Comm. / Ref. Comm. (Rs.)", "")
    comm, date = _split_comm_and_date(comm_raw)
    if not date:
        date = clean_cell_string(row_dict.get("Policy Expiry Date", ""))
    bank = row_dict.get("Bank Fin.", "")
    gst = row_dict.get("GST Exempt/ Non-Exempt", "")
    if bank:
        anchor.bank_fin = clean_cell_string(bank).replace("Non-", "").strip()
    if gst:
        anchor.gst = clean_cell_string(gst)
    if date and not anchor.expiry_date:
        anchor.expiry_date = date
    if prem or comm:
        anchor.coverages.append(
            {
                "Cvr. Type": cvr,
                "Premium / Ref. Premium (Rs.)": prem,
                "Comm. Rate": row_dict.get("Comm. Rate", ""),
                "Comm. / Ref. Comm. (Rs.)": comm,
            }
        )


def _anchor_to_output_rows(anchor: _PolicyAnchor, source_name: str) -> list[dict[str, object]]:
    if not anchor.policy_no or not anchor.coverages:
        return []
    out: list[dict[str, object]] = []
    for cov in anchor.coverages:
        row: dict[str, object] = {
            "Dept Description": anchor.dept,
            "Prod. Code Description": anchor.product,
            "Pol.Type": anchor.pol_type,
            "Policy No.": anchor.policy_no,
            "Instl No.": anchor.instl_no,
            "Insured Name": anchor.insured_name,
            "Colln. No.": anchor.colln_no,
            "Cvr. Type": cov.get("Cvr. Type", ""),
            "Premium / Ref. Premium (Rs.)": cov.get("Premium / Ref. Premium (Rs.)", ""),
            "Comm. Rate": cov.get("Comm. Rate", ""),
            "Comm. / Ref. Comm. (Rs.)": cov.get("Comm. / Ref. Comm. (Rs.)", ""),
            "Policy Expiry Date": anchor.expiry_date,
            "Bank Fin.": anchor.bank_fin,
            "GST Exempt/ Non-Exempt": anchor.gst,
            MERGE_GROUP_KEY: anchor.policy_no,
        }
        if source_name:
            row[SOURCE_FILE_KEY] = source_name
        out.append(row)
    return out


def _enrich_anchor_from_nearby_rows(
    anchor: _PolicyAnchor, body_rows: list[dict[str, str]], start_idx: int
) -> None:
    for j in range(max(0, start_idx - 2), start_idx):
        prev = body_rows[j]
        if _get_policy_from_row(prev) and prev.get("Policy No.") != anchor.policy_no:
            continue
        if not anchor.product:
            anchor.product = _merge_product_description(
                anchor.product, prev.get("Prod. Code Description", "")
            )
        if not anchor.pol_type:
            anchor.pol_type = _normalize_pol_type(prev.get("Pol.Type", ""))
        if not anchor.dept:
            anchor.dept = clean_cell_string(prev.get("Dept Description", ""))
        instl, insured, colln = _parse_insured_bundle(
            prev.get("Insured Name", "")
            or prev.get("Colln. No.", "")
            or prev.get("Instl No.", "")
        )
        if insured and _is_insured_name_fragment(insured):
            anchor.instl_no = instl or anchor.instl_no
            anchor.insured_name = _merge_cell_text(anchor.insured_name, insured)
            anchor.colln_no = colln or anchor.colln_no

    for j in range(start_idx + 1, min(start_idx + 3, len(body_rows))):
        nxt = body_rows[j]
        if _get_policy_from_row(nxt):
            break
        if not anchor.product:
            anchor.product = _merge_product_description(
                anchor.product, nxt.get("Prod. Code Description", "")
            )
        if not anchor.pol_type:
            anchor.pol_type = _normalize_pol_type(nxt.get("Pol.Type", ""))
        if not anchor.dept:
            anchor.dept = clean_cell_string(nxt.get("Dept Description", ""))
        instl, insured, colln = _parse_insured_bundle(
            nxt.get("Insured Name", "")
            or nxt.get("Colln. No.", "")
            or nxt.get("Instl No.", "")
        )
        if insured and _is_insured_name_fragment(insured):
            anchor.instl_no = instl or anchor.instl_no
            anchor.insured_name = _merge_cell_text(anchor.insured_name, insured)
            anchor.colln_no = colln or anchor.colln_no


def _process_body_rows(
    body_rows: list[dict[str, str]], source_name: str
) -> list[dict[str, object]]:
    """Turn grid rows into policy records (each record may span multiple grid rows)."""
    records: list[dict[str, object]] = []
    anchor: _PolicyAnchor | None = None

    def flush_anchor() -> None:
        nonlocal anchor
        if anchor is not None:
            records.extend(_anchor_to_output_rows(anchor, source_name))
            anchor = None

    for row_idx, row_dict in enumerate(body_rows):
        if _is_office_row(row_dict) or _is_footer_row(row_dict):
            continue
        if not any(clean_cell_string(v) for v in row_dict.values()):
            continue

        policy = _get_policy_from_row(row_dict)
        cvr = clean_cell_string(row_dict.get("Cvr. Type", "")).upper()
        has_premium = _row_has_premium_data(row_dict)

        if policy:
            flush_anchor()
            instl, insured, colln = _parse_insured_bundle(
                row_dict.get("Insured Name", "")
                or row_dict.get("Colln. No.", "")
                or row_dict.get("Instl No.", "")
            )
            pol_type = _normalize_pol_type(row_dict.get("Pol.Type", ""))
            comm, expiry = _split_comm_and_date(row_dict.get("Comm. / Ref. Comm. (Rs.)", ""))
            if not expiry:
                expiry = clean_cell_string(row_dict.get("Policy Expiry Date", ""))

            anchor = _PolicyAnchor(
                dept=clean_cell_string(row_dict.get("Dept Description", "")),
                product=clean_cell_string(row_dict.get("Prod. Code Description", "")),
                pol_type=pol_type,
                policy_no=policy,
                instl_no=instl or clean_cell_string(row_dict.get("Instl No.", "")),
                insured_name=insured,
                colln_no=colln or clean_cell_string(row_dict.get("Colln. No.", "")),
                expiry_date=expiry,
                bank_fin=clean_cell_string(row_dict.get("Bank Fin.", "")),
                gst=clean_cell_string(row_dict.get("GST Exempt/ Non-Exempt", "")),
            )
            _enrich_anchor_from_nearby_rows(anchor, body_rows, row_idx)
            if cvr in _CVR_TYPES or has_premium:
                _append_coverage(anchor, row_dict)
            continue

        if anchor is None:
            continue

        prod_bit = clean_cell_string(row_dict.get("Prod. Code Description", ""))
        if prod_bit and not has_premium and cvr not in _CVR_TYPES:
            anchor.product = _merge_product_description(anchor.product, prod_bit)
            continue

        if cvr in _CVR_TYPES or has_premium:
            inferred = (
                "OD"
                if anchor.coverages and anchor.coverages[-1].get("Cvr. Type") == "TP"
                else "TP"
            )
            if cvr not in _CVR_TYPES:
                cvr = inferred
            row_dict = dict(row_dict)
            row_dict["Cvr. Type"] = cvr
            _append_coverage(anchor, row_dict, inferred=cvr)

    flush_anchor()
    return records


def _parse_page_via_grid(
    tokens: list[TextToken], page_width: float, source_name: str
) -> list[dict[str, object]]:
    located = _locate_table(tokens, page_width)
    if located is None:
        logger.warning("Oriental: commission table not found on page (%s)", source_name)
        return []

    grid, _ = located
    body_tokens = _tokens_in_table_body(tokens, grid)
    grid_rows = _merge_multiline_grid_rows(_populate_grid(grid, body_tokens))

    logger.debug(
        "Oriental grid %s: cols=%d rows=%d region_y=%.0f-%.0f",
        source_name,
        len(grid.columns),
        len(grid.row_bands),
        grid.region_y0,
        grid.region_y1,
    )
    return _process_body_rows(grid_rows, source_name)


def _parse_oriental_page(path: Path, page_index: int, source_name: str) -> tuple[int, list[dict[str, object]]]:
    """Parse a single page (opens its own document handle for thread safety)."""
    doc = pymupdf.open(str(path))
    try:
        page = doc[page_index]
        tokens, page_width, engine = _page_tokens(page)
        page_rows = _parse_page_via_grid(tokens, page_width, source_name)
        logger.info(
            "Oriental page %d (%s): tokens=%d grid_rows=%d engine=%s",
            page_index + 1,
            source_name,
            len(tokens),
            len(page_rows),
            engine,
        )
        return page_index, page_rows
    except Exception as exc:
        logger.exception(
            "Oriental parse failed page %d file=%s: %s", page_index + 1, source_name, exc
        )
        return page_index, []
    finally:
        doc.close()


def extract_oriental_table_rows(
    pdf_source: Path | bytes, source_name: str = ""
) -> ParsedTableResult:
    tmp_pdf: Path | None = None
    if isinstance(pdf_source, bytes):
        fd, pname = tempfile.mkstemp(suffix=".pdf")
        os.close(fd)
        path = Path(pname)
        path.write_bytes(pdf_source)
        tmp_pdf = path
    else:
        path = Path(pdf_source)

    name = source_name or path.name
    all_rows: list[dict[str, object]] = []

    try:
        with pymupdf.open(str(path)) as doc:
            page_count = len(doc)
        if page_count == 0:
            page_results: list[tuple[int, list[dict[str, object]]]] = []
        elif page_count == 1:
            page_results = [_parse_oriental_page(path, 0, name)]
        else:
            page_results = run_parallel_map(
                lambda idx: _parse_oriental_page(path, idx, name),
                range(page_count),
            )
        for _idx, page_rows in sorted(page_results, key=lambda item: item[0]):
            all_rows.extend(page_rows)
    finally:
        if tmp_pdf is not None:
            try:
                tmp_pdf.unlink(missing_ok=True)
            except OSError:
                pass

    return ParsedTableResult(matched_headers={}, rows=finalize_oriental_extracted_rows(all_rows))


def extract_oriental_upload_bytes(raw: bytes, filename: str = "upload.pdf") -> ParsedTableResult:
    return extract_oriental_table_rows(raw, source_name=filename)


def get_oriental_fixed_values() -> dict[str, str]:
    cfg = _load_oriental_config()
    return dict(cfg.get("fixed_values", {}))


def get_oriental_output_mapping() -> dict[str, str]:
    cfg = _load_oriental_config()
    return dict(cfg.get("output_mapping", {}))
