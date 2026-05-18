"""
Extract commission tables from New India PDFs (format 1 and format 2).
Collects matching tables on every page; format is auto-detected per table.
Strict row filtering drops headers, footers, and non-schema noise.
"""

from __future__ import annotations

import json
import logging
import os
import re
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable, Iterable, Iterator, Sequence

import pdfplumber
import pymupdf

from app.extractor.pdf_parser import (
    ParsedTableResult,
    SchemaMatch,
    TABLE_PRESETS,
    _dedupe_header,
    _row_to_canonical,
    normalize_header_cells,
    validate_table,
)
from app.utils.cleaner import clean_cell_string, normalize_header

logger = logging.getLogger(__name__)

_CONFIG_PATH = Path(__file__).resolve().parent.parent / "config" / "pdf_insurers.json"

# Internal metadata on extracted rows (stripped before Excel mapping).
FORMAT_ID_KEY = "__format_id__"
SOURCE_FILE_KEY = "__source_file__"

# Normalized schema labels from both formats — used to detect repeated header rows.
_ALL_SCHEMA_LABEL_NORMS: frozenset[str] = frozenset(
    {
        normalize_header(label)
        for labels in (
            (
                "Department",
                "Policy Number",
                "Endorsement Number",
                "Insured Name",
                "Client Type",
                "Effective Start Date",
                "Policy Expiry Date",
                "Premium Amount",
                "Commission",
            ),
            (
                "Invoice Number",
                "Invoice Date",
                "Dept",
                "Policy Number",
                "Endorsement Number",
                "Insured Name",
                "Insured Type",
                "Policy Inception Date",
                "Policy Expiry Date",
                "Commission Percentage",
                "Premium",
                "Commission",
                "Portal Expenses",
            ),
        )
        for label in labels
    }
)

_INVALID_POLICY_NORMS = frozenset(
    {
        "number",
        "policynumber",
        "policy",
        "policyno",
        "dept",
        "department",
        "total",
        "reporttotal",
        "na",
        "n/a",
    }
)

_INVALID_INSURED_NORMS = frozenset(
    {
        "insuredname",
        "name",
        "customername",
        "expiry",
        "date",
        "number",
        "amount",
        "commission",
        "premium",
        "premiumamount",
        "policyexpirydate",
        "effectivestartdate",
        "policyinceptiondate",
        "clienttype",
        "insuredtype",
    }
)

_FOOTER_CELL_PATTERNS = re.compile(
    r"(report\s*total|collection\s*da|accounting|account\s*type|"
    r"like\s*\(|portal\s*expenses|commission\s*cycle|page\s*\d+\s*of|"
    r"grand\s*total|sub\s*total|printed\s*on|run\s*date)",
    re.IGNORECASE,
)

_POLICY_DIGITS_RE = re.compile(r"\d{6,}")


@dataclass(frozen=True)
class PdfFormatConfig:
    format_id: str
    schema_labels: tuple[str, ...]
    min_matches: int
    required_columns: tuple[str, ...]
    section_break_headers: frozenset[str]
    output_mapping: dict[str, str]


@dataclass(frozen=True)
class NewIndiaConfig:
    insurer_name: str
    fixed_values: dict[str, str]
    formats: tuple[PdfFormatConfig, ...]
    all_schema_norms: frozenset[str]


def _load_new_india_config() -> NewIndiaConfig:
    with _CONFIG_PATH.open("r", encoding="utf-8") as fh:
        raw = json.load(fh)
    payload = raw["new_india"]
    formats: list[PdfFormatConfig] = []
    all_norms: set[str] = set()
    for fmt in payload["formats"]:
        labels = tuple(fmt["schema_labels"])
        all_norms.update(normalize_header(l) for l in labels)
        formats.append(
            PdfFormatConfig(
                format_id=fmt["id"],
                schema_labels=labels,
                min_matches=int(fmt.get("min_matches", 6)),
                required_columns=tuple(
                    fmt.get("required_columns", ["Policy Number", "Insured Name"])
                ),
                section_break_headers=frozenset(
                    normalize_header(h) for h in fmt.get("section_break_headers", [])
                ),
                output_mapping=dict(fmt["output_mapping"]),
            )
        )
    return NewIndiaConfig(
        insurer_name=payload.get("insurer_name", "New India"),
        fixed_values=dict(payload.get("fixed_values", {})),
        formats=tuple(formats),
        all_schema_norms=frozenset(all_norms),
    )


def _format_has_required_columns(
    expected_to_pdf: dict[str, str], fmt: PdfFormatConfig
) -> bool:
    return all(col in expected_to_pdf for col in fmt.required_columns)


def _pick_format_for_headers(
    headers: Sequence[str], config: NewIndiaConfig
) -> tuple[PdfFormatConfig | None, dict[str, str], dict[str, str]]:
    best_fmt: PdfFormatConfig | None = None
    best_pdf_to_expected: dict[str, str] = {}
    best_expected_to_pdf: dict[str, str] = {}
    best_count = 0

    for fmt in config.formats:
        ok, pdf_to_expected, expected_to_pdf = validate_table(
            headers, fmt.schema_labels, fmt.min_matches
        )
        if not ok or not _format_has_required_columns(expected_to_pdf, fmt):
            continue
        count = len(expected_to_pdf)
        if count > best_count:
            best_count = count
            best_fmt = fmt
            best_pdf_to_expected = pdf_to_expected
            best_expected_to_pdf = expected_to_pdf

    return best_fmt, best_pdf_to_expected, best_expected_to_pdf


def _find_new_india_schema_in_matrix(
    matrix: Sequence[Sequence[Any]], config: NewIndiaConfig
) -> tuple[PdfFormatConfig, list[str], list[list[Any]], dict[str, str]] | None:
    if len(matrix) < 2:
        return None
    non_empty_cols = sum(
        1 for c in normalize_header_cells(matrix[0] if matrix else []) if c
    )
    scan = min(15, len(matrix))
    for i in range(scan):
        row_cells = normalize_header_cells(matrix[i])
        if sum(1 for c in row_cells if c) < 4:
            continue
        headers_list = _dedupe_header(list(row_cells))
        fmt, pdf_to_expected, _ = _pick_format_for_headers(headers_list, config)
        if fmt is None:
            continue
        body = list(matrix[i + 1 :])
        if not body:
            continue
        return fmt, headers_list, body, pdf_to_expected
    return None


def _normalize_policy_number(value: object) -> str:
    s = clean_cell_string(value).rstrip(":").strip()
    return s


def _is_valid_policy_number(value: object) -> bool:
    s = _normalize_policy_number(value)
    if not s:
        return False
    nh = normalize_header(s)
    if nh in _INVALID_POLICY_NORMS:
        return False
    if "newindia" in nh.replace(" ", ""):
        return False
    if _FOOTER_CELL_PATTERNS.search(s):
        return False
    if not _POLICY_DIGITS_RE.search(s):
        return False
    return True


def _is_valid_insured_name(value: object) -> bool:
    s = clean_cell_string(value)
    if len(s) < 4:
        return False
    nh = normalize_header(s)
    if nh in _INVALID_INSURED_NORMS:
        return False
    if _FOOTER_CELL_PATTERNS.search(s):
        return False
    if nh in _ALL_SCHEMA_LABEL_NORMS:
        return False
    if not re.search(r"[A-Za-z]{2,}", s):
        return False
    return True


def _row_values_match_schema_labels(row_dict: dict[str, object], config: NewIndiaConfig) -> int:
    """Count cells whose value equals a column header label (repeated header row)."""
    hits = 0
    for val in row_dict.values():
        n = normalize_header(clean_cell_string(val))
        if n and n in config.all_schema_norms:
            hits += 1
    return hits


def _row_is_repeated_header(row_dict: dict[str, object], config: NewIndiaConfig) -> bool:
    if _row_values_match_schema_labels(row_dict, config) >= 2:
        return True
    policy = clean_cell_string(row_dict.get("Policy Number", ""))
    insured = clean_cell_string(row_dict.get("Insured Name", ""))
    if normalize_header(policy) in _INVALID_POLICY_NORMS:
        return True
    if normalize_header(insured) in _INVALID_INSURED_NORMS:
        return True
    combined = f"{policy} {insured}".lower()
    if "expiry" in combined and "amount" in combined:
        return True
    if policy.lower() in {"number", "policy number"} or insured.lower() in {"name", "insured name"}:
        return True
    return False


def _row_is_footer_or_metadata(row: Sequence[Any]) -> bool:
    text = " ".join(clean_cell_string(c) for c in row if clean_cell_string(c))
    if not text:
        return False
    if _FOOTER_CELL_PATTERNS.search(text):
        return True
    if "???" in text and "report" in text.lower():
        return True
    return False


def _row_is_section_break(row: Sequence[Any], section_break_headers: frozenset[str]) -> bool:
    non_empty = [clean_cell_string(c) for c in row if clean_cell_string(c)]
    if len(non_empty) != 1:
        return False
    return normalize_header(non_empty[0]) in section_break_headers


def _is_valid_new_india_data_row(row_dict: dict[str, object], config: NewIndiaConfig) -> bool:
    if _row_is_repeated_header(row_dict, config):
        return False
    policy = row_dict.get("Policy Number", "")
    insured = row_dict.get("Insured Name", "")
    has_policy = _is_valid_policy_number(policy)
    has_insured = _is_valid_insured_name(insured)
    if has_policy and has_insured:
        return True
    return False


def _is_name_continuation_row(row_dict: dict[str, object]) -> bool:
    """Row with only a name fragment (split across lines in PDF)."""
    policy = _normalize_policy_number(row_dict.get("Policy Number", ""))
    insured = clean_cell_string(row_dict.get("Insured Name", ""))
    if policy:
        return False
    if not _is_valid_insured_name(insured):
        return False
    for key in row_dict:
        if key in ("Insured Name",):
            continue
        if clean_cell_string(row_dict.get(key, "")):
            return False
    return True


def _merge_name_continuation(
    rows_out: list[dict[str, object]], row_dict: dict[str, object]
) -> bool:
    if not rows_out:
        return False
    prev = rows_out[-1]
    if not _is_valid_policy_number(prev.get("Policy Number", "")):
        return False
    fragment = clean_cell_string(row_dict.get("Insured Name", ""))
    if not fragment:
        return False
    prev_name = clean_cell_string(prev.get("Insured Name", ""))
    if fragment.upper() in prev_name.upper():
        return True
    prev["Insured Name"] = f"{prev_name} {fragment}".strip()
    return True


def _count_valid_body_rows(
    body: list[list[Any]],
    headers_list: list[str],
    pdf_to_expected: dict[str, str],
    config: NewIndiaConfig,
    fmt: PdfFormatConfig,
) -> int:
    count = 0
    for r in body:
        if _row_is_section_break(r, fmt.section_break_headers) or _row_is_footer_or_metadata(r):
            continue
        if not any(clean_cell_string(c) for c in r):
            continue
        row_dict = _row_to_canonical(r, headers_list, pdf_to_expected)
        if _is_valid_new_india_data_row(row_dict, config):
            count += 1
    return count


def _process_body_rows(
    body: list[list[Any]],
    headers_list: list[str],
    pdf_to_expected: dict[str, str],
    config: NewIndiaConfig,
    fmt: PdfFormatConfig,
    rows_out: list[dict[str, object]],
    name: str,
) -> int:
    added = 0
    for r in body:
        if _row_is_section_break(r, fmt.section_break_headers):
            continue
        if _row_is_footer_or_metadata(r):
            continue
        if not any(clean_cell_string(c) if c is not None else False for c in r):
            continue
        try:
            row_dict = _row_to_canonical(r, headers_list, pdf_to_expected)
        except Exception as e:
            logger.warning("Corrupt row skipped in %s: %s", name, e)
            continue
        if not row_dict:
            continue
        if _is_name_continuation_row(row_dict):
            if _merge_name_continuation(rows_out, row_dict):
                continue
        if not _is_valid_new_india_data_row(row_dict, config):
            logger.debug("Skipped non-data row in %s: %s", name, row_dict)
            continue
        row_dict[FORMAT_ID_KEY] = fmt.format_id
        if name:
            row_dict[SOURCE_FILE_KEY] = name
        rows_out.append(row_dict)
        added += 1
    return added


def infer_format_id_for_row(row_dict: dict[str, object], config: NewIndiaConfig) -> str:
    """Pick format_1 vs format_2 from populated schema fields when metadata is missing."""
    best_id = config.formats[0].format_id
    best_score = -1
    for fmt in config.formats:
        score = sum(
            1
            for label in fmt.schema_labels
            if clean_cell_string(row_dict.get(label, ""))
        )
        if score > best_score:
            best_score = score
            best_id = fmt.format_id
    return best_id


def strip_row_metadata(row_dict: dict[str, object]) -> dict[str, object]:
    return {k: v for k, v in row_dict.items() if not str(k).startswith("__")}


def pdf_contains_new_india_tables(pdf_source: Path | bytes) -> bool:
    """Quick check whether a PDF has at least one New India commission table."""
    result = extract_new_india_table_rows(pdf_source, source_name="__probe__")
    return bool(result.rows)


def _iter_all_tables_pdfplumber(path: Path, config: NewIndiaConfig) -> Iterator[tuple[PdfFormatConfig, SchemaMatch]]:
    with pdfplumber.open(str(path)) as pdf:
        for page in pdf.pages:
            page_candidates: list[tuple[int, PdfFormatConfig, SchemaMatch]] = []
            for preset in TABLE_PRESETS:
                if preset:
                    tables = page.extract_tables(table_settings=preset)
                else:
                    tables = page.extract_tables()
                for t in tables or []:
                    if not t:
                        continue
                    hit = _find_new_india_schema_in_matrix(t, config)
                    if hit is None:
                        continue
                    fmt, headers_list, body, pdf_to_expected = hit
                    valid_count = _count_valid_body_rows(
                        body, headers_list, pdf_to_expected, config, fmt
                    )
                    if valid_count < 1:
                        continue
                    page_candidates.append(
                        (valid_count, fmt, (headers_list, body, pdf_to_expected))
                    )
            if not page_candidates:
                continue
            page_candidates.sort(key=lambda x: -x[0])
            seen_keys: set[tuple[str, tuple[str, ...]]] = set()
            for valid_count, fmt, match in page_candidates:
                headers_list = match[0]
                header_key = tuple(normalize_header(h) for h in headers_list if h)
                dedupe_key = (fmt.format_id, header_key)
                if dedupe_key in seen_keys:
                    continue
                seen_keys.add(dedupe_key)
                yield fmt, match


def _iter_all_tables_pymupdf(path: Path, config: NewIndiaConfig) -> Iterator[tuple[PdfFormatConfig, SchemaMatch]]:
    doc = pymupdf.open(str(path))
    try:
        for page in doc:
            find_tables = getattr(page, "find_tables", None)
            if not callable(find_tables):
                continue
            tabs = find_tables()
            if tabs is None:
                continue
            table_list = getattr(tabs, "tables", []) or []
            for tab in table_list:
                try:
                    data = tab.extract()
                except Exception as e:
                    logger.debug("pymupdf extract failed on a table: %s", e)
                    continue
                if not data:
                    continue
                hit = _find_new_india_schema_in_matrix(data, config)
                if hit is None:
                    continue
                fmt, headers_list, body, pdf_to_expected = hit
                if _count_valid_body_rows(body, headers_list, pdf_to_expected, config, fmt) < 1:
                    continue
                yield fmt, (headers_list, body, pdf_to_expected)
    finally:
        doc.close()


def extract_new_india_table_rows(
    pdf_source: Path | bytes, source_name: str = ""
) -> ParsedTableResult:
    config = _load_new_india_config()
    tmp_path: Path | None = None
    if isinstance(pdf_source, bytes):
        fd, pname = tempfile.mkstemp(suffix=".pdf")
        os.close(fd)
        Path(pname).write_bytes(pdf_source)
        path = Path(pname)
        tmp_path = path
    else:
        path = Path(pdf_source)

    name = source_name or path.name
    pipelines: list[tuple[str, Callable[[Path], Iterable[tuple[PdfFormatConfig, SchemaMatch]]]]] = [
        ("pdfplumber", lambda p: _iter_all_tables_pdfplumber(p, config)),
        ("pymupdf", lambda p: _iter_all_tables_pymupdf(p, config)),
    ]

    try:
        for engine, iterate in pipelines:
            try:
                rows_out: list[dict[str, object]] = []
                matched_headers: dict[str, str] = {}
                table_index = 0
                for fmt, (headers_list, body, pdf_to_expected) in iterate(path):
                    table_index += 1
                    if not matched_headers:
                        matched_headers = pdf_to_expected
                    logger.info(
                        "New India table %d (%s): file=%s engine=%s cols=%s body_rows=%d",
                        table_index,
                        fmt.format_id,
                        name,
                        engine,
                        list(pdf_to_expected.values()),
                        len(body),
                    )
                    added = _process_body_rows(
                        body, headers_list, pdf_to_expected, config, fmt, rows_out, name
                    )
                    logger.info("New India table %d: kept %d data row(s)", table_index, added)

                if table_index > 0:
                    logger.info(
                        "New India: %d row(s) from %d table(s) via %s file=%s",
                        len(rows_out),
                        table_index,
                        engine,
                        name,
                    )
                    return ParsedTableResult(matched_headers=matched_headers, rows=rows_out)

                logger.warning("New India: no qualifying table with %s (%s)", engine, name)
            except Exception as e:
                logger.exception("New India pipeline %s failed for %s: %s", engine, name, e)
                continue

        logger.warning("New India: no valid table in %s", name)
        return ParsedTableResult(matched_headers={}, rows=[])
    finally:
        if tmp_path is not None:
            try:
                tmp_path.unlink(missing_ok=True)
            except OSError:
                logger.debug("Temp PDF could not be removed: %s", tmp_path)


def extract_new_india_upload_bytes(raw: bytes, filename: str = "upload.pdf") -> ParsedTableResult:
    return extract_new_india_table_rows(raw, source_name=filename)


def get_new_india_output_mapping() -> dict[str, str]:
    config = _load_new_india_config()
    merged: dict[str, str] = {}
    for fmt in config.formats:
        merged.update(fmt.output_mapping)
    return merged


def get_new_india_format_mappings() -> dict[str, dict[str, str]]:
    """Per-format output mappings (format_1 and format_2)."""
    config = _load_new_india_config()
    return {fmt.format_id: dict(fmt.output_mapping) for fmt in config.formats}


def get_new_india_fixed_values() -> dict[str, str]:
    return dict(_load_new_india_config().fixed_values)
