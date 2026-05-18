"""Map validated PDF rows to the fixed Excel schema."""

from __future__ import annotations

import pandas as pd

from app.utils.cleaner import clean_cell_string, format_excel_numeric, format_risk_end_date, normalize_header

OUTPUT_COLUMNS = [
    "Sr No",
    "Month",
    "Quarter",
    "Invoice Date",
    "Invoice Number",
    "Insurer Name",
    "Policy No",
    "Endorsement No",
    "Policy details (New/Renewal)",
    "Insured Name",
    "Product Code",
    "Product Name",
    "Policy Issue date",
    "Risk Start Date",
    "Risk End Date",
    "Product Type",
    "Basic/OD Premium",
    "TP Premium",
    "Total Premium",
    "Basic/OD Rate (%)",
    "Basic/ OD Brokerage Amount",
    "TP Brokerage (%)",
    "TP Brokerage Amount",
    "Total Brokerage",
    "State",
    "Group/ Non Group",
]

# PDF source keys (canonical names after fuzzy match resolution)
FIELD_POLICY_OR_ENDT = "Policy/ Endt number"
FIELD_INSURED_NAME = "Insured Name"
FIELD_POLICY_EXPIRY = "Policy Expiry Date"
FIELD_ELG_PREMIUM = "ELG Premium Amount"
FIELD_COMMISSION = "Commission Amount"

# Drop rows whose only extracted content is spacer/junk — avoids gaps in Excel.
_SUBSTANCE_KEYS = frozenset(
    {
        "Policy No",
        "Insured Name",
        "Risk End Date",
        "Basic/OD Premium",
        "Basic/ OD Brokerage Amount",
    }
)


def _row_has_extracted_content(mapped: dict[str, object]) -> bool:
    return any(str(mapped.get(k, "") or "").strip() for k in _SUBSTANCE_KEYS)


def rows_to_output_dataframe(rows: list[dict[str, object]]) -> pd.DataFrame:
    """Build output DataFrame with exact column order; Sr No incremented from 1."""
    if not rows:
        return pd.DataFrame(columns=OUTPUT_COLUMNS)

    out_rows: list[dict[str, object]] = []
    for row in rows:
        mapped = map_row(row)
        if not _row_has_extracted_content(mapped):
            continue
        out_rows.append(mapped)

    for i, mapped in enumerate(out_rows, start=1):
        mapped["Sr No"] = i

    return pd.DataFrame(out_rows, columns=OUTPUT_COLUMNS)


def _new_india_row_has_substance(mapped: dict[str, object]) -> bool:
    policy = clean_cell_string(mapped.get("Policy No", "")).rstrip(":").strip()
    insured = clean_cell_string(mapped.get("Insured Name", ""))
    if not policy or not insured:
        return False
    if normalize_header(policy) in {
        "number",
        "policynumber",
        "policy",
        "total",
        "reporttotal",
    }:
        return False
    if normalize_header(insured) in {
        "name",
        "insuredname",
        "expiry",
        "date",
        "amount",
        "commission",
    }:
        return False
    if not any(ch.isdigit() for ch in policy):
        return False
    return True


def map_new_india_row(
    src: dict[str, object],
    field_mapping: dict[str, str],
    fixed_values: dict[str, str] | None = None,
) -> dict[str, object]:
    """Map New India schema labels (format 1 or 2) to the standard Excel columns."""
    base: dict[str, object] = {c: "" for c in OUTPUT_COLUMNS}
    for schema_label, output_col in field_mapping.items():
        if output_col not in base:
            continue
        raw = src.get(schema_label, "")
        if output_col == "Policy No":
            base[output_col] = clean_cell_string(raw).rstrip(":").strip()
        elif output_col in {"Risk Start Date", "Risk End Date", "Invoice Date"}:
            base[output_col] = format_risk_end_date(raw)
        elif output_col in {
            "Basic/OD Premium",
            "Basic/ OD Brokerage Amount",
            "TP Premium",
            "Total Premium",
            "Total Brokerage",
        }:
            base[output_col] = format_excel_numeric(raw)
        else:
            base[output_col] = clean_cell_string(raw)
    for out_col, val in (fixed_values or {}).items():
        if out_col in base:
            base[out_col] = val
    return base


def rows_to_new_india_output_dataframe(
    rows: list[dict[str, object]],
    field_mapping: dict[str, str] | None = None,
    fixed_values: dict[str, str] | None = None,
    format_mappings: dict[str, dict[str, str]] | None = None,
) -> pd.DataFrame:
    """
    Build Excel rows from New India PDF data.
    Supports mixed format_1 and format_2 rows in one batch (uses per-row format mapping).
    """
    if not rows:
        return pd.DataFrame(columns=OUTPUT_COLUMNS)

    from app.extractor.new_india_parser import (
        FORMAT_ID_KEY,
        _load_new_india_config,
        infer_format_id_for_row,
        strip_row_metadata,
    )

    config = _load_new_india_config()
    per_format = format_mappings or {
        fmt.format_id: dict(fmt.output_mapping) for fmt in config.formats
    }
    fallback_mapping = field_mapping or {}
    for fmt_map in per_format.values():
        fallback_mapping = {**fallback_mapping, **fmt_map}

    out_rows: list[dict[str, object]] = []
    for row in rows:
        fmt_id = str(row.get(FORMAT_ID_KEY, "") or "").strip()
        if not fmt_id:
            fmt_id = infer_format_id_for_row(strip_row_metadata(row), config)
        mapping = per_format.get(fmt_id, fallback_mapping)
        mapped = map_new_india_row(strip_row_metadata(row), mapping, fixed_values)
        if not _new_india_row_has_substance(mapped):
            continue
        out_rows.append(mapped)

    for i, mapped in enumerate(out_rows, start=1):
        mapped["Sr No"] = i

    return pd.DataFrame(out_rows, columns=OUTPUT_COLUMNS)


def map_oriental_row(
    src: dict[str, object],
    field_mapping: dict[str, str],
    fixed_values: dict[str, str] | None = None,
) -> dict[str, object]:
    """Map Oriental OCR schema labels to the standard Excel columns."""
    return map_new_india_row(src, field_mapping, fixed_values)


def _oriental_row_has_substance(mapped: dict[str, object]) -> bool:
    policy = clean_cell_string(mapped.get("Policy No", "")).rstrip(":").strip()
    insured = clean_cell_string(mapped.get("Insured Name", ""))
    if not policy or not insured:
        return False
    if normalize_header(policy) in {"number", "policynumber", "policy", "total"}:
        return False
    if normalize_header(insured) in {"name", "insuredname", "expiry", "date"}:
        return False
    return any(ch.isdigit() for ch in policy)


def rows_to_oriental_output_dataframe(
    rows: list[dict[str, object]],
    field_mapping: dict[str, str] | None = None,
    fixed_values: dict[str, str] | None = None,
) -> pd.DataFrame:
    """Build Excel rows from Oriental PDF OCR data."""
    if not rows:
        return pd.DataFrame(columns=OUTPUT_COLUMNS)

    from app.extractor.oriental_parser import get_oriental_output_mapping

    mapping = field_mapping or get_oriental_output_mapping()
    out_rows: list[dict[str, object]] = []
    for row in rows:
        clean = {k: v for k, v in row.items() if not str(k).startswith("__")}
        mapped = map_oriental_row(clean, mapping, fixed_values)
        if not _oriental_row_has_substance(mapped):
            continue
        out_rows.append(mapped)

    for i, mapped in enumerate(out_rows, start=1):
        mapped["Sr No"] = i

    return pd.DataFrame(out_rows, columns=OUTPUT_COLUMNS)


def compute_oriental_merge_ranges(df: pd.DataFrame) -> list[tuple[int, int]]:
    """
    Return (start, end) row index pairs (0-based, inclusive) where consecutive rows
    share the same Policy No and should have shared columns merged in Excel.
    """
    if df.empty or "Policy No" not in df.columns:
        return []
    ranges: list[tuple[int, int]] = []
    i = 0
    while i < len(df):
        policy = clean_cell_string(df.iloc[i].get("Policy No", ""))
        j = i + 1
        while j < len(df):
            next_policy = clean_cell_string(df.iloc[j].get("Policy No", ""))
            if not policy or next_policy != policy:
                break
            j += 1
        if j - i > 1:
            ranges.append((i, j - 1))
        i = j
    return ranges


ORIENTAL_MERGE_COLUMNS = frozenset(
    {
        "Insurer Name",
        "Policy No",
        "Policy details (New/Renewal)",
        "Insured Name",
        "Product Name",
        "Risk End Date",
    }
)


def apply_oriental_worksheet_merges(ws, df: pd.DataFrame) -> None:
    """Merge shared policy fields vertically for TP/OD row groups."""
    from openpyxl.styles import Alignment
    from openpyxl.utils import get_column_letter

    ranges = compute_oriental_merge_ranges(df)
    if not ranges:
        return

    col_indexes = [
        df.columns.get_loc(col) + 1
        for col in ORIENTAL_MERGE_COLUMNS
        if col in df.columns
    ]
    for start, end in ranges:
        excel_start = start + 2
        excel_end = end + 2
        for col_idx in col_indexes:
            col_letter = get_column_letter(col_idx)
            ws.merge_cells(f"{col_letter}{excel_start}:{col_letter}{excel_end}")
            top_cell = ws[f"{col_letter}{excel_start}"]
            top_cell.alignment = Alignment(vertical="center", wrap_text=True)

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            if cell.alignment is None:
                cell.alignment = Alignment(vertical="top", wrap_text=False)


def map_row(src: dict[str, object]) -> dict[str, object]:
    """Map United India PDF rows using output_mapping from pdf_insurers.json."""
    from app.admin.config_service import get_pdf_fixed_values, get_united_india_output_mapping

    return map_new_india_row(
        src,
        get_united_india_output_mapping(),
        get_pdf_fixed_values("united_india"),
    )
