from __future__ import annotations

import logging
from pathlib import Path
from typing import Dict, List, Tuple

import pandas as pd
from openpyxl import load_workbook

from .models import InsurerConfig, TableCandidate
from .utils import normalize_header

LOGGER = logging.getLogger(__name__)

try:
    from rapidfuzz import fuzz
except Exception:  # pragma: no cover
    fuzz = None


def _make_alias_lookup(insurer_config: InsurerConfig) -> Dict[str, str]:
    alias_lookup: Dict[str, str] = {}
    for required in insurer_config.required_headers:
        alias_lookup[normalize_header(required)] = required
        for alias in insurer_config.header_aliases.get(required, []):
            alias_lookup[normalize_header(alias)] = required
    return alias_lookup


def _match_header(
    source_header: str, alias_lookup: Dict[str, str], insurer_config: InsurerConfig
) -> Tuple[bool, str]:
    normalized = normalize_header(source_header)
    if not normalized:
        return False, ""
    if normalized in alias_lookup:
        return True, alias_lookup[normalized]

    if insurer_config.scan.enable_fuzzy_matching and fuzz:
        best_header = ""
        best_score = 0
        for known, expected in alias_lookup.items():
            score = fuzz.ratio(normalized, known)
            if score > best_score:
                best_score = score
                best_header = expected
        if best_score >= insurer_config.scan.fuzzy_match_threshold:
            return True, best_header
    return False, ""


def _read_all_rows(workbook_path: Path, sheet_name: str) -> pd.DataFrame:
    return pd.read_excel(
        workbook_path,
        sheet_name=sheet_name,
        header=None,
        engine=None,
        dtype=object,
    )


def _build_table_from_header(
    all_rows_df: pd.DataFrame,
    header_row_idx: int,
    max_blank_rows_inside_table: int,
) -> pd.DataFrame:
    raw_headers = list(all_rows_df.iloc[header_row_idx].values)
    raw_headers = ["" if pd.isna(v) else str(v).strip() for v in raw_headers]

    deduped = []
    counts: Dict[str, int] = {}
    for h in raw_headers:
        key = h if h else "__blank__"
        counts[key] = counts.get(key, 0) + 1
        if key == "__blank__":
            deduped.append("")
        elif counts[key] > 1:
            deduped.append(f"{h}__dup{counts[key]}")
        else:
            deduped.append(h)

    data_df = all_rows_df.iloc[header_row_idx + 1 :].copy()
    data_df.columns = deduped
    data_df = data_df.reset_index(drop=True)

    blank_streak = 0
    stop_idx = len(data_df)
    for idx, row in data_df.iterrows():
        row_is_blank = row.isna().all() or all(str(v).strip() == "" for v in row.fillna(""))
        if row_is_blank:
            blank_streak += 1
            if blank_streak >= max_blank_rows_inside_table:
                stop_idx = idx - max_blank_rows_inside_table + 1
                break
        else:
            blank_streak = 0

    data_df = data_df.iloc[:stop_idx].copy()
    return data_df


def scan_workbook_for_tables(workbook_path: Path, insurer_config: InsurerConfig) -> List[TableCandidate]:
    candidates: List[TableCandidate] = []
    alias_lookup = _make_alias_lookup(insurer_config)
    required_set = set(insurer_config.required_headers)

    try:
        excel_file = pd.ExcelFile(workbook_path)
        sheet_names = excel_file.sheet_names
    except Exception as exc:
        LOGGER.exception("Failed to open workbook: %s", workbook_path)
        return [
            TableCandidate(
                workbook_path=workbook_path,
                sheet_name="__workbook__",
                header_row_idx=-1,
                dataframe=pd.DataFrame(),
                header_map={},
                errors=[f"Cannot open workbook: {exc}"],
            )
        ]

    hidden_sheets = set()
    if workbook_path.suffix.lower() in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
        try:
            wb = load_workbook(workbook_path, read_only=True, data_only=True)
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                if ws.sheet_state == "hidden":
                    hidden_sheets.add(sheet_name)
        except Exception:
            LOGGER.warning("Hidden sheet metadata unavailable for %s", workbook_path.name)

    for sheet_name in sheet_names:
        if sheet_name in hidden_sheets and not insurer_config.scan.include_hidden_sheets:
            LOGGER.info("Skipping hidden sheet: %s in %s", sheet_name, workbook_path.name)
            continue

        try:
            sheet_rows = _read_all_rows(workbook_path, sheet_name)
        except Exception as exc:
            candidates.append(
                TableCandidate(
                    workbook_path=workbook_path,
                    sheet_name=sheet_name,
                    header_row_idx=-1,
                    dataframe=pd.DataFrame(),
                    header_map={},
                    errors=[f"Cannot read sheet: {exc}"],
                )
            )
            continue

        if sheet_rows.empty:
            continue

        max_scan = min(insurer_config.scan.max_header_scan_rows, len(sheet_rows))
        for r_idx in range(max_scan):
            row = sheet_rows.iloc[r_idx].tolist()
            found_headers: Dict[str, str] = {}
            for cell_value in row:
                matched, expected_header = _match_header(str(cell_value), alias_lookup, insurer_config)
                if matched and expected_header not in found_headers:
                    found_headers[expected_header] = str(cell_value).strip()

            if not found_headers:
                continue

            coverage = len(found_headers) / max(1, len(required_set))
            if len(found_headers) < insurer_config.scan.min_required_header_matches:
                continue
            if coverage < insurer_config.scan.min_header_match_ratio:
                continue

            extracted_df = _build_table_from_header(
                sheet_rows,
                header_row_idx=r_idx,
                max_blank_rows_inside_table=insurer_config.scan.max_blank_rows_inside_table,
            )

            if extracted_df.empty:
                continue

            missing_headers = sorted(required_set - set(found_headers.keys()))
            warnings = []
            if missing_headers:
                warnings.append(f"Missing expected headers: {missing_headers}")

            candidates.append(
                TableCandidate(
                    workbook_path=workbook_path,
                    sheet_name=sheet_name,
                    header_row_idx=r_idx,
                    dataframe=extracted_df,
                    header_map=found_headers,
                    warnings=warnings,
                    table_id=f"{workbook_path.name}:{sheet_name}:row{r_idx+1}",
                )
            )

    return candidates

