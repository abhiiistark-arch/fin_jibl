from __future__ import annotations

import logging
from typing import Dict

import pandas as pd

from .constants import DATE_COLUMNS, STANDARD_OUTPUT_COLUMNS
from .models import InsurerConfig, TableCandidate
from .utils import clean_text, normalize_header, quarter_from_month, safe_to_datetime

LOGGER = logging.getLogger(__name__)


def _make_source_column_lookup(df: pd.DataFrame) -> Dict[str, str]:
    lookup = {}
    for col in df.columns:
        if col is None:
            continue
        clean = clean_text(col)
        if clean and clean not in lookup:
            lookup[clean] = col
        normalized = normalize_header(clean)
        if normalized and normalized not in lookup:
            lookup[normalized] = col
    return lookup


def _resolve_source_column(source_lookup: Dict[str, str], expected_name: str, insurer_config: InsurerConfig) -> str | None:
    direct = source_lookup.get(expected_name)
    if direct is not None:
        return direct

    normalized = source_lookup.get(normalize_header(expected_name))
    if normalized is not None:
        return normalized

    for required, aliases in insurer_config.header_aliases.items():
        if normalize_header(required) != normalize_header(expected_name):
            continue
        for alias in aliases:
            via_alias = source_lookup.get(alias) or source_lookup.get(normalize_header(alias))
            if via_alias is not None:
                return via_alias
    return None


def transform_table_to_standard(candidate: TableCandidate, insurer_config: InsurerConfig) -> pd.DataFrame:
    source_df = candidate.dataframe.copy()
    source_lookup = _make_source_column_lookup(source_df)
    output_df = pd.DataFrame(index=source_df.index)

    for col in STANDARD_OUTPUT_COLUMNS:
        output_df[col] = ""

    for output_col, source_col_name in insurer_config.output_mapping.items():
        if output_col not in output_df.columns:
            continue
        source_col = _resolve_source_column(source_lookup, source_col_name, insurer_config)
        if source_col is None:
            candidate.warnings.append(f"Missing mapped source column '{source_col_name}' for '{output_col}'")
            continue
        output_df[output_col] = source_df[source_col].map(clean_text)

    for out_col, fixed_val in insurer_config.fixed_values.items():
        if out_col in output_df.columns:
            output_df[out_col] = fixed_val

    formula = insurer_config.preprocess.get("basic_od_brokerage_amount_formula", "").strip()
    if formula == "Commission + Incentive Amount":
        commission_col = source_lookup.get("Commission")
        incentive_col = source_lookup.get("Incentive Amount")
        if commission_col is not None and incentive_col is not None:
            comm = pd.to_numeric(source_df[commission_col], errors="coerce").fillna(0)
            inc = pd.to_numeric(source_df[incentive_col], errors="coerce").fillna(0)
            output_df["Basic/ OD Brokerage Amount"] = (comm + inc).round(2)
        else:
            candidate.warnings.append(
                "Formula 'Commission + Incentive Amount' could not be applied due to missing source columns."
            )

    if "Insurer Name" in output_df.columns and output_df["Insurer Name"].eq("").all():
        output_df["Insurer Name"] = insurer_config.insurer_name

    for date_col in DATE_COLUMNS:
        if date_col not in output_df.columns:
            continue
        parsed = output_df[date_col].map(safe_to_datetime)
        output_df[date_col] = parsed

    base_date = output_df["Invoice Date"].copy()
    missing_invoice = base_date.isna()
    base_date.loc[missing_invoice] = output_df.loc[missing_invoice, "Policy Issue date"]

    month_vals = []
    quarter_vals = []
    for dt_val in base_date.tolist():
        if isinstance(dt_val, pd.Timestamp):
            month_vals.append(dt_val.strftime("%B"))
            quarter_vals.append(quarter_from_month(dt_val.month))
        else:
            month_vals.append("")
            quarter_vals.append("")

    if output_df["Month"].eq("").all():
        output_df["Month"] = month_vals
    if output_df["Quarter"].eq("").all():
        output_df["Quarter"] = quarter_vals

    content_columns = [c for c in STANDARD_OUTPUT_COLUMNS if c not in {"Sr No", "Month", "Quarter"}]
    non_empty_mask = output_df[content_columns].apply(
        lambda row: any(clean_text(val) != "" for val in row.values), axis=1
    )
    output_df = output_df[non_empty_mask].copy()
    output_df = output_df[STANDARD_OUTPUT_COLUMNS]
    return output_df


def add_running_sr_no(df: pd.DataFrame, start_from: int = 1) -> pd.DataFrame:
    if df.empty:
        return df
    out = df.copy()
    out["Sr No"] = range(start_from, start_from + len(out))
    return out

