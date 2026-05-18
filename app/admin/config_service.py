"""Load and persist insurer field mappings for the admin UI."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from app.excel_pipeline.constants import STANDARD_OUTPUT_COLUMNS
from app.extractor.mapper import OUTPUT_COLUMNS
from app.extractor.pdf_parser import EXPECTED_SCHEMA_LABELS

BASE_DIR = Path(__file__).resolve().parent.parent
EXCEL_CONFIG_PATH = BASE_DIR / "config" / "insurers.json"
PDF_CONFIG_PATH = BASE_DIR / "config" / "pdf_insurers.json"

UNITED_INDIA_KEY = "united_india"
UNITED_INDIA_DEFAULT_MAPPING: dict[str, str] = {
    "Policy/ Endt number": "Policy No",
    "Insured Name": "Insured Name",
    "Policy Expiry Date": "Risk End Date",
    "ELG Premium Amount": "Basic/OD Premium",
    "Commission Amount": "Basic/ OD Brokerage Amount",
}


def standard_output_columns() -> list[str]:
    cols = list(STANDARD_OUTPUT_COLUMNS)
    for c in OUTPUT_COLUMNS:
        if c not in cols:
            cols.append(c)
    return cols


def _read_json(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8") as fh:
        return json.load(fh)


def _write_json(path: Path, data: dict[str, Any]) -> None:
    with path.open("w", encoding="utf-8") as fh:
        json.dump(data, fh, indent=2, ensure_ascii=False)
        fh.write("\n")


def list_excel_insurers() -> list[dict[str, str]]:
    raw = _read_json(EXCEL_CONFIG_PATH)
    insurers = raw.get("insurers", {})
    return sorted(
        [{"key": k, "name": v.get("insurer_name", k)} for k, v in insurers.items()],
        key=lambda x: x["name"].lower(),
    )


def list_pdf_insurers() -> list[dict[str, str]]:
    raw = _read_json(PDF_CONFIG_PATH)
    items: list[dict[str, str]] = []
    for key, payload in raw.items():
        if key.startswith("_"):
            continue
        items.append({"key": key, "name": payload.get("insurer_name", key)})
    if not any(i["key"] == UNITED_INDIA_KEY for i in items):
        items.append({"key": UNITED_INDIA_KEY, "name": "United India"})
    return sorted(items, key=lambda x: x["name"].lower())


def pdf_insurer_has_formats(insurer_key: str) -> bool:
    raw = _read_json(PDF_CONFIG_PATH)
    payload = raw.get(insurer_key, {})
    return bool(payload.get("formats"))


def list_pdf_formats(insurer_key: str) -> list[dict[str, str]]:
    raw = _read_json(PDF_CONFIG_PATH)
    payload = raw.get(insurer_key, {})
    formats = payload.get("formats", [])
    if formats:
        return [
            {"id": fmt.get("id", f"format_{i}"), "name": fmt.get("id", f"Format {i + 1}")}
            for i, fmt in enumerate(formats)
        ]
    return [{"id": "", "name": "Standard"}]


def get_input_schema(input_type: str, insurer_key: str, format_id: str = "") -> list[str]:
    if input_type == "excel":
        raw = _read_json(EXCEL_CONFIG_PATH)
        payload = raw.get("insurers", {}).get(insurer_key, {})
        headers = list(payload.get("required_headers", []))
        mapping = payload.get("output_mapping", {})
        for source in mapping.values():
            if source and source not in headers:
                headers.append(source)
        return sorted(set(headers), key=str.lower)

    if insurer_key == UNITED_INDIA_KEY:
        return list(EXPECTED_SCHEMA_LABELS)

    raw = _read_json(PDF_CONFIG_PATH)
    payload = raw.get(insurer_key, {})
    if payload.get("formats"):
        for fmt in payload["formats"]:
            if fmt.get("id") == format_id or (not format_id and fmt == payload["formats"][0]):
                return list(fmt.get("schema_labels", []))
        if payload["formats"]:
            return list(payload["formats"][0].get("schema_labels", []))
        return []
    return list(payload.get("schema_labels", []))


def _excel_mapping_dict(insurer_key: str) -> dict[str, str]:
    raw = _read_json(EXCEL_CONFIG_PATH)
    return dict(raw.get("insurers", {}).get(insurer_key, {}).get("output_mapping", {}))


def _pdf_mapping_dict(insurer_key: str, format_id: str = "") -> dict[str, str]:
    if insurer_key == UNITED_INDIA_KEY:
        raw = _read_json(PDF_CONFIG_PATH)
        payload = raw.get(UNITED_INDIA_KEY, {})
        stored = payload.get("output_mapping", {})
        return dict(stored) if stored else dict(UNITED_INDIA_DEFAULT_MAPPING)

    raw = _read_json(PDF_CONFIG_PATH)
    payload = raw.get(insurer_key, {})
    if payload.get("formats"):
        for fmt in payload["formats"]:
            if fmt.get("id") == format_id:
                return dict(fmt.get("output_mapping", {}))
        if payload["formats"]:
            return dict(payload["formats"][0].get("output_mapping", {}))
        return {}
    return dict(payload.get("output_mapping", {}))


def get_mapping_table(
    input_type: str, insurer_key: str, format_id: str = ""
) -> list[dict[str, str]]:
    """
  Rows for admin UI: one row per active mapping from config.
  Excel stores output_col -> source_col; display input=source, output=output.
  PDF stores source_col -> output_col.
    """
    if input_type == "excel":
        mapping = _excel_mapping_dict(insurer_key)
        return [
            {"input": source, "output": out_col}
            for out_col, source in sorted(mapping.items(), key=lambda item: item[0].lower())
            if source and out_col
        ]

    mapping = _pdf_mapping_dict(insurer_key, format_id)
    return [
        {"input": inp, "output": out_col}
        for inp, out_col in sorted(mapping.items(), key=lambda item: item[0].lower())
        if inp and out_col
    ]


def save_mapping_table(
    input_type: str,
    insurer_key: str,
    rows: list[dict[str, str]],
    format_id: str = "",
) -> None:
    if input_type == "excel":
        raw = _read_json(EXCEL_CONFIG_PATH)
        insurers = raw.setdefault("insurers", {})
        if insurer_key not in insurers:
            raise KeyError(f"Unknown excel insurer: {insurer_key}")
        new_mapping: dict[str, str] = {}
        for row in rows:
            inp = (row.get("input") or "").strip()
            out = (row.get("output") or "").strip()
            if out and inp:
                new_mapping[out] = inp
        insurers[insurer_key]["output_mapping"] = new_mapping
        _write_json(EXCEL_CONFIG_PATH, raw)
        return

    raw = _read_json(PDF_CONFIG_PATH)
    new_pdf_mapping: dict[str, str] = {}
    for row in rows:
        inp = (row.get("input") or "").strip()
        out = (row.get("output") or "").strip()
        if inp and out:
            new_pdf_mapping[inp] = out

    if insurer_key == UNITED_INDIA_KEY:
        payload = raw.setdefault(
            UNITED_INDIA_KEY,
            {
                "insurer_name": "United India",
                "schema_labels": list(EXPECTED_SCHEMA_LABELS),
                "output_mapping": {},
            },
        )
        payload["output_mapping"] = new_pdf_mapping
        _write_json(PDF_CONFIG_PATH, raw)
        return

    if insurer_key not in raw:
        raise KeyError(f"Unknown pdf insurer: {insurer_key}")

    payload = raw[insurer_key]
    if payload.get("formats"):
        formats = payload["formats"]
        target_id = format_id or (formats[0].get("id") if formats else "")
        for fmt in formats:
            if fmt.get("id") == target_id:
                fmt["output_mapping"] = new_pdf_mapping
                _write_json(PDF_CONFIG_PATH, raw)
                return
        raise KeyError(f"Unknown format: {format_id}")
    payload["output_mapping"] = new_pdf_mapping
    _write_json(PDF_CONFIG_PATH, raw)


def get_pdf_fixed_values(insurer_key: str) -> dict[str, str]:
    raw = _read_json(PDF_CONFIG_PATH)
    if insurer_key == UNITED_INDIA_KEY:
        return dict(raw.get(UNITED_INDIA_KEY, {}).get("fixed_values", {}))
    payload = raw.get(insurer_key, {})
    return dict(payload.get("fixed_values", {}))


def get_united_india_output_mapping() -> dict[str, str]:
    return _pdf_mapping_dict(UNITED_INDIA_KEY, "")


def get_insurer_display_name(input_type: str, insurer_key: str) -> str:
    if input_type == "excel":
        raw = _read_json(EXCEL_CONFIG_PATH)
        return raw.get("insurers", {}).get(insurer_key, {}).get("insurer_name", insurer_key)
    raw = _read_json(PDF_CONFIG_PATH)
    if insurer_key == UNITED_INDIA_KEY:
        return raw.get(UNITED_INDIA_KEY, {}).get("insurer_name", "United India")
    return raw.get(insurer_key, {}).get("insurer_name", insurer_key)
