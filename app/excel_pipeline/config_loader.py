from __future__ import annotations

import json
from pathlib import Path
from typing import Dict

from .models import InsurerConfig, SheetScanConfig


def _build_insurer_config(insurer_code: str, payload: dict) -> InsurerConfig:
    scan_payload = payload.get("scan", {})
    scan = SheetScanConfig(
        max_header_scan_rows=scan_payload.get("max_header_scan_rows", 30),
        max_blank_rows_inside_table=scan_payload.get("max_blank_rows_inside_table", 3),
        min_header_match_ratio=scan_payload.get("min_header_match_ratio", 0.7),
        min_required_header_matches=scan_payload.get("min_required_header_matches", 4),
        include_hidden_sheets=scan_payload.get("include_hidden_sheets", False),
        fuzzy_match_threshold=scan_payload.get("fuzzy_match_threshold", 90),
        enable_fuzzy_matching=scan_payload.get("enable_fuzzy_matching", False),
    )
    return InsurerConfig(
        insurer_code=insurer_code,
        insurer_name=payload.get("insurer_name", insurer_code),
        required_headers=payload.get("required_headers", []),
        header_aliases=payload.get("header_aliases", {}),
        output_mapping=payload.get("output_mapping", {}),
        fixed_values=payload.get("fixed_values", {}),
        preprocess=payload.get("preprocess", {}),
        scan=scan,
    )


def load_insurer_configs(config_path: Path) -> Dict[str, InsurerConfig]:
    with config_path.open("r", encoding="utf-8") as fh:
        raw = json.load(fh)
    insurers_raw = raw.get("insurers", {})
    return {
        insurer_code: _build_insurer_config(insurer_code, payload)
        for insurer_code, payload in insurers_raw.items()
    }

