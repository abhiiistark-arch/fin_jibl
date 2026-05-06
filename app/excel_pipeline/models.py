from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional


@dataclass
class SheetScanConfig:
    max_header_scan_rows: int = 30
    max_blank_rows_inside_table: int = 3
    min_header_match_ratio: float = 0.7
    min_required_header_matches: int = 4
    include_hidden_sheets: bool = False
    fuzzy_match_threshold: int = 90
    enable_fuzzy_matching: bool = False


@dataclass
class InsurerConfig:
    insurer_code: str
    insurer_name: str
    required_headers: List[str]
    header_aliases: Dict[str, List[str]] = field(default_factory=dict)
    output_mapping: Dict[str, str] = field(default_factory=dict)
    fixed_values: Dict[str, str] = field(default_factory=dict)
    preprocess: Dict[str, str] = field(default_factory=dict)
    scan: SheetScanConfig = field(default_factory=SheetScanConfig)


@dataclass
class TableCandidate:
    workbook_path: Path
    sheet_name: str
    header_row_idx: int
    dataframe: object
    header_map: Dict[str, str]
    errors: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)
    table_id: Optional[str] = None

