from __future__ import annotations

import logging
from pathlib import Path
from typing import List

import pandas as pd

from .models import InsurerConfig
from .sheet_scanner import scan_workbook_for_tables
from .transformer import add_running_sr_no, transform_table_to_standard

LOGGER = logging.getLogger(__name__)


class InsurerBatchProcessor:
    def __init__(self, insurer_config: InsurerConfig) -> None:
        self.insurer_config = insurer_config

    def process_files(self, file_paths: List[Path]) -> pd.DataFrame:
        collected: List[pd.DataFrame] = []
        for workbook_path in file_paths:
            LOGGER.info("Processing file: %s", workbook_path)
            if not workbook_path.exists():
                LOGGER.warning("File not found, skipping: %s", workbook_path)
                continue

            table_candidates = scan_workbook_for_tables(workbook_path, self.insurer_config)
            valid_table_count = 0
            for candidate in table_candidates:
                if candidate.errors:
                    LOGGER.error(
                        "Invalid table %s | errors=%s",
                        candidate.table_id or f"{candidate.sheet_name}@{candidate.header_row_idx}",
                        candidate.errors,
                    )
                    continue
                if candidate.dataframe.empty:
                    LOGGER.warning("Empty table skipped: %s", candidate.table_id)
                    continue

                transformed = transform_table_to_standard(candidate, self.insurer_config)
                if transformed.empty:
                    LOGGER.warning("No records produced for table: %s", candidate.table_id)
                    continue
                valid_table_count += 1
                if candidate.warnings:
                    LOGGER.warning("Table warnings for %s: %s", candidate.table_id, candidate.warnings)
                collected.append(transformed)

            if valid_table_count == 0:
                LOGGER.warning("No valid tables found for file: %s", workbook_path.name)

        if not collected:
            return pd.DataFrame()

        combined = pd.concat(collected, ignore_index=True).reset_index(drop=True)
        combined = add_running_sr_no(combined, start_from=1)
        return combined

