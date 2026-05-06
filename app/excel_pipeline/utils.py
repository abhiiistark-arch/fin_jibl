from __future__ import annotations

import logging
from datetime import datetime
from pathlib import Path
from typing import Optional

import pandas as pd


def setup_logging(log_dir: Path) -> Path:
    log_dir.mkdir(parents=True, exist_ok=True)
    log_path = log_dir / f"excel_transform_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)-8s | %(message)s",
        handlers=[
            logging.FileHandler(log_path, encoding="utf-8"),
            logging.StreamHandler(),
        ],
    )
    logging.getLogger("openpyxl").setLevel(logging.WARNING)
    return log_path


def normalize_header(value: object) -> str:
    if value is None:
        return ""
    normalized = str(value).strip().lower()
    separators = ["/", "\\", "-", "_", "\n", "\t", "(", ")", "."]
    for sep in separators:
        normalized = normalized.replace(sep, " ")
    normalized = " ".join(normalized.split())
    return normalized


def clean_text(value: object) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if text.lower() in {"nan", "nat", "none"}:
        return ""
    return text


def safe_to_datetime(value: object) -> Optional[pd.Timestamp]:
    if value is None:
        return None
    if isinstance(value, pd.Timestamp):
        return value if not pd.isna(value) else None
    try:
        parsed = pd.to_datetime(value, errors="coerce", dayfirst=True)
        if pd.isna(parsed):
            return None
        return parsed
    except Exception:
        return None


def quarter_from_month(month: int) -> str:
    if month in {1, 2, 3}:
        return "Q1"
    if month in {4, 5, 6}:
        return "Q2"
    if month in {7, 8, 9}:
        return "Q3"
    return "Q4"

