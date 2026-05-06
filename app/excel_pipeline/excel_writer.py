from __future__ import annotations

from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from .constants import DATE_COLUMNS, STANDARD_OUTPUT_COLUMNS


def write_consolidated_excel(dataframe: pd.DataFrame, output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    export_df = dataframe.copy()

    for date_col in DATE_COLUMNS:
        if date_col in export_df.columns:
            export_df[date_col] = export_df[date_col].apply(
                lambda x: x if isinstance(x, pd.Timestamp) else pd.NaT
            )

    export_df = export_df[STANDARD_OUTPUT_COLUMNS]

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        export_df.to_excel(writer, sheet_name="Consolidated", index=False)
        ws = writer.book["Consolidated"]

        for idx, col_name in enumerate(export_df.columns, start=1):
            col_letter = get_column_letter(idx)
            max_len = max(
                len(str(col_name)),
                max((len(str(v)) for v in export_df[col_name].fillna("")), default=0),
            )
            ws.column_dimensions[col_letter].width = min(max_len + 2, 40)

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=False)

        date_col_indexes = [
            export_df.columns.get_loc(col_name) + 1 for col_name in DATE_COLUMNS if col_name in export_df.columns
        ]
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for col_idx in date_col_indexes:
                row[col_idx - 1].number_format = "yyyy-mm-dd"

