from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook
from openpyxl.workbook.workbook import Workbook

from excel_context.domain.contracts import WorkbookReader


class OpenpyxlWorkbookReader(WorkbookReader):
    def open(self, workbook_path: Path) -> Workbook:
        return load_workbook(
            filename=workbook_path,
            read_only=True,
            data_only=False,
            keep_links=True,
        )
