from __future__ import annotations

from pathlib import Path

from excel_context.domain.contracts import WorkbookReader, WorksheetProfiler
from excel_context.domain.models import WorkbookProfile


class SummarizeWorkbook:
    def __init__(
        self,
        workbook_reader: WorkbookReader,
        worksheet_profiler: WorksheetProfiler,
    ) -> None:
        self._workbook_reader = workbook_reader
        self._worksheet_profiler = worksheet_profiler

    def execute(self, workbook_path: Path) -> WorkbookProfile:
        workbook = self._workbook_reader.open(workbook_path)

        try:
            sheets = [
                self._worksheet_profiler.profile_sheet(worksheet)
                for worksheet in workbook.worksheets
            ]

            return WorkbookProfile(
                file_name=workbook_path.name,
                file_path=str(workbook_path),
                file_size_bytes=workbook_path.stat().st_size if workbook_path.exists() else None,
                sheet_count=len(sheets),
                sheets=sheets,
                has_formulas=any(sheet.has_formulas for sheet in sheets),
                dependencies=[],
            )
        finally:
            close = getattr(workbook, "close", None)
            if callable(close):
                close()
