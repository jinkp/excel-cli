from __future__ import annotations

from typing import Any

from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from excel_context.domain.contracts import WorksheetProfiler
from excel_context.domain.models import SheetProfile


class OpenpyxlWorksheetProfiler(WorksheetProfiler):
    HEADER_SCAN_ROWS = 5

    def profile_sheet(self, worksheet: Worksheet) -> SheetProfile:
        row_count = worksheet.max_row or 0
        column_count = worksheet.max_column or 0
        headers = self._extract_headers(worksheet)
        formulas_count = self._count_formulas(worksheet)

        used_range = None
        if row_count > 0 and column_count > 0:
            used_range = f"A1:{get_column_letter(column_count)}{row_count}"

        return SheetProfile(
            name=worksheet.title,
            row_count=row_count,
            column_count=column_count,
            used_range=used_range,
            headers=headers,
            formulas_count=formulas_count,
            has_formulas=formulas_count > 0,
            is_empty=row_count == 0 or column_count == 0,
        )

    def _extract_headers(self, worksheet: Worksheet) -> list[str]:
        for row in worksheet.iter_rows(min_row=1, max_row=self.HEADER_SCAN_ROWS, values_only=True):
            values = [self._normalize_cell(value) for value in row]
            if any(values):
                return values
        return []

    def _count_formulas(self, worksheet: Worksheet) -> int:
        count = 0
        for row in worksheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    count += 1
        return count

    @staticmethod
    def _normalize_cell(value: Any) -> str:
        if value is None:
            return ""
        return str(value).strip()
