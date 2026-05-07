from __future__ import annotations

from pathlib import Path

from excel_context.domain.contracts import FormulaAnalyzer, WorkbookReader
from excel_context.domain.models import FormulaRecord


class ExtractFormulas:
    def __init__(
        self,
        workbook_reader: WorkbookReader,
        formula_analyzer: FormulaAnalyzer,
    ) -> None:
        self._workbook_reader = workbook_reader
        self._formula_analyzer = formula_analyzer

    def execute(self, workbook_path: Path) -> list[FormulaRecord]:
        workbook = self._workbook_reader.open(workbook_path)

        try:
            formulas: list[FormulaRecord] = []
            for worksheet in workbook.worksheets:
                formulas.extend(
                    self._formula_analyzer.extract_from_sheet(worksheet.title, worksheet)
                )

            return formulas
        finally:
            close = getattr(workbook, "close", None)
            if callable(close):
                close()
