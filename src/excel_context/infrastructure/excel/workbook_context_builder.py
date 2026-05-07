from __future__ import annotations

from pathlib import Path

from openpyxl.utils import get_column_letter

from excel_context.config import DEFAULT_HEADER_SCAN_ROWS, DEFAULT_SAMPLE_SIZE
from excel_context.domain.contracts import WorkbookContextBuilder, WorkbookReader
from excel_context.domain.models import FormulaExportStats, SheetProfile, WorkbookProfile, WorkbookScanResult

from .formula_extractor import OpenpyxlFormulaExtractor
from .formula_sampler import FormulaCandidate, select_representative


class OpenpyxlWorkbookContextBuilder(WorkbookContextBuilder):
    def __init__(
        self,
        workbook_reader: WorkbookReader,
        formula_analyzer: OpenpyxlFormulaExtractor,
    ) -> None:
        self._workbook_reader = workbook_reader
        self._formula_analyzer = formula_analyzer

    def scan(
        self,
        workbook_path: Path,
        max_formulas: int | None = None,
        max_formulas_per_sheet: int | None = None,
    ) -> WorkbookScanResult:
        workbook = self._workbook_reader.open(workbook_path)
        sheets: list[SheetProfile] = []
        formulas = []
        detected_total = 0
        truncated_sheets: set[str] = set()

        try:
            for worksheet in workbook.worksheets:
                row_count = worksheet.max_row or 0
                column_count = worksheet.max_column or 0
                headers: list[str] = []
                sample_rows: list[list[str]] = []
                formulas_count = 0

                # Phase 1: single-pass scan — collect metadata and raw formula candidates.
                # We defer per-sheet selection so the sampler can rank across all
                # candidates rather than blindly taking the first N it encounters.
                sheet_candidates: list[FormulaCandidate] = []
                discovery_counter = 0

                for row_index, row in enumerate(worksheet.iter_rows(), start=1):
                    row_values = tuple(cell.value for cell in row)

                    if row_index <= DEFAULT_HEADER_SCAN_ROWS and not headers:
                        normalized_headers = [self._normalize_cell(value) for value in row_values]
                        if any(normalized_headers):
                            headers = normalized_headers

                    if len(sample_rows) < DEFAULT_SAMPLE_SIZE:
                        normalized_row = self._normalize_sample_row(row_values)
                        if any(normalized_row):
                            sample_rows.append(normalized_row)

                    for cell in row:
                        if not (isinstance(cell.value, str) and cell.value.startswith("=")):
                            continue

                        formulas_count += 1
                        detected_total += 1
                        sheet_candidates.append(
                            FormulaCandidate(
                                sheet_title=worksheet.title,
                                coordinate=cell.coordinate,
                                value=cell.value,
                                col_index=cell.column,
                                discovery_order=discovery_counter,
                            )
                        )
                        discovery_counter += 1

                # Phase 2: smart selection — rank candidates when a limit is active.
                # When no limit is set every candidate is exported (original behaviour).
                sheet_budget = self._sheet_budget(
                    already_exported=len(formulas),
                    max_formulas=max_formulas,
                    max_formulas_per_sheet=max_formulas_per_sheet,
                )

                if sheet_budget is not None:
                    selected = select_representative(sheet_candidates, sheet_budget, column_count)
                else:
                    selected = sheet_candidates

                if len(selected) < len(sheet_candidates):
                    truncated_sheets.add(worksheet.title)

                for candidate in selected:
                    formulas.append(
                        self._formula_analyzer.build_record(
                            candidate.sheet_title,
                            candidate.coordinate,
                            candidate.value,
                        )
                    )

                used_range = None
                if row_count > 0 and column_count > 0:
                    used_range = f"A1:{get_column_letter(column_count)}{row_count}"

                sheets.append(
                    SheetProfile(
                        name=worksheet.title,
                        row_count=row_count,
                        column_count=column_count,
                        used_range=used_range,
                        headers=headers,
                        formulas_count=formulas_count,
                        sample_rows=sample_rows,
                        has_formulas=formulas_count > 0,
                        is_empty=row_count == 0 or column_count == 0,
                    )
                )

            workbook_profile = WorkbookProfile(
                file_name=workbook_path.name,
                file_path=str(workbook_path),
                file_size_bytes=workbook_path.stat().st_size if workbook_path.exists() else None,
                sheet_count=len(sheets),
                sheets=sheets,
                has_formulas=any(sheet.has_formulas for sheet in sheets),
                dependencies=[],
            )

            return WorkbookScanResult(
                workbook=workbook_profile,
                formulas=formulas,
                formula_stats=FormulaExportStats(
                    detected_total=detected_total,
                    exported_total=len(formulas),
                    truncated=len(formulas) < detected_total,
                    truncated_sheets=sorted(truncated_sheets),
                ),
            )
        finally:
            close = getattr(workbook, "close", None)
            if callable(close):
                close()

    @staticmethod
    def _sheet_budget(
        already_exported: int,
        max_formulas: int | None,
        max_formulas_per_sheet: int | None,
    ) -> int | None:
        """Return the maximum number of formulas that may be exported for one sheet.

        Returns *None* when there is no effective limit (unlimited export).
        """
        budgets: list[int] = []
        if max_formulas is not None:
            remaining = max_formulas - already_exported
            if remaining <= 0:
                return 0
            budgets.append(remaining)
        if max_formulas_per_sheet is not None:
            budgets.append(max_formulas_per_sheet)
        return min(budgets) if budgets else None

    @staticmethod
    def _normalize_cell(value: object) -> str:
        if value is None:
            return ""
        return str(value).strip()

    @classmethod
    def _normalize_sample_row(cls, row: tuple[object, ...]) -> list[str]:
        values = [cls._normalize_sample_cell(value) for value in row]

        while values and values[-1] == "":
            values.pop()

        return values

    @staticmethod
    def _normalize_sample_cell(value: object) -> str:
        if value is None:
            return ""
        return str(value)
