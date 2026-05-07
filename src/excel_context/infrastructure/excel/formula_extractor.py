from __future__ import annotations

from openpyxl.worksheet.worksheet import Worksheet

from excel_context.domain.contracts import FormulaAnalyzer
from excel_context.domain.models import FormulaRecord
from excel_context.domain.value_objects import FormulaComplexity

from .reference_parser import ExcelReferenceParser


class OpenpyxlFormulaExtractor(FormulaAnalyzer):
    def __init__(self, reference_parser: ExcelReferenceParser) -> None:
        self._reference_parser = reference_parser

    def extract_from_sheet(self, sheet_name: str, worksheet: Worksheet) -> list[FormulaRecord]:
        records: list[FormulaRecord] = []

        for row in worksheet.iter_rows():
            for cell in row:
                if not (isinstance(cell.value, str) and cell.value.startswith("=")):
                    continue

                records.append(self.build_record(sheet_name, cell.coordinate, cell.value))

        return records

    def build_record(self, sheet_name: str, cell_address: str, formula: str) -> FormulaRecord:
        functions = self._reference_parser.extract_functions(formula)
        references = self._reference_parser.extract_references(formula)
        referenced_sheets = self._reference_parser.extract_referenced_sheets(formula)
        complexity_score = self._estimate_complexity(functions, referenced_sheets, formula)

        return FormulaRecord(
            sheet_name=sheet_name,
            cell_address=cell_address,
            formula=formula,
            function_names=functions,
            references=references,
            referenced_sheets=referenced_sheets,
            complexity_score=complexity_score,
            complexity_level=self._map_complexity(complexity_score),
        )

    def _estimate_complexity(
        self,
        functions: list[str],
        referenced_sheets: list[str],
        formula: str,
    ) -> int:
        score = len(functions) + len(referenced_sheets) + formula.count("(")
        risky = {"INDIRECT", "OFFSET", "INDEX", "MATCH", "VLOOKUP", "XLOOKUP", "SUMIFS"}
        score += sum(2 for fn in functions if fn in risky)
        return score

    @staticmethod
    def _map_complexity(score: int) -> FormulaComplexity:
        if score >= 8:
            return FormulaComplexity.HIGH
        if score >= 4:
            return FormulaComplexity.MEDIUM
        return FormulaComplexity.LOW
