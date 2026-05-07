from __future__ import annotations

import re

from excel_context.domain.models import CellReference


class ExcelReferenceParser:
    FUNCTION_PATTERN = re.compile(r"\b([A-Z][A-Z0-9\.]*)\s*\(")
    SHEET_REF_PATTERN = re.compile(
        r"(?:'(?P<quoted_sheet>[^']+)'|(?P<plain_sheet>[A-Za-z0-9_]+))!"
        r"(?P<range>\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3})"
    )

    def extract_functions(self, formula: str) -> list[str]:
        matches = self.FUNCTION_PATTERN.findall(formula.upper())
        return list(dict.fromkeys(matches))

    def extract_references(self, formula: str) -> list[CellReference]:
        references: list[CellReference] = []

        for match in self.SHEET_REF_PATTERN.finditer(formula):
            sheet_name = match.group("quoted_sheet") or match.group("plain_sheet")
            cell_or_range = match.group("range")
            references.append(
                CellReference(
                    sheet_name=sheet_name,
                    cell_or_range=cell_or_range,
                )
            )

        return references

    def extract_referenced_sheets(self, formula: str) -> list[str]:
        return list(dict.fromkeys(ref.sheet_name for ref in self.extract_references(formula)))
