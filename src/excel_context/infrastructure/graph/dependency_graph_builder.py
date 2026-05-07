from __future__ import annotations

from collections import defaultdict

from excel_context.domain.contracts import DependencyGraphBuilder
from excel_context.domain.models import FormulaRecord, SheetDependency
from excel_context.domain.value_objects import DependencyType


class FormulaDependencyGraphBuilder(DependencyGraphBuilder):
    def build(self, formulas: list[FormulaRecord]) -> list[SheetDependency]:
        counter: dict[tuple[str, str], int] = defaultdict(int)

        for formula in formulas:
            for target_sheet in formula.referenced_sheets:
                if target_sheet == formula.sheet_name:
                    continue
                counter[(formula.sheet_name, target_sheet)] += 1

        return [
            SheetDependency(
                source_sheet=source,
                target_sheet=target,
                dependency_type=DependencyType.FORMULA,
                occurrences=occurrences,
            )
            for (source, target), occurrences in sorted(counter.items())
        ]
