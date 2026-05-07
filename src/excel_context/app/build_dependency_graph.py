from __future__ import annotations

from excel_context.domain.contracts import DependencyGraphBuilder
from excel_context.domain.models import FormulaRecord, SheetDependency


class BuildDependencyGraph:
    def __init__(self, dependency_graph_builder: DependencyGraphBuilder) -> None:
        self._dependency_graph_builder = dependency_graph_builder

    def execute(self, formulas: list[FormulaRecord]) -> list[SheetDependency]:
        return self._dependency_graph_builder.build(formulas)
