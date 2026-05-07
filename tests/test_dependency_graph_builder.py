from __future__ import annotations

from excel_context.domain.models import FormulaRecord
from excel_context.domain.value_objects import DependencyType
from excel_context.infrastructure.graph.dependency_graph_builder import FormulaDependencyGraphBuilder


def test_build_aggregates_dependencies_and_counts_occurrences() -> None:
    formulas = [
        FormulaRecord(
            sheet_name="Reporte",
            cell_address="A1",
            formula="=Ventas!C2",
            referenced_sheets=["Ventas"],
        ),
        FormulaRecord(
            sheet_name="Reporte",
            cell_address="A2",
            formula="=Ventas!C3+Ventas!C4",
            referenced_sheets=["Ventas"],
        ),
        FormulaRecord(
            sheet_name="Dashboard",
            cell_address="B2",
            formula="=Reporte!A1",
            referenced_sheets=["Reporte"],
        ),
    ]

    graph = FormulaDependencyGraphBuilder().build(formulas)

    assert [dependency.model_dump() for dependency in graph] == [
        {
            "source_sheet": "Dashboard",
            "target_sheet": "Reporte",
            "dependency_type": DependencyType.FORMULA,
            "occurrences": 1,
        },
        {
            "source_sheet": "Reporte",
            "target_sheet": "Ventas",
            "dependency_type": DependencyType.FORMULA,
            "occurrences": 2,
        },
    ]


def test_build_excludes_self_dependencies() -> None:
    formulas = [
        FormulaRecord(
            sheet_name="Ventas",
            cell_address="C2",
            formula="=Ventas!A1+Catalogo!B2",
            referenced_sheets=["Ventas", "Catalogo"],
        )
    ]

    graph = FormulaDependencyGraphBuilder().build(formulas)

    assert len(graph) == 1
    assert graph[0].source_sheet == "Ventas"
    assert graph[0].target_sheet == "Catalogo"
    assert graph[0].occurrences == 1
