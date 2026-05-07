from __future__ import annotations

import json

from openpyxl import Workbook
from typer.testing import CliRunner

from excel_context.cli import app


runner = CliRunner()


def _create_graph_fixture(workbook_path) -> None:
    workbook = Workbook()

    sales_sheet = workbook.active
    sales_sheet.title = "Ventas"
    sales_sheet.append(["Base", "Impuesto", "Total"])
    sales_sheet.append([100, 21, "=SUM(A2:B2)"])

    report_sheet = workbook.create_sheet("Reporte")
    report_sheet.append(["Valor"])
    report_sheet.append(["=Ventas!C2"])

    workbook.save(workbook_path)


def test_graph_returns_json_for_generated_workbook(tmp_path) -> None:
    workbook_path = tmp_path / "graph-fixture.xlsx"
    _create_graph_fixture(workbook_path)

    result = runner.invoke(app, ["graph", str(workbook_path), "--json"], terminal_width=200)

    assert result.exit_code == 0, result.output

    payload = json.loads(result.output)
    assert payload == [
        {
            "source_sheet": "Reporte",
            "target_sheet": "Ventas",
            "dependency_type": "formula",
            "occurrences": 1,
        }
    ]


def test_graph_renders_human_readable_output(tmp_path) -> None:
    workbook_path = tmp_path / "graph-readable.xlsx"
    _create_graph_fixture(workbook_path)

    result = runner.invoke(app, ["graph", str(workbook_path)], terminal_width=200, color=False)

    assert result.exit_code == 0, result.output
    assert "Workbook Graph" in result.output
    assert "graph-readable.xlsx" in result.output
    assert "Dependencias" in result.output
    assert "Reporte" in result.output
    assert "Ventas" in result.output
    assert "formula" in result.output
