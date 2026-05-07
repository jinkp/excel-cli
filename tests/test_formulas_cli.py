from __future__ import annotations

import json

from openpyxl import Workbook
from typer.testing import CliRunner

from excel_context.cli import app


runner = CliRunner()


def _create_formulas_fixture(workbook_path) -> None:
    workbook = Workbook()

    sales_sheet = workbook.active
    sales_sheet.title = "Ventas"
    sales_sheet.append(["Base", "Impuesto", "Total"])
    sales_sheet.append([100, 21, "=SUM(A2:B2)"])

    report_sheet = workbook.create_sheet("Reporte")
    report_sheet.append(["Valor"])
    report_sheet.append(["=Ventas!C2"])

    workbook.save(workbook_path)


def test_formulas_returns_json_for_generated_workbook(tmp_path) -> None:
    workbook_path = tmp_path / "formulas-fixture.xlsx"
    _create_formulas_fixture(workbook_path)

    result = runner.invoke(app, ["formulas", str(workbook_path), "--json"], terminal_width=200)

    assert result.exit_code == 0, result.output

    payload = json.loads(result.output)
    assert len(payload) == 2

    first_formula = payload[0]
    assert first_formula["sheet_name"] == "Ventas"
    assert first_formula["cell_address"] == "C2"
    assert first_formula["function_names"] == ["SUM"]
    assert first_formula["complexity_level"] == "low"

    second_formula = payload[1]
    assert second_formula["sheet_name"] == "Reporte"
    assert second_formula["cell_address"] == "A2"
    assert second_formula["referenced_sheets"] == ["Ventas"]
    assert second_formula["references"] == [{"sheet_name": "Ventas", "cell_or_range": "C2"}]


def test_formulas_renders_human_readable_output(tmp_path) -> None:
    workbook_path = tmp_path / "formulas-readable.xlsx"
    _create_formulas_fixture(workbook_path)

    result = runner.invoke(app, ["formulas", str(workbook_path)], terminal_width=200, color=False)

    assert result.exit_code == 0, result.output
    assert "Formulas (2)" in result.output
    assert "Ventas" in result.output
    assert "Reporte" in result.output
    assert "SUM" in result.output
    assert "Ventas!C2" in result.output
