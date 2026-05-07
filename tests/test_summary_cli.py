from __future__ import annotations

import json

import pytest
from openpyxl import Workbook
from typer import BadParameter
from typer.testing import CliRunner

from excel_context.cli import _validate_workbook_path, app


runner = CliRunner()


def _create_summary_fixture(workbook_path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Resumen"
    worksheet.append(["Concepto", "Valor"])
    worksheet.append(["Base", 10])
    worksheet.append(["Total", "=B2*2"])
    workbook.save(workbook_path)


def test_summary_returns_workbook_profile_for_generated_fixture(tmp_path) -> None:
    workbook_path = tmp_path / "summary-fixture.xlsx"
    _create_summary_fixture(workbook_path)

    result = runner.invoke(app, ["summary", str(workbook_path), "--json"], terminal_width=200)

    assert result.exit_code == 0, result.output

    payload = json.loads(result.output)
    assert payload["file_name"] == "summary-fixture.xlsx"
    assert payload["sheet_count"] == 1
    assert payload["has_formulas"] is True

    sheet = payload["sheets"][0]
    assert sheet["name"] == "Resumen"
    assert sheet["used_range"] == "A1:B3"
    assert sheet["formulas_count"] == 1
    assert sheet["headers"] == ["Concepto", "Valor"]

    workbook_path.unlink()
    assert not workbook_path.exists()


def test_summary_renders_human_readable_output(tmp_path) -> None:
    workbook_path = tmp_path / "summary-readable.xlsx"
    _create_summary_fixture(workbook_path)

    result = runner.invoke(app, ["summary", str(workbook_path)], terminal_width=200, color=False)

    assert result.exit_code == 0, result.output
    assert "Workbook Summary" in result.output
    assert "summary-readable.xlsx" in result.output
    assert "Resumen" in result.output
    assert "A1:B3" in result.output
    assert "Concepto, Valor" in result.output


def test_summary_rejects_missing_workbook_path(tmp_path) -> None:
    missing_workbook = tmp_path / "missing.xlsx"

    result = runner.invoke(app, ["summary", str(missing_workbook)])

    assert result.exit_code != 0
    assert "no existe" in result.output


def test_summary_rejects_directory_as_workbook_path(tmp_path) -> None:
    result = runner.invoke(app, ["summary", str(tmp_path)])

    assert result.exit_code != 0
    assert "no es un archivo" in result.output


def test_summary_rejects_unsupported_extension(tmp_path) -> None:
    workbook_path = tmp_path / "summary-fixture.csv"
    workbook_path.write_text("a,b\n1,2\n", encoding="utf-8")

    result = runner.invoke(app, ["summary", str(workbook_path)])

    assert result.exit_code != 0
    assert "Extensión no soportada" in result.output

    with pytest.raises(BadParameter) as exc_info:
        _validate_workbook_path(workbook_path)

    error_message = str(exc_info.value)
    assert "Extensión no soportada" in error_message
    assert ".xlsx" in error_message
    assert ".xlsm" in error_message
