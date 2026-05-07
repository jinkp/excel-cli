from __future__ import annotations

import json

from openpyxl import Workbook
from typer.testing import CliRunner

from excel_context.cli import app


runner = CliRunner()


def _create_build_fixture(workbook_path) -> None:
    workbook = Workbook()

    sales_sheet = workbook.active
    sales_sheet.title = "Ventas"
    sales_sheet.append(["Base", "Impuesto", "Total"])
    sales_sheet.append([100, 21, "=SUM(A2:B2)"])

    report_sheet = workbook.create_sheet("Reporte")
    report_sheet.append(["Valor"])
    report_sheet.append(["=Ventas!C2"])

    workbook.save(workbook_path)


def test_build_returns_json_and_exports_context_files(tmp_path) -> None:
    workbook_path = tmp_path / "build-fixture.xlsx"
    output_dir = tmp_path / "context-output"
    _create_build_fixture(workbook_path)

    result = runner.invoke(
        app,
        ["build", str(workbook_path), "--output-dir", str(output_dir), "--json"],
        terminal_width=200,
    )

    assert result.exit_code == 0, result.output

    payload = json.loads(result.output)
    assert payload["output_dir"] == str(output_dir)
    assert payload["context"]["workbook"]["file_name"] == "build-fixture.xlsx"
    assert payload["context"]["workbook"]["sheet_count"] == 2
    assert payload["context"]["dependencies"] == [
        {
            "source_sheet": "Reporte",
            "target_sheet": "Ventas",
            "dependency_type": "formula",
            "occurrences": 1,
        }
    ]
    assert payload["exported_files"] == [
        "workbook_structure.json",
        "formulas_index.json",
        "dependency_graph.json",
        "workbook_summary.md",
        "dependency_graph.mmd",
        "sheets/Ventas.md",
        "sheets/Reporte.md",
        "samples/Ventas.csv",
        "samples/Reporte.csv",
    ]

    for exported_file in payload["exported_files"]:
        exported_file_path = output_dir / exported_file

        assert exported_file_path.exists(), exported_file_path

    ventas_sheet = (output_dir / "sheets" / "Ventas.md").read_text(encoding="utf-8")
    reporte_sheet = (output_dir / "sheets" / "Reporte.md").read_text(encoding="utf-8")
    ventas_sample = (output_dir / "samples" / "Ventas.csv").read_text(encoding="utf-8")
    reporte_sample = (output_dir / "samples" / "Reporte.csv").read_text(encoding="utf-8")

    assert "# Hoja: Ventas" in ventas_sheet
    assert "- Rol inferido: transaction" in ventas_sheet
    assert "- Relaciones entrantes: Reporte" in ventas_sheet
    assert "- Headers: Base, Impuesto, Total" in ventas_sheet
    assert "# Hoja: Reporte" in reporte_sheet
    assert "- Relaciones salientes: Ventas" in reporte_sheet
    assert "Base,Impuesto,Total" in ventas_sample
    assert "100,21,=SUM(A2:B2)" in ventas_sample
    assert "Valor" in reporte_sample
    assert "=Ventas!C2" in reporte_sample


def test_build_renders_human_readable_output_and_keeps_export_behavior(tmp_path) -> None:
    workbook_path = tmp_path / "build-readable.xlsx"
    output_dir = tmp_path / "context-readable"
    _create_build_fixture(workbook_path)

    result = runner.invoke(
        app,
        ["build", str(workbook_path), "--output-dir", str(output_dir)],
        terminal_width=200,
        color=False,
    )

    assert result.exit_code == 0, result.output
    assert "Build Context" in result.output
    assert "build-readable.xlsx" in result.output
    assert output_dir.name in result.output
    assert "workbook_structure.json" in result.output
    assert "dependency_graph.mmd" in result.output
    assert "sheets/Ventas.md" in result.output
    assert "samples/Reporte.csv" in result.output

    assert (output_dir / "workbook_structure.json").exists()
    assert (output_dir / "formulas_index.json").exists()
    assert (output_dir / "dependency_graph.json").exists()
    assert (output_dir / "workbook_summary.md").exists()
    assert (output_dir / "dependency_graph.mmd").exists()
    assert (output_dir / "sheets" / "Ventas.md").exists()
    assert (output_dir / "sheets" / "Reporte.md").exists()
    assert (output_dir / "samples" / "Ventas.csv").exists()
    assert (output_dir / "samples" / "Reporte.csv").exists()


def test_build_can_limit_exported_formulas_for_large_workbooks(tmp_path) -> None:
    workbook_path = tmp_path / "build-limited.xlsx"
    output_dir = tmp_path / "context-limited"

    workbook = Workbook()
    ventas = workbook.active
    ventas.title = "Ventas"
    ventas.append(["Base", "Total"])
    ventas.append([10, "=A2*2"])
    ventas.append([20, "=A3*2"])

    reporte = workbook.create_sheet("Reporte")
    reporte.append(["Valor"])
    reporte.append(["=Ventas!B2"])
    reporte.append(["=Ventas!B3"])

    workbook.save(workbook_path)

    result = runner.invoke(
        app,
        [
            "build",
            str(workbook_path),
            "--output-dir",
            str(output_dir),
            "--fast",
            "--max-formulas",
            "2",
            "--max-formulas-per-sheet",
            "1",
            "--json",
        ],
        terminal_width=200,
    )

    assert result.exit_code == 0, result.output

    payload = json.loads(result.output)
    context = payload["context"]
    assert context["formula_stats"] == {
        "detected_total": 4,
        "exported_total": 2,
        "truncated": True,
        "truncated_sheets": ["Reporte", "Ventas"],
    }
    assert [formula["cell_address"] for formula in context["formulas"]] == ["B2", "A2"]
    assert context["workbook"]["sheets"][0]["formulas_count"] == 2
    assert context["workbook"]["sheets"][1]["formulas_count"] == 2

    exported_formulas = json.loads((output_dir / "formulas_index.json").read_text(encoding="utf-8"))
    assert len(exported_formulas) == 2


def test_build_human_output_shows_truncation_warning_when_fast(tmp_path) -> None:
    """With --fast and explicit limits that trigger truncation, human output must show the warning panel."""
    workbook_path = tmp_path / "build-warn.xlsx"
    output_dir = tmp_path / "context-warn"

    workbook = Workbook()
    ventas = workbook.active
    ventas.title = "Ventas"
    ventas.append(["Base", "Total"])
    ventas.append([10, "=A2*2"])
    ventas.append([20, "=A3*2"])

    reporte = workbook.create_sheet("Reporte")
    reporte.append(["Valor"])
    reporte.append(["=Ventas!B2"])
    reporte.append(["=Ventas!B3"])

    workbook.save(workbook_path)

    result = runner.invoke(
        app,
        [
            "build",
            str(workbook_path),
            "--output-dir",
            str(output_dir),
            "--fast",
            "--max-formulas",
            "2",
            "--max-formulas-per-sheet",
            "1",
        ],
        terminal_width=200,
        color=False,
    )

    assert result.exit_code == 0, result.output
    # Warning panel must appear
    assert "Truncamiento" in result.output
    assert "Modo" in result.output
    # Must show exported vs detected counts
    assert "2" in result.output
    assert "4" in result.output
    # Truncated sheets listed
    assert "Ventas" in result.output
    assert "Reporte" in result.output
    # Rows for truncated sheets get the warning marker
    assert "⚠" in result.output
