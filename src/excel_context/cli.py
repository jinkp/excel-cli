from __future__ import annotations

from pathlib import Path
from typing import Annotated

import typer

from excel_context.bootstrap import (
    build_build_context_use_case,
    build_dependency_graph_use_case,
    build_extract_formulas_use_case,
    build_summarize_workbook_use_case,
)
from excel_context.config import (
    DEFAULT_OUTPUT_DIR,
    FAST_BUILD_MAX_FORMULAS,
    FAST_BUILD_MAX_FORMULAS_PER_SHEET,
)
from excel_context.presentation.console import console
from excel_context.presentation.formatters import (
    dump_json,
    format_build,
    format_build_payload,
    format_formulas,
    format_graph,
    format_summary,
)

app = typer.Typer(help="CLI para extraer contexto estructurado desde archivos Excel.")
SUPPORTED_WORKBOOK_EXTENSIONS = {".xlsx", ".xlsm"}


def _validate_workbook_path(workbook_path: Path) -> Path:
    if not workbook_path.exists():
        raise typer.BadParameter(f"El archivo '{workbook_path}' no existe.")

    if not workbook_path.is_file():
        raise typer.BadParameter(f"La ruta '{workbook_path}' no es un archivo.")

    if workbook_path.suffix.lower() not in SUPPORTED_WORKBOOK_EXTENSIONS:
        supported_extensions = ", ".join(sorted(SUPPORTED_WORKBOOK_EXTENSIONS))
        raise typer.BadParameter(
            f"Extensión no soportada para '{workbook_path.name}'. Usa: {supported_extensions}."
        )

    return workbook_path


WorkbookPathArgument = Annotated[
    Path,
    typer.Argument(callback=_validate_workbook_path),
]


def main() -> None:
    app()


@app.command()
def summary(
    workbook_path: WorkbookPathArgument,
    as_json: bool = typer.Option(False, "--json", help="Imprime la salida en JSON."),
) -> None:
    result = build_summarize_workbook_use_case().execute(workbook_path)

    if as_json:
        typer.echo(result.model_dump_json(indent=2))
        return

    for renderable in format_summary(result):
        console.print(renderable)


@app.command()
def formulas(
    workbook_path: WorkbookPathArgument,
    as_json: bool = typer.Option(False, "--json", help="Imprime la salida en JSON."),
) -> None:
    result = build_extract_formulas_use_case().execute(workbook_path)

    if as_json:
        typer.echo(dump_json([item.model_dump(mode="json") for item in result]))
        return

    console.print(format_formulas(result))


@app.command()
def graph(
    workbook_path: WorkbookPathArgument,
    as_json: bool = typer.Option(False, "--json", help="Imprime la salida en JSON."),
) -> None:
    formulas_result = build_extract_formulas_use_case().execute(workbook_path)
    result = build_dependency_graph_use_case().execute(formulas_result)

    if as_json:
        typer.echo(dump_json([item.model_dump(mode="json") for item in result]))
        return

    for renderable in format_graph(workbook_path.name, result):
        console.print(renderable)


@app.command()
def build(
    workbook_path: WorkbookPathArgument,
    output_dir: Path = typer.Option(DEFAULT_OUTPUT_DIR, "--output-dir", help="Directorio de salida."),
    fast: bool = typer.Option(
        False,
        "--fast",
        help="Limita la exportacion de formulas para acelerar workbooks gigantes.",
    ),
    max_formulas: int | None = typer.Option(
        None,
        "--max-formulas",
        min=1,
        help="Maximo global de formulas a exportar en el context pack.",
    ),
    max_formulas_per_sheet: int | None = typer.Option(
        None,
        "--max-formulas-per-sheet",
        min=1,
        help="Maximo de formulas a exportar por hoja en el context pack.",
    ),
    as_json: bool = typer.Option(False, "--json", help="Imprime la salida en JSON."),
) -> None:
    effective_max_formulas = max_formulas
    effective_max_formulas_per_sheet = max_formulas_per_sheet

    if fast:
        if effective_max_formulas is None:
            effective_max_formulas = FAST_BUILD_MAX_FORMULAS
        if effective_max_formulas_per_sheet is None:
            effective_max_formulas_per_sheet = FAST_BUILD_MAX_FORMULAS_PER_SHEET

    result = build_build_context_use_case().execute(
        workbook_path,
        output_dir,
        max_formulas=effective_max_formulas,
        max_formulas_per_sheet=effective_max_formulas_per_sheet,
    )
    exported_files = result.exported_files

    if as_json:
        typer.echo(dump_json(format_build_payload(output_dir, result, exported_files)))
        return

    for renderable in format_build(output_dir, result, exported_files):
        console.print(renderable)


if __name__ == "__main__":
    main()
