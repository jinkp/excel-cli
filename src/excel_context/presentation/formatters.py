from __future__ import annotations

import json
from pathlib import Path

from rich.panel import Panel
from rich.table import Table

from excel_context.domain.models import ContextPack, FormulaRecord, SheetDependency, WorkbookProfile


def format_summary(profile: WorkbookProfile) -> list[object]:
    summary_lines = [
        f"Archivo: {profile.file_name}",
        f"Hojas: {profile.sheet_count}",
        f"Tamano: {profile.file_size_bytes or 0} bytes",
        f"Formulas: {'Si' if profile.has_formulas else 'No'}",
    ]

    table = Table(title="Hojas", show_lines=False)
    table.add_column("Hoja")
    table.add_column("Rango")
    table.add_column("Dimensiones", justify="right")
    table.add_column("Formulas", justify="right")
    table.add_column("Headers")

    for sheet in profile.sheets:
        table.add_row(
            sheet.name,
            sheet.used_range or "-",
            f"{sheet.row_count}x{sheet.column_count}",
            str(sheet.formulas_count),
            ", ".join(sheet.headers) or "-",
        )

    return [Panel("\n".join(summary_lines), title="Workbook Summary"), table]


def format_formulas(records: list[FormulaRecord]) -> Table:
    table = Table(title=f"Formulas ({len(records)})", show_lines=False)
    table.add_column("Hoja")
    table.add_column("Celda")
    table.add_column("Complejidad")
    table.add_column("Funciones")
    table.add_column("Referencias")
    table.add_column("Formula")

    for record in records:
        references = ", ".join(
            f"{reference.sheet_name}!{reference.cell_or_range}"
            for reference in record.references
        )
        table.add_row(
            record.sheet_name,
            record.cell_address,
            record.complexity_level.value,
            ", ".join(record.function_names) or "-",
            references or "-",
            record.formula,
        )

    if not records:
        table.add_row("-", "-", "-", "-", "-", "Sin formulas")

    return table


def format_graph(workbook_name: str, dependencies: list[SheetDependency]) -> list[object]:
    summary_lines = [
        f"Archivo: {workbook_name}",
        f"Dependencias entre hojas: {len(dependencies)}",
    ]

    table = Table(title="Dependencias", show_lines=False)
    table.add_column("Origen")
    table.add_column("Destino")
    table.add_column("Tipo")
    table.add_column("Ocurrencias", justify="right")

    for dependency in dependencies:
        table.add_row(
            dependency.source_sheet,
            dependency.target_sheet,
            dependency.dependency_type.value,
            str(dependency.occurrences),
        )

    if not dependencies:
        table.add_row("-", "-", "-", "0")

    return [Panel("\n".join(summary_lines), title="Workbook Graph"), table]


def format_build(output_dir: Path, context: ContextPack, exported_files: list[str]) -> list[object]:
    formula_line = f"Formulas: {context.formula_stats.detected_total}"
    if context.formula_stats.truncated:
        formula_line = (
            f"Formulas exportadas: {context.formula_stats.exported_total}/{context.formula_stats.detected_total} (limitado)"
        )

    summary_lines = [
        f"Archivo: {context.workbook.file_name}",
        f"Salida: {output_dir}",
        f"Hojas: {context.workbook.sheet_count}",
        formula_line,
        f"Dependencias: {len(context.dependencies)}",
        f"Archivos exportados: {len(exported_files)}",
    ]

    if context.formula_stats.truncated_sheets:
        summary_lines.append(f"Hojas truncadas: {', '.join(context.formula_stats.truncated_sheets)}")

    files_table = Table(title="Archivos exportados", show_lines=False)
    files_table.add_column("Archivo")

    for exported_file in exported_files:
        files_table.add_row(exported_file)

    return [Panel("\n".join(summary_lines), title="Build Context"), *format_summary(context.workbook), files_table]


def format_build_payload(output_dir: Path, context: ContextPack, exported_files: list[str]) -> dict[str, object]:
    return {
        "output_dir": str(output_dir),
        "exported_files": exported_files,
        "context": context.model_dump(mode="json"),
    }


def dump_json(data: object) -> str:
    return json.dumps(data, ensure_ascii=False, indent=2)
