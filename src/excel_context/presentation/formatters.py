from __future__ import annotations

import json
from pathlib import Path

from rich.panel import Panel
from rich.table import Table
from rich.text import Text

from excel_context.config import SUMMARY_MAX_SHEET_NAME_LEN, SUMMARY_MAX_VISIBLE_HEADERS
from excel_context.domain.models import ContextPack, FormulaRecord, SheetDependency, WorkbookProfile


def _truncate_sheet_name(name: str) -> str:
    """Cap sheet name at SUMMARY_MAX_SHEET_NAME_LEN chars, appending '…' if cut."""
    if len(name) <= SUMMARY_MAX_SHEET_NAME_LEN:
        return name
    return name[: SUMMARY_MAX_SHEET_NAME_LEN - 1] + "…"


def _format_headers(headers: list[str]) -> str:
    """Show up to SUMMARY_MAX_VISIBLE_HEADERS headers; collapse the rest to '+N más'."""
    if not headers:
        return "-"
    visible = headers[:SUMMARY_MAX_VISIBLE_HEADERS]
    extra = len(headers) - len(visible)
    text = ", ".join(visible)
    if extra > 0:
        text += f" (+{extra} más)"
    return text


def format_summary(profile: WorkbookProfile, truncated_sheets: set[str] | None = None) -> list[object]:
    summary_lines = [
        f"Archivo: {profile.file_name}",
        f"Hojas: {profile.sheet_count}",
        f"Tamaño: {profile.file_size_bytes or 0} bytes",
        f"Fórmulas: {'Sí' if profile.has_formulas else 'No'}",
    ]

    table = Table(title="Hojas", show_lines=False)
    table.add_column("Hoja")
    table.add_column("Rango")
    table.add_column("Dimensiones", justify="right")
    table.add_column("Fórmulas", justify="right")
    table.add_column("Headers")

    _truncated = truncated_sheets or set()

    for sheet in profile.sheets:
        sheet_name_display = _truncate_sheet_name(sheet.name)
        headers_display = _format_headers(sheet.headers)

        if sheet.name in _truncated:
            # Highlight truncated rows in yellow so they stand out
            table.add_row(
                Text(sheet_name_display + " ⚠", style="yellow"),
                Text(sheet.used_range or "-", style="yellow"),
                Text(f"{sheet.row_count}x{sheet.column_count}", style="yellow"),
                Text(str(sheet.formulas_count), style="yellow"),
                Text(headers_display, style="yellow"),
            )
        else:
            table.add_row(
                sheet_name_display,
                sheet.used_range or "-",
                f"{sheet.row_count}x{sheet.column_count}",
                str(sheet.formulas_count),
                headers_display,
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
    stats = context.formula_stats

    if stats.truncated:
        formula_line = (
            f"Fórmulas exportadas: {stats.exported_total} / {stats.detected_total} detectadas"
        )
    else:
        formula_line = f"Fórmulas: {stats.detected_total}"

    summary_lines = [
        f"Archivo: {context.workbook.file_name}",
        f"Salida: {output_dir}",
        f"Hojas: {context.workbook.sheet_count}",
        formula_line,
        f"Dependencias: {len(context.dependencies)}",
        f"Archivos exportados: {len(exported_files)}",
    ]

    files_table = Table(title="Archivos exportados", show_lines=False)
    files_table.add_column("Archivo")
    for exported_file in exported_files:
        files_table.add_row(exported_file)

    renderables: list[object] = [Panel("\n".join(summary_lines), title="Build Context")]

    if stats.truncated:
        pct = int(stats.exported_total / stats.detected_total * 100) if stats.detected_total else 0
        warning_lines = [
            f"[bold yellow]Modo rápido activo[/bold yellow]: se exportaron [bold]{stats.exported_total}[/bold] de [bold]{stats.detected_total}[/bold] fórmulas detectadas ({pct}%).",
        ]
        if stats.truncated_sheets:
            sheet_list = ", ".join(stats.truncated_sheets)
            warning_lines.append(f"Hojas con fórmulas truncadas: [yellow]{sheet_list}[/yellow]")
        warning_lines.append("Usa [bold]build[/bold] sin [bold]--fast[/bold] para exportar el conjunto completo.")
        renderables.append(
            Panel("\n".join(warning_lines), title="[bold yellow]⚠ Truncamiento de fórmulas[/bold yellow]", border_style="yellow")
        )

    truncated_set = set(stats.truncated_sheets) if stats.truncated else set()
    renderables.extend(format_summary(context.workbook, truncated_sheets=truncated_set))
    renderables.append(files_table)

    return renderables


def format_build_payload(output_dir: Path, context: ContextPack, exported_files: list[str]) -> dict[str, object]:
    return {
        "output_dir": str(output_dir),
        "exported_files": exported_files,
        "context": context.model_dump(mode="json"),
    }


def dump_json(data: object) -> str:
    return json.dumps(data, ensure_ascii=False, indent=2)
