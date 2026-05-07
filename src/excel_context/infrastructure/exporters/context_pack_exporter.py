from __future__ import annotations

from pathlib import Path

from excel_context.domain.contracts import ContextExporter
from excel_context.domain.models import ContextPack, SheetProfile
from excel_context.infrastructure.graph.mermaid_renderer import MermaidRenderer
from excel_context.utils.text import safe_artifact_name


EXPORTED_CONTEXT_FILES = (
    "workbook_structure.json",
    "formulas_index.json",
    "dependency_graph.json",
    "workbook_summary.md",
    "dependency_graph.mmd",
)


class ContextPackExporter(ContextExporter):
    def __init__(
        self,
        json_exporter,
        markdown_exporter,
        mermaid_renderer: MermaidRenderer,
        sample_csv_exporter,
    ) -> None:
        self._json_exporter = json_exporter
        self._markdown_exporter = markdown_exporter
        self._mermaid_renderer = mermaid_renderer
        self._sample_csv_exporter = sample_csv_exporter

    def export(self, output_dir: Path, context: ContextPack) -> list[str]:
        output_dir.mkdir(parents=True, exist_ok=True)
        exported_files = list(EXPORTED_CONTEXT_FILES)

        self._json_exporter.export(
            output_dir / "workbook_structure.json",
            context.workbook.model_dump(mode="json"),
        )
        self._json_exporter.export(
            output_dir / "formulas_index.json",
            [item.model_dump(mode="json") for item in context.formulas],
        )
        self._json_exporter.export(
            output_dir / "dependency_graph.json",
            [item.model_dump(mode="json") for item in context.dependencies],
        )

        self._markdown_exporter.export(
            output_dir / "workbook_summary.md",
            self._build_summary_markdown(context),
        )
        self._markdown_exporter.export(
            output_dir / "dependency_graph.mmd",
            self._mermaid_renderer.render(context.dependencies),
        )

        exported_files.extend(self._export_sheet_markdowns(output_dir, context))
        exported_files.extend(self._sample_csv_exporter.export(output_dir, context.workbook))
        return exported_files

    def _build_summary_markdown(self, context: ContextPack) -> str:
        lines = [
            "# Workbook Summary",
            "",
            f"- Archivo: {context.workbook.file_name}",
            f"- Hojas: {context.workbook.sheet_count}",
            f"- Tiene fórmulas: {'Sí' if context.workbook.has_formulas else 'No'}",
            "",
            "## Hojas",
            "",
            "| Hoja | Filas | Columnas | Fórmulas | Rol |",
            "|------|------:|---------:|---------:|-----|",
        ]

        for sheet in context.workbook.sheets:
            lines.append(
                f"| {sheet.name} | {sheet.row_count} | {sheet.column_count} | {sheet.formulas_count} | {sheet.inferred_role.value} |"
            )

        return "\n".join(lines)

    def _export_sheet_markdowns(self, output_dir: Path, context: ContextPack) -> list[str]:
        sheets_dir = output_dir / "sheets"
        sheets_dir.mkdir(parents=True, exist_ok=True)

        exported_files: list[str] = []
        for sheet in context.workbook.sheets:
            file_name = f"{safe_artifact_name(sheet.name)}.md"
            relative_path = Path("sheets") / file_name
            self._markdown_exporter.export(
                sheets_dir / file_name,
                self._build_sheet_markdown(sheet),
            )
            exported_files.append(relative_path.as_posix())

        return exported_files

    def _build_sheet_markdown(self, sheet: SheetProfile) -> str:
        lines = [
            f"# Hoja: {sheet.name}",
            "",
            f"- Rol inferido: {sheet.inferred_role.value}",
            f"- Rango usado: {sheet.used_range or '-'}",
            f"- Dimensiones: {sheet.row_count} filas x {sheet.column_count} columnas",
            f"- Headers: {', '.join(header for header in sheet.headers if header) or '-'}",
            f"- Cantidad de fórmulas: {sheet.formulas_count}",
            f"- Relaciones salientes: {', '.join(sheet.outgoing_references) or '-'}",
            f"- Relaciones entrantes: {', '.join(sheet.incoming_references) or '-'}",
        ]

        return "\n".join(lines)
