from __future__ import annotations

from pathlib import Path

from excel_context.app.extract_formulas import ExtractFormulas
from excel_context.app.summarize_workbook import SummarizeWorkbook
from excel_context.domain.contracts import ContextExporter, DependencyGraphBuilder, SheetRoleClassifier
from excel_context.domain.models import ContextPack


class BuildContext:
    def __init__(
        self,
        summarize_workbook: SummarizeWorkbook,
        extract_formulas: ExtractFormulas,
        dependency_graph_builder: DependencyGraphBuilder,
        sheet_role_classifier: SheetRoleClassifier,
        context_exporter: ContextExporter,
    ) -> None:
        self._summarize_workbook = summarize_workbook
        self._extract_formulas = extract_formulas
        self._dependency_graph_builder = dependency_graph_builder
        self._sheet_role_classifier = sheet_role_classifier
        self._context_exporter = context_exporter

    def execute(self, workbook_path: Path, output_dir: Path) -> ContextPack:
        workbook = self._summarize_workbook.execute(workbook_path)
        formulas = self._extract_formulas.execute(workbook_path)
        dependencies = self._dependency_graph_builder.build(formulas)

        outgoing_by_sheet = {
            sheet.name: sorted(
                {dependency.target_sheet for dependency in dependencies if dependency.source_sheet == sheet.name}
            )
            for sheet in workbook.sheets
        }
        incoming_by_sheet = {
            sheet.name: sorted(
                {dependency.source_sheet for dependency in dependencies if dependency.target_sheet == sheet.name}
            )
            for sheet in workbook.sheets
        }

        enriched_sheets = [
            self._sheet_role_classifier.classify(
                sheet.model_copy(
                    update={
                        "outgoing_references": outgoing_by_sheet.get(sheet.name, []),
                        "incoming_references": incoming_by_sheet.get(sheet.name, []),
                    }
                )
            )
            for sheet in workbook.sheets
        ]

        enriched_workbook = workbook.model_copy(
            update={
                "sheets": enriched_sheets,
                "dependencies": dependencies,
                "has_formulas": any(sheet.formulas_count > 0 for sheet in enriched_sheets),
            }
        )

        context = ContextPack(
            workbook=enriched_workbook,
            formulas=formulas,
            dependencies=dependencies,
        )

        exported_files = self._context_exporter.export(output_dir, context)
        return context.model_copy(update={"exported_files": exported_files})
