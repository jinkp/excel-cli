from __future__ import annotations

from pathlib import Path

from excel_context.domain.contracts import (
    ContextExporter,
    DependencyGraphBuilder,
    SheetRoleClassifier,
    WorkbookContextBuilder,
)
from excel_context.domain.models import ContextPack


class BuildContext:
    def __init__(
        self,
        workbook_context_builder: WorkbookContextBuilder,
        dependency_graph_builder: DependencyGraphBuilder,
        sheet_role_classifier: SheetRoleClassifier,
        context_exporter: ContextExporter,
    ) -> None:
        self._workbook_context_builder = workbook_context_builder
        self._dependency_graph_builder = dependency_graph_builder
        self._sheet_role_classifier = sheet_role_classifier
        self._context_exporter = context_exporter

    def execute(
        self,
        workbook_path: Path,
        output_dir: Path,
        max_formulas: int | None = None,
        max_formulas_per_sheet: int | None = None,
    ) -> ContextPack:
        scan_result = self._workbook_context_builder.scan(
            workbook_path,
            max_formulas=max_formulas,
            max_formulas_per_sheet=max_formulas_per_sheet,
        )
        workbook = scan_result.workbook
        formulas = scan_result.formulas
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
            formula_stats=scan_result.formula_stats,
        )

        exported_files = self._context_exporter.export(output_dir, context)
        return context.model_copy(update={"exported_files": exported_files})
