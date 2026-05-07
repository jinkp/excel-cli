from __future__ import annotations

from pathlib import Path

from excel_context.domain.contracts import SheetContextExporter
from excel_context.domain.models import WorkbookProfile


class ExportSheetContext:
    def __init__(self, sheet_context_exporter: SheetContextExporter) -> None:
        self._sheet_context_exporter = sheet_context_exporter

    def execute(self, output_dir: Path, workbook: WorkbookProfile) -> None:
        self._sheet_context_exporter.export(output_dir, workbook)
