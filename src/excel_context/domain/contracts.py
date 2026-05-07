from __future__ import annotations

from pathlib import Path
from typing import Protocol

from .models import (
    ContextPack,
    FormulaRecord,
    SheetDependency,
    SheetProfile,
    WorkbookProfile,
    WorkbookScanResult,
)


class WorkbookReader(Protocol):
    def open(self, workbook_path: Path) -> object: ...


class WorkbookContextBuilder(Protocol):
    def scan(
        self,
        workbook_path: Path,
        max_formulas: int | None = None,
        max_formulas_per_sheet: int | None = None,
    ) -> WorkbookScanResult: ...


class WorksheetProfiler(Protocol):
    def profile_sheet(self, worksheet: object) -> SheetProfile: ...


class FormulaAnalyzer(Protocol):
    def extract_from_sheet(self, sheet_name: str, worksheet: object) -> list[FormulaRecord]: ...


class DependencyGraphBuilder(Protocol):
    def build(self, formulas: list[FormulaRecord]) -> list[SheetDependency]: ...


class SheetRoleClassifier(Protocol):
    def classify(self, sheet: SheetProfile) -> SheetProfile: ...


class ContextExporter(Protocol):
    def export(self, output_dir: Path, context: ContextPack) -> list[str]: ...


class WorkbookSummaryExporter(Protocol):
    def export(self, output_file: Path, workbook: WorkbookProfile) -> None: ...


class FormulaIndexExporter(Protocol):
    def export(self, output_file: Path, formulas: list[FormulaRecord]) -> None: ...


class DependencyGraphExporter(Protocol):
    def export(self, output_file: Path, dependencies: list[SheetDependency]) -> None: ...


class SheetContextExporter(Protocol):
    def export(self, output_dir: Path, workbook: WorkbookProfile) -> None: ...
