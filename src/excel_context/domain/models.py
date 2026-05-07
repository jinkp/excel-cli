from __future__ import annotations

from datetime import UTC, datetime
from typing import Any

from pydantic import BaseModel, Field

from .value_objects import DependencyType, FormulaComplexity, SheetRole


class CellReference(BaseModel):
    sheet_name: str
    cell_or_range: str


class FormulaRecord(BaseModel):
    sheet_name: str
    cell_address: str
    formula: str
    function_names: list[str] = Field(default_factory=list)
    references: list[CellReference] = Field(default_factory=list)
    referenced_sheets: list[str] = Field(default_factory=list)
    complexity_score: int = 0
    complexity_level: FormulaComplexity = FormulaComplexity.LOW


class SheetDependency(BaseModel):
    source_sheet: str
    target_sheet: str
    dependency_type: DependencyType = DependencyType.FORMULA
    occurrences: int = 1


class SheetProfile(BaseModel):
    name: str
    row_count: int = 0
    column_count: int = 0
    used_range: str | None = None
    headers: list[str] = Field(default_factory=list)
    formulas_count: int = 0
    inferred_role: SheetRole = SheetRole.UNKNOWN
    sample_rows: list[dict[str, Any]] = Field(default_factory=list)
    outgoing_references: list[str] = Field(default_factory=list)
    incoming_references: list[str] = Field(default_factory=list)
    has_formulas: bool = False
    is_empty: bool = False


class WorkbookProfile(BaseModel):
    file_name: str
    file_path: str
    file_size_bytes: int | None = None
    sheet_count: int = 0
    sheets: list[SheetProfile] = Field(default_factory=list)
    has_formulas: bool = False
    dependencies: list[SheetDependency] = Field(default_factory=list)
    generated_at: datetime = Field(default_factory=lambda: datetime.now(UTC))


class ContextPack(BaseModel):
    workbook: WorkbookProfile
    formulas: list[FormulaRecord] = Field(default_factory=list)
    dependencies: list[SheetDependency] = Field(default_factory=list)
    exported_files: list[str] = Field(default_factory=list)
