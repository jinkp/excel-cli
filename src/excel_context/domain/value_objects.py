from enum import Enum


class SheetRole(str, Enum):
    CATALOG = "catalog"
    TRANSACTION = "transaction"
    DASHBOARD = "dashboard"
    LOOKUP = "lookup"
    UNKNOWN = "unknown"


class DependencyType(str, Enum):
    FORMULA = "formula"
    REFERENCE = "reference"
    INFERRED = "inferred"


class FormulaComplexity(str, Enum):
    LOW = "low"
    MEDIUM = "medium"
    HIGH = "high"
