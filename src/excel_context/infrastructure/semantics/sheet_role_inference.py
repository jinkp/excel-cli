from __future__ import annotations

from excel_context.domain.contracts import SheetRoleClassifier
from excel_context.domain.models import SheetProfile
from excel_context.domain.value_objects import SheetRole


class HeuristicSheetRoleClassifier(SheetRoleClassifier):
    CATALOG_NAMES = {"clientes", "productos", "usuarios", "catalogo", "catálogo"}
    DASHBOARD_NAMES = {"dashboard", "resumen", "kpi", "kpis"}
    TRANSACTION_NAMES = {"ventas", "pedidos", "facturacion", "facturación", "movimientos"}

    def classify(self, sheet: SheetProfile) -> SheetProfile:
        return sheet.model_copy(update={"inferred_role": self._infer_role(sheet)})

    def _infer_role(self, sheet: SheetProfile) -> SheetRole:
        name = sheet.name.strip().lower()

        if name in self.DASHBOARD_NAMES:
            return SheetRole.DASHBOARD
        if name in self.CATALOG_NAMES:
            return SheetRole.CATALOG
        if name in self.TRANSACTION_NAMES:
            return SheetRole.TRANSACTION
        if sheet.formulas_count > 10 and sheet.row_count < 500:
            return SheetRole.DASHBOARD
        if sheet.row_count > 1000 and sheet.formulas_count < 20:
            return SheetRole.TRANSACTION
        if sheet.row_count < 1000 and sheet.formulas_count == 0 and len(sheet.headers) >= 2:
            return SheetRole.CATALOG

        return SheetRole.UNKNOWN
