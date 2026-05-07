from __future__ import annotations

from excel_context.domain.models import SheetDependency


class MermaidRenderer:
    def render(self, dependencies: list[SheetDependency]) -> str:
        lines = ["graph TD"]
        for dep in dependencies:
            lines.append(f'    "{dep.source_sheet}" --> "{dep.target_sheet}"')
        return "\n".join(lines)
