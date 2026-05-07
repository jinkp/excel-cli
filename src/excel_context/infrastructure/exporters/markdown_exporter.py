from __future__ import annotations

from pathlib import Path


class MarkdownExporter:
    def export(self, output_file: Path, content: str) -> None:
        output_file.parent.mkdir(parents=True, exist_ok=True)
        output_file.write_text(content, encoding="utf-8")
