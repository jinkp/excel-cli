from __future__ import annotations

import json
from pathlib import Path
from typing import Any


class JsonExporter:
    def export(self, output_file: Path, payload: Any) -> None:
        output_file.parent.mkdir(parents=True, exist_ok=True)
        output_file.write_text(
            json.dumps(payload, indent=2, ensure_ascii=False, default=str),
            encoding="utf-8",
        )
