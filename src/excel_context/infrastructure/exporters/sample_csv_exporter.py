from __future__ import annotations

import csv
from pathlib import Path

from excel_context.domain.models import WorkbookProfile
from excel_context.utils.text import safe_artifact_name


class SampleCsvExporter:
    def export(self, output_dir: Path, workbook: WorkbookProfile) -> list[str]:
        samples_dir = output_dir / "samples"
        samples_dir.mkdir(parents=True, exist_ok=True)

        exported_files: list[str] = []

        for sheet in workbook.sheets:
            if sheet.is_empty or not sheet.sample_rows:
                continue

            file_name = f"{safe_artifact_name(sheet.name)}.csv"
            output_file = samples_dir / file_name
            with output_file.open("w", encoding="utf-8", newline="") as handle:
                writer = csv.writer(handle)
                writer.writerows(sheet.sample_rows)

            exported_files.append((Path("samples") / file_name).as_posix())

        return exported_files
