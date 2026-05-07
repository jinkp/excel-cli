from __future__ import annotations

import csv
from pathlib import Path
from typing import Any

from excel_context.domain.contracts import WorkbookReader
from excel_context.domain.models import WorkbookProfile
from excel_context.utils.text import safe_artifact_name


class SampleCsvExporter:
    MAX_SAMPLE_ROWS = 10

    def __init__(self, workbook_reader: WorkbookReader) -> None:
        self._workbook_reader = workbook_reader

    def export(self, output_dir: Path, workbook: WorkbookProfile) -> list[str]:
        samples_dir = output_dir / "samples"
        samples_dir.mkdir(parents=True, exist_ok=True)

        workbook_handle = self._workbook_reader.open(Path(workbook.file_path))
        exported_files: list[str] = []
        profile_by_sheet = {sheet.name: sheet for sheet in workbook.sheets}

        try:
            for worksheet in workbook_handle.worksheets:
                sheet_profile = profile_by_sheet.get(worksheet.title)
                if sheet_profile is None or sheet_profile.is_empty:
                    continue

                sample_rows = self._collect_sample_rows(worksheet)
                if not sample_rows:
                    continue

                file_name = f"{safe_artifact_name(worksheet.title)}.csv"
                output_file = samples_dir / file_name
                with output_file.open("w", encoding="utf-8", newline="") as handle:
                    writer = csv.writer(handle)
                    writer.writerows(sample_rows)

                exported_files.append((Path("samples") / file_name).as_posix())
        finally:
            close = getattr(workbook_handle, "close", None)
            if callable(close):
                close()

        return exported_files

    def _collect_sample_rows(self, worksheet: object) -> list[list[str]]:
        rows: list[list[str]] = []

        for row in worksheet.iter_rows(values_only=True):
            normalized_row = self._normalize_row(row)
            if not any(normalized_row):
                continue

            rows.append(normalized_row)
            if len(rows) >= self.MAX_SAMPLE_ROWS:
                break

        return rows

    def _normalize_row(self, row: tuple[Any, ...]) -> list[str]:
        values = ["" if value is None else str(value) for value in row]

        while values and values[-1] == "":
            values.pop()

        return values
