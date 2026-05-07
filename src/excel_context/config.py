from pathlib import Path

DEFAULT_OUTPUT_DIR = Path(".context")

CRITICAL_EXCEL_FUNCTIONS = {
    "INDIRECT",
    "OFFSET",
    "VLOOKUP",
    "XLOOKUP",
    "INDEX",
    "MATCH",
    "SUMIFS",
    "COUNTIFS",
    "IFERROR",
}

DEFAULT_HEADER_SCAN_ROWS = 5
DEFAULT_SAMPLE_SIZE = 10
