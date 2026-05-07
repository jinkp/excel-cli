from pathlib import Path

DEFAULT_OUTPUT_DIR = Path(".context")
FAST_BUILD_MAX_FORMULAS = 2000
FAST_BUILD_MAX_FORMULAS_PER_SHEET = 200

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

# UX display limits
SUMMARY_MAX_VISIBLE_HEADERS = 4   # headers shown before collapsing to "+N más"
SUMMARY_MAX_SHEET_NAME_LEN = 28   # chars before truncating sheet name with "…"
