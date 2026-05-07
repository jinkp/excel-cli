"""Smart formula sampler for the fast-build pipeline.

When a per-sheet limit is active, instead of naively taking the first N formulas
(top-left traversal order), this module scores every candidate formula collected
during the single scan pass and returns the highest-priority subset.

Scoring heuristics (additive, higher = more representative):
  +4  cross-sheet reference  (formula mentions another sheet → structural signal)
  +3  critical function       (VLOOKUP, SUMIFS, INDEX/MATCH, etc.)
  +2  last-column zone        (column ≥ 80 % of sheet width → aggregation/total area)
  +1  unique formula pattern  (first occurrence of a normalised skeleton → diversity)

Ties are broken by discovery order so the sample is deterministic.

The sampler is ONLY invoked when a per-sheet limit is smaller than the total
candidates for that sheet. Otherwise the original list is returned unchanged,
preserving the existing behaviour for unlimited / non-fast runs.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

from excel_context.config import CRITICAL_EXCEL_FUNCTIONS

# Scoring weights
_SCORE_CROSS_SHEET = 4
_SCORE_CRITICAL_FN = 3
_SCORE_LAST_COLUMN_ZONE = 2
_SCORE_UNIQUE_PATTERN = 1

# Column fraction that defines the "last column zone" (right 20 % of used columns)
_LAST_COLUMN_FRACTION = 0.80

# Regex to normalise a formula to its structural skeleton:
# strips numeric literals and cell addresses so =SUM(A1:A100) == =SUM(B1:B100)
_ADDR_PATTERN = re.compile(r"\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?")
_NUM_PATTERN = re.compile(r"\b\d+(\.\d+)?\b")
_FUNCTION_SCAN = re.compile(r"\b([A-Z][A-Z0-9\.]+)\s*\(")
_SHEET_REF_SCAN = re.compile(r"(?:'[^']+'|[A-Za-z0-9_]+)!")


@dataclass
class FormulaCandidate:
    """Raw formula data collected during the sheet scan pass."""

    sheet_title: str
    coordinate: str
    value: str
    col_index: int          # 1-based column index
    discovery_order: int    # position in traversal (for deterministic tie-breaking)


def _formula_skeleton(formula: str) -> str:
    """Return a normalised skeleton that captures pattern, not specific cells/numbers."""
    upper = formula.upper()
    skeleton = _ADDR_PATTERN.sub("REF", upper)
    skeleton = _NUM_PATTERN.sub("N", skeleton)
    return skeleton


def _has_cross_sheet_ref(formula: str) -> bool:
    return bool(_SHEET_REF_SCAN.search(formula))


def _has_critical_function(formula: str) -> bool:
    upper = formula.upper()
    found = {m.group(1) for m in _FUNCTION_SCAN.finditer(upper)}
    return bool(found & CRITICAL_EXCEL_FUNCTIONS)


def _score(
    candidate: FormulaCandidate,
    column_count: int,
    seen_patterns: set[str],
) -> int:
    score = 0
    formula = candidate.value

    if _has_cross_sheet_ref(formula):
        score += _SCORE_CROSS_SHEET

    if _has_critical_function(formula):
        score += _SCORE_CRITICAL_FN

    if column_count > 1 and candidate.col_index >= column_count * _LAST_COLUMN_FRACTION:
        score += _SCORE_LAST_COLUMN_ZONE

    skeleton = _formula_skeleton(formula)
    if skeleton not in seen_patterns:
        score += _SCORE_UNIQUE_PATTERN

    return score


def select_representative(
    candidates: list[FormulaCandidate],
    limit: int,
    column_count: int,
) -> list[FormulaCandidate]:
    """Return up to *limit* candidates ranked by representativeness.

    The selection is stable: among candidates with the same score, earlier
    discovery order wins.  When *limit* >= len(candidates) the original list
    is returned unchanged.
    """
    if limit <= 0:
        return []
    if len(candidates) <= limit:
        return candidates

    seen_patterns: set[str] = set()

    def _key(item: tuple[int, FormulaCandidate]) -> tuple[int, int]:
        idx, cand = item
        s = _score(cand, column_count, seen_patterns)
        # Register pattern after scoring so first occurrence gets the bonus
        seen_patterns.add(_formula_skeleton(cand.value))
        return (-s, cand.discovery_order)

    # Sort a copy; index is used only to preserve stable order on equal score
    ranked = sorted(enumerate(candidates), key=lambda ic: _key(ic))
    selected = [cand for _, cand in ranked[:limit]]

    # Restore original traversal order for deterministic, readable output
    selected.sort(key=lambda c: c.discovery_order)
    return selected
