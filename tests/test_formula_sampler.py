"""Tests for the smart formula sampler.

Each test is designed to show a concrete case where the smart sampler
picks a BETTER representative subset than the naive "first N" approach
would have selected.
"""
from __future__ import annotations

from excel_context.infrastructure.excel.formula_sampler import (
    FormulaCandidate,
    select_representative,
)


def _make(coordinate: str, value: str, col_index: int, order: int) -> FormulaCandidate:
    return FormulaCandidate(
        sheet_title="Sheet1",
        coordinate=coordinate,
        value=value,
        col_index=col_index,
        discovery_order=order,
    )


# ---------------------------------------------------------------------------
# Baseline: no limit — returns everything unchanged
# ---------------------------------------------------------------------------

def test_select_representative_returns_all_when_below_limit() -> None:
    candidates = [
        _make("A1", "=A1*2", 1, 0),
        _make("A2", "=A2*2", 1, 1),
    ]
    result = select_representative(candidates, limit=10, column_count=5)
    assert result == candidates


def test_select_representative_returns_empty_for_zero_limit() -> None:
    candidates = [_make("A1", "=A1*2", 1, 0)]
    result = select_representative(candidates, limit=0, column_count=5)
    assert result == []


# ---------------------------------------------------------------------------
# Priority 1: cross-sheet references beat plain formulas
# ---------------------------------------------------------------------------

def test_cross_sheet_formulas_beat_plain_when_limit_is_tight() -> None:
    """With limit=1 the cross-sheet formula should be selected over the plain one,
    even though the plain formula appears first in traversal order (naive would pick it)."""
    plain_first = _make("A1", "=A2*2", 1, 0)          # no cross-sheet ref, discovered first
    cross_sheet = _make("B1", "=Resumen!B2", 2, 1)    # cross-sheet ref, discovered second

    result = select_representative([plain_first, cross_sheet], limit=1, column_count=5)

    assert len(result) == 1
    assert result[0].coordinate == "B1", (
        "Smart sampler should prefer the cross-sheet formula over the plain one "
        "even when the plain formula was encountered first."
    )


# ---------------------------------------------------------------------------
# Priority 2: critical functions beat repetitive plain formulas
# ---------------------------------------------------------------------------

def test_critical_function_formula_beats_repetitive_plain() -> None:
    """SUMIFS/VLOOKUP should be picked over many identical =A*2 formulas."""
    repetitive = [_make(f"A{i}", "=A1*2", 1, i) for i in range(5)]
    critical = _make("Z1", "=SUMIFS(D:D,A:A,A1)", 26, 5)

    result = select_representative(repetitive + [critical], limit=2, column_count=26)

    selected_coords = {c.coordinate for c in result}
    assert "Z1" in selected_coords, (
        "SUMIFS formula should be selected despite appearing last in traversal."
    )


# ---------------------------------------------------------------------------
# Priority 3: last-column zone — aggregation/totals area
# ---------------------------------------------------------------------------

def test_last_column_formulas_preferred_over_interior_plain() -> None:
    """A formula in the rightmost 20 % of columns should beat plain interior formulas."""
    interior = [_make(f"B{i}", "=B1+1", 2, i) for i in range(5)]    # col 2 / 10 = 20 %
    last_col = _make("J1", "=SUM(B1:I1)", 10, 5)                    # col 10 / 10 = 100 %

    result = select_representative(interior + [last_col], limit=2, column_count=10)

    selected_coords = {c.coordinate for c in result}
    assert "J1" in selected_coords, (
        "Formula in the last-column zone (aggregation area) should be prioritised."
    )


# ---------------------------------------------------------------------------
# Priority 4: unique-pattern diversity
# ---------------------------------------------------------------------------

def test_diverse_patterns_preferred_over_repetitive_block() -> None:
    """Given many identical formulas and one with a unique structure, the unique
    one should be selected together with at most one representative of the others."""
    same_pattern = [_make(f"A{i}", f"=A{i}*2", 1, i) for i in range(4)]
    unique = _make("B1", "=IF(A1>0,A1,0)", 2, 4)   # different skeleton

    result = select_representative(same_pattern + [unique], limit=2, column_count=5)

    selected_coords = {c.coordinate for c in result}
    assert "B1" in selected_coords, (
        "The unique-pattern formula (IF vs multiplication) should appear in the sample."
    )


# ---------------------------------------------------------------------------
# Stability: output is sorted by original discovery order
# ---------------------------------------------------------------------------

def test_output_preserves_original_traversal_order() -> None:
    """Selected formulas should be returned in their original sheet traversal order,
    not in score order, to produce readable/deterministic context packs."""
    a = _make("A1", "=SUM(Sheet2!A:A)", 1, 0)   # cross-sheet, order 0
    b = _make("B1", "=VLOOKUP(A1,Ref!A:B,2,0)", 2, 1)  # critical fn, order 1
    c = _make("C1", "=C1*2", 3, 2)              # plain, order 2

    # All three fit in limit=3 → original order preserved
    result = select_representative([a, b, c], limit=3, column_count=3)
    assert [r.discovery_order for r in result] == [0, 1, 2]

    # With limit=2 the two high-score formulas should still come out in order 0, 1
    result2 = select_representative([a, b, c], limit=2, column_count=3)
    assert [r.discovery_order for r in result2] == [0, 1]


# ---------------------------------------------------------------------------
# Sheet-budget helper in the builder
# ---------------------------------------------------------------------------

def test_sheet_budget_returns_none_when_no_limits() -> None:
    from excel_context.infrastructure.excel.workbook_context_builder import (
        OpenpyxlWorkbookContextBuilder,
    )

    assert OpenpyxlWorkbookContextBuilder._sheet_budget(0, None, None) is None


def test_sheet_budget_respects_per_sheet_limit() -> None:
    from excel_context.infrastructure.excel.workbook_context_builder import (
        OpenpyxlWorkbookContextBuilder,
    )

    assert OpenpyxlWorkbookContextBuilder._sheet_budget(0, None, 50) == 50


def test_sheet_budget_respects_global_remaining() -> None:
    from excel_context.infrastructure.excel.workbook_context_builder import (
        OpenpyxlWorkbookContextBuilder,
    )

    # global=100, already exported 90 → remaining=10; per-sheet=50 → min is 10
    assert OpenpyxlWorkbookContextBuilder._sheet_budget(90, 100, 50) == 10


def test_sheet_budget_returns_zero_when_global_exhausted() -> None:
    from excel_context.infrastructure.excel.workbook_context_builder import (
        OpenpyxlWorkbookContextBuilder,
    )

    assert OpenpyxlWorkbookContextBuilder._sheet_budget(100, 100, 50) == 0
