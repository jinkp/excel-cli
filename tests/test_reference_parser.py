from __future__ import annotations

from excel_context.infrastructure.excel.reference_parser import ExcelReferenceParser


def test_extract_functions_returns_unique_names_in_order() -> None:
    parser = ExcelReferenceParser()

    formula = "=sum(A1:A3)+IF(B1>0,SUM(C1:C3),AVERAGE(D1:D3))"

    assert parser.extract_functions(formula) == ["SUM", "IF", "AVERAGE"]


def test_extract_references_supports_simple_and_quoted_sheet_names() -> None:
    parser = ExcelReferenceParser()

    formula = "=Ventas!A1+'Data Sheet'!$B$2+'Q1 Report'!C3:D4"

    references = parser.extract_references(formula)

    assert [(ref.sheet_name, ref.cell_or_range) for ref in references] == [
        ("Ventas", "A1"),
        ("Data Sheet", "$B$2"),
        ("Q1 Report", "C3:D4"),
    ]


def test_extract_referenced_sheets_deduplicates_preserving_order() -> None:
    parser = ExcelReferenceParser()

    formula = "=Ventas!A1+Ventas!B2+'Data Sheet'!C3+Ventas!D4+'Data Sheet'!E5"

    assert parser.extract_referenced_sheets(formula) == ["Ventas", "Data Sheet"]


def test_extract_references_returns_empty_when_formula_has_no_sheet_references() -> None:
    parser = ExcelReferenceParser()

    formula = "=SUM(A1:A10)+IF(B1>0,C1,0)"

    assert parser.extract_references(formula) == []
    assert parser.extract_referenced_sheets(formula) == []
