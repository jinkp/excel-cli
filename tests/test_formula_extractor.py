from __future__ import annotations

from openpyxl import Workbook

from excel_context.domain.value_objects import FormulaComplexity
from excel_context.infrastructure.excel.formula_extractor import OpenpyxlFormulaExtractor
from excel_context.infrastructure.excel.reference_parser import ExcelReferenceParser


def test_extract_from_sheet_returns_all_formulas_with_cross_sheet_metadata() -> None:
    workbook = Workbook()
    sales_sheet = workbook.active
    sales_sheet.title = "Ventas"
    sales_sheet["A1"] = 10
    sales_sheet["A2"] = 20
    sales_sheet["B1"] = "=SUM(A1:A2)"
    sales_sheet["B2"] = "='Lookup Sheet'!C5+Ventas!A1"
    sales_sheet["C1"] = 123

    extractor = OpenpyxlFormulaExtractor(ExcelReferenceParser())

    records = extractor.extract_from_sheet("Ventas", sales_sheet)

    assert [record.cell_address for record in records] == ["B1", "B2"]

    first = records[0]
    assert first.function_names == ["SUM"]
    assert first.references == []
    assert first.referenced_sheets == []
    assert first.complexity_score == 2
    assert first.complexity_level == FormulaComplexity.LOW

    second = records[1]
    assert second.function_names == []
    assert [(ref.sheet_name, ref.cell_or_range) for ref in second.references] == [
        ("Lookup Sheet", "C5"),
        ("Ventas", "A1"),
    ]
    assert second.referenced_sheets == ["Lookup Sheet", "Ventas"]
    assert second.complexity_score == 2
    assert second.complexity_level == FormulaComplexity.LOW


def test_extract_from_sheet_calculates_high_complexity_for_risky_cross_sheet_formula() -> None:
    workbook = Workbook()
    report_sheet = workbook.active
    report_sheet.title = "Reporte"
    workbook.create_sheet("Lookup")
    workbook.create_sheet("Rates")
    report_sheet["A1"] = (
        "=SUMIFS(Lookup!C:C,Lookup!A:A,A2)+XLOOKUP(A2,Rates!A:A,Rates!B:B)+INDIRECT(\"Lookup!D\"&MATCH(A2,Lookup!A:A,0))"
    )

    extractor = OpenpyxlFormulaExtractor(ExcelReferenceParser())

    records = extractor.extract_from_sheet("Reporte", report_sheet)

    assert len(records) == 1

    record = records[0]
    assert record.function_names == ["SUMIFS", "XLOOKUP", "INDIRECT", "MATCH"]
    assert record.referenced_sheets == ["Lookup", "Rates"]
    assert record.complexity_score == 18
    assert record.complexity_level == FormulaComplexity.HIGH


def test_extract_from_sheet_ignores_non_formula_cells() -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Datos"
    sheet["A1"] = "texto"
    sheet["A2"] = 42
    sheet["A3"] = None

    extractor = OpenpyxlFormulaExtractor(ExcelReferenceParser())

    assert extractor.extract_from_sheet("Datos", sheet) == []
