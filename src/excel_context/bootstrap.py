from __future__ import annotations

from dataclasses import dataclass

from excel_context.app.build_context import BuildContext
from excel_context.app.build_dependency_graph import BuildDependencyGraph
from excel_context.app.extract_formulas import ExtractFormulas
from excel_context.app.summarize_workbook import SummarizeWorkbook
from excel_context.infrastructure.excel.formula_extractor import OpenpyxlFormulaExtractor
from excel_context.infrastructure.excel.reference_parser import ExcelReferenceParser
from excel_context.infrastructure.excel.workbook_context_builder import OpenpyxlWorkbookContextBuilder
from excel_context.infrastructure.excel.workbook_reader import OpenpyxlWorkbookReader
from excel_context.infrastructure.excel.worksheet_profiler import OpenpyxlWorksheetProfiler
from excel_context.infrastructure.exporters.context_pack_exporter import ContextPackExporter
from excel_context.infrastructure.exporters.json_exporter import JsonExporter
from excel_context.infrastructure.exporters.markdown_exporter import MarkdownExporter
from excel_context.infrastructure.exporters.sample_csv_exporter import SampleCsvExporter
from excel_context.infrastructure.graph.dependency_graph_builder import FormulaDependencyGraphBuilder
from excel_context.infrastructure.graph.mermaid_renderer import MermaidRenderer
from excel_context.infrastructure.semantics.sheet_role_inference import HeuristicSheetRoleClassifier


@dataclass(frozen=True)
class ServiceRegistry:
    workbook_reader: OpenpyxlWorkbookReader
    worksheet_profiler: OpenpyxlWorksheetProfiler
    formula_analyzer: OpenpyxlFormulaExtractor
    workbook_context_builder: OpenpyxlWorkbookContextBuilder
    dependency_graph_builder: FormulaDependencyGraphBuilder
    sheet_role_classifier: HeuristicSheetRoleClassifier
    context_exporter: ContextPackExporter


def build_services() -> ServiceRegistry:
    reference_parser = ExcelReferenceParser()
    workbook_reader = OpenpyxlWorkbookReader()

    return ServiceRegistry(
        workbook_reader=workbook_reader,
        worksheet_profiler=OpenpyxlWorksheetProfiler(),
        formula_analyzer=OpenpyxlFormulaExtractor(reference_parser),
        workbook_context_builder=OpenpyxlWorkbookContextBuilder(
            workbook_reader=workbook_reader,
            formula_analyzer=OpenpyxlFormulaExtractor(reference_parser),
        ),
        dependency_graph_builder=FormulaDependencyGraphBuilder(),
        sheet_role_classifier=HeuristicSheetRoleClassifier(),
        context_exporter=ContextPackExporter(
            json_exporter=JsonExporter(),
            markdown_exporter=MarkdownExporter(),
            mermaid_renderer=MermaidRenderer(),
            sample_csv_exporter=SampleCsvExporter(),
        ),
    )


def build_summarize_workbook_use_case() -> SummarizeWorkbook:
    services = build_services()
    return SummarizeWorkbook(
        workbook_reader=services.workbook_reader,
        worksheet_profiler=services.worksheet_profiler,
    )


def build_extract_formulas_use_case() -> ExtractFormulas:
    services = build_services()
    return ExtractFormulas(
        workbook_reader=services.workbook_reader,
        formula_analyzer=services.formula_analyzer,
    )


def build_dependency_graph_use_case() -> BuildDependencyGraph:
    services = build_services()
    return BuildDependencyGraph(
        dependency_graph_builder=services.dependency_graph_builder,
    )


def build_build_context_use_case() -> BuildContext:
    services = build_services()

    return BuildContext(
        workbook_context_builder=services.workbook_context_builder,
        dependency_graph_builder=services.dependency_graph_builder,
        sheet_role_classifier=services.sheet_role_classifier,
        context_exporter=services.context_exporter,
    )
