"""P3-01: unified ReportContent renderers, parity and classic adapters."""

from __future__ import annotations

import copy
import json
from pathlib import Path

import pytest
from docx import Document
from openpyxl import load_workbook

from local_office_ai.ai.analyzer import AIAnalyzer
from local_office_ai.app.workflow import ExcelIntelligenceWorkflow
from local_office_ai.core.exceptions import ReportFormatError
from local_office_ai.excel.report_writer import ExcelReportWriter, ReportContext
from local_office_ai.reporting.formats import OutputFormat
from local_office_ai.reporting.generator import ReportGenerator
from local_office_ai.reporting.parity import (
    compare_deliverables,
    content_numeric_claims,
    source_values_in_content,
)
from local_office_ai.reporting.renderers import (
    ClassicXlsxRenderer,
    DocxRenderer,
    XlsxRenderer,
    renderer_for,
)
from local_office_ai.reporting.specification import (
    ReportContent,
    ReportSpecification,
    ReportTable,
)

GOLDEN = Path(__file__).with_name("golden") / "p3_01_report_content.json"


def _content(settings, source: Path, request: str = "گزارش حرفه‌ای بده") -> ReportContent:
    analysis = ExcelIntelligenceWorkflow(settings).analyze_only(source)
    return ReportContent.from_analysis(analysis, request=request)


def _docx_text(path: Path) -> str:
    document = Document(str(path))
    texts = [paragraph.text for paragraph in document.paragraphs]
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                texts.append(cell.text)
    for section in document.sections:
        for paragraph in (*section.header.paragraphs, *section.footer.paragraphs):
            texts.append(paragraph.text)
    return "\n".join(texts)


def _content_snapshot(content: ReportContent) -> dict:
    return {
        "table_titles": [table.title for table in content.tables],
        "metric_values": {
            key: item.value
            for key, item in sorted(content.values.items())
            if key.startswith("metric.")
        },
        "stat_values": {
            key: item.value
            for key, item in sorted(content.values.items())
            if key.startswith("stat.")
        },
        "chart_titles": [chart.title for chart in content.charts],
        "chart_categories": {
            chart.title: list(chart.categories) for chart in content.charts
        },
        "chart_values": {
            chart.title: list(chart.value_texts()) for chart in content.charts
        },
        "evidence_count": len(content.evidence),
        "dataset_shapes": {
            dataset.kind: [len(dataset.rows), len(dataset.headers)]
            for dataset in content.datasets
        },
    }


def test_renderer_registry_routes_each_delivery_path(settings):
    assert isinstance(renderer_for(OutputFormat.XLSX, "analytical"), XlsxRenderer)
    assert isinstance(
        renderer_for(OutputFormat.XLSX, "clean", settings=settings),
        ClassicXlsxRenderer,
    )
    assert isinstance(renderer_for(OutputFormat.DOCX, "clean"), DocxRenderer)
    with pytest.raises(ReportFormatError):
        renderer_for(OutputFormat.PDF, "clean", settings=settings)


def test_plan_reports_the_real_renderer_and_writer(settings, tmp_path):
    analytical = ReportGenerator(settings).plan(
        ReportSpecification(
            output_format=OutputFormat.XLSX,
            output_path=tmp_path / "plan.xlsx",
            profile="analytical",
        )
    )
    assert analytical.renderer == "XlsxRenderer"
    assert analytical.writer == "XlsxReportWriter"

    clean = ReportGenerator(settings).plan(
        ReportSpecification(
            output_format=OutputFormat.XLSX,
            output_path=tmp_path / "plan-clean.xlsx",
            profile="clean",
        )
    )
    assert clean.renderer == "ClassicXlsxRenderer"
    assert clean.writer == "ExcelReportWriter"

    word = ReportGenerator(settings).plan(
        ReportSpecification(
            output_format=OutputFormat.DOCX,
            output_path=tmp_path / "plan.docx",
            profile="clean",
        )
    )
    assert word.renderer == "DocxRenderer"
    assert word.writer == "DocxReportWriter"


def test_renderers_share_the_same_validated_content(settings, generic_workbook, tmp_path):
    content = _content(settings, generic_workbook)
    xlsx = XlsxRenderer().render(content, tmp_path / "shared.xlsx")
    docx = DocxRenderer().render(content, tmp_path / "shared.docx")

    assert xlsx.content is content
    assert docx.content is content
    assert xlsx.uses_report_content is True
    assert docx.uses_report_content is True
    assert xlsx.output_format is OutputFormat.XLSX
    assert docx.output_format is OutputFormat.DOCX
    assert xlsx.writer == "XlsxReportWriter"
    assert docx.writer == "DocxReportWriter"


def test_xlsx_and_docx_deliver_the_same_numbers_and_provenance(
    settings, generic_workbook, tmp_path
):
    content = _content(settings, generic_workbook)
    xlsx_path = tmp_path / "parity.xlsx"
    docx_path = tmp_path / "parity.docx"
    XlsxRenderer().render(content, xlsx_path)
    DocxRenderer().render(content, docx_path)

    parity = compare_deliverables(xlsx_path, docx_path, content)
    assert parity.numerical_parity, parity.to_dict()
    assert parity.provenance_parity, parity.to_dict()
    assert parity.source_parity, parity.to_dict()
    assert parity.is_equivalent is True
    assert parity.missing_from_xlsx == ()
    assert parity.missing_from_docx == ()
    assert parity.missing_evidence_ids_xlsx == ()
    assert parity.missing_evidence_ids_docx == ()
    assert parity.expected_numbers
    assert parity.expected_evidence_ids


def test_comparison_request_keeps_its_numbers_in_both_renderers(
    settings, make_workbook, tmp_path
):
    source = make_workbook(
        "year-columns.xlsx",
        {
            "شاخص‌ها": [
                ["شاخص", "تعداد 1404", "تعداد 1405"],
                ["ضرب و جرح", 1200, 1350],
                ["سرقت", 800, 900],
                ["تصادف", 400, 500],
            ]
        },
    )
    analysis = ExcelIntelligenceWorkflow(settings).analyze_only(
        source, request="مقایسه 1405 با 1404"
    )
    content = ReportContent.from_analysis(analysis, request="مقایسه 1405 با 1404")
    comparison = next(
        table for table in content.tables if table.title == "مقایسه دوره‌ای شاخص‌ها"
    )
    assert any("1200" in cell or "1,200" in cell for row in comparison.rows for cell in row)

    xlsx_path = tmp_path / "comparison.xlsx"
    docx_path = tmp_path / "comparison.docx"
    XlsxRenderer().render(content, xlsx_path)
    DocxRenderer().render(content, docx_path)

    parity = compare_deliverables(xlsx_path, docx_path, content)
    assert parity.is_equivalent, parity.to_dict()


def test_source_values_are_kept_in_content_and_in_the_analytical_workbook(
    settings, generic_workbook, tmp_path
):
    content = _content(settings, generic_workbook)
    xlsx_path = tmp_path / "source-values.xlsx"
    docx_path = tmp_path / "source-values.docx"
    XlsxRenderer().render(content, xlsx_path)
    DocxRenderer().render(content, docx_path)

    source_numbers = source_values_in_content(content)
    assert "12500000" in source_numbers
    parity = compare_deliverables(xlsx_path, docx_path, content)
    assert parity.datasets_preserved is True
    assert parity.source_values_missing_xlsx == ()
    assert parity.source_values_missing_docx == () or parity.warnings


def test_evidence_appendix_is_shared_and_skipped_when_a_provenance_table_exists(
    settings, generic_workbook, tmp_path
):
    content = _content(settings, generic_workbook)
    first = tmp_path / "evidence.docx"
    DocxRenderer().render(content, first)
    text = _docx_text(first)
    assert "پیوست شواهد و ردیابی منبع" in text
    for record in content.evidence:
        assert record.evidence_id in text

    with_provenance_table = copy.deepcopy(content)
    with_provenance_table.tables.append(
        ReportTable(
            "ردیابی منبع",
            ["شناسه", "شرح"],
            [["E-1", "نمونه"]],
            excel_sheet="ثبت شواهد",
        )
    )
    second = tmp_path / "evidence-folder.docx"
    DocxRenderer().render(with_provenance_table, second)
    second_text = _docx_text(second)
    assert "پیوست شواهد و ردیابی منبع" not in second_text
    assert "ردیابی منبع" in second_text


def test_parity_does_not_claim_source_parity_for_truncated_datasets(
    settings, generic_workbook, tmp_path
):
    content = _content(settings, generic_workbook)
    xlsx_path = tmp_path / "truncated.xlsx"
    docx_path = tmp_path / "truncated.docx"
    XlsxRenderer().render(content, xlsx_path)
    DocxRenderer().render(content, docx_path)
    content.datasets[0].truncated = True

    parity = compare_deliverables(xlsx_path, docx_path, content)
    assert parity.datasets_truncated is True
    assert parity.source_parity is False
    assert parity.is_equivalent is False
    assert parity.warnings


def test_parity_detects_a_missing_calculation_and_missing_provenance(
    settings, generic_workbook, tmp_path
):
    content = _content(settings, generic_workbook)
    reduced = copy.deepcopy(content)
    reduced.tables = [
        table
        for table in reduced.tables
        if table.title != "شاخص‌های محاسبه‌شده"
    ]
    reduced.evidence = reduced.evidence[:1]

    xlsx_path = tmp_path / "full.xlsx"
    docx_path = tmp_path / "reduced.docx"
    XlsxRenderer().render(content, xlsx_path)
    DocxRenderer().render(reduced, docx_path)

    parity = compare_deliverables(xlsx_path, docx_path, content)
    assert parity.is_equivalent is False
    assert parity.missing_from_docx
    assert parity.missing_evidence_ids_docx


def test_classic_adapter_keeps_the_clean_and_audit_workbooks_unchanged(
    settings, generic_workbook, tmp_path
):
    for profile in ("clean", "audit"):
        analysis = ExcelIntelligenceWorkflow(settings).analyze_only(generic_workbook)
        ai = AIAnalyzer(settings).analyze(analysis, use_ai=False)
        direct_path = tmp_path / f"{profile}-direct.xlsx"
        ExcelReportWriter(settings).build(
            ReportContext(
                analysis=analysis,
                ai=ai,
                performance=None,
                output_path=direct_path,
                monitor=None,
                profile=profile,
            )
        )
        adapter_path = tmp_path / f"{profile}-adapter.xlsx"
        result = ClassicXlsxRenderer(settings).render(
            None,
            adapter_path,
            analysis=analysis,
            ai=ai,
            profile=profile,
        )
        assert result.writer == "ExcelReportWriter"

        direct_workbook = load_workbook(direct_path, data_only=False)
        adapter_workbook = load_workbook(adapter_path, data_only=False)
        assert set(adapter_workbook.sheetnames) == set(direct_workbook.sheetnames)
        for name in direct_workbook.sheetnames:
            direct_rows = list(direct_workbook[name].iter_rows(values_only=True))
            adapter_rows = list(adapter_workbook[name].iter_rows(values_only=True))
            assert adapter_rows == direct_rows

        spec = ReportSpecification(
            output_format=OutputFormat.XLSX,
            output_path=tmp_path / f"{profile}-generator.xlsx",
            profile=profile,
        )
        generation = ReportGenerator(settings).generate(spec, analysis=analysis, ai=ai)
        assert generation.writer == "ExcelReportWriter"


def test_golden_report_content_snapshot(settings, generic_workbook):
    content = _content(settings, generic_workbook)
    snapshot = _content_snapshot(content)
    expected = json.loads(GOLDEN.read_text(encoding="utf-8"))
    assert snapshot == expected


def test_content_numeric_claims_cover_tables_charts_and_evidence(
    settings, generic_workbook
):
    content = _content(settings, generic_workbook)
    claims = content_numeric_claims(content)
    assert "12500000" in claims
    assert all(record.evidence_id for record in content.evidence)
    for chart in content.charts:
        for value in chart.value_texts():
            assert value.replace(",", "") in claims
