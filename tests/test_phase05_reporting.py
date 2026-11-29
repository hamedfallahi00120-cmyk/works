"""Phase 05: professional reporting, native charts, RTL fonts and template rewrite."""

from __future__ import annotations

import re
import zipfile
from decimal import Decimal
from pathlib import Path
from xml.etree import ElementTree

import pytest
from docx import Document
from docx.oxml import OxmlElement
from openpyxl import load_workbook

from local_office_ai.app.folder_workflow import FolderWorkflow
from local_office_ai.app.workflow import ExcelIntelligenceWorkflow
from local_office_ai.core.exceptions import ReportFormatError
from local_office_ai.reporting.charts import ChartSeries, ReportChart, build_report_charts
from local_office_ai.reporting.docx_report_writer import DocxReportWriter
from local_office_ai.reporting.docx_validation import validate_docx_output
from local_office_ai.reporting.fonts import resolve_docx_font
from local_office_ai.reporting.specification import (
    ReportContent,
    ReportOccasion,
    ReportTable,
)
from local_office_ai.reporting.template import inspect_docx_template
from local_office_ai.reporting.template_rewrite import analyze_template_history
from local_office_ai.reporting.xlsx_report import XlsxReportWriter

C_NS = {"c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}
W_NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}


def _source(make_workbook) -> Path:
    return make_workbook(
        "phase05.xlsx",
        {
            "هزینه‌ها": [
                ["گزارش هزینه‌های اداری 1404"],
                [],
                ["ردیف", "شرح", "مبلغ", "تاریخ", "دسته"],
                [1, "اجاره دفتر", 1250000, "1404/01/15", "اجاره"],
                [2, "برق و آب", 1250000, "1404/02/03", "انرژی"],
                [3, "تعمیرات", 500000, "1404/03/10", "نگهداری"],
            ]
        },
    )


def _content(settings, source: Path) -> ReportContent:
    analysis = ExcelIntelligenceWorkflow(settings).analyze_only(source)
    return ReportContent.from_analysis(analysis, request="گزارش حرفه‌ای بده")


def _all_docx_text(document) -> str:
    texts = [paragraph.text for paragraph in document.paragraphs]
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                texts.append(cell.text)
    return "\n".join(texts)


def _template(path: Path) -> Path:
    document = Document()
    section = document.sections[0]
    section._sectPr.append(OxmlElement("w:bidi"))
    document.add_heading("گزارش سال 1402", level=1)
    document.add_paragraph("در سال گذشته ۱۲٬۵۰۰٬۰۰۰ مورد ثبت شد.")
    document.add_heading("مناسبت‌ها", level=1)
    document.add_paragraph("هفته نیروی انتظامی 1402 برگزار شد.")
    document.add_paragraph("تهیه‌کننده: علی رضایی")
    document.add_paragraph("{{content}}")
    document.save(path)
    return path


# --------------------------------------------------------------------------- #
# 1. Chart engine
# --------------------------------------------------------------------------- #
def test_chart_engine_uses_only_real_analysis_values(settings, make_workbook):
    analysis = ExcelIntelligenceWorkflow(settings).analyze_only(_source(make_workbook))
    charts = build_report_charts(analysis)
    assert charts
    for chart in charts:
        assert chart.validate() == []
        assert chart.has_data
        assert len(chart.categories) >= 2
        assert any(value is not None for series in chart.series for value in series.values)
    trend_values = [
        point.total
        for trend in analysis.generic.trends
        for point in trend.points
        if point.total is not None
    ]
    chart_values = [value for chart in charts for series in chart.series for value in series.values]
    assert set(trend_values) <= set(chart_values)


def test_chart_without_real_data_is_rejected():
    chart = ReportChart(
        chart_id="chart.empty",
        title="نمودار بدون داده",
        kind="line",
        categories=["الف", "ب"],
        series=[ChartSeries("شاخص", (None, None))],
    )
    errors = chart.validate()
    assert any("هیچ مقدار معتبری" in error or "هیچ داده واقعی" in error for error in errors)
    with pytest.raises(ValueError):
        chart.ensure_valid()


def test_single_category_chart_is_rejected():
    chart = ReportChart(
        chart_id="chart.single",
        title="یک دسته",
        kind="column",
        categories=["تنها"],
        series=[ChartSeries("شاخص", (Decimal(5),))],
    )
    assert any("کمتر از دو دسته" in error for error in chart.validate())


# --------------------------------------------------------------------------- #
# 2. Native DOCX charts
# --------------------------------------------------------------------------- #
def test_docx_embeds_native_chart_part_with_cached_values(settings, make_workbook, tmp_path):
    content = _content(settings, _source(make_workbook))
    assert content.charts
    output = tmp_path / "chart-report.docx"
    result = DocxReportWriter().build(content, output)

    assert result.charts_written == len(content.charts)
    assert result.validation is not None and result.validation.valid is True
    assert result.validation.chart_count >= len(content.charts)
    with zipfile.ZipFile(output) as archive:
        chart_parts = [
            name for name in archive.namelist() if name.startswith("word/charts/chart")
        ]
        assert chart_parts
        cached: list[str] = []
        for part in chart_parts:
            raw_chart = archive.read(part)
            root = ElementTree.fromstring(raw_chart)
            assert root.find("c:chart", C_NS) is not None
            assert root.findall(".//c:numCache", C_NS)
            assert root.findall(".//c:cat", C_NS)
            # Bold is a DrawingML attribute, not a child element.
            assert b"<a:b/>" not in raw_chart
            cached.extend(
                item.text or "" for item in root.findall(".//c:numCache//c:v", C_NS)
            )
        document_xml = archive.read("word/document.xml")
    expected = [
        format(value, "f")
        for chart in content.charts
        for series in chart.series
        for value in series.values
        if value is not None
    ]
    assert sorted(cached) == sorted(expected)
    assert b"c:chart" in document_xml
    assert b"w:bidi" in document_xml


def test_docx_validation_rejects_a_tampered_chart_cache(settings, make_workbook, tmp_path):
    content = _content(settings, _source(make_workbook))
    output = tmp_path / "chart-report.docx"
    DocxReportWriter().build(content, output)

    tampered = tmp_path / "tampered.docx"
    with zipfile.ZipFile(output) as source_archive, zipfile.ZipFile(
        tampered, "w", zipfile.ZIP_DEFLATED
    ) as target_archive:
        for item in source_archive.infolist():
            data = source_archive.read(item.filename)
            if item.filename.startswith("word/charts/chart") and item.filename.endswith(".xml"):
                block = re.search(rb"<c:numCache>.*?</c:numCache>", data, re.S)
                assert block is not None
                changed = re.sub(
                    rb"<c:v>[0-9.]+</c:v>",
                    b"<c:v>987654321</c:v>",
                    block.group(0),
                    count=1,
                )
                data = data[: block.start()] + changed + data[block.end() :]
            target_archive.writestr(item, data)

    validation = validate_docx_output(
        tampered, content, minimum_charts=len(content.charts)
    )
    assert validation.valid is False
    assert any("نمودار" in error for error in validation.errors)


def test_chart_source_and_unit_are_visible(settings, make_workbook, tmp_path):
    content = _content(settings, _source(make_workbook))
    chart = content.charts[0]
    chart.unit = "ریال"
    chart.source_note = "منبع: برگه هزینه‌ها، ستون مبلغ"
    output = tmp_path / "unit.docx"
    DocxReportWriter().build(content, output)
    document = Document(str(output))
    assert chart.source_note in _all_docx_text(document)
    with zipfile.ZipFile(output) as archive:
        chart_xml = archive.read("word/charts/chart101.xml").decode("utf-8")
    assert "ریال" in chart_xml
    assert chart.title in chart_xml


# --------------------------------------------------------------------------- #
# 3. Fonts
# --------------------------------------------------------------------------- #
def test_font_resolution_prefers_b_nazanin_then_tahoma():
    primary = resolve_docx_font(["B Nazanin", "Tahoma"])
    assert primary.chosen == "B Nazanin"
    assert primary.inspected is True

    fallback = resolve_docx_font(["Tahoma", "Arial"])
    assert fallback.chosen == "Tahoma"
    assert "نصب نیست" in fallback.note

    missing = resolve_docx_font(["Arial"])
    assert missing.chosen == "Tahoma"
    assert "هیچ‌یک" in missing.note

    unknown = resolve_docx_font(None)
    assert unknown.chosen == "B Nazanin"
    assert unknown.inspected is False
    assert "Word" in unknown.note


def test_writer_reports_the_font_it_actually_chose(settings, make_workbook, tmp_path):
    content = _content(settings, _source(make_workbook))
    result = DocxReportWriter(available_fonts=["Tahoma"]).build(
        content, tmp_path / "font.docx"
    )
    assert result.font["chosen"] == "Tahoma"
    document = Document(str(tmp_path / "font.docx"))
    normal = next(style for style in document.styles if style.name == "Normal")
    assert normal.font.name == "Tahoma"


# --------------------------------------------------------------------------- #
# 4. Structural template rewrite
# --------------------------------------------------------------------------- #
def test_template_plan_detects_stale_year_occasion_and_identity(
    settings, make_workbook, tmp_path
):
    content = _content(settings, _source(make_workbook))
    template = inspect_docx_template(_template(tmp_path / "old.docx"))
    plan = analyze_template_history(template, content)

    assert "1402" in plan.stale_years
    assert plan.removed_occasions is True
    assert plan.remove_indices
    assert any("علی رضایی" in line for line in plan.preserved_identity_lines)
    assert any("حدس زده نشد" in warning for warning in plan.warnings)


def test_template_build_removes_stale_text_and_keeps_identity(
    settings, make_workbook, tmp_path
):
    content = _content(settings, _source(make_workbook))
    template = _template(tmp_path / "old.docx")
    output = tmp_path / "rewritten.docx"
    result = DocxReportWriter().build(content, output, template_path=template)

    text = _all_docx_text(Document(str(output)))
    assert "در سال گذشته" not in text
    assert "هفته نیروی انتظامی 1402" not in text
    assert "علی رضایی" in text
    assert "خلاصه اجرایی" in text
    assert result.removed_historical_paragraphs
    assert result.template_rewrite is not None
    assert "1402" in result.template_rewrite["stale_years"]


def test_template_rewrite_keeps_a_paragraph_that_matches_the_current_period(
    settings, make_workbook, tmp_path
):
    content = _content(settings, _source(make_workbook))
    current_year = content.generated_at.split("/")[0]
    document = Document()
    document.sections[0]._sectPr.append(OxmlElement("w:bidi"))
    document.add_paragraph(f"دوره جاری {current_year} با ۳ ردیف معتبر ثبت شده است.")
    document.add_paragraph("{{content}}")
    template = tmp_path / "current.docx"
    document.save(template)

    plan = analyze_template_history(inspect_docx_template(template), content)
    assert not plan.remove_indices


# --------------------------------------------------------------------------- #
# 5. Occasions
# --------------------------------------------------------------------------- #
def test_unsourced_occasion_is_omitted_and_sourced_occasion_is_kept(
    settings, make_workbook
):
    analysis = ExcelIntelligenceWorkflow(settings).analyze_only(_source(make_workbook))
    content = ReportContent.from_analysis(
        analysis,
        occasions=[
            ReportOccasion("OCC-1", "هفته نیروی انتظامی", "1404/01/10", ""),
            ReportOccasion(
                "OCC-2",
                "روز پلیس",
                "1404/01/13",
                "بخشنامه رسمی",
                "بخشنامه!A1",
            ),
        ],
    )
    assert [item.occasion_id for item in content.occasions] == ["OCC-2"]
    occasion_tables = [table for table in content.tables if table.title == "مناسبت‌ها"]
    assert occasion_tables
    assert "روز پلیس" in occasion_tables[0].rows[0]
    assert all("هفته نیروی انتظامی" not in row for row in occasion_tables[0].rows)


def test_template_occasion_body_is_removed_even_with_current_occasions(
    settings, make_workbook, tmp_path
):
    content = ReportContent.from_analysis(
        ExcelIntelligenceWorkflow(settings).analyze_only(_source(make_workbook)),
        occasions=[
            ReportOccasion(
                "OCC-1", "روز پلیس", "1404/01/13", "بخشنامه رسمی", "بخشنامه!A1"
            )
        ],
    )
    document = Document()
    document.add_heading("مناسبت‌ها", level=1)
    document.add_paragraph("روز پلیس 1404 در ستاد برگزار شد.")
    document.add_paragraph("{{content}}")
    template = tmp_path / "occasions.docx"
    document.save(template)

    plan = analyze_template_history(inspect_docx_template(template), content)
    assert plan.removed_occasions is True
    assert any(item.category == "historical_occasion" for item in plan.findings)
    assert 2 in plan.remove_indices
    assert 1 not in plan.remove_indices


# --------------------------------------------------------------------------- #
# 6. Analytical Excel workbook
# --------------------------------------------------------------------------- #
def test_analytical_excel_has_required_sheets_native_charts_and_rtl(
    settings, make_workbook, tmp_path
):
    content = _content(settings, _source(make_workbook))
    output = tmp_path / "analytical.xlsx"
    result = XlsxReportWriter().build(content, output)

    workbook = load_workbook(output)
    required = {
        "خلاصه مدیریتی",
        "ثبت منابع",
        "داده خام استخراج‌شده",
        "داده نرمال‌شده",
        "شاخص‌های آماری",
        "مقایسه چندمنبعی",
        "تحلیل دوره",
        "تحلیل روند",
        "نمودارها",
        "اعتبارسنجی و هشدارها",
        "ثبت شواهد",
    }
    assert required <= set(workbook.sheetnames)
    assert result.charts_written == len(content.charts)
    assert len(workbook["نمودارها"]._charts) == len(content.charts)
    for name in required:
        assert workbook[name].sheet_view.rightToLeft is True
    raw_values = [
        cell.value
        for row in workbook["داده خام استخراج‌شده"].iter_rows()
        for cell in row
    ]
    assert 1250000 in raw_values
    evidence_values = [
        str(cell.value)
        for row in workbook["ثبت شواهد"].iter_rows()
        for cell in row
        if cell.value is not None
    ]
    assert any("E-PROV" in value or "E-" in value for value in evidence_values)
    statistics_text = "\n".join(
        str(cell.value)
        for row in workbook["شاخص‌های آماری"].iter_rows()
        for cell in row
        if cell.value is not None
    )
    assert "شناسه شاهد: E-" in statistics_text


def test_analytical_workbook_keeps_source_formulas(settings, generic_workbook, tmp_path):
    content = _content(settings, generic_workbook)
    raw = next(dataset for dataset in content.datasets if dataset.kind == "raw")
    formula_column = raw.headers.index("فرمول")
    assert any(row[formula_column] for row in raw.rows)
    output = tmp_path / "formulas.xlsx"
    XlsxReportWriter().build(content, output)
    workbook = load_workbook(output)
    values = [cell.value for row in workbook["داده خام استخراج‌شده"].iter_rows() for cell in row]
    assert any(isinstance(value, str) and "SUM" in value for value in values)


def test_analytical_excel_uses_the_resolved_persian_font(settings, make_workbook, tmp_path):
    content = _content(settings, _source(make_workbook))
    output = tmp_path / "font.xlsx"
    result = XlsxReportWriter(available_fonts=["Tahoma"]).build(content, output)
    assert result.font["chosen"] == "Tahoma"
    workbook = load_workbook(output)
    assert workbook["خلاصه مدیریتی"]["A1"].font.name == "Tahoma"


def test_analytical_excel_rejects_a_word_suffix(settings, make_workbook, tmp_path):
    content = _content(settings, _source(make_workbook))
    with pytest.raises(ReportFormatError):
        XlsxReportWriter().build(content, tmp_path / "wrong.docx")


def test_analytical_excel_does_not_create_a_demo_chart_without_data(
    settings, make_workbook, tmp_path
):
    content = _content(settings, _source(make_workbook))
    content.charts = []
    output = tmp_path / "no-chart.xlsx"
    result = XlsxReportWriter().build(content, output)
    workbook = load_workbook(output)
    assert result.charts_written == 0
    assert len(workbook["نمودارها"]._charts) == 0
    assert result.warnings


# --------------------------------------------------------------------------- #
# 7. Word / Excel parity
# --------------------------------------------------------------------------- #
def test_word_and_excel_display_the_same_validated_values(
    settings, make_workbook, tmp_path
):
    content = _content(settings, _source(make_workbook))
    metric = next(
        item
        for key, item in content.values.items()
        if key.startswith("metric.") and item.value not in {"", "در دسترس نبود"}
    )
    docx_path = tmp_path / "parity.docx"
    xlsx_path = tmp_path / "parity.xlsx"
    DocxReportWriter().build(content, docx_path)
    XlsxReportWriter().build(content, xlsx_path)

    word_text = _all_docx_text(Document(str(docx_path)))
    assert metric.value in word_text

    workbook = load_workbook(xlsx_path)
    excel_values = {
        str(cell.value)
        for row in workbook["شاخص‌های آماری"].iter_rows()
        for cell in row
        if cell.value is not None
    }
    numeric = metric.value.replace(",", "")
    assert any(
        value.replace(",", "") == numeric or value == metric.value
        for value in excel_values
    )
    assert workbook["شاخص‌های آماری"]["A1"].value or workbook["شاخص‌های آماری"]["A2"].value


def test_report_content_carries_duplicate_control_evidence(settings, make_workbook):
    content = _content(settings, _source(make_workbook))
    tables = [table for table in content.tables if table.title == "کنترل تکرار و تجمیع"]
    assert tables
    table = tables[0]
    assert table.excel_sheet == "اعتبارسنجی و هشدارها"
    assert table.evidence_id.startswith("E-")
    assert any(row[0] == "نقش برگه" for row in table.rows)
    assert "هیچ ردیف یا برگه‌ای حذف نشده" in table.source_note


def test_report_table_gets_stable_ids_and_excel_sheet_mapping():
    table = ReportTable(
        "مقایسه چندمنبعی شاخص‌ها",
        ["شاخص", "مقدار"],
        [["الف", "۱"]],
    )
    assert table.table_id.startswith("TBL-")
    assert table.evidence_id == f"E-{table.table_id}"
    assert table.excel_sheet == "مقایسه چندمنبعی"


def test_content_validation_rejects_duplicate_chart_ids(settings, make_workbook):
    content = _content(settings, _source(make_workbook))
    content.charts = [content.charts[0], content.charts[0]]
    errors = content.validate()
    assert any("شناسه نمودار تکراری" in error for error in errors)


def test_cli_analytical_profile_writes_the_shared_content_workbook(
    project_root, make_workbook
):
    from local_office_ai.ui.cli import main

    source = _source(make_workbook)
    output = project_root / "analytical-cli.xlsx"
    code = main(
        [
            "--root",
            str(project_root),
            "--file",
            str(source),
            "--profile",
            "analytical",
            "--no-ai",
            "--yes",
            "--quiet",
            "--output",
            str(output),
        ]
    )
    assert code == 0
    assert output.exists()
    workbook = load_workbook(output)
    assert {"ثبت منابع", "ثبت شواهد", "نمودارها"} <= set(workbook.sheetnames)

def test_folder_analytical_profile_writes_multi_source_workbook(
    settings, make_workbook, tmp_path
):
    def book(name: str, year: str, amount: int) -> Path:
        return make_workbook(
            name,
            {
                "هزینه‌ها": [
                    [f"گزارش هزینه‌های اداری {year}"],
                    [],
                    ["ردیف", "شرح", "مبلغ", "تاریخ", "دسته"],
                    [1, "اجاره دفتر", amount, f"{year}/01/15", "اجاره"],
                    [2, "برق و آب", amount // 2, f"{year}/02/03", "انرژی"],
                ]
            },
        )

    first = book("phase05-a.xlsx", "1403", 1250000)
    second = book("phase05-b.xlsx", "1404", 1500000)
    output = tmp_path / "folder-analytical.xlsx"
    result = FolderWorkflow(settings).run(
        tmp_path,
        sources=[first, second],
        profile="analytical",
        output=output,
        use_ai=False,
    )
    assert result.output_path == str(output)
    assert result.report is not None and result.report.writer == "XlsxReportWriter"
    workbook = load_workbook(output)
    assert {
        "خلاصه مدیریتی",
        "ثبت منابع",
        "داده خام استخراج‌شده",
        "داده نرمال‌شده",
        "شاخص‌های آماری",
        "مقایسه چندمنبعی",
        "تحلیل دوره",
        "تحلیل روند",
        "نمودارها",
        "اعتبارسنجی و هشدارها",
        "ثبت شواهد",
    } <= set(workbook.sheetnames)
    source_text = "\n".join(
        str(cell.value)
        for row in workbook["ثبت منابع"].iter_rows()
        for cell in row
        if cell.value is not None
    )
    assert "phase05-a.xlsx" in source_text
    assert "phase05-b.xlsx" in source_text
    raw_text = "\n".join(
        str(cell.value)
        for row in workbook["داده خام استخراج‌شده"].iter_rows()
        for cell in row
        if cell.value is not None
    )
    assert "phase05-a.xlsx" in raw_text
    assert "phase05-b.xlsx" in raw_text


def test_cli_report_date_sets_the_generation_date(project_root, make_workbook):
    from local_office_ai.ui.cli import main

    source = _source(make_workbook)
    output = project_root / "dated-report.xlsx"
    code = main(
        [
            "--root",
            str(project_root),
            "--file",
            str(source),
            "--profile",
            "analytical",
            "--report-date",
            "1404/01/15",
            "--no-ai",
            "--yes",
            "--quiet",
            "--output",
            str(output),
        ]
    )
    assert code == 0
    workbook = load_workbook(output)
    summary = workbook["خلاصه مدیریتی"]
    generated = {
        str(summary.cell(row=row, column=2).value)
        for row in range(1, 8)
        if summary.cell(row=row, column=1).value == "تاریخ گزارش"
    }
    assert generated == {"1404/01/15"}


def test_cli_rejects_an_invalid_report_date(project_root, make_workbook):
    from local_office_ai.ui.cli import main

    source = _source(make_workbook)
    code = main(
        [
            "--root",
            str(project_root),
            "--file",
            str(source),
            "--report-date",
            "1404/13/40",
            "--no-ai",
            "--yes",
            "--quiet",
        ]
    )
    assert code == 2


def test_folder_word_report_has_the_required_professional_sections(
    settings, make_workbook, tmp_path
):
    def book(name: str, year: str, amount: int) -> Path:
        return make_workbook(
            name,
            {
                "هزینه‌ها": [
                    [f"گزارش هزینه‌های اداری {year}"],
                    [],
                    ["ردیف", "شرح", "مبلغ", "تاریخ", "دسته"],
                    [1, "اجاره دفتر", amount, f"{year}/01/15", "اجاره"],
                    [2, "برق و آب", amount // 2, f"{year}/02/03", "انرژی"],
                ]
            },
        )

    first = book("phase05-docx-a.xlsx", "1403", 1250000)
    second = book("phase05-docx-b.xlsx", "1404", 1500000)
    output = tmp_path / "folder-professional.docx"
    result = FolderWorkflow(settings).run(
        tmp_path,
        sources=[first, second],
        output=output,
        output_format="docx",
        use_ai=False,
    )
    assert result.output_path == str(output)
    text = _all_docx_text(Document(str(output)))
    for heading in (
        "هدف و دامنه تحلیل",
        "معرفی منابع",
        "خلاصه اجرایی",
        "تحلیل آماری",
        "تحلیل تطبیقی",
        "یافته‌ها",
        "پیشنهادها",
        "نتیجه‌گیری مدیریتی",
        "محدودیت‌های اطلاعات",
        "فهرست منابع",
    ):
        assert heading in text, heading
    assert "phase05-docx-a.xlsx" in text
    assert "phase05-docx-b.xlsx" in text
    assert "شناسه شاهد" in text
    assert "برگه متناظر در Excel" in text
