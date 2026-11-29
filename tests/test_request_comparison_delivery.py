"""P0-03: a computed comparison must reach the delivered report.

Every test reads a real workbook or a real DOCX package.  The gate tests use
the artifact itself, not only an internal object count.
"""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import pytest
from docx import Document
from openpyxl import Workbook, load_workbook

from local_office_ai.app.coordinator import Coordinator
from local_office_ai.app.workflow import ExcelIntelligenceWorkflow
from local_office_ai.quality import GateStage, GateStatus
from local_office_ai.quality.gate import QualityGate
from local_office_ai.quality.status import RunStatus, exit_code_for_run_status
from local_office_ai.reporting import (
    OutputFormat,
    ReportContent,
    ReportGenerator,
    ReportSpecification,
)
from local_office_ai.reporting.delivery import (
    extract_delivered_comparisons,
    covers_expected,
)

REQUEST = "مقایسه 1404 با 1403"
COMPARISON_HEADERS = [
    "شاخص",
    "دوره پایه",
    "مقدار پایه",
    "دوره مقایسه",
    "مقدار مقایسه",
    "اختلاف",
    "درصد تغییر",
    "جهت",
    "منبع پایه",
    "منبع مقایسه",
]


def _year_columns(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "شاخص‌ها"
    sheet.append(["گزارش شاخص‌ها"])
    sheet.append(["شاخص", 1403, 1404])
    for indicator, old, new in (
        ("شاخص الف", 1200, 1350),
        ("شاخص ب", 800, 700),
        ("شاخص ج", 500, 500),
        ("شاخص د", 200, 250),
    ):
        sheet.append([indicator, old, new])
    workbook.save(path)
    return path


def _zero_baseline(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "شاخص‌ها"
    sheet.append(["گزارش شاخص‌ها"])
    sheet.append(["شاخص", 1403, 1404])
    sheet.append(["بدون سابقه", 0, 50])
    sheet.append(["دارای سابقه", 100, 120])
    workbook.save(path)
    return path


def _comparison_rows(workbook) -> list[list]:
    rows: list[list] = []
    for sheet in workbook.worksheets:
        values = [list(row) for row in sheet.iter_rows(values_only=True)]
        for index, row in enumerate(values):
            if not {"شاخص", "دوره پایه", "مقدار پایه"} <= set(row):
                continue
            positions = {name: row.index(name) for name in COMPARISON_HEADERS}
            for data in values[index + 1 :]:
                metric = data[positions["شاخص"]] if len(data) > positions["شاخص"] else None
                if metric in (None, ""):
                    break
                rows.append(
                    [
                        data[position] if position < len(data) else None
                        for position in positions.values()
                    ]
                )
    return rows


def _docx_comparison_rows(path: Path) -> list[list[str]]:
    document = Document(str(path))
    rows: list[list[str]] = []
    for table in document.tables:
        values = [[cell.text for cell in row.cells] for row in table.rows]
        if not values or values[0] != COMPARISON_HEADERS:
            continue
        rows.extend(values[1:])
    return rows


def test_indicator_comparisons_become_structured_answers(settings, tmp_path):
    source = _year_columns(tmp_path / "year-columns.xlsx")
    analysis = ExcelIntelligenceWorkflow(settings).analyze_only(
        source, request=REQUEST
    )

    answers = [item for item in analysis.request_answers if item.kind == "comparison"]
    assert len(answers) == 4
    first = answers[0].comparison
    assert first.metric == "شاخص الف"
    assert (first.base_period, first.compare_period) == ("1403", "1404")
    assert first.base_value == Decimal("1200")
    assert first.compare_value == Decimal("1350")
    assert first.difference == Decimal("150")
    assert first.percent == Decimal("12.50")
    assert first.direction == "افزایش"
    assert "B3" in first.base_source and "C3" in first.compare_source
    assert "B3" in answers[0].source and "C3" in answers[0].source
    second = answers[1].comparison
    assert second.difference == Decimal("-100")
    assert second.percent == Decimal("-12.50")
    assert second.direction == "کاهش"


def test_clean_xlsx_delivers_all_four_comparisons(settings, tmp_path):
    settings.report_profile = "clean"
    source = _year_columns(tmp_path / "year-columns.xlsx")
    output = tmp_path / "report.xlsx"

    result = Coordinator(settings, console=False).run(
        source, use_ai=False, request=REQUEST, output=output
    )

    stage = result.quality_gate.stage(GateStage.REQUEST_FULFILLMENT)
    assert stage.status is GateStatus.PASS
    assert stage.evidence["expected_comparisons"] == 4
    assert stage.evidence["delivered_comparisons"] == 4

    workbook = load_workbook(output)
    rows = _comparison_rows(workbook)
    assert len(rows) == 4
    first = rows[0]
    assert first[0] == "شاخص الف"
    assert (first[1], first[3]) == ("1403", "1404")
    assert (first[2], first[4], first[5]) == (1200, 1350, 150)
    assert first[6] == 12.5
    assert first[7] == "افزایش"
    assert "B3" in first[8] and "C3" in first[9]
    workbook.close()


def test_audit_xlsx_delivers_comparison_table(settings, tmp_path):
    settings.report_profile = "audit"
    source = _year_columns(tmp_path / "year-columns.xlsx")
    output = tmp_path / "report-audit.xlsx"

    result = Coordinator(settings, console=False).run(
        source, use_ai=False, request=REQUEST, output=output
    )

    stage = result.quality_gate.stage(GateStage.REQUEST_FULFILLMENT)
    assert stage.status is GateStatus.PASS
    workbook = load_workbook(output)
    rows = _comparison_rows(workbook)
    assert len(rows) == 4
    assert rows[0][0] == "شاخص الف"
    assert rows[0][2] == 1200 and rows[0][4] == 1350
    workbook.close()


def test_docx_delivers_the_same_comparison_table(settings, tmp_path):
    settings.report_profile = "clean"
    source = _year_columns(tmp_path / "year-columns.xlsx")
    output = tmp_path / "report.docx"

    result = Coordinator(settings, console=False).run(
        source, use_ai=False, request=REQUEST, output=output
    )

    stage = result.quality_gate.stage(GateStage.REQUEST_FULFILLMENT)
    assert stage.status is GateStatus.PASS
    assert stage.evidence["delivered_comparisons"] == 4

    rows = _docx_comparison_rows(output)
    assert len(rows) == 4
    first = rows[0]
    assert first[0] == "شاخص الف"
    assert (first[2], first[4], first[5]) == ("1,200", "1,350", "+150")
    assert first[6] == "12.50%"
    assert "B3" in first[8] and "C3" in first[9]


def test_docx_template_delivers_comparison_table(settings, tmp_path):
    settings.report_profile = "clean"
    source = _year_columns(tmp_path / "year-columns.xlsx")
    template = tmp_path / "template.docx"
    document = Document()
    document.add_paragraph("گزارش سازمانی")
    document.add_paragraph("{{content}}")
    document.save(template)
    output = tmp_path / "report-template.docx"

    result = Coordinator(settings, console=False).run(
        source,
        use_ai=False,
        request=REQUEST,
        output=output,
        template=template,
    )

    stage = result.quality_gate.stage(GateStage.REQUEST_FULFILLMENT)
    assert stage.status is GateStatus.PASS
    rows = _docx_comparison_rows(output)
    assert len(rows) == 4
    assert rows[0][2] == "1,200" and rows[0][4] == "1,350"
    assert "B3" in rows[0][8] and "C3" in rows[0][9]


def test_analytical_xlsx_delivers_comparison_table(settings, tmp_path):
    settings.report_profile = "clean"
    source = _year_columns(tmp_path / "year-columns.xlsx")
    output = tmp_path / "report-analytical.xlsx"

    result = Coordinator(settings, console=False).run(
        source,
        use_ai=False,
        request=REQUEST,
        output=output,
        profile="analytical",
    )

    assert result.report is not None
    assert result.report.mode == "analytical"
    stage = result.quality_gate.stage(GateStage.REQUEST_FULFILLMENT)
    assert stage.status is GateStatus.PASS
    assert stage.evidence["delivered_comparisons"] == 4

    workbook = load_workbook(output)
    rows = _comparison_rows(workbook)
    assert len(rows) == 4
    assert rows[0][2] == 1200 and rows[0][4] == 1350
    assert rows[0][5] == "+150"
    assert rows[0][6] == "12.50%"
    assert "B3" in rows[0][8] and "C3" in rows[0][9]
    workbook.close()


def test_zero_baseline_percentage_stays_unavailable(settings, tmp_path):
    settings.report_profile = "clean"
    source = _zero_baseline(tmp_path / "zero-baseline.xlsx")
    analysis = ExcelIntelligenceWorkflow(settings).analyze_only(
        source, request=REQUEST
    )
    answers = {
        item.comparison.metric: item.comparison
        for item in analysis.request_answers
        if item.kind == "comparison"
    }
    assert answers["بدون سابقه"].percent is None
    assert answers["بدون سابقه"].difference == Decimal("50")
    assert answers["دارای سابقه"].percent == Decimal("20.00")

    output = tmp_path / "zero.xlsx"
    result = Coordinator(settings, console=False).run(
        source, use_ai=False, request=REQUEST, output=output
    )
    stage = result.quality_gate.stage(GateStage.REQUEST_FULFILLMENT)
    assert stage.status is GateStatus.PASS

    workbook = load_workbook(output)
    rows = _comparison_rows(workbook)
    zero = next(row for row in rows if row[0] == "بدون سابقه")
    assert zero[6] == "در دسترس نیست"
    workbook.close()


def test_removed_comparison_fails_fulfillment_and_partial_status(settings, tmp_path):
    settings.report_profile = "clean"
    source = _year_columns(tmp_path / "year-columns.xlsx")
    analysis = ExcelIntelligenceWorkflow(settings).analyze_only(
        source, request=REQUEST
    )
    content = ReportContent.from_analysis(analysis, request=REQUEST)
    assert any(table.table_id == "TBL-COMPARISON" for table in content.tables)
    content.tables = [
        table for table in content.tables if table.table_id != "TBL-COMPARISON"
    ]

    output = tmp_path / "missing-comparison.docx"
    specification = ReportSpecification(OutputFormat.DOCX, output, request=REQUEST)
    specification.validate()
    generation = ReportGenerator(settings).generate(
        specification, analysis=analysis, content=content
    )
    assert extract_delivered_comparisons(output) == []

    gate = QualityGate().evaluate(
        analysis,
        source_path=source,
        specification=specification,
        generation=generation,
        report_content=content,
        request=REQUEST,
    )
    stage = gate.stage(GateStage.REQUEST_FULFILLMENT)
    assert stage.status is GateStatus.FAIL
    assert stage.evidence["delivered_comparisons"] == 0
    assert any(
        check.code == "request-comparison-not-delivered" for check in stage.checks
    )
    status = RunStatus.PARTIALLY_COMPLETED
    assert gate.is_complete_success is False
    assert exit_code_for_run_status(status) == 3


@pytest.mark.parametrize(
    ("profile", "suffix"),
    [("clean", ".docx"), ("analytical", ".xlsx")],
)
def test_workflow_without_comparison_table_returns_partial(
    settings, tmp_path, monkeypatch, profile, suffix
):
    settings.report_profile = profile
    source = _year_columns(tmp_path / "year-columns.xlsx")
    output = tmp_path / f"missing-comparison-workflow{suffix}"
    original = ReportContent.from_analysis.__func__

    def without_comparison(cls, analysis, **kwargs):
        content = original(cls, analysis, **kwargs)
        content.tables = [
            table for table in content.tables if table.table_id != "TBL-COMPARISON"
        ]
        return content

    monkeypatch.setattr(
        ReportContent, "from_analysis", classmethod(without_comparison)
    )

    result = Coordinator(settings, console=False).run(
        source, use_ai=False, request=REQUEST, output=output
    )

    assert result.status == RunStatus.PARTIALLY_COMPLETED.value
    assert exit_code_for_run_status(result.status) == 3
    assert result.report is not None
    assert output.is_file()
    assert result.quality_gate is not None
    stage = result.quality_gate.stage(GateStage.REQUEST_FULFILLMENT)
    assert stage.status is GateStatus.FAIL
    assert stage.evidence["delivered_comparisons"] == 0
    assert extract_delivered_comparisons(output) == []


def test_missing_requested_year_does_not_use_another_period(
    settings, tmp_path
):
    settings.report_profile = "clean"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "شاخص‌ها"
    sheet.append(["گزارش شاخص‌ها"])
    sheet.append(["شاخص", 1402, 1404])
    sheet.append(["شاخص الف", 1000, 1200])
    source = tmp_path / "wrong-years.xlsx"
    workbook.save(source)

    analysis = ExcelIntelligenceWorkflow(settings).analyze_only(
        source, request=REQUEST
    )
    assert [
        answer for answer in analysis.request_answers if answer.kind == "comparison"
    ] == []

    output = tmp_path / "wrong-years.xlsx.out.xlsx"
    result = Coordinator(settings, console=False).run(
        source, use_ai=False, request=REQUEST, output=output
    )
    stage = result.quality_gate.stage(GateStage.REQUEST_FULFILLMENT)
    assert stage.status is GateStatus.FAIL
    assert result.status == RunStatus.PARTIALLY_COMPLETED.value
    assert exit_code_for_run_status(result.status) == 3


def test_header_only_table_is_not_delivered_evidence(tmp_path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "مقایسه دوره‌ها"
    sheet.append(["شاخص", "جمع پایه", "جمع مقایسه", "اختلاف", "درصد تغییر"])
    sheet.append(["دوره", "جمع پایه", "جمع مقایسه", None, None])
    path = tmp_path / "header-only.xlsx"
    workbook.save(path)

    assert extract_delivered_comparisons(path) == []


def test_delivery_coverage_requires_the_same_values(settings, tmp_path):
    source = _year_columns(tmp_path / "year-columns.xlsx")
    analysis = ExcelIntelligenceWorkflow(settings).analyze_only(
        source, request=REQUEST
    )
    expected = [
        answer.comparison
        for answer in analysis.request_answers
        if answer.kind == "comparison"
    ]
    output = tmp_path / "report.docx"
    Coordinator(settings, console=False).run(
        source, use_ai=False, request=REQUEST, output=output
    )
    delivered = extract_delivered_comparisons(output)
    covered, missing = covers_expected(expected, delivered)
    assert covered is True and missing == []

    tampered = delivered[:3]
    covered, missing = covers_expected(expected, tampered)
    assert covered is False
    assert missing == ["شاخص د"]

    delivered[0].difference = Decimal("999")
    covered, missing = covers_expected(expected, delivered)
    assert covered is False
    assert missing == ["شاخص الف"]
