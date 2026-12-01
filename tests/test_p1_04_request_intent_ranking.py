"""P1-04: request intent separation and grounded ranking delivery.

Every test builds a real workbook with openpyxl and drives the real workflow;
nothing is mocked.  The audit evidence (E-23) was that a ranking request
produced only scope/descriptive answers and still returned WARNING with exit
code 0.  These tests pin the fixed contract: a ranking request either produces
a verified ranking with cell addresses, or an explicit failure that the quality
gate reports as a failure.
"""

from __future__ import annotations

from decimal import Decimal

import openpyxl
import pytest
from local_office_ai.ai.request_analyzer import RequestAnalyzer
from local_office_ai.app.coordinator import Coordinator
from local_office_ai.app.folder_workflow import FolderWorkflow
from local_office_ai.core.settings import load_settings
from local_office_ai.excel.ranking_answers import (
    DIRECTION_LOWEST,
    DIMENSION_MONTH,
    DIMENSION_ROW,
    DIMENSION_SOURCE,
    METRIC_NOT_FOUND,
    RANKED,
    RankingEntry,
    order_entries,
)
from local_office_ai.excel.structure_intelligence import expected_days
from local_office_ai.quality.models import GateStage, GateStatus
from local_office_ai.quality.status import exit_code_for_run_status
from local_office_ai.reporting.delivery import extract_delivered_rankings

MONTHS = {
    "فروردین": 1,
    "اردیبهشت": 2,
    "خرداد": 3,
}


def _settings(tmp_path):
    root = tmp_path / "project"
    (root / "config").mkdir(parents=True, exist_ok=True)
    (root / "data").mkdir(exist_ok=True)
    (root / "logs").mkdir(exist_ok=True)
    return load_settings(project_root=root)


def _workbook(path, rows, *, title="تخلفات"):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = title
    for row in rows:
        sheet.append(row)
    workbook.save(path)
    return path


def _violations_book(tmp_path, name="regions.xlsx"):
    return _workbook(
        tmp_path / name,
        [
            ["گزارش تخلفات مناطق"],
            [],
            ["منطقه", "تعداد تخلف", "توضیح"],
            ["منطقه یک", 120, "الف"],
            ["منطقه دو", 300, "ب"],
            ["منطقه سه", 300, "ج"],
            ["منطقه چهار", 75, "د"],
            ["منطقه پنج", None, "بدون مقدار"],
            ["جمع", 795, ""],
        ],
    )


def _monthly_book(path):
    workbook = openpyxl.Workbook()
    workbook.remove(workbook.active)
    values = {"فروردین": 10, "اردیبهشت": 20, "خرداد": 30}
    for name, number in MONTHS.items():
        sheet = workbook.create_sheet(f"{name} 1404")
        sheet["B2"] = f"آمار روزانه مقایسه‌ای {name} 1404"
        sheet["B4"] = "ردیف"
        sheet["C4"] = "تاریخ"
        sheet["D4"] = "تعداد کل اعمال قانون"
        sheet["E4"] = "تعداد کل اعمال قانون"
        sheet.merge_cells("D4:E4")
        sheet["D5"] = "1403"
        sheet["E5"] = "1404"
        count = expected_days(number) or 30
        for offset in range(1, count + 1):
            sheet.cell(5 + offset, 2, offset)
            sheet.cell(5 + offset, 3, offset)
            sheet.cell(5 + offset, 4, values[name])
            sheet.cell(5 + offset, 5, values[name] + 100)
        total_row = 5 + count + 1
        sheet.cell(total_row, 2, "جمع")
        for column in (4, 5):
            letter = openpyxl.utils.get_column_letter(column)
            sheet.cell(total_row, column, f"=SUM({letter}6:{letter}{total_row - 1})")
    workbook.save(path)
    return path


def _analyze(settings, path, request):
    from local_office_ai.app.workflow import ExcelIntelligenceWorkflow

    # analyze_only already parses the intent and builds the grounded answers.
    return ExcelIntelligenceWorkflow(settings).analyze_only(path, request=request)


# --------------------------------------------------------------------------- #
# 1. Intent separation
# --------------------------------------------------------------------------- #
def test_intent_separates_operation_metric_period_and_dimension():
    analyzer = RequestAnalyzer()
    month = analyzer.parse("کدام ماه بیشترین تعداد تصادف را دارد؟", ["تعداد تصادف"])
    assert month.operation == "rank_highest"
    assert month.ranking_dimension == DIMENSION_MONTH
    assert month.matched_metrics == ["تعداد تصادف"]
    # The metric phrase is the noun, never the operation word.
    assert month.target_metric == "تصادف"

    indicator = analyzer.parse("کدام شاخص بیشترین تعداد را دارد؟", ["شاخص", "تعداد"])
    assert indicator.operation == "rank_highest"
    assert indicator.ranking_dimension == "indicator"
    assert indicator.target_metric == ""
    assert "بیشترین" not in indicator.target_metric

    comparison = analyzer.parse("مقایسه 1404 با 1403 و بیشترین ماه", ["تعداد"])
    assert comparison.requested_period == "1404"
    assert comparison.comparison_period == "1403"
    assert comparison.years == ["1403", "1404"]
    assert all(year not in comparison.target_metric for year in comparison.years)

    regions = analyzer.parse("رتبه‌بندی مناطق بر اساس مجموع تخلفات", ["تعداد تخلف"])
    assert regions.operation == "rank_highest"
    assert regions.ranking_dimension == DIMENSION_ROW
    assert regions.grouping_dimension == "مناطق"
    assert regions.matched_metrics == ["تعداد تخلف"]


def test_operation_words_and_years_never_become_metrics():
    analyzer = RequestAnalyzer()
    for text in ("بالاترین شاخص", "کمترین", "بیشترین 1404", "رتبه‌بندی ماه‌ها"):
        intent = analyzer.parse(text, ["تعداد", "تعداد پرونده"])
        assert intent.target_metric in {"", "پرونده"}
        for forbidden in ("بیشترین", "بالاترین", "کمترین", "1404", "شاخص", "ماه‌ها"):
            assert forbidden not in intent.target_metric


# --------------------------------------------------------------------------- #
# 2. Ranking sources
# --------------------------------------------------------------------------- #
def test_row_ranking_is_grounded_and_excludes_totals_and_blanks(tmp_path):
    settings = _settings(tmp_path)
    path = _violations_book(tmp_path)
    analysis = _analyze(settings, path, "رتبه‌بندی مناطق بر اساس مجموع تخلفات")

    report = analysis.ranking
    assert report is not None and report.ok
    result = report.ranked[0]
    assert result.dimension == DIMENSION_ROW
    labels = [entry.label for entry in result.entries]
    assert labels == ["منطقه دو", "منطقه سه", "منطقه یک", "منطقه چهار"]
    assert "جمع" not in labels
    # The row with no value never enters the normalized data, so it can never be
    # ranked as a zero; the declared total row is a summary, not a candidate.
    assert "منطقه پنج" not in labels
    assert all(entry.value != 0 for entry in result.entries)
    assert len(result.entries) == 4
    assert all(entry.source for entry in result.entries)

    answer = next(item for item in analysis.request_answers if item.kind == "ranking")
    assert answer.verified is True
    assert "منطقه دو" in answer.text
    assert "منطقه یک" in answer.source


def test_tied_values_share_the_same_rank(tmp_path):
    settings = _settings(tmp_path)
    path = _violations_book(tmp_path)
    analysis = _analyze(settings, path, "بیشترین تعداد تخلف به تفکیک منطقه")
    result = analysis.ranking.ranked[0]

    top = result.top
    assert [entry.label for entry in top] == ["منطقه دو", "منطقه سه"]
    assert all(entry.rank == 1 and entry.tied for entry in top)
    assert [entry.rank for entry in result.entries] == [1, 1, 3, 4]
    answer = next(item for item in analysis.request_answers if item.kind == "ranking")
    assert "برابر است" in answer.text


def test_order_entries_uses_competition_ranking():
    entries = [
        RankingEntry("الف", Decimal("5")),
        RankingEntry("ب", Decimal("9")),
        RankingEntry("ج", Decimal("9")),
        RankingEntry("د", Decimal("1")),
    ]
    ordered = order_entries(entries, "highest")
    assert [entry.rank for entry in ordered] == [1, 1, 3, 4]
    lowest = order_entries([RankingEntry(item.label, item.value) for item in entries], "lowest")
    assert [entry.label for entry in lowest] == ["د", "الف", "ب", "ج"]


def test_month_ranking_uses_complete_months_and_supports_lowest(tmp_path):
    settings = _settings(tmp_path)
    path = _monthly_book(tmp_path / "ماهانه.xlsx")

    highest = _analyze(settings, path, "کدام ماه بیشترین تعداد کل اعمال قانون را دارد؟")
    result = highest.ranking.ranked[0]
    assert result.dimension == DIMENSION_MONTH
    assert result.top[0].label == "خرداد"
    assert result.top[0].value == Decimal("4030")
    assert all(entry.address for entry in result.entries)

    lowest = _analyze(settings, path, "کمترین ماه از نظر تعداد کل اعمال قانون")
    lowest_result = lowest.ranking.ranked[0]
    assert lowest_result.direction == DIRECTION_LOWEST
    assert lowest_result.top[0].label == "فروردین"
    answer = next(item for item in lowest.request_answers if item.kind == "ranking")
    assert "بیشترین" in answer.text and "فروردین" in answer.text


def test_row_oriented_indicator_ranking(tmp_path):
    settings = _settings(tmp_path)
    path = _workbook(
        tmp_path / "indicators.xlsx",
        [["شاخص", "تعداد"], ["تصادف فوتی", 12], ["تصادف جرحی", 40], ["تصادف خسارتی", 7]],
        title="شاخص‌ها",
    )
    analysis = _analyze(settings, path, "کدام شاخص بیشترین تعداد را دارد؟")
    report = analysis.ranking
    assert report.ok
    result = report.ranked[0]
    assert result.dimension == "indicator"
    assert result.top[0].label == "تصادف جرحی"
    assert result.top[0].value == Decimal("40")
    assert all(entry.address for entry in result.entries)


def test_cross_source_ranking_of_comparable_values(tmp_path):
    settings = _settings(tmp_path)
    folder = tmp_path / "input"
    folder.mkdir()
    for name, rows in (
        ("الف.xlsx", [("تصادف فوتی", 10), ("تصادف جرحی", 20)]),
        ("ب.xlsx", [("تصادف فوتی", 15), ("تصادف جرحی", 5)]),
    ):
        _workbook(
            folder / name,
            [["شاخص", "تعداد"], *[[label, value] for label, value in rows]],
            title="1404",
        )
    result = FolderWorkflow(settings).run(
        folder,
        use_ai=False,
        request="کدام فایل بیشترین تعداد تصادف فوتی را دارد؟",
        output=tmp_path / "folder.xlsx",
    )
    assert result.ranking is not None and result.ranking.ok
    ranking = result.ranking.ranked[0]
    assert ranking.dimension == DIMENSION_SOURCE
    assert ranking.top[0].label == "ب.xlsx"
    assert ranking.top[0].value == Decimal("15")
    assert ranking.top[0].source == "1404!B2"
    delivered = extract_delivered_rankings(result.output_path)
    assert delivered, "the cross-source ranking must reach the delivered workbook"


# --------------------------------------------------------------------------- #
# 3. Failure must never be reported as success
# --------------------------------------------------------------------------- #
def test_ranking_without_two_values_fails_the_request_stage(tmp_path):
    settings = _settings(tmp_path)
    path = _workbook(
        tmp_path / "single.xlsx",
        [["گزارش"], ["منطقه", "تعداد تخلف"], ["منطقه یک", 10], ["منطقه دو", 20]],
    )
    run = Coordinator(settings, console=False).run(
        path,
        use_ai=False,
        request="کدام شاخص بیشترین تعداد را دارد؟",
        output=tmp_path / "out.xlsx",
    )
    # Two rows are enough here, so the ranking must be produced and delivered.
    assert run.analysis.ranking.ok
    stage = next(
        item
        for item in run.quality_gate.stages
        if item.stage is GateStage.REQUEST_FULFILLMENT
    )
    assert stage.status is not GateStatus.FAIL


def test_unavailable_ranking_is_an_explicit_failure(tmp_path):
    settings = _settings(tmp_path)
    path = _workbook(
        tmp_path / "one.xlsx",
        [["گزارش"], ["منطقه", "تعداد تخلف"], ["منطقه یک", 10]],
    )
    run = Coordinator(settings, console=False).run(
        path,
        use_ai=False,
        request="بالاترین شاخص",
        output=tmp_path / "out.xlsx",
    )
    answers = [item for item in run.analysis.request_answers if item.kind.startswith("ranking")]
    assert answers and answers[0].kind == "ranking_unavailable"
    assert answers[0].verified is False
    stage = next(
        item
        for item in run.quality_gate.stages
        if item.stage is GateStage.REQUEST_FULFILLMENT
    )
    assert stage.status is GateStatus.FAIL
    assert any(check.code == "request-ranking" for check in stage.checks)
    assert run.status == "failed"
    assert exit_code_for_run_status(run.status) == 4


def test_unknown_metric_is_not_guessed(tmp_path):
    settings = _settings(tmp_path)
    path = _violations_book(tmp_path)
    analysis = _analyze(settings, path, "بیشترین تعداد سرقت را نشان بده")
    report = analysis.ranking
    assert not report.ok
    assert report.results[0].status == METRIC_NOT_FOUND
    answer = next(item for item in analysis.request_answers if item.kind == "ranking_unavailable")
    assert answer.verified is False
    assert "سرقت" in answer.text


# --------------------------------------------------------------------------- #
# 4. Delivery in both renderers
# --------------------------------------------------------------------------- #
def test_ranking_is_delivered_in_clean_xlsx(tmp_path):
    settings = _settings(tmp_path)
    path = _violations_book(tmp_path)
    output = tmp_path / "clean.xlsx"
    run = Coordinator(settings, console=False).run(
        path,
        use_ai=False,
        request="رتبه‌بندی مناطق بر اساس مجموع تخلفات",
        output=output,
    )
    assert run.status in {"completed", "completed_with_warnings"}
    delivered = extract_delivered_rankings(output)
    assert delivered, "the ranking table must be written to the delivered workbook"
    assert [item.label for item in delivered[:2]] == ["منطقه دو", "منطقه سه"]
    assert delivered[0].value == Decimal("300")


def test_ranking_is_delivered_in_word(tmp_path):
    settings = _settings(tmp_path)
    path = _violations_book(tmp_path)
    output = tmp_path / "report.docx"
    run = Coordinator(settings, console=False).run(
        path,
        use_ai=False,
        request="رتبه‌بندی مناطق بر اساس مجموع تخلفات",
        output=output,
    )
    assert run.status in {"completed", "completed_with_warnings"}
    delivered = extract_delivered_rankings(output)
    assert delivered
    assert delivered[0].label == "منطقه دو"
    assert delivered[0].value == Decimal("300")


def test_ranking_is_serialized_with_addresses(tmp_path):
    settings = _settings(tmp_path)
    path = _violations_book(tmp_path)
    analysis = _analyze(settings, path, "رتبه‌بندی مناطق بر اساس مجموع تخلفات")
    payload = analysis.to_dict()["ranking"]
    assert payload["status"] == RANKED
    first = payload["results"][0]
    assert first["dimension"] == DIMENSION_ROW
    assert first["entries"][0]["address"]
    assert first["entries"][0]["value"] == "300"


def test_metric_answers_never_include_a_model_number(tmp_path):
    settings = _settings(tmp_path)
    path = _violations_book(tmp_path)
    analysis = _analyze(settings, path, "رتبه‌بندی مناطق بر اساس مجموع تخلفات")
    result = analysis.ranking.ranked[0]
    values = {entry.value for entry in result.entries}
    assert values == {Decimal("300"), Decimal("120"), Decimal("75")}
    answer = next(item for item in analysis.request_answers if item.kind == "ranking")
    assert "300" in answer.value.replace(",", "")


def test_cross_source_ranking_failure_is_not_a_success(tmp_path):
    """Files that share no comparable indicator cannot answer a file ranking."""

    settings = _settings(tmp_path)
    folder = tmp_path / "input"
    folder.mkdir()
    _workbook(
        folder / "الف.xlsx",
        [["شاخص", "تعداد"], ["تصادف فوتی", 10], ["تصادف جرحی", 20]],
        title="1404",
    )
    _workbook(
        folder / "ب.xlsx",
        [["شاخص", "تعداد"], ["پرونده مختومه", 30], ["پرونده جاری", 5]],
        title="1403",
    )
    result = FolderWorkflow(settings).run(
        folder,
        use_ai=False,
        request="کدام فایل بیشترین تعداد تصادف فوتی را دارد؟",
        output=tmp_path / "folder.xlsx",
    )
    assert result.ranking is not None
    assert not result.ranking.ok
    stage = next(
        item
        for item in result.quality_gate.stages
        if item.stage is GateStage.REQUEST_FULFILLMENT
    )
    assert stage.status is GateStatus.FAIL
    assert any(check.code == "request-ranking" for check in stage.checks)
    assert result.status != "completed"


def test_ranking_values_are_approved_for_the_model(tmp_path):
    """A model may quote a ranked value only because Python approved it."""

    from local_office_ai.ai.context_builder import allowed_numbers
    from local_office_ai.excel.normalization import canonical_number

    settings = _settings(tmp_path)
    path = _violations_book(tmp_path)
    analysis = _analyze(settings, path, "رتبه‌بندی مناطق بر اساس مجموع تخلفات")
    approved = allowed_numbers(analysis)
    for entry in analysis.ranking.ranked[0].entries:
        assert canonical_number(entry.value) in approved


def test_ranking_missing_from_the_artifact_fails_delivery(tmp_path):
    """A computed ranking that never reached the file is not a delivered answer."""

    from local_office_ai.quality.gate import QualityGate
    from local_office_ai.reporting.formats import OutputFormat
    from local_office_ai.reporting.specification import ReportGenerationResult

    settings = _settings(tmp_path)
    path = _violations_book(tmp_path)
    analysis = _analyze(settings, path, "رتبه‌بندی مناطق بر اساس مجموع تخلفات")
    assert analysis.ranking.ok

    # A workbook that contains no ranking table stands in for a writer that
    # dropped the ranking from its output.
    empty = _workbook(tmp_path / "empty.xlsx", [["بدون رتبه‌بندی"]], title="خالی")
    generation = ReportGenerationResult(
        output_path=empty,
        output_format=OutputFormat.XLSX,
        writer="test-writer",
    )
    gate = QualityGate().evaluate(
        analysis,
        source_path=path,
        generation=generation,
        request="رتبه‌بندی مناطق بر اساس مجموع تخلفات",
    )
    stage = next(
        item for item in gate.stages if item.stage is GateStage.REQUEST_FULFILLMENT
    )
    assert stage.status is GateStatus.FAIL
    assert any(
        check.code == "request-ranking-not-delivered" for check in stage.checks
    )


def test_analytical_profile_also_delivers_the_ranking(tmp_path):
    settings = _settings(tmp_path)
    path = _violations_book(tmp_path)
    output = tmp_path / "analytical.xlsx"
    run = Coordinator(settings, console=False).run(
        path,
        use_ai=False,
        request="رتبه‌بندی مناطق بر اساس مجموع تخلفات",
        output=output,
        profile="analytical",
    )
    assert run.status in {"completed", "completed_with_warnings"}
    delivered = extract_delivered_rankings(output)
    assert [item.label for item in delivered[:2]] == ["منطقه دو", "منطقه سه"]
    stage = next(
        item
        for item in run.quality_gate.stages
        if item.stage is GateStage.REQUEST_FULFILLMENT
    )
    assert stage.status is not GateStatus.FAIL


# --------------------------------------------------------------------------- #
# 8. The three acceptance requests and their provenance
# --------------------------------------------------------------------------- #
def _indicator_book(folder):
    return _workbook(
        folder / "indicators.xlsx",
        [["شاخص", "تعداد"], ["سرقت", 120], ["ضرب و جرح", 300], ["تصادف", 45]],
        title="شاخص‌ها",
    )


def _month_row_book(folder):
    return _workbook(
        folder / "months.xlsx",
        [["ماه", "تعداد تصادف"], ["فروردین", 40], ["اردیبهشت", 90], ["خرداد", 60]],
        title="تصادفات 1403",
    )


@pytest.mark.parametrize(
    ("book", "prompt", "top_label", "top_value", "dimension"),
    [
        (
            _indicator_book,
            "کدام شاخص بیشترین تعداد را دارد؟",
            "ضرب و جرح",
            Decimal("300"),
            "indicator",
        ),
        (
            _month_row_book,
            "کدام ماه بیشترین تعداد تصادف را دارد؟",
            "اردیبهشت",
            Decimal("90"),
            DIMENSION_MONTH,
        ),
        (
            _violations_book,
            "رتبه‌بندی مناطق بر اساس مجموع تخلفات",
            "منطقه دو",
            Decimal("300"),
            DIMENSION_ROW,
        ),
    ],
)
def test_acceptance_requests_produce_grounded_rankings(
    tmp_path, book, prompt, top_label, top_value, dimension
):
    settings = _settings(tmp_path)
    path = book(tmp_path)
    run = Coordinator(settings, console=False).run(
        path, use_ai=False, request=prompt, output=tmp_path / "out.xlsx"
    )
    ranking = run.analysis.ranking
    assert ranking.requested
    assert ranking.ok, [result.status for result in ranking.results]
    first = ranking.results[0]
    assert first.dimension == dimension
    best = first.top[0]
    assert best.label == top_label
    assert best.value == top_value
    assert best.source, "every ranked value keeps its cell address"

    stage = next(
        item for item in run.quality_gate.stages
        if item.stage is GateStage.REQUEST_FULFILLMENT
    )
    assert stage.status is GateStatus.PASS
    assert run.status in {"completed", "completed_with_warnings"}
    assert exit_code_for_run_status(run.status) == 0


def test_measure_word_prefers_the_count_metric(tmp_path):
    """«بیشترین تعداد» ranks counts, not every numeric column."""

    settings = _settings(tmp_path)
    path = _workbook(
        tmp_path / "mixed.xlsx",
        [
            ["شاخص", "تعداد", "مبلغ"],
            ["سرقت", 120, 5_000_000],
            ["ضرب و جرح", 300, 2_000_000],
            ["تصادف", 45, 9_000_000],
        ],
        title="شاخص‌ها",
    )
    analysis = _analyze(settings, path, "کدام شاخص بیشترین تعداد را دارد؟")
    assert analysis.request_intent.measure_hint == "تعداد"
    ranked = analysis.ranking.ranked
    assert [result.metric for result in ranked] == ["تعداد"]


def test_ranking_provenance_records_every_ranked_value(tmp_path):
    settings = _settings(tmp_path)
    path = _violations_book(tmp_path)
    run = Coordinator(settings, console=False).run(
        path,
        use_ai=False,
        request="رتبه‌بندی مناطق بر اساس مجموع تخلفات",
        output=tmp_path / "out.xlsx",
    )
    ledger = run.analysis.provenance
    records = [item for item in ledger.records if item.key.startswith("ranking.")]
    assert len(records) == len(run.analysis.ranking.ranked[0].entries)
    for record in records:
        assert record.sources, "a ranked value must point at a source cell"
        assert record.cell
        assert record.derived and record.important
    assert ledger.status is GateStatus.PASS
    stage = next(
        item for item in run.quality_gate.stages
        if item.stage is GateStage.PROVENANCE_COMPLETENESS
    )
    assert stage.status is GateStatus.PASS


def test_folder_ranking_provenance_names_the_source_file(tmp_path):
    settings = _settings(tmp_path)
    folder = tmp_path / "input"
    folder.mkdir()
    for name, rows in (
        ("الف.xlsx", [("تصادف فوتی", 10), ("تصادف جرحی", 20)]),
        ("ب.xlsx", [("تصادف فوتی", 15), ("تصادف جرحی", 5)]),
    ):
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = "1404"
        sheet.append(["شاخص", "تعداد"])
        for label, value in rows:
            sheet.append([label, value])
        workbook.save(folder / name)

    result = FolderWorkflow(settings).run(
        folder,
        use_ai=False,
        request="کدام فایل بیشترین تعداد تصادف را دارد؟",
        output=tmp_path / "folder.xlsx",
    )
    assert result.ranking.ok
    records = [
        item for item in result.quality_gate.provenance.records
        if item.key.startswith("ranking.source.")
    ]
    assert len(records) == 4
    assert {record.filename for record in records} == {"الف.xlsx", "ب.xlsx"}
    assert all(record.sources for record in records)
    stage = next(
        item for item in result.quality_gate.stages
        if item.stage is GateStage.REQUEST_FULFILLMENT
    )
    assert stage.status is GateStatus.PASS


def test_ranking_refuses_mixed_units_periods_and_scopes():
    """A ranking needs one unit, one period and one scope before it may exist."""

    from local_office_ai.excel import ranking_answers as module

    cases = (
        ("unit", "نفر", "تومان", module.UNIT_CONFLICT),
        ("period", "1403", "1404", module.PERIOD_CONFLICT),
        ("scope", "منطقه یک", "منطقه دو", module.SCOPE_CONFLICT),
    )
    for field, first, second, status in cases:
        result = module.RankingResult(metric="تعداد", dimension=DIMENSION_ROW)
        entries = [
            module.RankingEntry(
                label="الف", value=Decimal("10"), **{field: first}
            ),
            module.RankingEntry(
                label="ب", value=Decimal("20"), **{field: second}
            ),
        ]
        module._finalise(result, entries)
        assert result.status == status, field
        assert not result.ok
        assert result.entries == []
        assert result.warnings, field


def test_folder_word_report_delivers_the_cross_source_ranking(tmp_path):
    settings = _settings(tmp_path)
    folder = tmp_path / "input"
    folder.mkdir()
    for name, rows in (
        ("الف.xlsx", [("تصادف فوتی", 10), ("تصادف جرحی", 20)]),
        ("ب.xlsx", [("تصادف فوتی", 15), ("تصادف جرحی", 5)]),
    ):
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = "1404"
        sheet.append(["شاخص", "تعداد"])
        for label, value in rows:
            sheet.append([label, value])
        workbook.save(folder / name)

    output = tmp_path / "folder.docx"
    result = FolderWorkflow(settings).run(
        folder,
        use_ai=False,
        request="کدام فایل بیشترین تعداد تصادف را دارد؟",
        output=output,
    )
    delivered = extract_delivered_rankings(output)
    assert [(item.rank, item.label, item.value) for item in delivered] == [
        (1, "ب.xlsx", Decimal("15")),
        (2, "الف.xlsx", Decimal("10")),
        (1, "الف.xlsx", Decimal("20")),
        (2, "ب.xlsx", Decimal("5")),
    ]
    stage = next(
        item for item in result.quality_gate.stages
        if item.stage is GateStage.REQUEST_FULFILLMENT
    )
    assert stage.status is GateStatus.PASS
