"""P1-01: canonical row-oriented indicator observations.

Every workbook is a real ``.xlsx`` package.  The tests cover the two layouts
(indicator rows with period columns, indicator rows with one measure column),
the accident/casualty separation, scope preservation, cross-source conflicts
and the refusal to promote an unproven entity table to an indicator model.
"""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook

from local_office_ai.ai.request_analyzer import RequestAnalyzer
from local_office_ai.app.workflow import ExcelIntelligenceWorkflow
from local_office_ai.excel.accident_semantics import (
    KIND_ACCIDENT_COUNT,
    KIND_DAMAGE_ACCIDENT,
    KIND_FATALITY,
    KIND_FATAL_ACCIDENT,
    KIND_INJURY_ACCIDENT,
    KIND_INJURY,
    build_accident_semantics,
)
from local_office_ai.excel.data_qa import answer_request
from local_office_ai.excel.indicator_observations import (
    AMBIGUITY_DUPLICATE_IDENTITY,
    AMBIGUITY_NONE,
)
from local_office_ai.excel.indicator_periods import (
    build_indicator_periods,
    combine_indicator_periods,
)
from local_office_ai.excel.multi_source_engine import analyze_multi_source


def _write(path: Path, sheets: dict[str, list[list]]) -> Path:
    workbook = Workbook()
    first = True
    for name, rows in sheets.items():
        sheet = workbook.active if first else workbook.create_sheet(name)
        if first:
            sheet.title = name
            first = False
        for row_index, row in enumerate(rows, start=1):
            for column_index, value in enumerate(row, start=1):
                if value is not None:
                    sheet.cell(row_index, column_index, value)
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path


def _analyze(settings, path: Path):
    return ExcelIntelligenceWorkflow(settings, progress=lambda message: None).analyze_only(path)


def _accidents_single_measure(path: Path) -> Path:
    return _write(
        path,
        {
            "تصادفات": [
                ["آمار تصادفات پنج ماهه 1404"],
                [],
                ["نوع شاخص", "تعداد"],
                ["کل تصادفات", 500],
                ["تصادفات فوتی", 20],
                ["فوتی", 25],
                ["تصادفات جرحی", 80],
                ["مجروح", 95],
                ["خسارتی", 40],
            ]
        },
    )


def _violations_single_measure(path: Path, *, scale: int = 1) -> Path:
    return _write(
        path,
        {
            "تخلفات": [
                ["آمار تخلفات سال 1404"],
                [],
                ["نوع تخلف", "تعداد"],
                ["سرعت غیرمجاز", 800 * scale],
                ["سبقت غیرمجاز", 300 * scale],
                ["عدم استفاده از کلاه کاسکت", 120 * scale],
                ["جمع کل تخلفات", 1220 * scale],
            ]
        },
    )


def _observation(report, label: str):
    return next(item for item in report.observations if item.row_label == label)


def test_single_measure_accident_observations_keep_identity_value_and_cell(
    settings, tmp_path: Path
) -> None:
    path = _accidents_single_measure(tmp_path / "accidents.xlsx")
    analysis = _analyze(settings, path)
    report = analysis.indicator_periods

    assert len(report.observations) == 6
    assert report.periods == ["1404"]

    fatal_accidents = _observation(report, "تصادفات فوتی")
    assert fatal_accidents.original_label == "تصادفات فوتی"
    assert fatal_accidents.indicator == "تصادفات فوتی"
    assert fatal_accidents.metric_key == "تصادفات فوتی"
    assert fatal_accidents.value == Decimal("20")
    assert fatal_accidents.period == "1404"
    assert fatal_accidents.unit == ""
    assert fatal_accidents.source == "accidents.xlsx"
    assert fatal_accidents.sheet == "تصادفات"
    assert fatal_accidents.address == "B5"
    assert fatal_accidents.confidence >= 0.5
    assert fatal_accidents.ambiguity == AMBIGUITY_NONE
    assert fatal_accidents.role == "data"
    assert fatal_accidents.comparison_eligible is True

    fatalities = _observation(report, "فوتی")
    assert fatalities.value == Decimal("25")
    assert fatalities.address == "B6"
    # The row-oriented single measure column is one period, so there is nothing
    # to compare; the observations themselves are still canonical.
    assert report.comparisons == []
    assert report.metric_names == [
        "کل تصادفات",
        "تصادفات فوتی",
        "فوتی",
        "تصادفات جرحی",
        "مجروح",
        "خسارتی",
    ]


def test_single_measure_accident_metrics_keep_counts_and_casualties_apart(
    settings, tmp_path: Path
) -> None:
    path = _accidents_single_measure(tmp_path / "accidents.xlsx")
    analysis = _analyze(settings, path)
    semantics = build_accident_semantics(analysis, source=path.name)

    by_label = {}
    for metric in semantics.metrics:
        by_label.setdefault(metric.label, []).append(metric)

    fatal_accidents = by_label["تصادفات فوتی"][0]
    fatalities = by_label["فوتی"][0]
    assert fatal_accidents.kind == KIND_FATAL_ACCIDENT
    assert fatalities.kind == KIND_FATALITY
    assert fatal_accidents.kind != fatalities.kind
    assert fatal_accidents.value == Decimal("20")
    assert fatalities.value == Decimal("25")
    assert fatal_accidents.address == "B5"
    assert fatalities.address == "B6"

    assert by_label["کل تصادفات"][0].kind == KIND_ACCIDENT_COUNT
    assert by_label["کل تصادفات"][0].value == Decimal("500")
    assert by_label["تصادفات جرحی"][0].kind == KIND_INJURY_ACCIDENT
    assert by_label["مجروح"][0].kind == KIND_INJURY
    assert by_label["خسارتی"][0].kind == KIND_DAMAGE_ACCIDENT

    # A bare severity label is recorded, but it is not a definite metric.
    assert fatalities.ambiguity != AMBIGUITY_NONE
    assert fatalities.is_definite is False
    assert "نیازمند تأیید" in fatalities.kind_label
    assert any(
        finding.code == "ambiguous_severity_label" and "فوتی" in finding.message
        for finding in semantics.findings
    )
    assert KIND_FATALITY not in semantics.confirmed_kinds
    assert KIND_FATAL_ACCIDENT in semantics.confirmed_kinds

    # No metric is the sum of unrelated indicators.
    assert all(
        metric.value != Decimal("500") for metric in semantics.metrics if metric.label != "کل تصادفات"
    )


def test_row_oriented_violation_workbook_feeds_indicator_answers_and_profile(
    settings, tmp_path: Path
) -> None:
    path = _violations_single_measure(tmp_path / "violations.xlsx")
    analysis = _analyze(settings, path)
    report = analysis.indicator_periods

    assert [item.value for item in report.observations] == [
        Decimal("800"),
        Decimal("300"),
        Decimal("120"),
        Decimal("1220"),
    ]
    assert [item.address for item in report.observations] == ["B4", "B5", "B6", "B7"]
    assert all(item.period == "1404" for item in report.observations)
    assert all(item.scope == "" for item in report.observations)
    # The last totals row is kept as a declared total, not as a component.
    total = _observation(report, "جمع کل تخلفات")
    assert total.role == "total"
    assert total.comparison_eligible is True
    assert total.value == Decimal("1220")

    intent = RequestAnalyzer().parse(
        "شاخص‌ها را نشان بده", available_metrics=report.metric_names
    )
    answers = answer_request(intent, analysis, analysis.integration)
    indicator_answers = [item for item in answers if item.kind == "indicator"]
    assert indicator_answers
    assert "سرعت غیرمجاز" in indicator_answers[0].text
    assert "B4" in indicator_answers[0].text
    assert indicator_answers[0].verified is True

    multi = analyze_multi_source(
        [("violations.xlsx", analysis)],
        settings=settings,
        indicator_periods=report,
    )
    profile = multi.sources[0]
    assert "سرعت غیرمجاز" in profile.metrics
    assert profile.periods == ["1404"]
    assert profile.indicator_observations == 4


def test_cross_source_conflict_uses_the_row_oriented_observation(
    settings, tmp_path: Path
) -> None:
    first = _violations_single_measure(tmp_path / "first.xlsx", scale=1)
    second = _violations_single_measure(tmp_path / "second.xlsx", scale=2)
    analysis_a = _analyze(settings, first)
    analysis_b = _analyze(settings, second)
    # No explicit indicator report: the engine must combine the row-oriented
    # evidence each analysis already carries (D-19).
    report = analyze_multi_source(
        [("first.xlsx", analysis_a), ("second.xlsx", analysis_b)],
        settings=settings,
    )

    conflict = next(
        item
        for item in report.conflicts
        if item.kind == "value_conflict" and "سرعت غیرمجاز" in item.detail
    )
    assert conflict.sources == ["first.xlsx", "second.xlsx"]
    assert conflict.addresses == ["تخلفات!B4", "تخلفات!B4"]
    assert conflict.values["value_a"] == Decimal("800")
    assert conflict.values["value_b"] == Decimal("1600")

    shared = [
        item
        for item in report.comparisons
        if item.kind == "shared_indicator" and item.indicator == "سرعت غیرمجاز"
    ]
    assert shared
    assert all(item.address_a == "B4" and item.address_b == "B4" for item in shared)
    assert all(item.value_a != Decimal("1220") for item in shared)
    # The comparison is a difference, never a cross-source sum.
    assert all(item.difference == item.value_b - item.value_a for item in shared)
    assert all(
        item.value_a != Decimal("2400") and item.value_b != Decimal("2400")
        for item in shared
    )


def test_scope_is_preserved_and_not_mixed_across_zones(settings, tmp_path: Path) -> None:
    def workbook(path: Path, factor: int) -> Path:
        return _write(
            path,
            {
                "تصادفات": [
                    ["آمار تصادفات 1404"],
                    [],
                    ["منطقه", "نوع شاخص", "تعداد"],
                    ["منطقه ۱", "تصادفات فوتی", 20 * factor],
                    ["منطقه ۲", "تصادفات فوتی", 10 * factor],
                ]
            },
        )

    first = workbook(tmp_path / "zone-a.xlsx", 1)
    second = workbook(tmp_path / "zone-b.xlsx", 2)
    analysis_a = _analyze(settings, first)
    analysis_b = _analyze(settings, second)

    report_a = analysis_a.indicator_periods
    assert {item.scope for item in report_a.observations} == {
        "منطقه: منطقه 1",
        "منطقه: منطقه 2",
    }
    zone_one = next(item for item in report_a.observations if item.scope == "منطقه: منطقه 1")
    assert zone_one.indicator == "تصادفات فوتی"
    assert zone_one.value == Decimal("20")
    assert zone_one.address == "C4"

    indicators = combine_indicator_periods(
        [
            build_indicator_periods(analysis_a, source="zone-a.xlsx"),
            build_indicator_periods(analysis_b, source="zone-b.xlsx"),
        ]
    )
    multi = analyze_multi_source(
        [("zone-a.xlsx", analysis_a), ("zone-b.xlsx", analysis_b)],
        settings=settings,
        indicator_periods=indicators,
    )
    shared = [
        item
        for item in multi.comparisons
        if item.kind == "shared_indicator" and item.indicator == "تصادفات فوتی"
    ]
    assert len(shared) == 2
    assert {item.scope for item in shared} == {
        "منطقه: منطقه 1",
        "منطقه: منطقه 2",
    }
    assert all(item.value_a != item.value_b for item in shared)
    # No comparison pairs zone 1 with zone 2.
    assert all(
        item.scope == "منطقه: منطقه 1" or item.scope == "منطقه: منطقه 2"
        for item in shared
    )


def test_generic_statistical_workbook_uses_its_own_labels(settings, tmp_path: Path) -> None:
    path = _write(
        tmp_path / "generic.xlsx",
        {
            "شاخص": [
                ["گزارش شاخص‌های عمومی"],
                [],
                ["شاخص", "مقدار"],
                ["شاخص الف", 10],
                ["شاخص ب", 20],
                ["شاخص ج", 30],
            ]
        },
    )
    analysis = _analyze(settings, path)
    report = analysis.indicator_periods

    assert report.metric_names == ["شاخص الف", "شاخص ب", "شاخص ج"]
    assert [item.value for item in report.observations] == [
        Decimal("10"),
        Decimal("20"),
        Decimal("30"),
    ]
    assert [item.address for item in report.observations] == ["B4", "B5", "B6"]
    assert all(item.period == "" for item in report.observations)
    # The generic model never invents accident meaning.
    assert analysis.accident_semantics.metrics == []
    assert analysis.accident_semantics.is_accident_source is False


def test_an_entity_table_is_not_promoted_to_indicators(settings, tmp_path: Path) -> None:
    path = _write(
        tmp_path / "branches.xlsx",
        {
            "پرونده‌ها": [
                ["گزارش پرونده‌ها"],
                [],
                ["شعبه", "تعداد پرونده"],
                ["الف", 10],
                ["ب", 20],
            ]
        },
    )
    analysis = _analyze(settings, path)
    report = analysis.indicator_periods

    assert report.observations == []
    assert report.metric_names == []


def test_duplicate_identity_is_ambiguous_and_not_published(settings, tmp_path: Path) -> None:
    path = _write(
        tmp_path / "duplicate.xlsx",
        {
            "شاخص": [
                ["گزارش شاخص‌ها"],
                [],
                ["شاخص", "تعداد"],
                ["شاخص الف", 10],
                ["شاخص الف", 20],
            ]
        },
    )
    analysis = _analyze(settings, path)
    report = analysis.indicator_periods

    assert len(report.observations) == 2
    assert all(
        item.ambiguity == AMBIGUITY_DUPLICATE_IDENTITY for item in report.observations
    )
    assert report.metric_names == []
    assert report.comparisons == []


def test_period_columns_still_produce_the_canonical_observations(
    settings, tmp_path: Path
) -> None:
    path = _write(
        tmp_path / "periods.xlsx",
        {
            "شاخص": [
                ["گزارش شاخص‌ها"],
                [],
                ["شاخص", 1404, 1405],
                ["تعداد پرونده", 100, 120],
                ["تعداد پرونده مختومه", 60, 70],
            ]
        },
    )
    analysis = _analyze(settings, path)
    report = analysis.indicator_periods

    assert report.periods == ["1404", "1405"]
    first = next(item for item in report.observations if item.row_label == "تعداد پرونده" and item.period == "1404")
    second = next(item for item in report.observations if item.row_label == "تعداد پرونده" and item.period == "1405")
    assert first.indicator == "تعداد پرونده"
    assert first.metric_key == "تعداد پرونده"
    assert first.value == Decimal("100")
    assert first.address == "B4"
    assert second.value == Decimal("120")
    assert second.address == "C4"
    assert first.scope == second.scope == ""
    assert first.confidence >= 0.5

    comparison = next(
        item for item in report.comparisons if item.indicator == "تعداد پرونده"
    )
    assert comparison.previous == Decimal("100")
    assert comparison.current == Decimal("120")
    assert comparison.difference == Decimal("20")
    assert comparison.previous_address == "B4"
    assert comparison.current_address == "C4"


def test_unit_and_scope_are_recorded_from_the_source(settings, tmp_path: Path) -> None:
    path = _write(
        tmp_path / "unit.xlsx",
        {
            "درآمد": [
                ["گزارش درآمد 1404"],
                [],
                ["منطقه", "شاخص", "مبلغ (ریال)"],
                ["منطقه ۱", "درآمد اختصاصی", 1000],
                ["منطقه ۲", "درآمد اختصاصی", 2000],
            ]
        },
    )
    analysis = _analyze(settings, path)
    report = analysis.indicator_periods

    assert len(report.observations) == 2
    first = report.observations[0]
    assert first.unit == "ریال"
    assert first.scope == "منطقه: منطقه 1"
    assert first.value == Decimal("1000")
    assert first.address == "C4"
    assert first.period == "1404"


def test_descriptive_column_is_not_treated_as_scope(settings, tmp_path: Path) -> None:
    path = _write(
        tmp_path / "description.xlsx",
        {
            "تخلفات": [
                ["آمار تخلفات سال 1404"],
                [],
                ["شاخص", "شرح", "تعداد"],
                ["سرعت غیرمجاز", "توضیح الف", 800],
                ["سبقت غیرمجاز", "توضیح ب", 300],
            ]
        },
    )
    analysis = _analyze(settings, path)
    report = analysis.indicator_periods

    speed = _observation(report, "سرعت غیرمجاز")
    assert speed.value == Decimal("800")
    assert speed.scope == ""
    assert speed.address == "C4"


def test_english_score_header_is_a_generic_measure(settings, tmp_path: Path) -> None:
    path = _write(
        tmp_path / "english.xlsx",
        {
            "Accidents": [
                ["Accident statistics 1404"],
                [],
                ["Indicator", "Score"],
                ["Total accidents", 500],
                ["Fatal accidents", 20],
                ["Fatalities", 25],
                ["Injury accidents", 80],
                ["Injured persons", 95],
                ["Property damage", 40],
            ]
        },
    )
    analysis = _analyze(settings, path)
    report = analysis.indicator_periods

    assert len(report.observations) == 6
    fatalities = _observation(report, "Fatalities")
    assert fatalities.value == Decimal("25")
    assert fatalities.address == "B6"
    assert fatalities.unit == "امتیاز"

    semantics = build_accident_semantics(analysis, source="english.xlsx")
    fatal_metric = next(item for item in semantics.metrics if item.label == "Fatalities")
    assert fatal_metric.kind == KIND_FATALITY
    assert fatal_metric.ambiguity == AMBIGUITY_NONE
    injured_metric = next(
        item for item in semantics.metrics if item.label == "Injured persons"
    )
    assert injured_metric.kind == KIND_INJURY
