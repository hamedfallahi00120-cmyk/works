"""P1-03: compare one indicator across different periods in separate files.

Every workbook is a real openpyxl package created in the test.  The comparison
must be a difference with provenance, never a cross-file sum, and a missing or
conflicting period must never be guessed from a filename timestamp.
"""

from __future__ import annotations

import os
import time
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook

from local_office_ai.app.folder_workflow import FolderWorkflow
from local_office_ai.app.workflow import ExcelIntelligenceWorkflow
from local_office_ai.excel.duplicate_control import DuplicateControlAnalyzer
from local_office_ai.excel.indicator_periods import (
    build_indicator_periods,
    combine_indicator_periods,
)
from local_office_ai.excel.multi_source_engine import (
    KIND_CONSECUTIVE_PERIOD,
    KIND_SHARED_INDICATOR,
    KIND_TEMPORAL_COMPARISON,
    analyze_multi_source,
)
from local_office_ai.excel.period_alignment import (
    TEMPORAL_CONSECUTIVE,
    TEMPORAL_INCOMPARABLE,
    TEMPORAL_ORDERED,
    TEMPORAL_SAME_PERIOD,
    compare_temporal_periods,
    parse_period,
)
from local_office_ai.reporting.delivery import extract_delivered_comparisons


def _write(path: Path, sheet: str, rows: list[list]) -> Path:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = sheet
    for row_index, row in enumerate(rows, start=1):
        for column_index, value in enumerate(row, start=1):
            if value is not None:
                worksheet.cell(row_index, column_index, value)
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path


def _month_file(path: Path, sheet: str, title: str, first: int, second: int) -> Path:
    return _write(
        path,
        sheet,
        [
            [title],
            [],
            ["شاخص", "تعداد"],
            ["تعداد پرونده", first],
            ["تعداد پرونده مختومه", second],
        ],
    )


def _report(settings, paths: list[Path]):
    workflow = ExcelIntelligenceWorkflow(settings)
    analyses = [workflow.analyze_only(path) for path in paths]
    indicators = combine_indicator_periods(
        [
            build_indicator_periods(analysis, source=path.name)
            for analysis, path in zip(analyses, paths)
        ]
    )
    report = analyze_multi_source(
        [(path.name, analysis) for path, analysis in zip(paths, analyses)],
        settings=settings,
        indicator_periods=indicators,
    )
    return analyses, report


def _comparison(report, indicator: str, kinds: set[str] | None = None):
    return next(
        item
        for item in report.comparisons
        if item.indicator == indicator
        and (kinds is None or item.kind in kinds)
    )


def test_consecutive_jalali_months_produce_one_temporal_comparison(
    settings, tmp_path: Path
) -> None:
    mordad = _month_file(
        tmp_path / "mordad.xlsx", "مرداد", "گزارش عملکرد مرداد 1404", 120, 80
    )
    shahrivar = _month_file(
        tmp_path / "shahrivar.xlsx", "شهریور", "گزارش عملکرد شهریور 1404", 150, 95
    )
    analyses, report = _report(settings, [mordad, shahrivar])

    assert analyses[0].indicator_periods.periods == ["مرداد 1404"]
    assert analyses[1].indicator_periods.periods == ["شهریور 1404"]

    comparison = _comparison(
        report, "تعداد پرونده", {KIND_CONSECUTIVE_PERIOD}
    )
    assert comparison.source_a == "mordad.xlsx"
    assert comparison.source_b == "shahrivar.xlsx"
    assert comparison.period_a == "مرداد 1404"
    assert comparison.period_b == "شهریور 1404"
    assert comparison.value_a == Decimal("120")
    assert comparison.value_b == Decimal("150")
    assert comparison.difference == Decimal("30")
    assert comparison.percent == Decimal("25.00")
    assert comparison.address_a == "B4"
    assert comparison.address_b == "B4"
    assert comparison.sheet_a == "مرداد"
    assert comparison.sheet_b == "شهریور"
    assert comparison.comparable is True
    assert comparison.period_relation == TEMPORAL_CONSECUTIVE
    assert comparison.status == "compared"
    assert any("هم‌پوشانی ندارند" in reason for reason in comparison.reasons)
    # The result is a difference, never a cross-file sum.
    assert comparison.difference == comparison.value_b - comparison.value_a
    assert comparison.difference != comparison.value_a + comparison.value_b


def test_same_period_with_different_values_is_a_conflict_not_a_time_change(
    settings, tmp_path: Path
) -> None:
    first = _month_file(tmp_path / "first.xlsx", "مرداد", "گزارش مرداد 1404", 120, 80)
    second = _month_file(tmp_path / "second.xlsx", "مرداد", "گزارش مرداد 1404", 130, 90)
    _analyses, report = _report(settings, [first, second])

    assert not [
        item
        for item in report.comparisons
        if item.kind in {KIND_CONSECUTIVE_PERIOD, KIND_TEMPORAL_COMPARISON}
    ]
    shared = _comparison(report, "تعداد پرونده", {KIND_SHARED_INDICATOR})
    assert shared.status == "different_value"
    assert shared.value_a == Decimal("120") and shared.value_b == Decimal("130")

    conflict = next(
        item
        for item in report.conflicts
        if item.kind == "value_conflict" and "تعداد پرونده" in item.detail
    )
    assert conflict.sources == ["first.xlsx", "second.xlsx"]
    assert conflict.addresses == ["مرداد!B4", "مرداد!B4"]
    assert "مرداد 1404" in conflict.detail


def test_different_units_do_not_generate_a_numeric_comparison(
    settings, tmp_path: Path
) -> None:
    mordad = _write(
        tmp_path / "mordad.xlsx",
        "مرداد",
        [
            ["گزارش عملکرد مرداد 1404"],
            [],
            ["شاخص", "تعداد (نفر)"],
            ["تعداد پرونده", 120],
            ["تعداد پرونده مختومه", 80],
        ],
    )
    shahrivar = _write(
        tmp_path / "shahrivar.xlsx",
        "شهریور",
        [
            ["گزارش عملکرد شهریور 1404"],
            [],
            ["شاخص", "تعداد (مورد)"],
            ["تعداد پرونده", 150],
            ["تعداد پرونده مختومه", 95],
        ],
    )
    analyses, report = _report(settings, [mordad, shahrivar])

    units = {
        observation.indicator: observation.unit
        for analysis in analyses
        for observation in analysis.indicator_periods.observations
    }
    assert units["تعداد پرونده"] in {"نفر", "مورد"}
    assert not report.comparisons
    blocked = [item for item in report.conflicts if item.kind == "non_comparable"]
    assert blocked
    assert any("واحد" in item.detail for item in blocked)
    assert all(item.addresses for item in blocked)


def test_different_scopes_do_not_generate_a_numeric_comparison(
    settings, tmp_path: Path
) -> None:
    mordad = _write(
        tmp_path / "mordad.xlsx",
        "مرداد",
        [
            ["گزارش عملکرد مرداد 1404"],
            [],
            ["منطقه", "شاخص", "تعداد"],
            ["منطقه 1", "تعداد پرونده", 120],
            ["منطقه 1", "تعداد پرونده مختومه", 80],
        ],
    )
    shahrivar = _write(
        tmp_path / "shahrivar.xlsx",
        "شهریور",
        [
            ["گزارش عملکرد شهریور 1404"],
            [],
            ["منطقه", "شاخص", "تعداد"],
            ["منطقه 2", "تعداد پرونده", 150],
            ["منطقه 2", "تعداد پرونده مختومه", 95],
        ],
    )
    analyses, report = _report(settings, [mordad, shahrivar])

    scopes = {
        observation.scope
        for analysis in analyses
        for observation in analysis.indicator_periods.observations
    }
    assert any("منطقه 1" in scope for scope in scopes)
    assert any("منطقه 2" in scope for scope in scopes)
    assert not report.comparisons
    blocked = [item for item in report.conflicts if item.kind == "non_comparable"]
    assert blocked
    assert any("محدوده" in item.detail for item in blocked)
    assert all(item.addresses for item in blocked)


def test_period_is_not_inferred_from_file_modification_time(
    settings, tmp_path: Path
) -> None:
    mordad = _write(
        tmp_path / "mordad.xlsx",
        "مرداد",
        [
            ["گزارش عملکرد"],
            [],
            ["شاخص", "تعداد"],
            ["تعداد پرونده", 120],
            ["تعداد پرونده مختومه", 80],
        ],
    )
    shahrivar = _write(
        tmp_path / "shahrivar.xlsx",
        "شهریور",
        [
            ["گزارش عملکرد"],
            [],
            ["شاخص", "تعداد"],
            ["تعداد پرونده", 150],
            ["تعداد پرونده مختومه", 95],
        ],
    )
    old = time.time() - 200_000
    os.utime(mordad, (old, old))
    os.utime(shahrivar, (time.time(), time.time()))
    _analyses, report = _report(settings, [mordad, shahrivar])

    assert not report.comparisons


def test_non_consecutive_months_are_ordered_and_zero_baseline_has_no_percent(
    settings, tmp_path: Path
) -> None:
    mordad = _month_file(tmp_path / "mordad.xlsx", "مرداد", "گزارش مرداد 1404", 0, 10)
    mehr = _month_file(tmp_path / "mehr.xlsx", "مهر", "گزارش مهر 1404", 50, 20)
    _analyses, report = _report(settings, [mordad, mehr])

    comparison = _comparison(report, "تعداد پرونده", {KIND_TEMPORAL_COMPARISON})
    assert comparison.period_relation == TEMPORAL_ORDERED
    assert comparison.value_a == Decimal("0")
    assert comparison.value_b == Decimal("50")
    assert comparison.difference == Decimal("50")
    assert comparison.percent is None
    assert comparison.status == "zero_baseline"


def test_identical_sources_are_left_to_duplicate_control(
    settings, tmp_path: Path
) -> None:
    first = _month_file(tmp_path / "first.xlsx", "مرداد", "گزارش مرداد 1404", 120, 80)
    second = _month_file(tmp_path / "second.xlsx", "مرداد", "گزارش مرداد 1404", 120, 80)
    _analyses, report = _report(settings, [first, second])

    assert not [
        item
        for item in report.comparisons
        if item.kind in {KIND_CONSECUTIVE_PERIOD, KIND_TEMPORAL_COMPARISON}
    ]
    assert report.duplicates or any(
        item.kind == KIND_SHARED_INDICATOR and item.status == "same_value"
        for item in report.comparisons
    )


def test_temporal_comparability_refuses_same_overlapping_and_mixed_levels() -> None:
    mordad = parse_period("مرداد 1404")
    shahrivar = parse_period("شهریور 1404")
    mehr = parse_period("مهر 1404")
    year = parse_period("1404")
    assert mordad is not None and shahrivar is not None and mehr is not None and year is not None

    consecutive = compare_temporal_periods(mordad, shahrivar)
    assert consecutive.comparable is True
    assert consecutive.relation == TEMPORAL_CONSECUTIVE
    assert consecutive.gap_days == 0

    ordered = compare_temporal_periods(mordad, mehr)
    assert ordered.comparable is True
    assert ordered.relation == TEMPORAL_ORDERED
    assert ordered.gap_days is not None and ordered.gap_days > 0

    same = compare_temporal_periods(mordad, parse_period("1404/05"))
    assert same.comparable is False
    assert same.relation == TEMPORAL_SAME_PERIOD

    mixed_level = compare_temporal_periods(mordad, year)
    assert mixed_level.comparable is False
    assert mixed_level.relation == TEMPORAL_INCOMPARABLE

    overlapping = compare_temporal_periods(mordad, parse_period("مرداد و شهریور 1404"))
    assert overlapping.comparable is False
    assert overlapping.relation == TEMPORAL_INCOMPARABLE


def test_temporal_comparison_serializes_its_provenance(
    settings, tmp_path: Path
) -> None:
    mordad = _month_file(tmp_path / "mordad.xlsx", "مرداد", "گزارش مرداد 1404", 120, 80)
    shahrivar = _month_file(
        tmp_path / "shahrivar.xlsx", "شهریور", "گزارش شهریور 1404", 150, 95
    )
    _analyses, report = _report(settings, [mordad, shahrivar])
    payload = report.to_dict()
    item = next(
        row
        for row in payload["comparisons"]
        if row["indicator"] == "تعداد پرونده"
        and row["kind"] == KIND_CONSECUTIVE_PERIOD
    )
    assert item["period_a"] == "مرداد 1404"
    assert item["period_b"] == "شهریور 1404"
    assert item["value_a"] == "120" and item["value_b"] == "150"
    assert item["difference"] == "30" and item["percent"] == "25"
    assert item["address_a"] == "B4" and item["address_b"] == "B4"
    assert item["comparable"] is True
    assert item["period_relation"] == TEMPORAL_CONSECUTIVE
    assert item["reasons"]


def test_ambiguous_period_is_recorded_as_non_comparable(
    settings, tmp_path: Path
) -> None:
    mordad = _write(
        tmp_path / "mordad.xlsx",
        "مرداد",
        [
            ["گزارش عملکرد مرداد 1404"],
            [],
            ["شاخص", "تعداد"],
            ["تعداد پرونده", 120],
            ["تعداد پرونده مختومه", 80],
        ],
    )
    combined = _write(
        tmp_path / "combined.xlsx",
        "دوره",
        [
            ["گزارش عملکرد مرداد و شهریور 1404"],
            [],
            ["شاخص", "تعداد"],
            ["تعداد پرونده", 150],
            ["تعداد پرونده مختومه", 95],
        ],
    )
    analyses, report = _report(settings, [mordad, combined])

    periods = {
        observation.period
        for analysis in analyses
        for observation in analysis.indicator_periods.observations
    }
    assert "مرداد 1404" in periods
    assert "" in periods
    assert not report.comparisons
    blocked = [item for item in report.conflicts if item.kind == "non_comparable"]
    assert blocked
    assert any("مشخص نیست" in item.detail for item in blocked)


def test_month_and_year_periods_are_not_compared(
    settings, tmp_path: Path
) -> None:
    mordad = _write(
        tmp_path / "mordad.xlsx",
        "مرداد",
        [
            ["گزارش عملکرد مرداد 1404"],
            [],
            ["شاخص", "تعداد"],
            ["تعداد پرونده", 120],
            ["تعداد پرونده مختومه", 80],
        ],
    )
    yearly = _write(
        tmp_path / "yearly.xlsx",
        "دوره",
        [
            ["گزارش عملکرد 1403/01/01-1403/03/31"],
            [],
            ["شاخص", "تعداد"],
            ["تعداد پرونده", 150],
            ["تعداد پرونده مختومه", 95],
        ],
    )
    analyses, report = _report(settings, [mordad, yearly])

    periods = {
        observation.period
        for analysis in analyses
        for observation in analysis.indicator_periods.observations
    }
    assert "مرداد 1404" in periods
    assert "1403" in periods
    assert not report.comparisons
    blocked = [item for item in report.conflicts if item.kind == "non_comparable"]
    assert blocked
    assert any("سطح دوره" in item.detail for item in blocked)


def test_folder_report_delivers_the_cross_file_comparison(
    settings, tmp_path: Path
) -> None:
    mordad = _month_file(tmp_path / "mordad.xlsx", "مرداد", "گزارش مرداد 1404", 120, 80)
    shahrivar = _month_file(
        tmp_path / "shahrivar.xlsx", "شهریور", "گزارش شهریور 1404", 150, 95
    )
    output = tmp_path / "out" / "folder.xlsx"
    result = FolderWorkflow(settings).run(
        tmp_path,
        sources=[mordad, shahrivar],
        request="مقایسه مرداد و شهریور را نشان بده",
        use_ai=False,
        output=output,
    )
    assert result.multi_source is not None
    comparison = _comparison(
        result.multi_source, "تعداد پرونده", {KIND_CONSECUTIVE_PERIOD}
    )
    assert comparison.difference == Decimal("30")

    from openpyxl import load_workbook

    workbook = load_workbook(output, read_only=True)
    try:
        assert "هوشمندی چندمنبعی" in workbook.sheetnames
        sheet = workbook["هوشمندی چندمنبعی"]
        values = [cell for row in sheet.iter_rows(values_only=True) for cell in row]
        assert "مقایسه شاخص‌ها بین دوره‌ها و منابع" in values
        assert KIND_CONSECUTIVE_PERIOD in values
        assert "مرداد 1404" in values and "شهریور 1404" in values
        assert "رابطه دوره" in values
        assert "قابل مقایسه" in values and "دلیل مقایسه" in values
        assert "دوره‌های متوالی" in values
        assert "مرداد!B4" in values and "شهریور!B4" in values
        assert any("هم‌پوشانی ندارند" in str(value) for value in values)
    finally:
        workbook.close()

    delivered = extract_delivered_comparisons(output)
    delivered_item = next(item for item in delivered if item.metric == "تعداد پرونده")
    assert delivered_item.base_period == "مرداد 1404"
    assert delivered_item.compare_period == "شهریور 1404"
    assert delivered_item.base_value == Decimal("120")
    assert delivered_item.compare_value == Decimal("150")
    assert delivered_item.difference == Decimal("30")
    assert delivered_item.percent == Decimal("25")
    stages = {
        stage.stage.name: stage.status.value for stage in result.quality_gate.stages
    }
    assert stages["REQUEST_FULFILLMENT"] == "PASS"


def test_month_only_sheet_name_and_month_year_title_are_not_a_conflict(
    settings, tmp_path: Path
) -> None:
    path = _month_file(tmp_path / "mordad.xlsx", "مرداد", "گزارش مرداد 1404", 120, 80)
    analysis = ExcelIntelligenceWorkflow(settings).analyze_only(path)
    sheet = analysis.intelligence.sheet("مرداد")

    assert sheet.period_status == "detected"
    assert {"مرداد", "مرداد 1404"} <= set(sheet.periods)
    quality = {
        finding.code: finding.status.value for finding in analysis.quality.findings
    }
    assert quality["conflicting_periods"] == "PASS"


def test_same_period_spellings_share_one_identity(
    settings, tmp_path: Path
) -> None:
    first = _month_file(tmp_path / "first.xlsx", "مرداد", "گزارش مرداد 1404", 120, 80)
    second = _write(
        tmp_path / "second.xlsx",
        "مرداد",
        [
            ["گزارش 1404/05"],
            [],
            ["شاخص", "تعداد"],
            ["تعداد پرونده", 130],
            ["تعداد پرونده مختومه", 90],
        ],
    )
    _analyses, report = _report(settings, [first, second])

    assert not [
        item
        for item in report.comparisons
        if item.kind in {KIND_CONSECUTIVE_PERIOD, KIND_TEMPORAL_COMPARISON}
    ]
    shared = _comparison(report, "تعداد پرونده", {KIND_SHARED_INDICATOR})
    assert shared.status == "different_value"
    assert any(
        item.kind == "value_conflict" and "تعداد پرونده" in item.detail
        for item in report.conflicts
    )


def test_duplicate_control_keeps_identical_periods_out_of_temporal_comparison(
    settings, tmp_path: Path
) -> None:
    first = _month_file(tmp_path / "first.xlsx", "مرداد", "گزارش مرداد 1404", 120, 80)
    second = _month_file(tmp_path / "second.xlsx", "مرداد", "گزارش مرداد 1404", 120, 80)
    workflow = ExcelIntelligenceWorkflow(settings)
    analyses = [
        ("first.xlsx", workflow.analyze_only(first)),
        ("second.xlsx", workflow.analyze_only(second)),
    ]
    control = DuplicateControlAnalyzer(settings).analyze_sources(analyses)
    report = analyze_multi_source(analyses, settings=settings, duplicate_control=control)

    assert control.duplicate_groups
    assert report.duplicates
    assert not [
        item
        for item in report.comparisons
        if item.kind in {KIND_CONSECUTIVE_PERIOD, KIND_TEMPORAL_COMPARISON}
    ]
    assert all(not item.safe_to_aggregate for item in report.duplicates)


def test_identical_values_in_different_periods_are_a_temporal_comparison(
    settings, tmp_path: Path
) -> None:
    mordad = _month_file(tmp_path / "mordad.xlsx", "مرداد", "گزارش مرداد 1404", 120, 80)
    shahrivar = _month_file(
        tmp_path / "shahrivar.xlsx", "شهریور", "گزارش شهریور 1404", 120, 80
    )
    workflow = ExcelIntelligenceWorkflow(settings)
    analyses = [
        ("mordad.xlsx", workflow.analyze_only(mordad)),
        ("shahrivar.xlsx", workflow.analyze_only(shahrivar)),
    ]
    control = DuplicateControlAnalyzer(settings).analyze_sources(analyses)
    report = analyze_multi_source(analyses, settings=settings, duplicate_control=control)

    comparison = _comparison(
        report, "تعداد پرونده", {KIND_CONSECUTIVE_PERIOD}
    )
    assert comparison.difference == Decimal("0")
    assert comparison.percent == Decimal("0.00")
    assert comparison.status == "compared"
    assert all(not item.safe_to_aggregate for item in report.duplicates)


def test_folder_report_delivers_non_comparable_conflict(
    settings, tmp_path: Path
) -> None:
    mordad = _write(
        tmp_path / "mordad.xlsx",
        "مرداد",
        [
            ["گزارش عملکرد مرداد 1404"],
            [],
            ["شاخص", "تعداد (نفر)"],
            ["تعداد پرونده", 120],
            ["تعداد پرونده مختومه", 80],
        ],
    )
    shahrivar = _write(
        tmp_path / "shahrivar.xlsx",
        "شهریور",
        [
            ["گزارش عملکرد شهریور 1404"],
            [],
            ["شاخص", "تعداد (مورد)"],
            ["تعداد پرونده", 150],
            ["تعداد پرونده مختومه", 95],
        ],
    )
    output = tmp_path / "out" / "folder.xlsx"
    result = FolderWorkflow(settings).run(
        tmp_path,
        sources=[mordad, shahrivar],
        request="مقایسه مرداد و شهریور را نشان بده",
        use_ai=False,
        output=output,
    )
    assert result.multi_source is not None
    assert not result.multi_source.comparisons
    blocked = [
        item for item in result.multi_source.conflicts if item.kind == "non_comparable"
    ]
    assert blocked
    assert all("واحد" in item.detail for item in blocked)

    from openpyxl import load_workbook

    workbook = load_workbook(output, read_only=True)
    try:
        sheet = workbook["هوشمندی چندمنبعی"]
        values = [cell for row in sheet.iter_rows(values_only=True) for cell in row]
        assert "تعارض‌های منابع" in values
        assert "غیرقابل مقایسه" in values
        assert "آدرس سلول" in values
        assert "مقایسه شاخص‌ها بین دوره‌ها و منابع" not in values
        assert any("نفر" in str(value) and "مورد" in str(value) for value in values)
        assert any("مرداد!B4" in str(value) for value in values)
        assert any("شهریور!B4" in str(value) for value in values)
    finally:
        workbook.close()


def test_folder_docx_delivers_the_temporal_comparison(
    settings, tmp_path: Path
) -> None:
    mordad = _month_file(tmp_path / "mordad.xlsx", "مرداد", "گزارش مرداد 1404", 120, 80)
    shahrivar = _month_file(
        tmp_path / "shahrivar.xlsx", "شهریور", "گزارش شهریور 1404", 150, 95
    )
    output = tmp_path / "out" / "folder.docx"
    result = FolderWorkflow(settings).run(
        tmp_path,
        sources=[mordad, shahrivar],
        request="مقایسه مرداد و شهریور را نشان بده",
        use_ai=False,
        output=output,
    )

    assert Path(result.output_path).suffix == ".docx"
    assert result.report is not None and result.report.validation.valid is True
    delivered = extract_delivered_comparisons(output)
    item = next(row for row in delivered if row.metric == "تعداد پرونده")
    assert item.base_period == "مرداد 1404"
    assert item.compare_period == "شهریور 1404"
    assert item.base_value == Decimal("120")
    assert item.compare_value == Decimal("150")
    assert item.difference == Decimal("30")
    assert item.percent == Decimal("25.00")

    from docx import Document

    document = Document(output)
    table = next(
        table
        for table in document.tables
        if "دلیل مقایسه" in [cell.text for cell in table.rows[0].cells]
        and "سلول الف" in [cell.text for cell in table.rows[0].cells]
    )
    headers = [cell.text for cell in table.rows[0].cells]
    assert headers[9] == "رابطه دوره"
    assert headers[11] == "دلیل مقایسه"
    row = next(
        row for row in table.rows[1:] if "تعداد پرونده" in row.cells[0].text
    )
    assert row.cells[9].text == "دوره‌های متوالی"
    assert "هم‌پوشانی ندارند" in row.cells[11].text
    assert row.cells[12].text == "مرداد!B4"
    assert row.cells[13].text == "شهریور!B4"
