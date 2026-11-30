"""P1-02: monthly periods stored as rows inside one worksheet.

Every workbook is a real ``.xlsx`` package.  The tests cover the acceptance
example (``ماه | تعداد`` with the year in the table title), the year evidence
sources, ambiguous years, duplicate month labels, months without a value,
months that are absent, serialization and the month-per-sheet layout that must
keep working unchanged.
"""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import openpyxl
from openpyxl import Workbook

from local_office_ai.app.workflow import ExcelIntelligenceWorkflow
from local_office_ai.excel.data_qa import answer_request
from local_office_ai.excel.month_rows import (
    AMBIGUITY_YEAR_CONFLICT,
    AMBIGUITY_YEAR_MISSING,
    STATUS_AMBIGUOUS,
    STATUS_RESOLVED,
)

METRIC = "تعداد"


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


def _analyze(settings, path: Path, *, request: str | None = None):
    return ExcelIntelligenceWorkflow(settings, progress=lambda message: None).analyze_only(
        path, request=request
    )


def _month_rows(path: Path) -> Path:
    """The acceptance example: four months in rows, the year in the title."""

    return _write(
        path,
        {
            "آمار": [
                ["آمار ماهانه پرونده‌ها 1404"],
                [],
                ["ماه", METRIC],
                ["فروردین", 100],
                ["اردیبهشت", 150],
                ["خرداد", 120],
                ["تیر", 130],
            ]
        },
    )


def _series(analysis, metric: str = METRIC):
    integration = analysis.integration
    assert integration is not None, "month rows must produce a monthly matrix"
    return next(item for item in integration.series if item.metric == metric)


# --------------------------------------------------------------------------- #
# Acceptance example
# --------------------------------------------------------------------------- #
def test_month_rows_become_monthly_periods(settings, tmp_path: Path) -> None:
    analysis = _analyze(settings, _month_rows(tmp_path / "ماهانه.xlsx"))
    integration = analysis.integration

    assert integration is not None
    assert integration.months == ["فروردین", "اردیبهشت", "خرداد", "تیر"]
    assert integration.granularity == "month"
    assert integration.periods == ["1404"]

    series = _series(analysis)
    cells = {cell.month: cell for cell in series.cells}
    assert list(cells) == ["فروردین", "اردیبهشت", "خرداد", "تیر"]
    assert cells["فروردین"].total == Decimal("100")
    assert cells["اردیبهشت"].total == Decimal("150")
    assert cells["خرداد"].total == Decimal("120")
    assert cells["تیر"].total == Decimal("130")
    # Every cell keeps its worksheet address and is re-read from the grid.
    assert [cells[month].total_address for month in cells] == ["B4", "B5", "B6", "B7"]
    assert all(cell.verification == "verified" for cell in cells.values())
    assert all(cell.granularity == "month" for cell in cells.values())
    assert series.total("1404") == Decimal("500")
    assert integration.month_row_sources == ["برگه «آمار» — سال 1404، 4 ماه"]


def test_highest_month_is_ordibehesht_with_150(settings, tmp_path: Path) -> None:
    analysis = _analyze(
        settings, _month_rows(tmp_path / "ماهانه.xlsx"), request="بیشترین ماه کدام است؟"
    )
    series = _series(analysis)
    best = series.best("1404")
    assert best is not None
    assert best.month == "اردیبهشت"
    assert best.total == Decimal("150")

    answers = answer_request(analysis.request_intent, analysis, analysis.integration)
    ranking = next(item for item in answers if item.kind == "ranking")
    assert "اردیبهشت" in ranking.text
    assert "150" in ranking.text
    assert ranking.value == "اردیبهشت: 150"
    scope = next(item for item in answers if item.kind == "scope")
    assert scope.value == "4 ماه"


# --------------------------------------------------------------------------- #
# Year evidence
# --------------------------------------------------------------------------- #
def test_year_comes_from_an_explicit_year_column(settings, tmp_path: Path) -> None:
    path = _write(
        tmp_path / "year_column.xlsx",
        {
            "آمار": [
                ["آمار پرونده‌ها"],
                [],
                ["ماه", "سال", METRIC],
                ["فروردین", 1404, 100],
                ["اردیبهشت", 1404, 150],
                ["خرداد", 1404, 120],
            ]
        },
    )
    analysis = _analyze(settings, path)
    series = _series(analysis)
    assert series.periods() == ["1404"]
    assert analysis.integration.granularity == "month"
    record = analysis.intelligence.sheets[0].month_rows[0]
    assert record["status"] == STATUS_RESOLVED
    assert record["year_source"].startswith("ستون")


def test_year_comes_from_the_sheet_name(settings, tmp_path: Path) -> None:
    path = _write(
        tmp_path / "sheet_name.xlsx",
        {
            "آمار 1404": [
                ["آمار ماهانه"],
                [],
                ["ماه", METRIC],
                ["فروردین", 100],
                ["اردیبهشت", 150],
                ["خرداد", 120],
            ]
        },
    )
    analysis = _analyze(settings, path)
    series = _series(analysis)
    assert series.periods() == ["1404"]


def test_year_comes_from_the_file_name(settings, tmp_path: Path) -> None:
    path = _write(
        tmp_path / "گزارش 1404.xlsx",
        {
            "آمار": [
                ["آمار ماهانه"],
                [],
                ["ماه", METRIC],
                ["فروردین", 100],
                ["اردیبهشت", 150],
                ["خرداد", 120],
            ]
        },
    )
    analysis = _analyze(settings, path)
    series = _series(analysis)
    assert series.periods() == ["1404"]
    record = analysis.intelligence.sheets[0].month_rows[0]
    assert record["year_source"] == "نام فایل"
    assert record["confidence"] < 0.9


def test_month_label_with_its_own_year_needs_no_other_evidence(
    settings, tmp_path: Path
) -> None:
    path = _write(
        tmp_path / "labelled_year.xlsx",
        {
            "آمار": [
                ["آمار ماهانه"],
                [],
                ["ماه", METRIC],
                ["فروردین 1404", 100],
                ["اردیبهشت 1404", 150],
                ["خرداد 1404", 120],
            ]
        },
    )
    analysis = _analyze(settings, path)
    series = _series(analysis)
    assert series.periods() == ["1404"]
    assert analysis.intelligence.sheets[0].month_rows[0]["status"] == STATUS_RESOLVED


def test_year_column_with_two_years_keeps_two_periods(settings, tmp_path: Path) -> None:
    path = _write(
        tmp_path / "two_years.xlsx",
        {
            "آمار": [
                ["آمار پرونده‌ها"],
                [],
                ["ماه", "سال", METRIC],
                ["اسفند", 1403, 90],
                ["فروردین", 1404, 100],
                ["اردیبهشت", 1404, 150],
            ]
        },
    )
    analysis = _analyze(settings, path)
    integration = analysis.integration
    assert integration is not None
    assert integration.periods == ["1403", "1404"]
    assert integration.period_months("1403") == ["اسفند"]
    assert integration.period_months("1404") == ["فروردین", "اردیبهشت"]


# --------------------------------------------------------------------------- #
# Ambiguity: no guessed year
# --------------------------------------------------------------------------- #
def test_missing_year_is_an_explicit_warning(settings, tmp_path: Path) -> None:
    path = _write(
        tmp_path / "no_year.xlsx",
        {
            "آمار": [
                ["آمار ماهانه"],
                [],
                ["ماه", METRIC],
                ["فروردین", 100],
                ["اردیبهشت", 150],
                ["خرداد", 120],
            ]
        },
    )
    analysis = _analyze(settings, path, request="بیشترین ماه کدام است؟")
    sheet = analysis.intelligence.sheets[0]

    assert sheet.month_rows
    record = sheet.month_rows[0]
    assert record["status"] == STATUS_AMBIGUOUS
    assert record["ambiguity"] == AMBIGUITY_YEAR_MISSING
    assert record["months"] == []
    assert any("سال" in warning for warning in record["warnings"])
    assert any("سال" in warning for warning in sheet.warnings)

    # No month is invented: the matrix keeps the old single-period shape and the
    # answer says so instead of presenting an annual total as monthly data.
    assert analysis.integration is None or analysis.integration.months == []
    answers = answer_request(analysis.request_intent, analysis, analysis.integration)
    scope = next(item for item in answers if item.kind == "scope")
    assert scope.value == "دوره ماهانه شناسایی نشد"


def test_conflicting_years_are_not_resolved(settings, tmp_path: Path) -> None:
    path = _write(
        tmp_path / "conflict.xlsx",
        {
            "آمار 1403": [
                ["آمار ماهانه 1404"],
                [],
                ["ماه", METRIC],
                ["فروردین", 100],
                ["اردیبهشت", 150],
                ["خرداد", 120],
            ]
        },
    )
    analysis = _analyze(settings, path)
    sheet = analysis.intelligence.sheets[0]
    record = sheet.month_rows[0]
    assert record["status"] == STATUS_AMBIGUOUS
    assert record["ambiguity"] == AMBIGUITY_YEAR_CONFLICT
    assert any("1403" in warning and "1404" in warning for warning in record["warnings"])
    assert analysis.integration is None or analysis.integration.months == []


# --------------------------------------------------------------------------- #
# Missing and duplicate months
# --------------------------------------------------------------------------- #
def test_duplicate_month_label_is_reported_and_not_summed(
    settings, tmp_path: Path
) -> None:
    path = _write(
        tmp_path / "duplicate.xlsx",
        {
            "آمار": [
                ["آمار ماهانه 1404"],
                [],
                ["ماه", METRIC],
                ["فروردین", 100],
                ["فروردین", 999],
                ["اردیبهشت", 150],
                ["خرداد", 120],
            ]
        },
    )
    analysis = _analyze(settings, path)
    record = analysis.intelligence.sheets[0].month_rows[0]
    assert record["status"] == STATUS_RESOLVED
    assert len(record["duplicates"]) == 1
    duplicate = record["duplicates"][0]
    assert duplicate["month"] == "فروردین"
    assert duplicate["addresses"] == ["B4", "B5"]
    assert any("فروردین" in warning for warning in record["warnings"])

    series = _series(analysis)
    assert "فروردین" not in {cell.month for cell in series.cells}
    assert series.total("1404") == Decimal("270")  # 150 + 120, never 100 or 999


def test_missing_months_are_named_and_not_zero_filled(settings, tmp_path: Path) -> None:
    path = _write(
        tmp_path / "partial.xlsx",
        {
            "آمار": [
                ["آمار ماهانه 1404"],
                [],
                ["ماه", METRIC],
                ["فروردین", 100],
                ["اردیبهشت", 150],
                ["خرداد", 120],
            ]
        },
    )
    analysis = _analyze(settings, path)
    record = analysis.intelligence.sheets[0].month_rows[0]
    assert "تیر" in record["missing_months"]
    assert "اسفند" in record["missing_months"]
    assert "فروردین" not in record["missing_months"]

    series = _series(analysis)
    assert len(series.cells) == 3
    assert all(cell.total not in (None, Decimal("0")) for cell in series.cells)
    assert series.total("1404") == Decimal("370")


def test_month_without_a_value_stays_missing(settings, tmp_path: Path) -> None:
    path = _write(
        tmp_path / "blank_value.xlsx",
        {
            "آمار": [
                ["آمار ماهانه 1404"],
                [],
                ["ماه", METRIC],
                ["فروردین", 100],
                ["اردیبهشت", None],
                ["خرداد", 120],
            ]
        },
    )
    analysis = _analyze(settings, path)
    record = analysis.intelligence.sheets[0].month_rows[0]
    assert [item["month"] for item in record["months_without_value"]] == ["اردیبهشت"]

    series = _series(analysis)
    assert "اردیبهشت" not in {cell.month for cell in series.cells}
    assert analysis.integration.period_months("1404") == ["فروردین", "خرداد"]
    assert series.total("1404") == Decimal("220")


# --------------------------------------------------------------------------- #
# Guards and regressions
# --------------------------------------------------------------------------- #
def test_arbitrary_row_labels_are_not_converted_into_months(
    settings, tmp_path: Path
) -> None:
    path = _write(
        tmp_path / "labels.xlsx",
        {
            "آمار": [
                ["آمار کلانتری 1404"],
                [],
                ["شرح", METRIC],
                ["کلانتری ۱۲", 100],
                ["پرونده‌های فروردین", 150],
                ["جمع فروردین", 120],
                ["کل", 130],
            ]
        },
    )
    analysis = _analyze(settings, path)
    assert analysis.intelligence.sheets[0].month_rows == []
    assert analysis.integration is None or analysis.integration.months == []


def test_month_per_sheet_integration_is_unchanged(settings, tmp_path: Path) -> None:
    """The month-per-sheet layout keeps producing the monthly matrix it always did."""

    workbook = Workbook()
    workbook.remove(workbook.active)
    for name, year, value in (("فروردین", "1404", 10), ("اردیبهشت", "1404", 40)):
        sheet = workbook.create_sheet(f"{name} {year}")
        sheet["B2"] = f"آمار روزانه {name} {year}"
        sheet["B4"] = "ردیف"
        sheet["C4"] = "تاریخ"
        sheet["D4"] = METRIC
        sheet["E4"] = METRIC
        sheet.merge_cells("D4:E4")
        sheet["D5"] = str(int(year) - 1)
        sheet["E5"] = str(year)
        for offset in range(1, 32):
            sheet.cell(5 + offset, 2, offset)
            sheet.cell(5 + offset, 3, offset)
            sheet.cell(5 + offset, 4, value)
            sheet.cell(5 + offset, 5, value + 100)
    path = tmp_path / "per_sheet.xlsx"
    workbook.save(path)

    analysis = _analyze(settings, path)
    integration = analysis.integration
    assert integration is not None
    assert integration.granularity == "month"
    assert integration.months == ["فروردین", "اردیبهشت"]
    assert integration.period_months("1404") == ["فروردین", "اردیبهشت"]
    assert integration.month_row_sources == []
    series = _series(analysis)
    assert series.total("1404") == 31 * 110 + 31 * 140
    assert all(cell.granularity == "month" for cell in series.cells)


def test_month_rows_are_serialized_with_label_and_address(
    settings, tmp_path: Path
) -> None:
    analysis = _analyze(settings, _month_rows(tmp_path / "ماهانه.xlsx"))
    payload = analysis.intelligence.sheets[0].to_dict()
    record = payload["month_rows"][0]
    assert record["metric"] == METRIC
    assert record["year"] == "1404"
    assert record["status"] == STATUS_RESOLVED
    assert [(item["month"], item["address"]) for item in record["months"]] == [
        ("فروردین", "B4"),
        ("اردیبهشت", "B5"),
        ("خرداد", "B6"),
        ("تیر", "B7"),
    ]
    assert record["months"][1]["label"] == "اردیبهشت"
    assert record["period"]["label"] == "فروردین 1404"
    assert analysis.integration.to_dict()["month_row_sources"] == [
        "برگه «آمار» — سال 1404، 4 ماه"
    ]


def test_month_row_cells_do_not_claim_a_column_total_reconciliation(
    settings, tmp_path: Path
) -> None:
    """A month row is the observation itself; no period total is reconciled."""

    analysis = _analyze(settings, _month_rows(tmp_path / "ماهانه.xlsx"))
    series = _series(analysis)
    assert all(cell.origin == "row" for cell in series.cells)
    assert all(cell.declared_total is None for cell in series.cells)
    monthly = [
        item
        for item in analysis.statistical_reconciliation.reconciliations
        if item.kind == "monthly_period"
    ]
    assert monthly == []


def test_clean_report_states_the_month_row_detection(settings, tmp_path: Path) -> None:
    from local_office_ai.app.coordinator import Coordinator

    source = _write(
        tmp_path / "دو سال.xlsx",
        {
            "آمار": [
                ["آمار پرونده‌ها"],
                [],
                ["ماه", "سال", METRIC],
                ["فروردین", 1403, 100],
                ["اردیبهشت", 1403, 120],
                ["خرداد", 1403, 90],
                ["فروردین", 1404, 100],
                ["اردیبهشت", 1404, 150],
                ["خرداد", 1404, 120],
            ]
        },
    )
    result = Coordinator(settings, console=False).run(
        source,
        use_ai=False,
        output=tmp_path / "report.xlsx",
        request="مقایسه 1404 با 1403",
        profile="clean",
    )
    workbook = openpyxl.load_workbook(result.output_path)
    try:
        comparison = workbook["مقایسه دوره‌ای شاخص‌ها"]
        texts = [
            str(cell)
            for row in comparison.iter_rows(values_only=True)
            for cell in row
            if cell is not None
        ]
        assert any("دوره‌های ماهانه در ردیف‌ها" in text for text in texts)
        assert any("سال 1403، 3 ماه" in text and "سال 1404، 3 ماه" in text for text in texts)
        row = next(
            item
            for item in comparison.iter_rows(values_only=True)
            if item and item[0] == METRIC
        )
        assert (row[1], row[2]) == (310, 370)
    finally:
        workbook.close()


def test_numeric_identifier_column_is_not_read_as_a_measure(
    settings, tmp_path: Path
) -> None:
    path = _write(
        tmp_path / "code_column.xlsx",
        {
            "آمار": [
                ["آمار ماهانه 1404"],
                [],
                ["ماه", "کد کلانتری", METRIC],
                ["فروردین", 101, 100],
                ["اردیبهشت", 102, 150],
                ["خرداد", 103, 120],
            ]
        },
    )
    analysis = _analyze(settings, path)
    metrics = [item.metric for item in analysis.integration.series]
    assert metrics == [METRIC]
    series = _series(analysis)
    assert series.total("1404") == Decimal("370")


def test_row_level_year_conflict_excludes_that_row(settings, tmp_path: Path) -> None:
    path = _write(
        tmp_path / "row_conflict.xlsx",
        {
            "آمار": [
                ["آمار پرونده‌ها"],
                [],
                ["ماه", "سال", METRIC],
                ["فروردین 1403", 1404, 100],
                ["اردیبهشت", 1404, 150],
                ["خرداد", 1404, 120],
            ]
        },
    )
    analysis = _analyze(settings, path)
    record = analysis.intelligence.sheets[0].month_rows[0]
    assert record["status"] == STATUS_RESOLVED
    assert [item["month"] for item in record["rows_without_year"]] == ["فروردین"]
    assert "ناهم‌خوان" in record["rows_without_year"][0]["note"]
    assert any("ناهم‌خوان" in warning for warning in record["warnings"])
    series = _series(analysis)
    assert [cell.month for cell in series.cells] == ["اردیبهشت", "خرداد"]
    assert series.total("1404") == Decimal("270")


def test_month_range_columns_are_not_a_monthly_series(settings, tmp_path: Path) -> None:
    """`ماه شروع`/`ماه پایان` describe a range, not one observation per month."""

    path = _write(
        tmp_path / "range.xlsx",
        {
            "پروژه‌ها": [
                ["فهرست پروژه‌ها"],
                [],
                ["عنوان", "ماه شروع", "ماه پایان", "هزینه"],
                ["پروژه الف", "فروردین", "خرداد", 1000],
                ["پروژه ب", "تیر", "شهریور", 2000],
            ]
        },
    )
    analysis = _analyze(settings, path)
    assert analysis.intelligence.sheets[0].month_rows == []
    assert analysis.integration is None or analysis.integration.months == []


def test_month_header_is_not_confused_with_mahiyat(settings, tmp_path: Path) -> None:
    """`ماهیت` (nature) is not a month header; the chronological list still is."""

    path = _write(
        tmp_path / "mahiyat.xlsx",
        {
            "آمار": [
                ["آمار ماهانه 1404"],
                [],
                ["ماهیت", METRIC],
                ["فروردین", 100],
                ["اردیبهشت", 150],
                ["خرداد", 120],
            ]
        },
    )
    analysis = _analyze(settings, path)
    assert analysis.intelligence.sheets[0].month_rows
    assert _series(analysis).total("1404") == Decimal("370")


def test_month_rows_without_a_month_header_are_still_detected(
    settings, tmp_path: Path
) -> None:
    """A month list in calendar order needs no `ماه` header."""

    path = _write(
        tmp_path / "blank_header.xlsx",
        {
            "آمار": [
                ["آمار ماهانه 1404"],
                [],
                ["شرح", METRIC],
                ["فروردین", 100],
                ["اردیبهشت", 150],
                ["خرداد", 120],
                ["تیر", 130],
            ]
        },
    )
    analysis = _analyze(settings, path)
    record = analysis.intelligence.sheets[0].month_rows[0]
    assert record["status"] == STATUS_RESOLVED
    assert record["label_column"] == "A"
    assert _series(analysis).total("1404") == Decimal("500")


def test_each_month_row_keeps_its_label_and_value_address(
    settings, tmp_path: Path
) -> None:
    analysis = _analyze(settings, _month_rows(tmp_path / "ماهانه.xlsx"))
    months = analysis.intelligence.sheets[0].month_rows[0]["months"]
    assert [(item["label_address"], item["address"]) for item in months] == [
        ("A4", "B4"),
        ("A5", "B5"),
        ("A6", "B6"),
        ("A7", "B7"),
    ]


def test_month_rows_are_not_reported_twice_as_row_indicators(
    settings, tmp_path: Path
) -> None:
    """The monthly matrix owns these cells; the indicator model must stay silent."""

    path = _write(
        tmp_path / "two_years.xlsx",
        {
            "آمار": [
                ["آمار پرونده‌ها"],
                [],
                ["ماه", "سال", METRIC],
                ["فروردین", 1403, 100],
                ["اردیبهشت", 1403, 120],
                ["فروردین", 1404, 100],
                ["اردیبهشت", 1404, 150],
            ]
        },
    )
    analysis = _analyze(settings, path)
    indicators = analysis.indicator_periods
    assert indicators.observations == []
    assert indicators.comparisons == []
    assert indicators.warnings == []
    assert len(indicators.excluded_rows) == 4
    assert all("دوره ماهانه" in item["reason"] for item in indicators.excluded_rows)
    # The monthly matrix still holds both years.
    assert analysis.integration.periods == ["1403", "1404"]
