"""P2-01: reporting days come from temporal keys, never from worksheet rows."""

from __future__ import annotations

from datetime import datetime

import openpyxl
from openpyxl import Workbook

from local_office_ai.app.coordinator import Coordinator
from local_office_ai.app.workflow import ExcelIntelligenceWorkflow
from local_office_ai.core.settings import load_settings


def _settings(root):
    (root / "config").mkdir(exist_ok=True)
    (root / "data").mkdir(exist_ok=True)
    (root / "logs").mkdir(exist_ok=True)
    loaded = load_settings(project_root=root)
    loaded.report_profile = "audit"
    return loaded


def _build(path, rows, *, header="تاریخ", title="گزارش روزانه 1403", sheet="فروردین 1403"):
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = sheet
    worksheet["A1"] = title
    worksheet["A2"] = header
    worksheet["B2"] = "تعداد"
    for index, (label, value) in enumerate(rows, start=3):
        worksheet.cell(index, 1, label)
        worksheet.cell(index, 2, value)
    workbook.save(path)
    return path


def _coverage(path, root):
    analysis = ExcelIntelligenceWorkflow(_settings(root)).analyze_only(path)
    return analysis.intelligence.sheet("فروردین 1403").coverage


def test_rows_without_a_date_column_are_not_reporting_days(tmp_path):
    path = _build(
        tmp_path / "no_date.xlsx",
        [("منطقه یک", 10), ("منطقه دو", 20), ("منطقه سه", 30), ("منطقه چهار", 40)],
        header="منطقه",
    )
    coverage = _coverage(path, tmp_path)
    assert coverage.observed_observations == 4
    assert coverage.temporal_status == "unavailable"
    assert coverage.first_period == ""
    assert coverage.last_period == ""
    # Physical rows survive only as source-location metadata.
    assert coverage.first_row == 3
    assert coverage.last_row == 6
    assert "3" not in (coverage.first_period, coverage.last_period)


def test_no_temporal_key_reports_unavailable_in_the_coverage_sheet(tmp_path):
    path = _build(
        tmp_path / "no_date.xlsx",
        [("منطقه یک", 10), ("منطقه دو", 20), ("منطقه سه", 30), ("منطقه چهار", 40)],
        header="منطقه",
    )
    result = Coordinator(_settings(tmp_path), console=False).run(
        path, use_ai=False, output=tmp_path / "out.xlsx"
    )
    workbook = openpyxl.load_workbook(result.output_path)
    try:
        sheet = workbook["کیفیت و پوشش داده"]
        header = [cell.value for cell in sheet[3]]
        assert "اولین مقدار زمانی" in header
        assert "اولین ردیف داده (مکان منبع)" in header
        values = {
            header[index]: cell.value
            for index, cell in enumerate(sheet[4])
            if index < len(header)
        }
        assert values["اولین مقدار زمانی"] == "در دسترس نیست"
        assert values["آخرین مقدار زمانی"] == "در دسترس نیست"
        assert values["اولین ردیف داده (مکان منبع)"] == 3
        assert values["آخرین ردیف داده (مکان منبع)"] == 6
    finally:
        workbook.close()


def test_jalali_text_dates_keep_the_real_range(tmp_path):
    path = _build(
        tmp_path / "jalali.xlsx",
        [("1403/04/01", 5), ("1403/04/02", 6), ("1403/04/03", 7)],
    )
    coverage = _coverage(path, tmp_path)
    assert coverage.temporal_status == "detected"
    assert coverage.temporal_kind == "date"
    assert coverage.first_period == "1403/04/01"
    assert coverage.last_period == "1403/04/03"


def test_gregorian_datetime_cells_are_rendered_in_jalali(tmp_path):
    path = _build(
        tmp_path / "gregorian.xlsx",
        [(datetime(2024, 3, 21), 5), (datetime(2024, 3, 23), 7)],
    )
    coverage = _coverage(path, tmp_path)
    assert coverage.temporal_status == "detected"
    assert coverage.temporal_kind == "date"
    assert coverage.first_period == "1403/01/02"
    assert coverage.last_period == "1403/01/04"


def test_day_number_key_still_reports_day_coverage(tmp_path):
    path = _build(
        tmp_path / "days.xlsx",
        [(day, 100 + day) for day in range(1, 11)],
    )
    coverage = _coverage(path, tmp_path)
    assert coverage.temporal_status == "detected"
    assert coverage.temporal_kind == "day"
    assert coverage.first_period == "1"
    assert coverage.last_period == "10"
    assert coverage.expected_observations == 31
    assert coverage.missing_observations == 21
    assert coverage.missing_labels[:3] == ["11", "12", "13"]


def test_year_key_is_not_read_as_a_day_column(tmp_path):
    path = _build(
        tmp_path / "years.xlsx",
        [(1403, 5), (1404, 6)],
        header="سال",
    )
    coverage = _coverage(path, tmp_path)
    assert coverage.temporal_status == "detected"
    assert coverage.temporal_kind == "year"
    assert coverage.first_period == "1403"
    assert coverage.last_period == "1404"
    # A year key must not create day-by-day expectations.
    assert coverage.expected_observations is None
    assert coverage.missing_observations is None
    assert coverage.missing_labels == []


def test_year_key_does_not_reconstruct_a_calendar_date(tmp_path):
    path = _build(
        tmp_path / "years.xlsx",
        [(1403, 5), (1404, 6)],
        header="سال",
    )
    analysis = ExcelIntelligenceWorkflow(_settings(tmp_path)).analyze_only(path)
    sheet = analysis.intelligence.sheet("فروردین 1403")
    assert sheet.reconstructed_dates == []


def test_valid_dates_are_displayed_in_the_coverage_sheet(tmp_path):
    path = _build(
        tmp_path / "jalali.xlsx",
        [("1403/04/01", 5), ("1403/04/02", 6), ("1403/04/03", 7)],
    )
    result = Coordinator(_settings(tmp_path), console=False).run(
        path, use_ai=False, output=tmp_path / "dated.xlsx"
    )
    workbook = openpyxl.load_workbook(result.output_path)
    try:
        sheet = workbook["کیفیت و پوشش داده"]
        header = [cell.value for cell in sheet[3]]
        values = {
            header[index]: cell.value
            for index, cell in enumerate(sheet[4])
            if index < len(header)
        }
        assert values["اولین مقدار زمانی"] == "1403/04/01"
        assert values["آخرین مقدار زمانی"] == "1403/04/03"
        assert values["نوع کلید زمانی"] == "تاریخ"
        assert values["اولین ردیف داده (مکان منبع)"] == 3
    finally:
        workbook.close()


def test_month_key_does_not_invent_calendar_dates(tmp_path):
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "فروردین 1403"
    worksheet["A1"] = "گزارش فروردین 1403"
    worksheet["A2"] = "ماه"
    worksheet["B2"] = "تعداد"
    worksheet.merge_cells("B2:C2")
    worksheet["B3"] = "1403"
    worksheet["C3"] = "1404"
    for month in range(1, 13):
        worksheet.cell(3 + month, 1, month)
        worksheet.cell(3 + month, 2, 100 + month)
        worksheet.cell(3 + month, 3, 200 + month)
    path = tmp_path / "month_key.xlsx"
    workbook.save(path)

    analysis = ExcelIntelligenceWorkflow(_settings(tmp_path)).analyze_only(path)
    sheet = analysis.intelligence.sheet("فروردین 1403")
    assert sheet.coverage.temporal_kind == "month"
    # Month numbers 1..12 are not days of the month.
    assert sheet.reconstructed_dates == []
    assert sheet.coverage.expected_observations is None


def test_coverage_contract_is_profile_independent(tmp_path):
    path = _build(
        tmp_path / "no_date.xlsx",
        [("منطقه یک", 10), ("منطقه دو", 20), ("منطقه سه", 30)],
        header="منطقه",
    )
    audit_coverage = _coverage(path, tmp_path)
    for profile in ("clean", "analytical"):
        settings = _settings(tmp_path)
        settings.report_profile = profile
        analysis = ExcelIntelligenceWorkflow(settings).analyze_only(path)
        profile_coverage = analysis.intelligence.sheet("فروردین 1403").coverage
        assert profile_coverage.temporal_status == audit_coverage.temporal_status
        assert profile_coverage.first_period == audit_coverage.first_period == ""
        assert profile_coverage.last_period == audit_coverage.last_period == ""
        assert profile_coverage.first_row == audit_coverage.first_row == 3
        assert profile_coverage.last_row == audit_coverage.last_row == 5


def test_clean_profile_has_no_row_number_day_report(tmp_path):
    path = _build(
        tmp_path / "no_date.xlsx",
        [("منطقه یک", 10), ("منطقه دو", 20), ("منطقه سه", 30), ("منطقه چهار", 40)],
        header="منطقه",
    )
    settings = _settings(tmp_path)
    settings.report_profile = "clean"
    result = Coordinator(settings, console=False).run(
        path, use_ai=False, output=tmp_path / "clean.xlsx"
    )
    workbook = openpyxl.load_workbook(result.output_path)
    try:
        assert "کیفیت و پوشش داده" not in workbook.sheetnames
        for sheet in workbook.worksheets:
            for row in sheet.iter_rows(values_only=True):
                for value in row:
                    assert value != "اولین روز"
    finally:
        workbook.close()


def test_coverage_serialization_keeps_location_and_temporal_fields(tmp_path):
    path = _build(
        tmp_path / "no_date.xlsx",
        [("منطقه یک", 10), ("منطقه دو", 20), ("منطقه سه", 30)],
        header="منطقه",
    )
    payload = _coverage(path, tmp_path).to_dict()
    assert payload["temporal_status"] == "unavailable"
    assert payload["first_period"] == ""
    assert payload["last_period"] == ""
    assert payload["first_row"] == 3
    assert payload["last_row"] == 5
