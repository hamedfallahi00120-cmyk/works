"""P2-02: one percentage contract across Persian, Arabic and English input.

A marked percentage is stored as a fractional ratio (``25%`` -> ``0.25``).  A
bare number is never forced to a ratio.  A computed percentage change is stored
in percentage points and must be displayed with a points format, otherwise
Excel's ``%`` format multiplies it by 100 a second time.
"""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest
from openpyxl import Workbook

from local_office_ai.app.coordinator import Coordinator
from local_office_ai.app.folder_workflow import FolderWorkflow
from local_office_ai.app.workflow import ExcelIntelligenceWorkflow
from local_office_ai.core.models import ValueKind
from local_office_ai.core.settings import load_settings
from local_office_ai.excel.normalization import (
    looks_like_number,
    parse_number,
    parse_value,
)
from local_office_ai.excel.structure_intelligence import expected_days
from local_office_ai.excel.units import detect_unit

RATIO = Decimal("0.25")
POINTS_FORMAT = '0.00"%"'

EQUIVALENT_FORMS = [
    "25%",
    "۲۵%",
    "۲۵٪",
    "25 درصد",
    "۲۵ درصد",
    "25 percent",
    "25 percentage",
    "25 pct",
    "25 per cent",
    "25％",
    "۲۵﹪",
    "۲۵درصد",
    "۲۵ %",
    # Arabic-Indic digits, the Arabic percent sign and Arabic percent words.
    "٢٥٪",
    "٢٥%",
    "٢٥ بالمئة",
    "٢٥ في المئة",
    "٢٥ بالمائة",
]


@pytest.mark.parametrize("raw", EQUIVALENT_FORMS)
def test_every_percent_spelling_becomes_the_same_ratio(raw):
    parsed = parse_number(raw)
    assert parsed.kind is ValueKind.NUMBER
    assert parsed.value == RATIO
    assert parsed.raw == raw  # raw source text is preserved
    assert any("percent" in warning for warning in parsed.warnings)

    dispatched = parse_value(raw)
    assert dispatched.kind is ValueKind.NUMBER
    assert dispatched.value == RATIO
    assert looks_like_number(raw)


def test_bare_numbers_are_not_forced_to_a_ratio():
    assert parse_number("25").value == Decimal("25")
    assert parse_number("0.25").value == RATIO
    assert parse_number(Decimal("25")).value == Decimal("25")
    assert parse_number(25).value == Decimal("25")
    assert parse_value("25").value == Decimal("25")
    assert parse_value(0.25).value == Decimal("0.25")


def test_percent_word_inside_prose_does_not_turn_a_cell_into_a_number():
    assert parse_value("۲۵ درصد از کل").kind is ValueKind.TEXT
    assert parse_value("25% increase").kind is ValueKind.TEXT
    # Explicit extraction still reports the ratio, but marks it as embedded.
    embedded = parse_number("۲۵ درصد از کل")
    assert embedded.value == RATIO
    assert embedded.method == "embedded-in-text"


def test_percentage_headers_are_recognized_in_every_language():
    for header in (
        "درصد",
        "%",
        "٪",
        "percent",
        "percentage",
        "per cent",
        "pct",
        "بالمئة",
        "بالمائة",
        "في المئة",
        "في المائة",
    ):
        unit = detect_unit(header)
        assert unit.is_percentage is True, header
        assert unit.unit == "درصد", header
    assert detect_unit("مبلغ").is_percentage is False


def test_percent_column_is_not_treated_as_a_count_column(settings, make_workbook):
    path = make_workbook(
        "percent-column.xlsx",
        {
            "داده": [
                ["منطقه", "تعداد", "درصد"],
                ["الف", 100, "۲۵ درصد"],
                ["ب", 200, "25%"],
                ["ج", 300, "۲۵٪"],
                ["د", 400, "0.25"],
            ]
        },
    )
    analysis = ExcelIntelligenceWorkflow(settings).analyze_only(path)
    columns = {column.header: column for column in analysis.generic.columns}

    percent = columns["درصد"]
    assert percent.is_percentage is True
    assert percent.total is None  # a ratio has no arithmetic count total
    assert percent.mean == RATIO  # all four spellings normalized identically

    count = columns["تعداد"]
    assert count.is_percentage is False
    assert count.total == Decimal("1000")
    assert count.mean == Decimal("250")


def _month_row_workbook(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "آمار"
    sheet.append(["آمار پرونده‌ها"])
    sheet.append([])
    sheet.append(["ماه", "سال", "تعداد"])
    for month, year, value in (
        ("فروردین", 1403, 100),
        ("اردیبهشت", 1403, 120),
        ("خرداد", 1403, 90),
        ("فروردین", 1404, 100),
        ("اردیبهشت", 1404, 150),
        ("خرداد", 1404, 120),
    ):
        sheet.append([month, year, value])
    workbook.save(path)
    return path


def test_period_comparison_percent_is_stored_in_points_and_not_double_scaled(
    settings, tmp_path
):
    source = _month_row_workbook(tmp_path / "month-rows.xlsx")
    output = tmp_path / "report.xlsx"
    Coordinator(settings, console=False).run(
        source,
        use_ai=False,
        request="مقایسه 1404 با 1403",
        output=output,
    )

    workbook = openpyxl.load_workbook(output)
    try:
        sheet = workbook["مقایسه دوره‌ای شاخص‌ها"]
        data_row = next(
            row for row in sheet.iter_rows() if row and row[0].value == "تعداد"
        )
        percent_cell = data_row[4]
        # 310 -> 370 is +19.35 points, stored as 19.35 (not 0.1935).
        assert percent_cell.value == 19.35
        assert percent_cell.number_format == POINTS_FORMAT
        # Excel's own "%" format would render 19.35 as 1935.00%.
        assert "0.00%" not in percent_cell.number_format
    finally:
        workbook.close()


def _monthly_book(path: Path, months: list[tuple[str, str, list[int]]]) -> Path:
    numbers = {"فروردین": 1, "اردیبهشت": 2, "خرداد": 3}
    metric = "تعداد کل اعمال قانون"
    workbook = openpyxl.Workbook()
    workbook.remove(workbook.active)
    for name, year, values in months:
        sheet = workbook.create_sheet(f"{name} {year}")
        sheet["B2"] = f"آمار روزانه {name} {year}"
        sheet["B4"] = "ردیف"
        sheet["C4"] = "تاریخ"
        sheet["D4"] = metric
        sheet["E4"] = metric
        sheet.merge_cells("D4:E4")
        sheet["D5"] = str(int(year) - 1)
        sheet["E5"] = str(year)
        days = expected_days(numbers[name]) or 30
        for offset in range(1, days + 1):
            value = values[(offset - 1) % len(values)]
            sheet.cell(5 + offset, 2, offset)
            sheet.cell(5 + offset, 3, offset)
            sheet.cell(5 + offset, 4, value)
            sheet.cell(5 + offset, 5, value + 100)
        total_row = 5 + days + 1
        sheet.cell(total_row, 2, "جمع")
        for column in (4, 5):
            letter = openpyxl.utils.get_column_letter(column)
            sheet.cell(
                total_row, column, f"=SUM({letter}6:{letter}{total_row - 1})"
            )
    workbook.save(path)
    return path


def test_folder_share_uses_a_points_format(tmp_path):
    root = tmp_path / "project"
    (root / "config").mkdir(parents=True)
    (root / "data").mkdir()
    (root / "logs").mkdir()
    settings = load_settings(project_root=root)

    folder = tmp_path / "in"
    folder.mkdir()
    _monthly_book(
        folder / "تنها.xlsx",
        [("فروردین", "1404", [10]), ("اردیبهشت", "1404", [20])],
    )
    result = FolderWorkflow(settings).run(
        folder, request="جمع شاخص‌ها را مقایسه کن", use_ai=False
    )

    workbook = openpyxl.load_workbook(result.output_path)
    try:
        sheet = workbook["مقایسه بین فایل‌ها"]
        header = next(
            row for row in sheet.iter_rows() if row and row[0].value == "شاخص"
        )
        share_column = next(
            index
            for index, cell in enumerate(header)
            if cell.value == "سهم بزرگ‌ترین فایل"
        )
        data_row = next(
            row
            for row in sheet.iter_rows()
            if row and row[0].value == "تعداد کل اعمال قانون"
        )
        share_cell = data_row[share_column]
        # One source contributes everything, so the stored share is 100 points.
        assert share_cell.value == 100
        assert share_cell.number_format == POINTS_FORMAT
        assert "0.00%" not in share_cell.number_format
    finally:
        workbook.close()
