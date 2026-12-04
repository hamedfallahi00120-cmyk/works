"""P2-05: preflight path safety and honest folder summary counts."""

from __future__ import annotations

import os
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from local_office_ai.app.document_set_workflow import DocumentSetWorkflow
from local_office_ai.app.folder_workflow import FolderWorkflow
from local_office_ai.app.workflow import ExcelIntelligenceWorkflow, WorkflowOptions
from local_office_ai.core.exceptions import EngineError, ProcessingAborted


def _workbook(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "داده"
    sheet.append(["شرح", "مبلغ"])
    sheet.append(["الف", 10])
    sheet.append(["ب", 20])
    workbook.save(path)
    return path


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


def _period_columns_book(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "داده"
    sheet.append(["شرح", "تعداد 1403", "تعداد 1404"])
    for name, old, new in (("الف", 10, 20), ("ب", 30, 40), ("ج", 50, 60)):
        sheet.append([name, old, new])
    workbook.save(path)
    return path


def _monthly_book(path: Path) -> Path:
    workbook = Workbook()
    workbook.remove(workbook.active)
    for month in ("فروردین", "اردیبهشت"):
        sheet = workbook.create_sheet(f"{month} 1404")
        sheet["B2"] = f"آمار روزانه مقایسه‌ای {month} 1404"
        sheet["B4"] = "ردیف"
        sheet["C4"] = "تاریخ"
        sheet["D4"] = "تعداد کل"
        sheet["E4"] = "تعداد کل"
        sheet.merge_cells("D4:E4")
        sheet["D5"] = "1403"
        sheet["E5"] = "1404"
        for offset in range(1, 6):
            sheet.cell(5 + offset, 2, offset)
            sheet.cell(5 + offset, 3, offset)
            sheet.cell(5 + offset, 4, 10)
            sheet.cell(5 + offset, 5, 20)
        sheet.cell(12, 2, "جمع")
        sheet.cell(12, 4, "=SUM(D6:D11)")
        sheet.cell(12, 5, "=SUM(E6:E11)")
    workbook.save(path)
    return path


def _block_analysis(monkeypatch: pytest.MonkeyPatch) -> None:
    def fail(*args, **kwargs):
        raise AssertionError("analysis started before path preflight")

    monkeypatch.setattr(ExcelIntelligenceWorkflow, "_analyze", fail)
    monkeypatch.setattr(ExcelIntelligenceWorkflow, "analyze_only", fail)


def _summary(path: Path) -> dict[str, object]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook["خلاصه پوشه"]
        return {
            str(row[0]): row[1]
            for row in sheet.iter_rows(min_row=4, max_col=2, values_only=True)
            if row and row[0]
        }
    finally:
        workbook.close()


def test_output_equal_input_fails_before_analysis(
    settings, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path / "data.xlsx")
    _block_analysis(monkeypatch)

    with pytest.raises(ProcessingAborted):
        ExcelIntelligenceWorkflow(settings).run(
            WorkflowOptions(source=source, output_path=source, use_ai=False)
        )


def test_preflight_failure_does_not_start_resource_monitor(
    settings, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path / "data.xlsx")
    _block_analysis(monkeypatch)

    class Monitor:
        started = False

        def start(self) -> None:
            self.started = True

        def stop(self) -> float:
            return 0.0

    monitor = Monitor()
    with pytest.raises(ProcessingAborted):
        ExcelIntelligenceWorkflow(settings, monitor=monitor).run(
            WorkflowOptions(source=source, output_path=source, use_ai=False)
        )
    assert monitor.started is False


def test_relative_output_equal_input_fails_before_analysis(
    settings, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path / "data.xlsx")
    _block_analysis(monkeypatch)
    monkeypatch.chdir(tmp_path)

    with pytest.raises(ProcessingAborted):
        ExcelIntelligenceWorkflow(settings).run(
            WorkflowOptions(source=source, output_path=Path("data.xlsx"), use_ai=False)
        )


def test_symlink_output_to_input_fails_before_analysis(
    settings, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path / "data.xlsx")
    link = tmp_path / "report.xlsx"
    try:
        os.symlink(source, link)
    except OSError as exc:
        if getattr(exc, "winerror", None) == 1314:
            pytest.skip(
                "Creating symlinks requires the Windows symlink privilege "
                "(WinError 1314)"
            )
        raise
    _block_analysis(monkeypatch)

    with pytest.raises(ProcessingAborted):
        ExcelIntelligenceWorkflow(settings).run(
            WorkflowOptions(source=source, output_path=link, use_ai=False)
        )


def test_folder_output_equal_source_fails_before_analysis(
    settings, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path / "data.xlsx")
    _block_analysis(monkeypatch)

    with pytest.raises(EngineError):
        FolderWorkflow(settings).run(
            tmp_path, sources=[source], output=source, use_ai=False
        )


def test_document_set_output_equal_source_fails_before_analysis(
    settings, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path / "data.xlsx")
    _block_analysis(monkeypatch)

    with pytest.raises(EngineError):
        DocumentSetWorkflow(settings).run(
            paths=[source], output=source, use_ai=False
        )


def test_folder_summary_reports_row_indicator_comparisons(
    settings, tmp_path: Path
) -> None:
    source = _year_columns(tmp_path / "year.xlsx")
    result = FolderWorkflow(settings).run(
        tmp_path, sources=[source], output=tmp_path / "folder.xlsx", use_ai=False
    )

    assert result.metrics == []
    assert len(result.indicator_periods.comparisons) == 4
    summary = _summary(Path(result.output_path))
    assert int(summary["شاخص‌های عددی شناسایی‌شده"]) == 4
    assert int(summary["مقایسه‌های شاخص"]) >= 4
    assert int(summary["سری‌های دوره‌ای (ماهانه)"]) == 0
    assert int(summary["شاخص‌های مشترک سری ماهانه"]) == 0
    assert int(summary["ستون‌های دارای آمار توصیفی"]) >= 1


def test_folder_summary_does_not_count_text_or_period_columns_as_indicators(
    settings, tmp_path: Path
) -> None:
    source = _period_columns_book(tmp_path / "period-columns.xlsx")
    result = FolderWorkflow(settings).run(
        tmp_path, sources=[source], output=tmp_path / "period-report.xlsx", use_ai=False
    )

    summary = _summary(Path(result.output_path))
    # Three row indicators; the descriptive ``شرح`` column and the two
    # period-specific ``تعداد 1403/1404`` columns are not indicators.
    assert int(summary["شاخص‌های عددی شناسایی‌شده"]) == 3
    assert int(summary["سری‌های دوره‌ای (ماهانه)"]) == 2


def test_folder_summary_keeps_monthly_series_counts(settings, tmp_path: Path) -> None:
    source = _monthly_book(tmp_path / "monthly.xlsx")
    result = FolderWorkflow(settings).run(
        tmp_path, sources=[source], output=tmp_path / "monthly-report.xlsx", use_ai=False
    )

    assert "تعداد کل" in result.metrics
    summary = _summary(Path(result.output_path))
    assert int(summary["شاخص‌های عددی شناسایی‌شده"]) >= 1
    assert int(summary["سری‌های دوره‌ای (ماهانه)"]) >= 1
    assert int(summary["شاخص‌های مشترک سری ماهانه"]) >= 1
