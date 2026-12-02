"""Deterministic analytical Excel workbook built from validated report content.

The Word and Excel renderers share :class:`ReportContent`; no figure is
recalculated here.  Every sheet is traceable to a content table, dataset,
evidence record or chart, and the native Excel charts use the same cached
``Decimal`` values as the Word charts.
"""

from __future__ import annotations

import re
import tempfile
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from local_office_ai.core.exceptions import ReportFormatError
from local_office_ai.reporting.fonts import (
    DEFAULT_FALLBACK_FONT,
    DEFAULT_PRIMARY_FONT,
    default_installed_fonts,
    resolve_docx_font,
)
from local_office_ai.reporting.formats import OutputFormat, ensure_extension_matches
from local_office_ai.reporting.specification import ReportContent, ReportDataset, ReportTable

_HEADER_FILL = "1F3A5F"
_NUMERIC = re.compile(r"^-?[0-9][0-9,٬\s]*(?:\.[0-9]+)?$")


@dataclass
class XlsxReportResult:
    output_path: Path
    sheets_written: tuple[str, ...] = ()
    charts_written: int = 0
    rows_written: int = 0
    warnings: list[str] = field(default_factory=list)
    font: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return {
            "output_path": str(self.output_path),
            "format": OutputFormat.XLSX.value,
            "sheets_written": list(self.sheets_written),
            "charts_written": self.charts_written,
            "rows_written": self.rows_written,
            "font": dict(self.font),
            "warnings": list(self.warnings),
        }


def _excel_value(value: Any) -> Any:
    if value is None:
        return ""
    if isinstance(value, (int, float, Decimal, date, datetime, bool)):
        return value
    text = str(value).strip()
    if not text or text in {"—", "-", "در دسترس نبود"}:
        return text
    if _NUMERIC.match(text):
        try:
            number = Decimal(text.replace(",", "").replace("٬", "").replace(" ", ""))
        except InvalidOperation:
            return text
        return int(number) if number == number.to_integral_value() else float(number)
    return text


def _write_title(
    worksheet: Any,
    title: str,
    subtitle: str = "",
    *,
    font_name: str = "B Nazanin",
    start_row: int = 1,
) -> int:
    from openpyxl.styles import Alignment, Font

    worksheet.cell(row=start_row, column=1, value=title).font = Font(
        name=font_name, size=15, bold=True, color=_HEADER_FILL
    )
    worksheet.cell(row=start_row, column=1).alignment = Alignment(
        horizontal="right", vertical="center", readingOrder=2
    )
    worksheet.merge_cells(
        start_row=start_row, start_column=1, end_row=start_row, end_column=8
    )
    worksheet.row_dimensions[start_row].height = 28
    if subtitle:
        worksheet.cell(row=start_row + 1, column=1, value=subtitle).font = Font(
            name=font_name, size=10, color="555555"
        )
        worksheet.cell(row=start_row + 1, column=1).alignment = Alignment(
            horizontal="right", readingOrder=2
        )
        worksheet.merge_cells(
            start_row=start_row + 1, start_column=1, end_row=start_row + 1, end_column=8
        )
        return start_row + 3
    return start_row + 2


def _write_table(
    worksheet: Any,
    table: ReportTable,
    start_row: int = 1,
    *,
    font_name: str = "B Nazanin",
) -> int:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    thin = Side(style="thin", color="B7C4D6")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    row = start_row
    if table.title:
        worksheet.cell(row=row, column=1, value=table.title).font = Font(
            name=font_name, size=12, bold=True, color=_HEADER_FILL
        )
        worksheet.cell(row=row, column=1).alignment = Alignment(
            horizontal="right", readingOrder=2
        )
        worksheet.merge_cells(
            start_row=row, start_column=1, end_row=row, end_column=max(1, len(table.headers))
        )
        row += 1
    for column, header in enumerate(table.headers, start=1):
        cell = worksheet.cell(row=row, column=column, value=str(header))
        cell.font = Font(name=font_name, size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=_HEADER_FILL)
        cell.alignment = Alignment(horizontal="center", vertical="center", readingOrder=2)
        cell.border = border
    header_row = row
    for values in table.rows:
        row += 1
        for column, value in enumerate(values, start=1):
            cell = worksheet.cell(row=row, column=column, value=_excel_value(value))
            cell.font = Font(name=font_name, size=10)
            cell.alignment = Alignment(
                horizontal="right", vertical="center", readingOrder=2, wrap_text=True
            )
            cell.border = border
            if isinstance(cell.value, (int, float, Decimal)):
                cell.number_format = "#,##0.00"
    worksheet.freeze_panes = worksheet.cell(row=header_row + 1, column=1)
    worksheet.auto_filter.ref = (
        f"A{header_row}:{get_column_letter(max(1, len(table.headers)))}{max(header_row, row)}"
    )
    for index, header in enumerate(table.headers, start=1):
        width = max(12, min(40, len(str(header)) + 6))
        worksheet.column_dimensions[get_column_letter(index)].width = width
    note_row = row + 2
    source_location = (
        f"محل منبع: {table.source_sheet or '—'} {table.source_range}".strip()
        if table.source_sheet or table.source_range
        else ""
    )
    provenance = f"شناسه شاهد: {table.evidence_id}" if table.evidence_id else ""
    for note in (
        table.source_note,
        table.statistical_note,
        source_location,
        provenance,
        table.caption,
    ):
        if note:
            worksheet.cell(row=note_row, column=1, value=note).font = Font(
                name=font_name, size=9, italic=True, color="555555"
            )
            worksheet.cell(row=note_row, column=1).alignment = Alignment(
                horizontal="right", readingOrder=2, wrap_text=True
            )
            worksheet.merge_cells(
                start_row=note_row,
                start_column=1,
                end_row=note_row,
                end_column=max(1, len(table.headers)),
            )
            note_row += 1
    return note_row + 1


def _write_dataset(
    worksheet: Any,
    dataset: ReportDataset,
    *,
    font_name: str = "B Nazanin",
    start_row: int = 1,
) -> int:
    from openpyxl.styles import Alignment, Font

    row = _write_title(
        worksheet,
        dataset.title,
        f"{dataset.note} منبع: {dataset.source_sheet or '—'} {dataset.source_address or ''}".strip(),
        font_name=font_name,
        start_row=start_row,
    )
    for column, header in enumerate(dataset.headers, start=1):
        cell = worksheet.cell(row=row, column=column, value=str(header))
        cell.font = Font(name=font_name, size=10, bold=True, color="FFFFFF")
        from openpyxl.styles import PatternFill

        cell.fill = PatternFill("solid", fgColor=_HEADER_FILL)
        cell.alignment = Alignment(horizontal="center", readingOrder=2)
    header_row = row
    for values in dataset.rows:
        row += 1
        for column, value in enumerate(values, start=1):
            cell = worksheet.cell(row=row, column=column, value=_excel_value(value))
            cell.font = Font(name=font_name, size=10)
            cell.alignment = Alignment(horizontal="right", readingOrder=2)
    worksheet.freeze_panes = worksheet.cell(row=header_row + 1, column=1)
    if dataset.truncated:
        worksheet.cell(row=row + 2, column=1, value="داده نمایشی بریده شده است؛ فایل منبع کامل است.").font = Font(
            name=font_name, size=9, italic=True, color="B45F06"
        )
    return row + 2


def _write_evidence(
    worksheet: Any, content: ReportContent, *, font_name: str = "B Nazanin"
) -> int:
    table = ReportTable(
        "ثبت شواهد",
        [
            "شناسه شاهد",
            "نوع ادعا",
            "شرح",
            "منبع",
            "نشانی منبع",
            "مقدار",
            "روش",
            "اعتبارسنجی Python",
            "اطمینان",
            "محدودیت‌ها",
        ],
        [
            [
                record.evidence_id,
                record.claim_type,
                record.statement,
                record.source,
                record.source_address or "—",
                record.value or "—",
                record.method or "—",
                record.validation or "—",
                f"{record.confidence:.2f}",
                "؛ ".join(record.limitations) or "—",
            ]
            for record in content.evidence
        ],
        caption="هر نتیجه تحلیلی به شناسه شاهد و نشانی منبع آن متصل است.",
    )
    row = _write_table(worksheet, table, font_name=font_name)
    for extra in _table_for_sheet(content, "ثبت شواهد"):
        row = _write_table(worksheet, extra, start_row=row, font_name=font_name)
    return row


def _write_charts(
    workbook: Any, content: ReportContent, *, font_name: str = "B Nazanin"
) -> tuple[int, list[str]]:
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.chart.label import DataLabelList
    from openpyxl.styles import Alignment, Font

    chart_sheet = workbook.create_sheet("نمودارها")
    chart_sheet.sheet_view.rightToLeft = True
    row = _write_title(
        chart_sheet,
        "نمودارهای گزارش",
        "هر نمودار از مقادیر تأییدشده Python ساخته شده و منبع آن ثبت شده است.",
        font_name=font_name,
    )
    data_sheet = workbook.create_sheet("داده نمودارها")
    data_sheet.sheet_view.rightToLeft = True
    data_sheet.sheet_state = "hidden"
    data_row = 1
    written = 0
    warnings: list[str] = []
    for chart_index, chart in enumerate(content.charts, start=1):
        if not chart.series:
            continue
        data_sheet.cell(row=data_row, column=1, value="دسته")
        for series_index, series in enumerate(chart.series, start=2):
            data_sheet.cell(row=data_row, column=series_index, value=series.name)
        for category_index, category in enumerate(chart.categories, start=1):
            data_sheet.cell(row=data_row + category_index, column=1, value=category)
            for series_index, series in enumerate(chart.series, start=2):
                value = series.values[category_index - 1] if category_index - 1 < len(series.values) else None
                data_sheet.cell(
                    row=data_row + category_index,
                    column=series_index,
                    value=float(value) if value is not None else None,
                )
        data = Reference(
            data_sheet,
            min_col=2,
            min_row=data_row,
            max_col=1 + len(chart.series),
            max_row=data_row + len(chart.categories),
        )
        categories = Reference(
            data_sheet,
            min_col=1,
            min_row=data_row + 1,
            max_row=data_row + len(chart.categories),
        )
        excel_chart = LineChart() if chart.kind == "line" else BarChart()
        if chart.kind == "bar":
            excel_chart.type = "bar"
        excel_chart.style = 10
        excel_chart.title = chart.title
        excel_chart.y_axis.title = chart.unit or "مقدار"
        excel_chart.x_axis.title = "دسته"
        excel_chart.height = 8
        excel_chart.width = 18
        excel_chart.legend.position = "b"
        excel_chart.dataLabels = DataLabelList()
        excel_chart.dataLabels.showVal = True
        excel_chart.add_data(data, titles_from_data=True)
        excel_chart.set_categories(categories)
        chart_sheet.add_chart(excel_chart, f"A{row}")
        chart_sheet.cell(row=row, column=1, value=f"نمودار {chart_index}: {chart.title}").font = Font(
            name=font_name, size=11, bold=True
        )
        chart_sheet.cell(row=row, column=1).alignment = Alignment(horizontal="right", readingOrder=2)
        note_row = row + 17
        source = "؛ ".join(
            item
            for item in (
                chart.source_note,
                (
                    f"نشانی منبع: {chart.source_sheet or '—'} {chart.source_address}".strip()
                    if chart.source_sheet or chart.source_address
                    else ""
                ),
            )
            if item
        )
        if source:
            chart_sheet.cell(row=note_row, column=1, value=source).font = Font(
                name=font_name, size=9, italic=True, color="555555"
            )
        if chart.statistical_note:
            chart_sheet.cell(row=note_row + 1, column=1, value=chart.statistical_note).font = Font(
                name=font_name, size=9, italic=True, color="555555"
            )
        row = note_row + 3
        data_row = data_row + len(chart.categories) + 3
        written += 1
    if written == 0:
        chart_sheet.cell(
            row=row,
            column=1,
            value="برای داده فعلی نمودار معتبری ساخته نشد؛ نمودار نمایشی تولید نمی‌شود.",
        ).font = Font(name=font_name, size=10, color="B45F06")
        warnings.append("هیچ نمودار معتبری برای داده فعلی ساخته نشد.")
    return written, warnings


def _table_for_sheet(content: ReportContent, sheet: str) -> list[ReportTable]:
    return [table for table in content.tables if table.excel_sheet == sheet]


def _write_summary(
    worksheet: Any, content: ReportContent, *, font_name: str = "B Nazanin"
) -> int:
    from openpyxl.styles import Alignment, Font

    row = _write_title(
        worksheet,
        content.title,
        content.subtitle or "خلاصه مدیریتی گزارش",
        font_name=font_name,
    )
    worksheet.cell(row=row, column=1, value="تاریخ گزارش").font = Font(name=font_name, bold=True)
    worksheet.cell(row=row, column=2, value=content.generated_at)
    row += 1
    worksheet.cell(row=row, column=1, value="تعداد منابع").font = Font(name=font_name, bold=True)
    worksheet.cell(row=row, column=2, value=len(content.sources))
    row += 1
    worksheet.cell(row=row, column=1, value="تعداد شواهد").font = Font(name=font_name, bold=True)
    worksheet.cell(row=row, column=2, value=len(content.evidence))
    row += 2
    for heading, lines in (
        ("خلاصه اجرایی", content.executive_summary),
        ("نتیجه‌گیری", content.conclusions),
        ("پیشنهادها", content.recommendations),
        ("هشدارها", content.warnings),
    ):
        if not lines:
            continue
        worksheet.cell(row=row, column=1, value=heading).font = Font(
            name=font_name, size=12, bold=True, color=_HEADER_FILL
        )
        row += 1
        for text in lines:
            cell = worksheet.cell(row=row, column=1, value=str(text))
            cell.font = Font(name=font_name, size=10)
            cell.alignment = Alignment(horizontal="right", wrap_text=True, readingOrder=2)
            worksheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
            row += 1
        row += 1
    for table in _table_for_sheet(content, "خلاصه مدیریتی"):
        row = _write_table(worksheet, table, start_row=row, font_name=font_name)
    return row


def _write_validation(
    worksheet: Any, content: ReportContent, *, font_name: str = "B Nazanin"
) -> int:
    from openpyxl.styles import Alignment, Font

    row = _write_title(
        worksheet,
        "اعتبارسنجی و هشدارها",
        "این برگه فقط موارد غیرقبول، هشدارها و روایت‌های تأییدنشده را ثبت می‌کند.",
        font_name=font_name,
    )
    worksheet.cell(row=row, column=1, value="وضعیت دروازه کیفیت").font = Font(
        name=font_name, bold=True
    )
    gate = content.quality_gate or {}
    gate_status = str(gate.get("status", "—") or "—")
    gate_label = {
        "PASS": "قبول",
        "WARNING": "هشدار",
        "FAIL": "رد",
        "pass": "قبول",
        "warning": "هشدار",
        "fail": "رد",
    }.get(gate_status, gate_status)
    worksheet.cell(row=row, column=2, value=gate_label)
    row += 2
    for table in _table_for_sheet(content, "اعتبارسنجی و هشدارها"):
        row = _write_table(worksheet, table, start_row=row, font_name=font_name)
    if content.warnings:
        worksheet.cell(row=row, column=1, value="هشدارها").font = Font(
            name=font_name, size=12, bold=True, color=_HEADER_FILL
        )
        row += 1
        for text in content.warnings:
            worksheet.cell(row=row, column=1, value=str(text)).alignment = Alignment(
                horizontal="right", wrap_text=True, readingOrder=2
            )
            worksheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
            row += 1
    if content.unverified_narrative:
        row += 1
        worksheet.cell(row=row, column=1, value="روایت‌های تأییدنشده (حذف‌شده از گزارش)").font = Font(
            name=font_name, size=12, bold=True, color="B45F06"
        )
        row += 1
        for text in content.unverified_narrative:
            worksheet.cell(row=row, column=1, value=str(text)).alignment = Alignment(
                horizontal="right", wrap_text=True, readingOrder=2
            )
            worksheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
            row += 1
    return row


def _save_atomic(workbook: Any, output: Path) -> None:
    import os

    output.parent.mkdir(parents=True, exist_ok=True)
    handle, temp_name = tempfile.mkstemp(
        prefix=f".{output.stem}-", suffix=".xlsx", dir=str(output.parent)
    )
    # Windows cannot unlink the temporary file while mkstemp's descriptor is open.
    os.close(handle)
    try:
        Path(temp_name).unlink(missing_ok=True)
        workbook.save(temp_name)
        Path(temp_name).replace(output)
    finally:
        try:
            Path(temp_name).unlink(missing_ok=True)
        except OSError:
            pass


class XlsxReportWriter:
    """Write the analytical Excel workbook from the same validated content."""

    def __init__(
        self,
        *,
        font_family: str | None = None,
        fallback_font: str | None = None,
        available_fonts: Any = None,
    ) -> None:
        if available_fonts is None:
            available_fonts = default_installed_fonts()
        self._font = resolve_docx_font(
            available_fonts,
            primary=font_family or DEFAULT_PRIMARY_FONT,
            fallback=fallback_font or DEFAULT_FALLBACK_FONT,
        )
        self._font_name = self._font.chosen

    def build(self, content: ReportContent, output_path: Path | str) -> XlsxReportResult:
        content.ensure_valid()
        output = ensure_extension_matches(Path(output_path), OutputFormat.XLSX)
        try:
            from openpyxl import Workbook, load_workbook
        except ImportError as exc:  # pragma: no cover - optional dependency branch
            raise ReportFormatError("برای تولید گزارش Excel، کتابخانه openpyxl نصب نیست.") from exc
        workbook = Workbook()
        workbook.remove(workbook.active)
        workbook.properties.title = content.title
        workbook.properties.creator = "Local Office AI Engine"
        sheets: list[str] = []
        rows_written = 0
        warnings: list[str] = []

        summary = workbook.create_sheet("خلاصه مدیریتی")
        summary.sheet_view.rightToLeft = True
        _write_summary(summary, content, font_name=self._font_name)
        sheets.append("خلاصه مدیریتی")

        source_tables = [
            table
            for table in content.tables
            if table.title == "ثبت منابع" or table.excel_sheet == "ثبت منابع"
        ]
        source_sheet = workbook.create_sheet("ثبت منابع")
        source_sheet.sheet_view.rightToLeft = True
        if source_tables:
            row = 1
            for table in source_tables:
                row = _write_table(
                    source_sheet, table, start_row=row, font_name=self._font_name
                )
        else:
            _write_title(
                source_sheet,
                "ثبت منابع",
                "منبعی برای این گزارش ثبت نشده است.",
                font_name=self._font_name,
            )
        sheets.append("ثبت منابع")

        raw_datasets = [dataset for dataset in content.datasets if dataset.kind == "raw"]
        raw_sheet = workbook.create_sheet("داده خام استخراج‌شده")
        raw_sheet.sheet_view.rightToLeft = True
        if raw_datasets:
            row = 1
            for dataset in raw_datasets:
                row = _write_dataset(
                    raw_sheet, dataset, font_name=self._font_name, start_row=row
                )
                rows_written += len(dataset.rows)
        else:
            _write_title(
                raw_sheet,
                "داده خام استخراج‌شده",
                "داده خامی برای این گزارش در دسترس نبود.",
                font_name=self._font_name,
            )
        sheets.append("داده خام استخراج‌شده")

        normalized_datasets = [
            dataset for dataset in content.datasets if dataset.kind == "normalized"
        ]
        normalized_sheet = workbook.create_sheet("داده نرمال‌شده")
        normalized_sheet.sheet_view.rightToLeft = True
        if normalized_datasets:
            row = 1
            for dataset in normalized_datasets:
                row = _write_dataset(
                    normalized_sheet, dataset, font_name=self._font_name, start_row=row
                )
                rows_written += len(dataset.rows)
        else:
            _write_title(
                normalized_sheet,
                "داده نرمال‌شده",
                "داده نرمال‌شده‌ای در دسترس نبود.",
                font_name=self._font_name,
            )
        sheets.append("داده نرمال‌شده")

        for sheet_name, table_sheet in (
            ("شاخص‌های آماری", "شاخص‌های آماری"),
            ("مقایسه چندمنبعی", "مقایسه چندمنبعی"),
            ("تحلیل دوره", "تحلیل دوره"),
            ("تحلیل روند", "تحلیل روند"),
        ):
            worksheet = workbook.create_sheet(sheet_name)
            worksheet.sheet_view.rightToLeft = True
            tables = _table_for_sheet(content, table_sheet)
            if tables:
                row = 1
                for table in tables:
                    row = _write_table(
                        worksheet, table, start_row=row, font_name=self._font_name
                    )
            else:
                _write_title(
                    worksheet,
                    sheet_name,
                    "برای این بخش داده معتبری شناسایی نشد.",
                    font_name=self._font_name,
                )
            sheets.append(sheet_name)

        chart_count, chart_warnings = _write_charts(
            workbook, content, font_name=self._font_name
        )
        sheets.append("نمودارها")
        warnings.extend(chart_warnings)

        validation = workbook.create_sheet("اعتبارسنجی و هشدارها")
        validation.sheet_view.rightToLeft = True
        _write_validation(validation, content, font_name=self._font_name)
        sheets.append("اعتبارسنجی و هشدارها")

        evidence = workbook.create_sheet("ثبت شواهد")
        evidence.sheet_view.rightToLeft = True
        _write_evidence(evidence, content, font_name=self._font_name)
        sheets.append("ثبت شواهد")

        for worksheet in workbook.worksheets:
            worksheet.sheet_view.rightToLeft = True

        _save_atomic(workbook, output)
        try:
            reopened = load_workbook(output, read_only=True, data_only=False)
            missing = [name for name in sheets if name not in reopened.sheetnames]
            reopened.close()
        except Exception as exc:  # noqa: BLE001 - openpyxl raises several parser errors; boundary: data-processing
            raise ReportFormatError(f"خروجی Excel ساخته شد اما بازخوانی نشد: {exc}") from exc
        if missing:
            raise ReportFormatError(
                "خروجی Excel برگه‌های لازم را ندارد: " + "، ".join(missing)
            )
        return XlsxReportResult(
            output_path=output,
            sheets_written=tuple(sheets),
            charts_written=chart_count,
            rows_written=rows_written,
            warnings=warnings,
            font=self._font.to_dict(),
        )
