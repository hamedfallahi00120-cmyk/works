"""Deterministic report charts built only from validated analysis values.

A chart is a presentation of numbers Python already calculated.  This module
never invents a category, a value or a series: when the analysis has no real
data for a chart, no chart is produced.  The same :class:`ReportChart` objects
feed the Word and Excel renderers, so both outputs display identical figures.
"""

from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from typing import Any, Iterable

from local_office_ai.excel.normalization import normalize_digits


def _decimal(value: Any) -> Decimal | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    try:
        return Decimal(str(value).replace(",", "").replace("٬", ""))
    except (InvalidOperation, ValueError):
        return None


def decimal_text(value: Decimal | None) -> str:
    if value is None:
        return "در دسترس نبود"
    text = f"{value:,f}"
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    return text or "0"


def safe_token(value: str) -> str:
    text = normalize_digits(str(value or "")).strip()
    token = "".join(char if char.isalnum() else "_" for char in text)
    return token.strip("_")[:48] or "chart"


@dataclass(frozen=True)
class ChartSeries:
    name: str
    values: tuple[Decimal | None, ...]

    def to_dict(self) -> dict[str, Any]:
        return {
            "name": self.name,
            "values": [decimal_text(value) if value is not None else None for value in self.values],
        }


@dataclass
class ReportChart:
    """One real chart: categories, one or more series, unit and source."""

    chart_id: str
    title: str
    kind: str
    categories: list[str]
    series: list[ChartSeries]
    unit: str = ""
    source_note: str = ""
    evidence_id: str = ""
    source_sheet: str = ""
    source_address: str = ""
    caption: str = ""
    statistical_note: str = ""
    excel_sheet: str = "نمودارها"

    @property
    def has_data(self) -> bool:
        return any(value is not None for item in self.series for value in item.values)

    @property
    def series_names(self) -> list[str]:
        return [item.name for item in self.series]

    def data_rows(self) -> list[list[Any]]:
        rows: list[list[Any]] = []
        for index, category in enumerate(self.categories):
            row: list[Any] = [category]
            for item in self.series:
                row.append(item.values[index] if index < len(item.values) else None)
            rows.append(row)
        return rows

    def value_texts(self) -> list[str]:
        return [
            decimal_text(value)
            for item in self.series
            for value in item.values
            if value is not None
        ]

    def validate(self) -> list[str]:
        errors: list[str] = []
        if not self.title.strip():
            errors.append("عنوان نمودار خالی است.")
        if self.kind not in {"column", "bar", "line"}:
            errors.append(f"نوع نمودار «{self.kind}» پشتیبانی نمی‌شود.")
        if len(self.categories) < 2:
            errors.append(f"نمودار «{self.title}» کمتر از دو دسته دارد.")
        if not self.series:
            errors.append(f"نمودار «{self.title}» سری داده ندارد.")
        for item in self.series:
            if len(item.values) != len(self.categories):
                errors.append(f"سری «{item.name}» با دسته‌های نمودار هم‌طول نیست.")
            if not any(value is not None for value in item.values):
                errors.append(f"سری «{item.name}» هیچ مقدار معتبری ندارد.")
        if not self.has_data:
            errors.append(f"نمودار «{self.title}» هیچ داده واقعی ندارد.")
        return errors

    def ensure_valid(self) -> None:
        errors = self.validate()
        if errors:
            raise ValueError("نمودار معتبر نیست: " + "؛ ".join(errors))

    def to_dict(self) -> dict[str, Any]:
        return {
            "chart_id": self.chart_id,
            "title": self.title,
            "kind": self.kind,
            "categories": list(self.categories),
            "series": [item.to_dict() for item in self.series],
            "unit": self.unit,
            "source_note": self.source_note,
            "evidence_id": self.evidence_id,
            "source_sheet": self.source_sheet,
            "source_address": self.source_address,
            "caption": self.caption,
            "statistical_note": self.statistical_note,
            "excel_sheet": self.excel_sheet,
            "has_data": self.has_data,
        }


def _chart(
    *,
    chart_id: str,
    title: str,
    kind: str,
    categories: Iterable[str],
    series: Iterable[ChartSeries],
    unit: str = "",
    source_note: str = "",
    evidence_id: str = "",
    source_sheet: str = "",
    source_address: str = "",
) -> ReportChart | None:
    chart = ReportChart(
        chart_id=chart_id,
        title=title,
        kind=kind,
        categories=[str(item) for item in categories],
        series=list(series),
        unit=unit,
        source_note=source_note or "داده از تحلیل قطعی Python؛ هیچ مقدار ساختگی در نمودار نیست.",
        evidence_id=evidence_id,
        source_sheet=source_sheet,
        source_address=source_address,
        caption=f"نمودار {title}",
    )
    return chart if not chart.validate() else None


def _integration_charts(integration: Any) -> list[ReportChart]:
    charts: list[ReportChart] = []
    if integration is None or not getattr(integration, "is_usable", False):
        return charts
    headline = integration.headline_metric()
    period = integration.main_period()
    if headline is not None:
        months = [month for month in headline.months(period) if headline.cell(period, month)]
        values: list[Decimal | None] = []
        categories: list[str] = []
        first_cell = None
        for month in months:
            cell = headline.cell(period, month)
            if cell is None:
                continue
            first_cell = first_cell or cell
            categories.append(month if cell.complete else f"{month} (ناقص)")
            values.append(cell.total)
        if len(categories) >= 2 and any(value is not None for value in values):
            chart = _chart(
                chart_id=f"chart.monthly.{safe_token(headline.metric)}",
                title=f"روند ماهانه «{headline.metric}» — دوره {period}",
                kind="column",
                categories=categories,
                series=[ChartSeries(headline.metric, tuple(values))],
                unit="",
                evidence_id="CHART-MONTHLY",
                source_sheet=getattr(first_cell, "source", "") if first_cell else "",
                source_address=getattr(first_cell, "total_address", "") if first_cell else "",
            )
            if chart is not None:
                charts.append(chart)

    for metric in list(getattr(integration, "metrics", []) or [])[:4]:
        periods = [item for item in metric.periods() if metric.total(item) is not None]
        if len(periods) < 2:
            continue
        values = [metric.total(item) for item in periods]
        if not any(value is not None for value in values):
            continue
        chart = _chart(
            chart_id=f"chart.period.{safe_token(metric.metric)}",
            title=f"مقایسه دوره‌ای «{metric.metric}»",
            kind="bar",
            categories=periods,
            series=[ChartSeries(metric.metric, tuple(values))],
            evidence_id="CHART-PERIOD",
        )
        if chart is not None:
            charts.append(chart)
    return charts


def _generic_charts(generic: Any) -> list[ReportChart]:
    charts: list[ReportChart] = []
    if generic is None:
        return charts
    for group in list(getattr(generic, "groups", []) or [])[:3]:
        values = [
            (str(getattr(item, "label", "") or "—"), _decimal(getattr(item, "total", None)))
            for item in list(getattr(group, "groups", []) or [])
        ]
        values = [item for item in values if item[1] is not None]
        values.sort(key=lambda item: abs(item[1] or Decimal(0)), reverse=True)
        values = values[:8]
        if len(values) < 2:
            continue
        chart = _chart(
            chart_id=f"chart.group.{safe_token(getattr(group, 'group_header', 'group'))}",
            title=f"جمع «{getattr(group, 'measure_header', 'مقدار')}» به تفکیک «{getattr(group, 'group_header', 'گروه')}»",
            kind="bar",
            categories=[item[0] for item in values],
            series=[ChartSeries(str(getattr(group, "measure_header", "مقدار")), tuple(item[1] for item in values))],
            evidence_id="CHART-GROUP",
        )
        if chart is not None:
            charts.append(chart)

    for trend in list(getattr(generic, "trends", []) or [])[:2]:
        points = [
            (str(getattr(point, "period_label", "") or getattr(point, "period", "")), _decimal(getattr(point, "total", None)))
            for point in list(getattr(trend, "points", []) or [])
        ]
        points = [item for item in points if item[1] is not None]
        if len(points) < 2:
            continue
        chart = _chart(
            chart_id=f"chart.trend.{safe_token(getattr(trend, 'measure_header', 'trend'))}",
            title=f"روند «{getattr(trend, 'measure_header', 'مقدار')}» بر پایه «{getattr(trend, 'date_header', 'تاریخ')}»",
            kind="line",
            categories=[item[0] for item in points],
            series=[ChartSeries(str(getattr(trend, "measure_header", "مقدار")), tuple(item[1] for item in points))],
            evidence_id="CHART-TREND",
        )
        if chart is not None:
            charts.append(chart)
    return charts


def _multi_source_charts(report: Any) -> list[ReportChart]:
    charts: list[ReportChart] = []
    if report is None:
        return charts
    grouped: dict[str, list[Any]] = {}
    for comparison in list(getattr(report, "comparisons", []) or []):
        if getattr(comparison, "kind", "") != "shared_indicator":
            continue
        grouped.setdefault(str(getattr(comparison, "indicator", "") or "—"), []).append(comparison)
    for indicator, comparisons in list(grouped.items())[:4]:
        categories: list[str] = []
        values: list[Decimal | None] = []
        for comparison in comparisons[:6]:
            source = str(getattr(comparison, "source_a", "") or "—")
            period = str(getattr(comparison, "period_a", "") or "")
            categories.append(f"{source} {period}".strip())
            values.append(_decimal(getattr(comparison, "value_a", None)))
            if getattr(comparison, "value_b", None) is not None:
                source_b = str(getattr(comparison, "source_b", "") or "—")
                period_b = str(getattr(comparison, "period_b", "") or "")
                categories.append(f"{source_b} {period_b}".strip())
                values.append(_decimal(getattr(comparison, "value_b", None)))
        if len(categories) < 2 or not any(value is not None for value in values):
            continue
        chart = _chart(
            chart_id=f"chart.source.{safe_token(indicator)}",
            title=f"مقایسه منبعی شاخص «{indicator}»",
            kind="bar",
            categories=categories,
            series=[ChartSeries(indicator, tuple(values))],
            evidence_id="CHART-SOURCE",
            source_note="فقط مقایسه‌های مجاز/قابل بررسی چندمنبعی نمایش داده می‌شود؛ جمع بین منابع انجام نشده است.",
        )
        if chart is not None:
            charts.append(chart)
    return charts


def build_report_charts(analysis: Any, *, max_charts: int = 8) -> list[ReportChart]:
    """Build charts from real analysis values only, in a stable order."""

    if analysis is None:
        return []
    candidates: list[ReportChart] = []
    candidates.extend(_integration_charts(getattr(analysis, "integration", None)))
    candidates.extend(_generic_charts(getattr(analysis, "generic", None)))
    candidates.extend(_multi_source_charts(getattr(analysis, "multi_source", None)))
    result: list[ReportChart] = []
    seen: set[str] = set()
    for chart in candidates:
        if chart.chart_id in seen or chart.title in seen:
            continue
        seen.add(chart.chart_id)
        seen.add(chart.title)
        result.append(chart)
        if len(result) >= max_charts:
            break
    return result
