"""One deterministic source for requested indicator comparisons.

Two existing views can prove a period comparison:

* :class:`PeriodIntegration` compares monthly metric columns across years.
* :class:`IndicatorPeriodReport` compares row-oriented indicators whose periods
  live in the column headers (``شاخص | 1403 | 1404``).

The request answer layer and the quality gate must see the same comparisons.
This module builds :class:`ComparisonAnswer` objects from both views, keeps the
cell address of each side, and never invents a percentage when the baseline is
missing or zero.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal
from typing import Any, Iterable

from local_office_ai.excel.normalization import normalize_digits, normalize_text

MAX_METRICS = 5
ZERO = Decimal("0")
HUNDRED = Decimal("100")


def format_number(value: Decimal | None) -> str:
    if value is None:
        return "—"
    if value == value.to_integral_value():
        return f"{int(value):,}"
    return f"{value.normalize():,f}"


def format_signed(value: Decimal | None) -> str:
    if value is None:
        return "—"
    text = format_number(abs(value))
    if value > 0:
        return f"+{text}"
    if value < 0:
        return f"-{text}"
    return text


def format_percent(value: Decimal | None) -> str:
    return "در دسترس نیست" if value is None else f"{value}%"


@dataclass
class ComparisonAnswer:
    """A verified two-period comparison with both source addresses."""

    metric: str
    base_period: str
    base_value: Decimal | None
    compare_period: str
    compare_value: Decimal | None
    difference: Decimal | None
    percent: Decimal | None
    direction: str
    base_source: str = ""
    compare_source: str = ""
    sheet: str = ""
    block: str = ""
    unit: str = ""
    role: str = "data"
    status: str = ""
    note: str = ""
    basis: str = ""
    months_used: list[str] = field(default_factory=list)

    @property
    def available(self) -> bool:
        return (
            self.base_value is not None
            and self.compare_value is not None
            and self.difference is not None
        )

    @property
    def identity(self) -> tuple[str, str, str]:
        return (
            normalize_text(normalize_digits(self.metric)),
            self.base_period,
            self.compare_period,
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "metric": self.metric,
            "base_period": self.base_period,
            "base_value": "" if self.base_value is None else format(self.base_value, "f"),
            "compare_period": self.compare_period,
            "compare_value": (
                "" if self.compare_value is None else format(self.compare_value, "f")
            ),
            "difference": "" if self.difference is None else format(self.difference, "f"),
            "percent": "" if self.percent is None else format(self.percent, "f"),
            "direction": self.direction,
            "base_source": self.base_source,
            "compare_source": self.compare_source,
            "sheet": self.sheet,
            "block": self.block,
            "unit": self.unit,
            "role": self.role,
            "status": self.status,
            "note": self.note,
            "basis": self.basis,
            "months_used": list(self.months_used),
        }


# --------------------------------------------------------------------------- #
# Period matrix helpers (kept here so the comparison layer owns them)
# --------------------------------------------------------------------------- #
def comparison_pair(intent: Any, integration: Any) -> tuple[str, str] | None:
    """Two comparable periods; years named in the request win."""

    named = [str(year) for year in getattr(intent, "years", []) or []]
    if len(named) >= 2:
        requested = [
            year for year in named if year in set(getattr(integration, "periods", []))
        ]
        if len(requested) < 2:
            return None
        ordered = sorted(dict.fromkeys(requested))
        pair = (ordered[0], ordered[1])
        if integration.series and any(
            series.compare(pair[0], pair[1]).months_used for series in integration.series
        ):
            return pair
        return None
    periods = integration.comparison_periods()
    if len(periods) < 2:
        return None
    return periods[-2], periods[-1]


def select_metrics(intent: Any, integration: Any) -> list[Any]:
    if intent is not None and getattr(intent, "matched_metrics", None):
        wanted = [normalize_text(name) for name in intent.matched_metrics]
        chosen: list[Any] = []
        for item in integration.series:
            normal = normalize_text(item.metric)
            if any(name == normal or name in normal or normal in name for name in wanted):
                chosen.append(item)
        if chosen:
            return chosen[:MAX_METRICS]
    headline = integration.headline_metric()
    ordered = list(integration.series)
    if headline is not None and headline in ordered:
        ordered.remove(headline)
        ordered.insert(0, headline)
    return ordered[:MAX_METRICS]


def _direction(difference: Decimal | None) -> str:
    if difference is None:
        return "قابل مقایسه نیست"
    if difference > 0:
        return "افزایش"
    if difference < 0:
        return "کاهش"
    return "بدون تغییر"


def _percent(difference: Decimal, base: Decimal) -> Decimal | None:
    if base == ZERO:
        return None
    return (difference / abs(base) * HUNDRED).quantize(Decimal("0.01"))


def _cell_source(sheet: str, address: str, fallback: str = "") -> str:
    if sheet and address:
        return f"{sheet}!{address}"
    return address or fallback


def _series_source(series: Any, period: str, months: Iterable[str]) -> str:
    parts: list[str] = []
    for month in months:
        cell = series.cell(period, month)
        if cell is None:
            continue
        address = getattr(cell, "total_address", "") or "جمع ستون"
        parts.append(
            _cell_source(
                str(getattr(cell, "source", "") or ""),
                address,
                f"جمع ماهانه دوره {period}",
            )
        )
    return "؛ ".join(parts) or f"جمع ماهانه دوره {period}"


def _from_period_integration(
    intent: Any,
    integration: Any,
    metrics: Iterable[Any] | None,
) -> list[ComparisonAnswer]:
    if integration is None or not getattr(integration, "is_usable", False):
        return []
    pair = comparison_pair(intent, integration)
    if pair is None:
        return []
    period_a, period_b = pair
    chosen = list(metrics) if metrics is not None else select_metrics(intent, integration)
    answers: list[ComparisonAnswer] = []
    for series in chosen:
        change = series.compare(period_a, period_b)
        if change.difference is None or change.total_a is None or change.total_b is None:
            continue
        answers.append(
            ComparisonAnswer(
                metric=str(getattr(series, "metric", "") or ""),
                base_period=period_a,
                base_value=change.total_a,
                compare_period=period_b,
                compare_value=change.total_b,
                difference=change.difference,
                percent=change.percent,
                direction=change.direction,
                base_source=_series_source(series, period_a, change.months_used),
                compare_source=_series_source(series, period_b, change.months_used),
                note=change.note,
                basis="جمع ماه‌های مشترک و کامل",
                months_used=list(change.months_used),
            )
        )
    return answers


def _requested_indicator_pair(report: Any, intent: Any) -> tuple[str, str] | None:
    named = [str(year) for year in getattr(intent, "years", []) or []]
    if len(named) < 2:
        return None
    present = [
        year for year in named if year in set(getattr(report, "periods", []) or [])
    ]
    if len(present) < 2:
        return None
    ordered = sorted(dict.fromkeys(present))
    return ordered[0], ordered[1]


def _indicator_comparisons(report: Any, intent: Any) -> list[ComparisonAnswer]:
    if report is None:
        return []
    named_years = [str(year) for year in getattr(intent, "years", []) or []]
    pair = _requested_indicator_pair(report, intent)
    if pair is None and len(named_years) >= 2:
        return []
    answers: list[ComparisonAnswer] = []
    if pair is not None:
        period_a, period_b = pair
        grouped: dict[tuple[str, str, str], list[Any]] = {}
        for observation in getattr(report, "observations", []) or []:
            key = (
                str(getattr(observation, "source", "") or ""),
                str(getattr(observation, "indicator", "") or ""),
                str(getattr(observation, "unit", "") or ""),
            )
            grouped.setdefault(key, []).append(observation)
        for (_source, indicator, _unit), items in grouped.items():
            base = next((item for item in items if item.period == period_a), None)
            current = next((item for item in items if item.period == period_b), None)
            if base is None or current is None:
                continue
            if base.value is None or current.value is None:
                continue
            difference = current.value - base.value
            answers.append(
                ComparisonAnswer(
                    metric=indicator,
                    base_period=period_a,
                    base_value=base.value,
                    compare_period=period_b,
                    compare_value=current.value,
                    difference=difference,
                    percent=_percent(difference, base.value),
                    direction=_direction(difference),
                    base_source=_cell_source(base.sheet, base.address, base.source),
                    compare_source=_cell_source(
                        current.sheet, current.address, current.source
                    ),
                    sheet=base.sheet or current.sheet,
                    block=base.block or current.block,
                    unit=base.unit or current.unit,
                    role="total" if "total" in {base.role, current.role} else "data",
                    status="compared" if base.value != ZERO else "zero_baseline",
                    note=(
                        ""
                        if base.value != ZERO
                        else "مبنا صفر است؛ درصد تغییر محاسبه نمی‌شود."
                    ),
                    basis="مقدار دو سلول هم‌ردیف در دو دوره",
                )
            )
        answers.sort(key=lambda item: (item.sheet, item.block, item.metric))
        return answers
    for item in getattr(report, "comparisons", []) or []:
        if item.previous is None or item.current is None:
            continue
        answers.append(
            ComparisonAnswer(
                metric=str(getattr(item, "indicator", "") or ""),
                base_period=str(getattr(item, "previous_period", "") or ""),
                base_value=item.previous,
                compare_period=str(getattr(item, "current_period", "") or ""),
                compare_value=item.current,
                difference=item.difference,
                percent=item.percent,
                direction=item.direction,
                base_source=_cell_source(
                    str(getattr(item, "sheet", "") or ""),
                    str(getattr(item, "previous_address", "") or ""),
                    str(getattr(item, "source", "") or ""),
                ),
                compare_source=_cell_source(
                    str(getattr(item, "sheet", "") or ""),
                    str(getattr(item, "current_address", "") or ""),
                    str(getattr(item, "source", "") or ""),
                ),
                sheet=str(getattr(item, "sheet", "") or ""),
                block=str(getattr(item, "block", "") or ""),
                unit=str(getattr(item, "unit", "") or ""),
                role=str(getattr(item, "role", "data") or "data"),
                status=str(getattr(item, "status", "") or ""),
                note=str(getattr(item, "note", "") or ""),
                basis="مقدار دو سلول هم‌ردیف در دو دوره",
            )
        )
    return answers


def build_comparison_answers(
    analysis: Any,
    *,
    intent: Any = None,
    integration: Any = None,
    metrics: Iterable[Any] | None = None,
) -> list[ComparisonAnswer]:
    """Every valid comparison from the period matrix and row indicators."""

    if analysis is None:
        return []
    if integration is None:
        integration = getattr(analysis, "integration", None)
    if intent is None:
        intent = getattr(analysis, "request_intent", None)

    combined: list[ComparisonAnswer] = []
    # Row indicators carry exact cell addresses, so they win a duplicate.
    combined.extend(
        _indicator_comparisons(getattr(analysis, "indicator_periods", None), intent)
    )
    seen = {item.identity for item in combined}
    for item in _from_period_integration(intent, integration, metrics):
        if item.identity in seen:
            continue
        combined.append(item)
        seen.add(item.identity)
    return combined
