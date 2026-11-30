"""Compare one indicator across reporting periods inside a row-oriented block.

Administrative workbooks often place indicators in rows and one column per
reporting year (``شاخص | 1404 | 1405``).  The period matrix
(:mod:`period_integration`) reads the opposite shape: metrics in columns and a
month per worksheet, so it cannot compare two year columns without summing
unrelated indicators.

The observations themselves come from
:mod:`local_office_ai.excel.indicator_observations`, the canonical model for
row-oriented indicators.  That model also extracts a single measure column
(``نوع شاخص | تعداد``); this module only pairs the same observation across
periods.  An indicator comparison never adds one indicator to another.
Summary, percentage, difference and note rows are excluded by the shared row
classifier.  A missing value stays ``None``; a zero baseline yields
``percent=None``.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal
from difflib import SequenceMatcher
from typing import Any, Iterable

from local_office_ai.excel.indicator_observations import (
    AMBIGUITY_NONE,
    IndicatorObservation,
    cells_by_address as _cells_by_address,
    decimal_value as _decimal,
    period_label,
    period_sort_key as _period_sort_key,
    row_roles as _row_roles,
)
from local_office_ai.excel.normalization import normalize_digits, normalize_text

ZERO = Decimal("0")
HUNDRED = Decimal("100")

STATUS_COMPARED = "compared"
STATUS_PREVIOUS_MISSING = "previous_missing"
STATUS_CURRENT_MISSING = "current_missing"
STATUS_BOTH_MISSING = "both_missing"
STATUS_ZERO_BASELINE = "zero_baseline"

STATUS_FA = {
    STATUS_COMPARED: "مقایسه شد",
    STATUS_PREVIOUS_MISSING: "مقدار دوره قبل موجود نیست",
    STATUS_CURRENT_MISSING: "مقدار دوره جاری موجود نیست",
    STATUS_BOTH_MISSING: "هیچ یک از دو دوره مقدار ندارد",
    STATUS_ZERO_BASELINE: "مبنا صفر است؛ درصد تعریف نمی‌شود",
}


def _text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, Decimal):
        return format(value, "f")
    return str(value)


@dataclass
class IndicatorComparison:
    indicator: str
    measure: str
    previous_period: str
    current_period: str
    previous: Decimal | None
    current: Decimal | None
    previous_address: str = ""
    current_address: str = ""
    sheet: str = ""
    block: str = ""
    unit: str = ""
    scope: str = ""
    difference: Decimal | None = None
    percent: Decimal | None = None
    status: str = STATUS_COMPARED
    note: str = ""
    source: str = ""
    role: str = "data"
    row_label: str = ""

    @property
    def status_label(self) -> str:
        return STATUS_FA.get(self.status, self.status)

    @property
    def direction(self) -> str:
        if self.difference is None:
            return "قابل مقایسه نیست"
        if self.difference > 0:
            return "افزایش"
        if self.difference < 0:
            return "کاهش"
        return "بدون تغییر"

    def to_dict(self) -> dict[str, Any]:
        return {
            "indicator": self.indicator,
            "measure": self.measure,
            "row_label": self.row_label,
            "previous_period": self.previous_period,
            "current_period": self.current_period,
            "previous": _text(self.previous),
            "current": _text(self.current),
            "difference": _text(self.difference),
            "percent": _text(self.percent),
            "direction": self.direction,
            "status": self.status,
            "status_label": self.status_label,
            "sheet": self.sheet,
            "block": self.block,
            "unit": self.unit,
            "scope": self.scope,
            "previous_address": self.previous_address,
            "current_address": self.current_address,
            "note": self.note,
            "source": self.source,
            "role": self.role,
        }


@dataclass
class IndicatorPeriodReport:
    source: str = ""
    observations: list[IndicatorObservation] = field(default_factory=list)
    comparisons: list[IndicatorComparison] = field(default_factory=list)
    periods: list[str] = field(default_factory=list)
    excluded_rows: list[dict[str, Any]] = field(default_factory=list)
    blocked_blocks: list[dict[str, Any]] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def confirmed_observations(self) -> list[IndicatorObservation]:
        return [item for item in self.observations if item.is_definite]

    @property
    def ambiguous_observations(self) -> list[IndicatorObservation]:
        return [item for item in self.observations if not item.is_definite]

    @property
    def metric_names(self) -> list[str]:
        names: list[str] = []
        for item in self.confirmed_observations:
            if item.indicator and item.indicator not in names:
                names.append(item.indicator)
        return names

    def cross_source_comparison(self, label: str) -> IndicatorComparison | None:
        """Compare the earliest and latest period across two different files.

        This is a verification-only probe.  It refuses ties, a single file, a
        zero-period gap, same-period duplicates and mixed scopes, so it never
        pairs one file's previous period with another file's current period for
        the report itself.
        """

        key = normalize_text(normalize_digits(label))
        observations = [
            item
            for item in self.confirmed_observations
            if key
            and key
            in {
                normalize_text(normalize_digits(item.indicator)),
                normalize_text(normalize_digits(item.row_label)),
            }
            and item.value is not None
        ]
        if len({item.scope for item in observations}) > 1:
            return None
        by_period: dict[str, list[IndicatorObservation]] = {}
        for item in observations:
            by_period.setdefault(item.period, []).append(item)
        periods = sorted(by_period, key=_period_sort_key)
        if len(periods) < 2:
            return None
        previous_period, current_period = periods[0], periods[-1]
        previous = by_period[previous_period]
        current = by_period[current_period]
        if len(previous) != 1 or len(current) != 1:
            return None
        first, last = previous[0], current[0]
        if first.source == last.source:
            return None
        comparison = IndicatorComparison(
            indicator=first.indicator,
            measure=first.measure or last.measure,
            previous_period=previous_period,
            current_period=current_period,
            previous=first.value,
            current=last.value,
            previous_address=first.address,
            current_address=last.address,
            sheet=first.sheet,
            block=first.block,
            unit=first.unit or last.unit,
            scope=first.scope or last.scope,
            source=f"{first.source} → {last.source}",
            role="total" if "total" in {first.role, last.role} else "data",
            row_label=first.row_label or last.row_label,
            note=(
                "مقایسه بین دو فایل فقط برای تأیید checkpoint است؛ "
                "در گزارش به‌عنوان یک سری واحد استفاده نمی‌شود."
            ),
        )
        comparison.difference = last.value - first.value
        if first.value == ZERO:
            comparison.status = STATUS_ZERO_BASELINE
        else:
            comparison.percent = (
                comparison.difference / abs(first.value) * HUNDRED
            ).quantize(Decimal("0.01"))
            comparison.status = STATUS_COMPARED
        return comparison

    def exact_comparisons(self, label: str) -> list[IndicatorComparison]:
        key = normalize_text(normalize_digits(label))
        return [
            item
            for item in self.comparisons
            if key
            and key
            in {
                normalize_text(normalize_digits(item.indicator)),
                normalize_text(normalize_digits(item.row_label)),
            }
        ]

    def comparison(self, label: str) -> IndicatorComparison | None:
        """Find one indicator by normalized label, exact first then near match."""

        key = normalize_text(normalize_digits(label))
        exact = self.exact_comparisons(label)
        if len(exact) == 1:
            return exact[0]
        best: tuple[float, IndicatorComparison] | None = None
        for item in self.comparisons:
            candidates = {
                normalize_text(normalize_digits(item.indicator)),
                normalize_text(normalize_digits(item.row_label)),
            }
            score = max(
                (SequenceMatcher(None, key, candidate).ratio() for candidate in candidates),
                default=0.0,
            )
            if best is None or score > best[0]:
                best = (score, item)
        if best is not None and best[0] >= 0.85:
            return best[1]
        return None

    def values_for(self, label: str, period: str) -> IndicatorObservation | None:
        key = normalize_text(normalize_digits(label))
        for item in self.confirmed_observations:
            if (
                normalize_text(normalize_digits(item.indicator)) == key
                and item.period == period
            ):
                return item
        return None

    def to_dict(self) -> dict[str, Any]:
        return {
            "source": self.source,
            "periods": list(self.periods),
            "metric_names": self.metric_names,
            "observations": [item.to_dict() for item in self.observations],
            "comparisons": [item.to_dict() for item in self.comparisons],
            "excluded_rows": list(self.excluded_rows),
            "blocked_blocks": list(self.blocked_blocks),
            "warnings": list(self.warnings),
        }


def build_indicator_periods(
    analysis: Any,
    *,
    source: str = "",
    blocked_role: str = "",
    component_set: Any = None,
) -> IndicatorPeriodReport:
    """Compare row-oriented indicators across the periods of their columns."""

    from local_office_ai.excel.indicator_observations import (
        build_indicator_observations,
    )

    observations = build_indicator_observations(
        analysis, source=source, component_set=component_set
    )
    report = IndicatorPeriodReport(source=observations.source)
    report.observations = list(observations.observations)
    report.periods = list(observations.periods)
    report.excluded_rows = list(observations.excluded_rows)
    report.blocked_blocks = list(observations.blocked_blocks)
    report.warnings = list(observations.warnings)
    report.comparisons = _comparisons(report.observations)
    return report


def _comparisons(observations: list[IndicatorObservation]) -> list[IndicatorComparison]:
    grouped: dict[tuple[str, str, str, str], list[IndicatorObservation]] = {}
    for item in observations:
        if not item.is_definite or not item.comparison_eligible:
            continue
        # A comparison must stay inside one source and one scope: pooling two
        # files or two zones would pair unrelated values.
        grouped.setdefault(
            (item.source, item.indicator, item.unit, item.scope), []
        ).append(item)

    comparisons: list[IndicatorComparison] = []
    for (_source, indicator, unit, scope), items in grouped.items():
        periods = sorted({item.period for item in items}, key=_period_sort_key)
        if len(periods) < 2:
            continue
        previous_period, current_period = periods[0], periods[-1]
        previous = _first(items, previous_period)
        current = _first(items, current_period)
        comparison = IndicatorComparison(
            indicator=indicator,
            measure=previous.measure if previous else (current.measure if current else ""),
            previous_period=previous_period,
            current_period=current_period,
            previous=previous.value if previous else None,
            current=current.value if current else None,
            previous_address=previous.address if previous else "",
            current_address=current.address if current else "",
            sheet=previous.sheet if previous else (current.sheet if current else ""),
            block=previous.block if previous else (current.block if current else ""),
            unit=unit,
            scope=scope,
            source=(previous.source if previous else (current.source if current else "")),
            role=(
                "total"
                if any(item.role == "total" for item in items)
                else "data"
            ),
            row_label=(
                previous.row_label if previous else (current.row_label if current else "")
            ),
        )
        if previous is None or previous.value is None:
            comparison.status = (
                STATUS_BOTH_MISSING
                if current is None or current.value is None
                else STATUS_PREVIOUS_MISSING
            )
        elif current is None or current.value is None:
            comparison.status = STATUS_CURRENT_MISSING
        else:
            comparison.difference = current.value - previous.value
            if previous.value == ZERO:
                comparison.status = STATUS_ZERO_BASELINE
                comparison.note = "مبنا صفر است؛ درصد تغییر محاسبه نمی‌شود."
            else:
                comparison.percent = (
                    comparison.difference / abs(previous.value) * HUNDRED
                ).quantize(Decimal("0.01"))
                comparison.status = STATUS_COMPARED
        comparisons.append(comparison)
    comparisons.sort(key=lambda item: (item.sheet, item.block, item.indicator))
    return comparisons


def _first(items: list[IndicatorObservation], period: str) -> IndicatorObservation | None:
    for item in items:
        if item.period == period:
            return item
    return None


def combine_indicator_periods(
    reports: Iterable[IndicatorPeriodReport],
) -> IndicatorPeriodReport:
    combined = IndicatorPeriodReport(source="folder")
    for report in reports:
        combined.observations.extend(report.observations)
        combined.excluded_rows.extend(report.excluded_rows)
        combined.blocked_blocks.extend(report.blocked_blocks)
        combined.warnings.extend(
            warning for warning in report.warnings if warning not in combined.warnings
        )
    combined.periods = sorted(
        {item.period for item in combined.confirmed_observations if item.period},
        key=_period_sort_key,
    )
    combined.comparisons = _comparisons(combined.observations)
    return combined


__all__ = [
    "AMBIGUITY_NONE",
    "IndicatorComparison",
    "IndicatorObservation",
    "IndicatorPeriodReport",
    "build_indicator_periods",
    "combine_indicator_periods",
    "period_label",
]
