"""Bring the per-sheet (or per-file) periods into one comparable matrix.

A workbook that repeats the same table once per month is the normal shape of an
administrative report, yet every sheet on its own only answers "what happened
in this month".  This module merges those sheets into a single matrix — metric
x month x period — and recomputes every cell from the raw cells instead of
trusting the declared totals.

Rules kept from the rest of the engine:

* ``Decimal`` only; no float arithmetic.
* A cell that was not measured stays ``None``; it is never coerced to zero.
* An incomplete month is kept in the matrix but excluded from totals, means
  and rankings, and is named in ``excluded`` so the report can say why.
* Comparing two periods only uses months that exist in both, and lists the
  months that were left out.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from typing import Any, Iterable

from local_office_ai.core.logging_config import get_logger
from local_office_ai.core.models import ColumnRole, ValueKind
from local_office_ai.core.settings import Settings
from local_office_ai.excel.normalization import (
    gregorian_to_jalali,
    parse_value,
)
from local_office_ai.excel.period_alignment import NormalizedPeriod, parse_period
from local_office_ai.excel.month_rows import STATUS_RESOLVED as MONTH_ROWS_RESOLVED
from local_office_ai.excel.sheet_analyzer import JALALI_MONTHS, SheetGrid

LOGGER = get_logger(__name__)

ZERO = Decimal("0")
HUNDRED = Decimal("100")

MONTH_INDEX = {name: index for index, name in enumerate(JALALI_MONTHS, start=1)}

VERIFIED = "verified"
MISMATCH = "mismatch"
NOT_CHECKED = "not_checked"

ORIGIN_COLUMN = "column"
ORIGIN_ROW = "row"

_REF_RE = re.compile(
    r"(?:'([^']+)'|([^\s'!()=+*/\-]+))!\$?([A-Z]{1,3})\$?(\d+)"
)


@dataclass
class PeriodTotal:
    metric: str
    period: str
    month: str
    month_index: int | None
    source: str
    total: Decimal | None
    observations: int = 0
    complete: bool = True
    total_address: str = ""
    declared_total: Decimal | None = None
    verification: str = NOT_CHECKED
    note: str = ""
    # A monthly cell keeps a month name; a year/quarter sheet has no month
    # name and is bucketed by its period span (``year`` or ``1-3``).  The
    # bucket key pairs like-for-like positions across two periods.
    granularity: str = "month"
    bucket: str = ""
    bucket_index: int | None = None
    # ``column``: a cell whose total came from a measure column (the usual
    # month-per-sheet layout).  ``row``: a month label stored in a row, where
    # the cell is the observation itself and no independent column total exists.
    origin: str = ORIGIN_COLUMN

    @property
    def label(self) -> str:
        return f"{self.bucket or self.month} {self.period}".strip()

    def to_dict(self) -> dict[str, Any]:
        return {
            "metric": self.metric,
            "period": self.period,
            "month": self.month,
            "month_index": self.month_index,
            "granularity": self.granularity,
            "origin": self.origin,
            "bucket": self.bucket or self.month,
            "bucket_index": self.bucket_index,
            "source": self.source,
            "total": _text(self.total),
            "observations": self.observations,
            "complete": self.complete,
            "total_address": self.total_address,
            "declared_total": _text(self.declared_total),
            "verification": self.verification,
            "note": self.note,
        }


@dataclass
class ChangeResult:
    period_a: str
    period_b: str
    total_a: Decimal | None
    total_b: Decimal | None
    difference: Decimal | None = None
    percent: Decimal | None = None
    months_used: list[str] = field(default_factory=list)
    months_missing: list[str] = field(default_factory=list)
    incomplete_excluded: list[str] = field(default_factory=list)
    note: str = ""
    granularity: str = "month"
    buckets_used: list[str] = field(default_factory=list)
    buckets_missing: list[str] = field(default_factory=list)

    @property
    def direction(self) -> str:
        if self.difference is None:
            return "قابل محاسبه نیست"
        if self.difference > 0:
            return "افزایش"
        if self.difference < 0:
            return "کاهش"
        return "بدون تغییر"

    def to_dict(self) -> dict[str, Any]:
        return {
            "period_a": self.period_a,
            "period_b": self.period_b,
            "total_a": _text(self.total_a),
            "total_b": _text(self.total_b),
            "difference": _text(self.difference),
            "percent": _text(self.percent),
            "direction": self.direction,
            "months_used": list(self.months_used),
            "months_missing": list(self.months_missing),
            "incomplete_excluded": list(self.incomplete_excluded),
            "note": self.note,
            "granularity": self.granularity,
            "buckets_used": list(self.buckets_used),
            "buckets_missing": list(self.buckets_missing),
        }


@dataclass
class MetricSeries:
    metric: str
    cells: list[PeriodTotal] = field(default_factory=list)

    # -- lookups ------------------------------------------------------- #
    def periods(self) -> list[str]:
        return _ordered_periods({cell.period for cell in self.cells})

    def months(self, period: str | None = None) -> list[str]:
        cells = [cell for cell in self.cells if period is None or cell.period == period]
        known = {cell.month for cell in cells}
        return [name for name in JALALI_MONTHS if name in known]

    def cell(self, period: str, month: str) -> PeriodTotal | None:
        for cell in self.cells:
            if cell.period == period and cell.month == month:
                return cell
        return None

    def buckets(self, period: str | None = None) -> list[str]:
        """Bucket keys in order: month names, or ``year``/``1-3`` for y/q data."""

        seen: dict[str, int] = {}
        for cell in self.cells:
            if period is not None and cell.period != period:
                continue
            key = cell.bucket or cell.month
            if not key:
                continue
            index = cell.bucket_index if cell.bucket_index is not None else 999
            if key not in seen or index < seen[key]:
                seen[key] = index
        return [key for key, _ in sorted(seen.items(), key=lambda item: (item[1], item[0]))]

    def granularities(self) -> set[str]:
        return {cell.granularity for cell in self.cells if cell.total is not None}

    # -- aggregates ---------------------------------------------------- #
    def total(self, period: str, *, include_incomplete: bool = False) -> Decimal | None:
        values = [
            cell.total
            for cell in self.cells
            if cell.period == period
            and cell.total is not None
            and (include_incomplete or cell.complete)
        ]
        return sum(values, ZERO) if values else None

    def observations(self, period: str, *, include_incomplete: bool = False) -> int:
        return sum(
            cell.observations
            for cell in self.cells
            if cell.period == period and (include_incomplete or cell.complete)
        )

    def mean(self, period: str) -> Decimal | None:
        total = self.total(period)
        count = sum(
            1 for cell in self.cells if cell.period == period and cell.complete and cell.total is not None
        )
        if total is None or count == 0:
            return None
        return total / Decimal(count)

    def months_used(self, period: str) -> list[str]:
        return [
            cell.month
            for cell in self.cells
            if cell.period == period and cell.complete and cell.total is not None
        ]

    def excluded_incomplete(self, period: str) -> list[str]:
        return [
            cell.month for cell in self.cells if cell.period == period and not cell.complete
        ]

    def best(self, period: str) -> PeriodTotal | None:
        candidates = [
            cell for cell in self.cells if cell.period == period and cell.complete and cell.total is not None
        ]
        return max(candidates, key=lambda cell: cell.total or ZERO) if candidates else None

    def worst(self, period: str) -> PeriodTotal | None:
        candidates = [
            cell for cell in self.cells if cell.period == period and cell.complete and cell.total is not None
        ]
        return min(candidates, key=lambda cell: cell.total or ZERO) if candidates else None

    def month_changes(self, period: str) -> list[tuple[str, Decimal, Decimal | None, Decimal | None]]:
        """Month-over-month change inside one period, complete months only."""

        ordered = [
            cell
            for month in self.months(period)
            for cell in [self.cell(period, month)]
            if cell is not None and cell.complete and cell.total is not None
        ]
        result: list[tuple[str, Decimal, Decimal | None, Decimal | None]] = []
        previous: Decimal | None = None
        for cell in ordered:
            assert cell.total is not None
            if previous is None:
                result.append((cell.month, cell.total, None, None))
            else:
                difference = cell.total - previous
                percent = (
                    (difference / abs(previous) * HUNDRED).quantize(Decimal("0.01"))
                    if previous != ZERO
                    else None
                )
                result.append((cell.month, cell.total, difference, percent))
            previous = cell.total
        return result

    def compare(self, period_a: str, period_b: str) -> ChangeResult:
        cells_a_all = [cell for cell in self.cells if cell.period == period_a]
        cells_b_all = [cell for cell in self.cells if cell.period == period_b]
        if not self._is_monthly(cells_a_all + cells_b_all):
            return self._compare_buckets(period_a, period_b, cells_a_all, cells_b_all)
        cells_a = {cell.month: cell for cell in self.cells if cell.period == period_a}
        cells_b = {cell.month: cell for cell in self.cells if cell.period == period_b}
        months = [
            month
            for month in JALALI_MONTHS
            if month in cells_a and month in cells_b
        ]
        complete: list[str] = []
        incomplete: list[str] = []
        for month in months:
            left, right = cells_a[month], cells_b[month]
            if left.total is None or right.total is None:
                incomplete.append(month)
                continue
            if left.complete and right.complete:
                complete.append(month)
                continue
            # A partial month on both sides with the same number of observations
            # is still a like-for-like comparison; it is flagged, not dropped.
            if not left.complete and not right.complete and left.observations == right.observations:
                complete.append(month)
                continue
            incomplete.append(month)
        missing = [month for month in cells_a if month not in cells_b] + [
            month for month in cells_b if month not in cells_a
        ]
        if not complete:
            return ChangeResult(
                period_a=period_a,
                period_b=period_b,
                total_a=None,
                total_b=None,
                months_used=[],
                months_missing=_ordered_months(missing),
                incomplete_excluded=_ordered_months(incomplete),
                note="هیچ ماه مشترک و کاملی برای مقایسه دو دوره وجود ندارد.",
            )
        total_a = sum((cells_a[month].total for month in complete), ZERO)
        total_b = sum((cells_b[month].total for month in complete), ZERO)
        difference = total_b - total_a
        percent = (
            (difference / abs(total_a) * HUNDRED).quantize(Decimal("0.01"))
            if total_a != ZERO
            else None
        )
        partial = [
            month
            for month in complete
            if not cells_a[month].complete or not cells_b[month].complete
        ]
        note_parts = ["مقایسه فقط روی ماه‌های مشترک و هم‌پوشش انجام شد."]
        if partial:
            note_parts.append(
                "ماه ناقص با پوشش برابر در دو دوره لحاظ شد: " + "، ".join(partial) + "."
            )
        if incomplete:
            note_parts.append(
                "ماه ناقص کنار گذاشته شد: " + "، ".join(_ordered_months(incomplete)) + "."
            )
        if missing:
            note_parts.append(
                "ماه بدون داده در یک دوره: " + "، ".join(_ordered_months(set(missing))) + "."
            )
        return ChangeResult(
            period_a=period_a,
            period_b=period_b,
            total_a=total_a,
            total_b=total_b,
            difference=difference,
            percent=percent,
            months_used=complete,
            months_missing=_ordered_months(set(missing)),
            incomplete_excluded=_ordered_months(incomplete),
            note=" ".join(note_parts),
        )

    @staticmethod
    def _is_monthly(cells: list[PeriodTotal]) -> bool:
        if not cells:
            return True
        return all(cell.granularity == "month" and bool(cell.month) for cell in cells)

    def _compare_buckets(
        self,
        period_a: str,
        period_b: str,
        cells_a: list[PeriodTotal],
        cells_b: list[PeriodTotal],
    ) -> ChangeResult:
        """Compare year/quarter buckets without inventing a month series.

        The pairing key is the bucket label inside the period (``year`` or
        ``1-3``); the period provides the year.  A metric that exists in only one
        period keeps a ``None`` side and a ``WARNING``, never zero.
        """

        granularity = next(
            (cell.granularity for cell in [*cells_a, *cells_b] if cell.granularity), "period"
        )
        by_bucket_a: dict[str, list[PeriodTotal]] = {}
        by_bucket_b: dict[str, list[PeriodTotal]] = {}
        for cell in cells_a:
            by_bucket_a.setdefault(cell.bucket or cell.period, []).append(cell)
        for cell in cells_b:
            by_bucket_b.setdefault(cell.bucket or cell.period, []).append(cell)
        common = [
            bucket
            for bucket in self.buckets(period_a)
            if bucket in by_bucket_b
        ]
        missing = [bucket for bucket in by_bucket_a if bucket not in by_bucket_b] + [
            bucket for bucket in by_bucket_b if bucket not in by_bucket_a
        ]
        complete = [
            bucket
            for bucket in common
            if all(cell.total is not None and cell.complete for cell in by_bucket_a[bucket] + by_bucket_b[bucket])
        ]
        if not complete:
            return ChangeResult(
                period_a=period_a,
                period_b=period_b,
                total_a=None,
                total_b=None,
                months_missing=[],
                note="هیچ دوره مشترک و کاملی برای مقایسه سالانه/فصلی وجود ندارد.",
                granularity=granularity,
                buckets_used=[],
                buckets_missing=common or missing,
            )
        total_a = sum(
            (cell.total for bucket in complete for cell in by_bucket_a[bucket]),
            ZERO,
        )
        total_b = sum(
            (cell.total for bucket in complete for cell in by_bucket_b[bucket]),
            ZERO,
        )
        difference = total_b - total_a
        percent = (
            (difference / abs(total_a) * HUNDRED).quantize(Decimal("0.01"))
            if total_a != ZERO
            else None
        )
        note = (
            "مقایسه سالانه/فصلی فقط روی دوره‌های مشترک و کامل انجام شد؛ "
            "هیچ ماه یا بخشی از دوره به‌صورت ناقص جمع نشد."
        )
        if missing:
            note += " دوره بدون داده در یک طرف: " + "، ".join(missing) + "."
        return ChangeResult(
            period_a=period_a,
            period_b=period_b,
            total_a=total_a,
            total_b=total_b,
            difference=difference,
            percent=percent,
            months_used=complete,
            months_missing=[],
            note=note,
            granularity=granularity,
            buckets_used=complete,
            buckets_missing=missing,
        )

    def to_dict(self) -> dict[str, Any]:
        periods = self.periods()
        return {
            "metric": self.metric,
            "periods": periods,
            "cells": [cell.to_dict() for cell in self.cells],
            "totals": {period: _text(self.total(period)) for period in periods},
            "best": (
                {
                    period: (self.best(period).label if self.best(period) else None)
                    for period in periods
                }
            ),
            "worst": (
                {
                    period: (self.worst(period).label if self.worst(period) else None)
                    for period in periods
                }
            ),
            "comparisons": [
                self.compare(periods[index], periods[index + 1]).to_dict()
                for index in range(len(periods) - 1)
            ],
        }


@dataclass
class IntegrationCheck:
    code: str
    label: str
    status: str
    detail: str = ""
    affected: int = 0

    def to_dict(self) -> dict[str, Any]:
        return {
            "code": self.code,
            "label": self.label,
            "status": self.status,
            "detail": self.detail,
            "affected": self.affected,
        }


@dataclass
class PeriodIntegration:
    source_kind: str = "workbook"
    months: list[str] = field(default_factory=list)
    # Year/quarter data has no month names; bucket labels keep the comparison
    # position (``year``, ``1-3``) explicit instead of pretending to be monthly.
    buckets: list[str] = field(default_factory=list)
    granularity: str = "month"
    periods: list[str] = field(default_factory=list)
    series: list[MetricSeries] = field(default_factory=list)
    sources: list[str] = field(default_factory=list)
    excluded_sources: list[str] = field(default_factory=list)
    checks: list[IntegrationCheck] = field(default_factory=list)
    alignment: list[dict[str, Any]] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    verified_cells: int = 0
    mismatched_cells: int = 0
    missing_metric_records: int = 0
    # Periods whose label only covers one month: the label is not a real
    # comparison year in this workbook (a mislabelled or stub column).
    suspicious_periods: list[str] = field(default_factory=list)
    # Sheets whose months were stored as rows; each entry names the sheet, the
    # resolved year and the number of monthly cells it contributed.
    month_row_sources: list[str] = field(default_factory=list)

    # ------------------------------------------------------------------ #
    @property
    def metric_names(self) -> list[str]:
        return [item.metric for item in self.series]

    def metric(self, name: str) -> MetricSeries | None:
        for item in self.series:
            if item.metric == name:
                return item
        return None

    def select(self, names: Iterable[str] | None = None) -> list[MetricSeries]:
        if not names:
            return list(self.series)
        wanted = list(names)
        chosen = [item for item in self.series if item.metric in wanted]
        return chosen or list(self.series)

    def headline_metric(self) -> MetricSeries | None:
        """Largest cumulative volume in the newest period, by computed totals."""

        if not self.series:
            return None
        period = self.periods[-1] if self.periods else ""
        scored = [
            (item.total(period) if period else None, item) for item in self.series
        ]
        scored = [(value, item) for value, item in scored if value is not None]
        if not scored:
            return self.series[0]
        return max(scored, key=lambda pair: pair[0])[1]

    def period_months(self, period: str) -> list[str]:
        months = {
            cell.month
            for item in self.series
            for cell in item.cells
            if cell.period == period and cell.total is not None and cell.complete
        }
        return [name for name in JALALI_MONTHS if name in months]

    def period_buckets(self, period: str) -> list[str]:
        seen: dict[str, int] = {}
        for item in self.series:
            for cell in item.cells:
                if cell.period != period or cell.total is None or not cell.complete:
                    continue
                key = cell.bucket or cell.month
                if not key:
                    continue
                index = cell.bucket_index if cell.bucket_index is not None else 999
                if key not in seen or index < seen[key]:
                    seen[key] = index
        return [key for key, _ in sorted(seen.items(), key=lambda item: (item[1], item[0]))]

    def periods_summary(self) -> str:
        """Human label per period: month count plus a flag for partly covered periods."""

        if not self.periods:
            return "—"
        if not self.months:
            labels = []
            widest = max(len(self.period_buckets(period)) for period in self.periods)
            for period in self.periods:
                count = len(self.period_buckets(period))
                suffix = " — فقط بخشی از دوره‌ها" if 0 < count < widest else ""
                labels.append(f"{period} ({count} دوره{suffix})")
            return "، ".join(labels)
        widest = max(len(self.period_months(period)) for period in self.periods)
        labels = []
        for period in self.periods:
            months = len(self.period_months(period))
            suffix = " — فقط بخشی از برگه‌ها" if 0 < months < widest else ""
            labels.append(f"{period} ({months} ماه{suffix})")
        return "، ".join(labels)

    def period_observations(self, period: str) -> int:
        return sum(
            cell.observations
            for item in self.series
            for cell in item.cells
            if cell.period == period and cell.total is not None
        )

    def main_period(self) -> str:
        """Period with the widest month coverage, then the most observations."""

        if not self.periods:
            return ""
        return max(
            self.periods,
            key=lambda period: (
                len(self.period_months(period) or self.period_buckets(period)),
                self.period_observations(period),
                period,
            ),
        )

    def comparison_periods(self) -> list[str]:
        """The two periods that are actually comparable in this workbook."""

        if not self.months:
            substantial = [
                period for period in self.periods if self.period_buckets(period)
            ]
        else:
            substantial = [
                period
                for period in self.periods
                if len(self.period_months(period)) >= 2
            ]
        if len(substantial) < 2:
            return substantial
        return substantial[-2:]

    @property
    def is_usable(self) -> bool:
        has_positions = len(self.months) >= 2 or len(self.buckets) >= 2
        return has_positions and bool(self.series)

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_kind": self.source_kind,
            "months": list(self.months),
            "buckets": list(self.buckets),
            "granularity": self.granularity,
            "periods": list(self.periods),
            "sources": list(self.sources),
            "excluded_sources": list(self.excluded_sources),
            "verified_cells": self.verified_cells,
            "mismatched_cells": self.mismatched_cells,
            "missing_metric_records": self.missing_metric_records,
            "suspicious_periods": list(self.suspicious_periods),
            "month_row_sources": list(self.month_row_sources),
            "period_months": {period: self.period_months(period) for period in self.periods},
            "checks": [check.to_dict() for check in self.checks],
            "alignment": list(self.alignment),
            "warnings": list(self.warnings),
            "series": [item.to_dict() for item in self.series],
        }


# --------------------------------------------------------------------------- #
# Year / quarter helpers
# --------------------------------------------------------------------------- #
def _jalali_month_span(period: NormalizedPeriod) -> list[int]:
    if period.start is None or period.end is None:
        return []
    jy1, jm1, _ = gregorian_to_jalali(period.start.year, period.start.month, period.start.day)
    jy2, jm2, _ = gregorian_to_jalali(period.end.year, period.end.month, period.end.day)
    months: list[int] = []
    year, month = jy1, jm1
    while (year, month) <= (jy2, jm2) and len(months) < 12:
        months.append(month)
        month += 1
        if month > 12:
            month = 1
            year += 1
    return months


def _period_granularity(text: str) -> str:
    period = parse_period(text)
    if period is None or period.year is None:
        return ""
    if period.granularity == "year":
        return "year"
    if period.granularity == "range":
        span = _jalali_month_span(period)
        if len(span) == 3:
            return "quarter"
        if len(span) == 6:
            return "half_year"
        return "range"
    if period.granularity == "month":
        return "month"
    return period.granularity or "period"


def _bucket_key(text: str, granularity: str) -> str:
    period = parse_period(text)
    if period is None or period.year is None:
        return ""
    if granularity == "year":
        return "year"
    if granularity in {"quarter", "half_year", "range"}:
        span = _jalali_month_span(period)
        if span:
            return f"{min(span)}-{max(span)}"
        return granularity
    if period.month is not None:
        return f"{period.month:02d}"
    return granularity


def _bucket_index(text: str, granularity: str) -> int | None:
    period = parse_period(text)
    if period is None:
        return None
    if granularity == "year":
        return 1
    if period.month is not None:
        return period.month
    span = _jalali_month_span(period)
    return min(span) if span else None


def _sheet_period_info(sheet: Any) -> tuple[str, str, str, int | None]:
    """Return the sheet's own period label, granularity, bucket and index."""

    candidates = [str(item) for item in (getattr(sheet, "periods", []) or [])]
    candidates.extend(str(item) for item in (getattr(sheet, "sheet_years", []) or []))
    candidates.extend(str(item) for item in (getattr(sheet, "title_years", []) or []))
    for raw in candidates:
        granularity = _period_granularity(raw)
        if not granularity:
            continue
        bucket = _bucket_key(raw, granularity)
        if not bucket:
            continue
        period = parse_period(raw)
        label = str(raw)
        if period is not None and period.year is not None:
            label = str(period.year) if granularity == "year" else (period.label or raw)
        return label, granularity, bucket, _bucket_index(raw, granularity)
    return "", "", "", None


def _combine_granularity(values: Iterable[str]) -> str:
    present = {value for value in values if value}
    if not present:
        return "month"
    if len(present) == 1:
        return next(iter(present))
    return "mixed"


# --------------------------------------------------------------------------- #
# Builder
# --------------------------------------------------------------------------- #
class PeriodIntegrator:
    """Merge per-sheet period totals and verify every cell against raw data."""

    def __init__(self, settings: Settings) -> None:
        self.settings = settings

    def build(
        self,
        sheets: Iterable[Any],
        grids: dict[str, SheetGrid] | None = None,
        *,
        formulas: dict[str, Any] | None = None,
        source_kind: str = "workbook",
        component_set: Any = None,
    ) -> PeriodIntegration:
        grids = grids or {}
        formulas = formulas or {}
        sheets = list(sheets)
        integration = PeriodIntegration(source_kind=source_kind)
        series: dict[str, MetricSeries] = {}
        month_set: set[str] = set()
        bucket_set: set[str] = set()
        granularity_set: set[str] = set()
        period_set: set[str] = set()
        sources: list[str] = []
        checked = 0
        mismatched = 0

        for sheet in sheets:
            if getattr(sheet, "derived", False):
                integration.excluded_sources.append(sheet.sheet)
                continue
            if getattr(sheet, "row_oriented_periods", False):
                integration.excluded_sources.append(sheet.sheet)
                continue
            grid = grids.get(sheet.sheet)
            month_row_series = list(getattr(sheet, "month_rows", []) or [])
            for item in month_row_series:
                for warning in item.get("warnings", []) or []:
                    if warning not in integration.warnings:
                        integration.warnings.append(warning)
            # Only a resolved series replaces its column total; an ambiguous
            # month layout keeps the ordinary year bucket instead of dropping it.
            consumed_letters = {
                str(item.get("label_column") or "") for item in month_row_series
            }
            consumed_letters.update(
                str(item.get(key) or "")
                for item in month_row_series
                if item.get("status") == MONTH_ROWS_RESOLVED
                for key in ("column", "year_column")
            )
            month_row_added = self._add_month_rows(
                integration,
                sheet,
                grid,
                month_row_series,
                series,
                month_set,
                period_set,
                granularity_set,
            )
            month = getattr(sheet, "month", "") or ""
            month_index = getattr(sheet, "month_index", None)
            monthly = bool(month and month_index is not None)
            sheet_period, sheet_granularity, sheet_bucket, sheet_bucket_index = (
                _sheet_period_info(sheet)
            )
            if not monthly and not sheet_period and not month_row_added:
                if sheet.column_totals:
                    integration.excluded_sources.append(sheet.sheet)
                continue
            sources.append(sheet.sheet)
            completeness = not (
                getattr(sheet, "coverage", None) is not None
                and getattr(sheet.coverage, "incomplete_period", False)
            )
            total_row = (getattr(sheet, "summary_rows", {}) or {}).get("total", [])
            total_row_number = total_row[0] if total_row else 0
            for record in getattr(sheet, "column_totals", []) or []:
                period = str(record.get("period") or "")
                metric = str(record.get("metric") or "")
                total = record.get("total")
                letter = str(record.get("letter") or "")
                if not metric or letter == "":
                    continue
                # A month-row measure is already in the matrix month by month;
                # its annual column total would double count the same cells.
                if letter in consumed_letters:
                    continue
                cell_granularity = "month"
                cell_bucket = month
                cell_bucket_index = month_index
                if monthly:
                    if not period:
                        continue
                else:
                    period = period or sheet_period
                    cell_granularity = _period_granularity(period) or sheet_granularity
                    cell_bucket = _bucket_key(period, cell_granularity) or sheet_bucket
                    cell_bucket_index = _bucket_index(period, cell_granularity)
                    if cell_bucket_index is None:
                        cell_bucket_index = sheet_bucket_index
                if not period or not cell_bucket:
                    continue
                if isinstance(total, (int, float)) and not isinstance(total, bool):
                    total = Decimal(str(total))
                if total is not None and not isinstance(total, Decimal):
                    continue
                cell = PeriodTotal(
                    metric=metric,
                    period=period,
                    month=month,
                    month_index=month_index,
                    source=sheet.sheet,
                    total=total,
                    observations=int(record.get("count") or 0),
                    complete=completeness,
                    total_address=f"{letter}{total_row_number}" if total_row_number else "",
                    granularity=cell_granularity,
                    bucket=cell_bucket,
                    bucket_index=cell_bucket_index,
                )
                if grid is not None:
                    verification, recomputed = self._verify(
                        grid, sheet, letter, total, component_set=component_set
                    )
                    cell.verification = verification
                    checked += 1
                    if verification == MISMATCH:
                        mismatched += 1
                        cell.note = f"جمع بازمحاسبه‌شده {_text(recomputed)} با مجموع ثبت‌شده {_text(total)} یکسان نیست."
                if total_row_number and grid is not None:
                    declared = self._declared_total(grid, total_row_number, letter)
                    cell.declared_total = declared
                bucket = series.setdefault(metric, MetricSeries(metric=metric))
                bucket.cells.append(cell)
                granularity_set.add(cell_granularity)
                if monthly:
                    month_set.add(month)
                else:
                    bucket_set.add(cell_bucket)
                period_set.add(period)

        for bucket in series.values():
            bucket.cells.sort(
                key=lambda item: (
                    item.month_index if item.month_index is not None else 99,
                    item.bucket_index if item.bucket_index is not None else 99,
                    item.period,
                )
            )

        integration.months = [name for name in JALALI_MONTHS if name in month_set]
        integration.buckets = sorted(bucket_set)
        integration.granularity = _combine_granularity(granularity_set)
        integration.periods = _ordered_periods(period_set)
        newest = integration.periods[-1] if integration.periods else ""
        integration.series = sorted(
            series.values(),
            key=lambda item: (-(item.total(newest) or ZERO), item.metric),
        )
        integration.sources = sources
        integration.verified_cells = checked
        integration.mismatched_cells = mismatched
        integration.missing_metric_records = sum(
            1
            for bucket in integration.series
            for period in integration.periods
            if bucket.total(period) is None
        )
        integration.suspicious_periods = _suspicious_periods(integration)
        integration.alignment = self._summary_alignment(sheets, formulas)
        integration.checks = self._checks(integration)
        integration.warnings = self._warnings(integration)
        return integration

    def _add_month_rows(
        self,
        integration: PeriodIntegration,
        sheet: Any,
        grid: SheetGrid | None,
        month_row_series: list[dict[str, Any]],
        series: dict[str, MetricSeries],
        month_set: set[str],
        period_set: set[str],
        granularity_set: set[str],
    ) -> int:
        """Turn resolved month rows into monthly cells; return the cell count.

        A month row is one observed value, so its total is the cell value
        itself.  It is re-read from the grid and marked ``verified`` on the
        cell, but it is not counted as a recomputed column total: there is no
        independent period total behind it.
        """

        added = 0
        for item in month_row_series:
            if item.get("status") != MONTH_ROWS_RESOLVED:
                continue
            metric = str(item.get("metric") or "")
            year = str(item.get("year") or "")
            months = list(item.get("months") or [])
            if not metric or not year or not months:
                continue
            for month in months:
                total = _decimal_total(month.get("value"))
                if total is None:
                    continue
                name = str(month.get("month") or "")
                index = int(month.get("month_index") or 0) or None
                if not name:
                    continue
                address = str(month.get("address") or "")
                cell = PeriodTotal(
                    metric=metric,
                    period=year,
                    month=name,
                    month_index=index,
                    source=sheet.sheet,
                    total=total,
                    observations=1,
                    complete=True,
                    total_address=address,
                    origin=ORIGIN_ROW,
                    granularity="month",
                    bucket=name,
                    bucket_index=index,
                )
                if grid is not None:
                    cell.verification = self._verify_cell(grid, address, total)
                    if cell.verification == MISMATCH:
                        cell.note = "مقدار سلول با مقدار خوانده‌شده یکسان نیست."
                series.setdefault(metric, MetricSeries(metric=metric)).cells.append(cell)
                month_set.add(name)
                period_set.add(year)
                granularity_set.add("month")
                added += 1
            label = f"برگه «{sheet.sheet}» — سال {year}، {len(months)} ماه"
            if label not in integration.month_row_sources:
                integration.month_row_sources.append(label)
        return added

    @staticmethod
    def _verify_cell(grid: SheetGrid, address: str, expected: Decimal) -> str:
        """Re-read one cell by address and compare it with the recorded value."""

        match = re.fullmatch(r"([A-Z]{1,3})(\d+)", address or "")
        if not match:
            return NOT_CHECKED
        try:
            from openpyxl.utils import column_index_from_string

            column_index = column_index_from_string(match.group(1))
        except (ValueError, KeyError):
            return NOT_CHECKED
        parsed = parse_value(
            grid.value(int(match.group(2)), column_index), kind_hint=ValueKind.NUMBER
        )
        if not isinstance(parsed.value, Decimal):
            return NOT_CHECKED
        return VERIFIED if parsed.value == expected else MISMATCH

    def merge(self, integrations: Iterable[PeriodIntegration], *, source_kind: str = "folder") -> PeriodIntegration:
        """Combine already-built per-file integrations into one matrix."""

        merged = PeriodIntegration(source_kind=source_kind)
        buckets: dict[str, MetricSeries] = {}
        months: set[str] = set()
        period_buckets: set[str] = set()
        granularities: set[str] = set()
        periods: set[str] = set()
        for integration in integrations:
            for sheet in integration.excluded_sources:
                merged.excluded_sources.append(sheet)
            for name in integration.sources:
                merged.sources.append(name)
            granularities.add(integration.granularity)
            for bucket in integration.series:
                target = buckets.setdefault(bucket.metric, MetricSeries(metric=bucket.metric))
                target.cells.extend(bucket.cells)
                months.update(bucket.months())
                for cell in bucket.cells:
                    if cell.granularity != "month" and cell.bucket:
                        period_buckets.add(cell.bucket)
                periods.update(bucket.periods())
            for label in integration.month_row_sources:
                if label not in merged.month_row_sources:
                    merged.month_row_sources.append(label)
            merged.verified_cells += integration.verified_cells
            merged.mismatched_cells += integration.mismatched_cells
            merged.alignment.extend(integration.alignment)
            for warning in integration.warnings:
                if warning not in merged.warnings:
                    merged.warnings.append(warning)
        merged.series = list(buckets.values())
        merged.months = [name for name in JALALI_MONTHS if name in months]
        merged.buckets = sorted(period_buckets)
        merged.granularity = _combine_granularity(granularities)
        merged.periods = _ordered_periods(periods)
        merged.suspicious_periods = _suspicious_periods(merged)
        merged.checks = self._checks(merged)
        for warning in self._warnings(merged):
            if warning not in merged.warnings:
                merged.warnings.append(warning)
        return merged

    # ------------------------------------------------------------------ #
    @staticmethod
    def _verify(
        grid: SheetGrid,
        sheet: Any,
        letter: str,
        reported: Decimal | None,
        *,
        component_set: Any = None,
    ) -> tuple[str, Decimal | None]:
        """Recompute one column without using the intelligence layer's totals."""

        start = getattr(sheet, "data_start", 0) or 0
        end = getattr(sheet, "data_end", 0) or 0
        if not start or not end or end < start:
            return NOT_CHECKED, None
        try:
            from openpyxl.utils import column_index_from_string

            column_index = column_index_from_string(letter)
        except (ValueError, KeyError):
            return NOT_CHECKED, None
        values: list[Decimal] = []
        errors = 0
        columns = {profile.letter: profile for profile in getattr(sheet, "columns", [])}
        profile = columns.get(letter)
        role = getattr(profile, "role", None)
        if role in {ColumnRole.ID, ColumnRole.DATE}:
            return NOT_CHECKED, None
        decision = None
        if component_set is not None and profile is not None:
            try:
                decision = component_set.decision(
                    str(getattr(sheet, "sheet", "") or grid.sheet_name),
                    str(getattr(sheet, "table_address", "") or ""),
                    header=str(getattr(profile, "header", "") or ""),
                    column_index=column_index,
                )
            except AttributeError:
                decision = None
        if decision is not None and not getattr(decision, "authoritative", True):
            return NOT_CHECKED, None
        policy_rows = set()
        if decision is not None:
            policy_rows.update(
                int(item.row)
                for item in (getattr(decision, "excluded_rows", []) or [])
            )
            policy_rows.update(
                int(item.row)
                for item in (getattr(decision, "ambiguous_rows", []) or [])
            )
        role_map = {
            item["row"]: item["role"]
            for item in (getattr(sheet, "row_roles", []) or [])
        }
        for row in range(start, end + 1):
            if role_map.get(row, "data") != "data" or row in policy_rows:
                continue
            raw = grid.value(row, column_index)
            parsed = parse_value(raw, kind_hint=ValueKind.NUMBER)
            if parsed.kind is ValueKind.NUMBER and isinstance(parsed.value, Decimal):
                values.append(parsed.value)
            elif parsed.kind is ValueKind.ERROR:
                errors += 1
        recomputed = sum(values, ZERO) if values else None
        if reported is None or recomputed is None:
            return NOT_CHECKED, recomputed
        return (VERIFIED if reported == recomputed else MISMATCH), recomputed

    @staticmethod
    def _declared_total(grid: SheetGrid, row: int, letter: str) -> Decimal | None:
        from openpyxl.utils import column_index_from_string

        try:
            column_index = column_index_from_string(letter)
        except (ValueError, KeyError):
            return None
        parsed = parse_value(grid.value(row, column_index), kind_hint=ValueKind.NUMBER)
        return parsed.value if isinstance(parsed.value, Decimal) else None

    # ------------------------------------------------------------------ #
    @staticmethod
    def _summary_alignment(
        sheets: Iterable[Any], formulas: dict[str, Any] | None = None
    ) -> list[dict[str, Any]]:
        """Find aggregate sheets whose formulas read a different year column.

        The aggregate sheet keeps its own period label per column; when the
        formula points at a column of another sheet that carries a different
        period label, the summary is not a like-for-like total.  This is a real
        property of the source file, reported with cell addresses, not a guess.
        """

        sheets = list(sheets)
        formulas = formulas or {}
        by_name = {sheet.sheet: sheet for sheet in sheets}
        counts: dict[tuple[str, str, str, str], dict[str, Any]] = {}
        for sheet in sheets:
            if not getattr(sheet, "derived", False):
                continue
            book = formulas.get(sheet.sheet)
            if book is None:
                continue
            probe_row = getattr(sheet, "data_start", 0) or 0
            if not probe_row:
                continue
            for profile in getattr(sheet, "columns", []):
                expected = (profile.period or "").strip()
                if not expected:
                    continue
                for referenced_sheet, column, _row in _formula_references(
                    book, probe_row, profile.letter
                ):
                    target = by_name.get(referenced_sheet)
                    if target is None:
                        continue
                    target_period = {
                        item.letter: (item.period or "") for item in target.columns
                    }.get(column, "")
                    if not target_period or target_period == expected:
                        continue
                    key = (sheet.sheet, expected, referenced_sheet, target_period)
                    bucket = counts.setdefault(
                        key,
                        {
                            "summary_sheet": sheet.sheet,
                            "summary_column": profile.letter,
                            "summary_period": expected,
                            "referenced_sheet": referenced_sheet,
                            "referenced_column": column,
                            "referenced_period": target_period,
                            "cells": 0,
                        },
                    )
                    bucket["cells"] += 1
        return sorted(counts.values(), key=lambda item: -item["cells"])

    # ------------------------------------------------------------------ #
    def _checks(self, integration: PeriodIntegration) -> list[IntegrationCheck]:
        checks: list[IntegrationCheck] = []
        checks.append(
            IntegrationCheck(
                code="period_sources",
                label="برگه‌های دوره‌ای قابل استفاده",
                status="passed" if integration.sources else "failed",
                affected=len(integration.sources),
                detail="، ".join(integration.sources) or "برگه دوره‌ای شناسایی نشد.",
            )
        )
        if integration.excluded_sources:
            checks.append(
                IntegrationCheck(
                    code="derived_sources",
                    label="برگه‌های مشتق/بدون دوره (کنار گذاشته شد)",
                    status="warning",
                    affected=len(integration.excluded_sources),
                    detail="، ".join(integration.excluded_sources)
                    + "؛ این برگه‌ها از فرمول سایر برگه‌ها ساخته شده‌اند و در ماتریس ماهانه دوباره جمع نمی‌شوند.",
                )
            )
        if integration.verified_cells:
            status = "passed" if integration.mismatched_cells == 0 else "failed"
            checks.append(
                IntegrationCheck(
                    code="recalculation",
                    label="بازمحاسبه مستقل جمع هر ستون",
                    status=status,
                    affected=integration.mismatched_cells,
                    detail=(
                        f"{integration.verified_cells} ستون بازمحاسبه شد؛ "
                        f"{integration.mismatched_cells} مورد با مجموع ثبت‌شده اختلاف داشت."
                    ),
                )
            )
        if integration.alignment:
            affected = sum(item["cells"] for item in integration.alignment)
            checks.append(
                IntegrationCheck(
                    code="summary_alignment",
                    label="هم‌ترازی سال در برگه خلاصه",
                    status="failed",
                    affected=affected,
                    detail=(
                        "برگه خلاصه، ستون سال را از ستون برگه‌های ماهانه می‌خواند که برچسب سال دیگری دارند؛ "
                        "جمع برگه خلاصه با جمع ماهانه هم‌تعریف نیست."
                    ),
                )
            )
        if integration.month_row_sources:
            checks.append(
                IntegrationCheck(
                    code="month_rows",
                    label="دوره‌های ماهانه در ردیف‌ها",
                    status="passed",
                    affected=len(integration.month_row_sources),
                    detail=(
                        "برچسب ماه در ردیف‌های جدول شناسایی شد و به دوره سالانه نسبت داده شد: "
                        + "؛ ".join(integration.month_row_sources)
                        + "."
                    ),
                )
            )
        if integration.suspicious_periods:
            checks.append(
                IntegrationCheck(
                    code="period_labels",
                    label="برچسب دوره‌های ناقص/مشکوک",
                    status="warning",
                    affected=len(integration.suspicious_periods),
                    detail=(
                        "این دوره‌ها در کمتر از دو ماه داده دارند و برچسب سال آن‌ها در فایل ناهم‌خوان است: "
                        + "، ".join(integration.suspicious_periods)
                        + "؛ از مقایسه پیش‌فرض کنار گذاشته شدند."
                    ),
                )
            )
        if integration.missing_metric_records:
            checks.append(
                IntegrationCheck(
                    code="metric_coverage",
                    label="پوشش شاخص در همه دوره‌ها",
                    status="warning",
                    affected=integration.missing_metric_records,
                    detail=(
                        "برای بخشی از شاخص‌ها در یک دوره داده‌ای وجود ندارد؛ "
                        "خانه خالی به صفر تبدیل نشد."
                    ),
                )
            )
        return checks

    @staticmethod
    def _warnings(integration: PeriodIntegration) -> list[str]:
        warnings: list[str] = []
        if integration.mismatched_cells:
            warnings.append(
                f"{integration.mismatched_cells} ستون با بازمحاسبه مستقل اختلاف دارد؛ "
                "مقدار محاسبه‌شده در گزارش استفاده شد و اختلاف ثبت شد."
            )
        for item in integration.alignment:
            warnings.append(
                f"«{item['summary_sheet']}» ستون {item['summary_column']} (سال {item['summary_period']}) "
                f"را از ستون {item['referenced_column']} برگه «{item['referenced_sheet']}» می‌خواند "
                f"که سال {item['referenced_period']} است."
            )
        for check in integration.checks:
            if check.code in {"period_sources", "recalculation", "summary_alignment"}:
                continue
            if check.status in {"warning", "failed"}:
                warnings.append(check.detail)
        return warnings


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #
def _formula_references(formulas: Any, row: int, letter: str) -> list[tuple[str, str, int]]:
    try:
        from openpyxl.utils import column_index_from_string

        value = formulas.value(row, column_index_from_string(letter))
    except (ValueError, KeyError, AttributeError):
        return []
    if value is None or not isinstance(value, str) or not value.startswith("="):
        return []
    return [
        (match.group(1) or match.group(2), match.group(3), int(match.group(4)))
        for match in _REF_RE.finditer(value)
    ]


def _suspicious_periods(integration: PeriodIntegration) -> list[str]:
    """Period labels that cover far fewer months than the best-covered period.

    A column labelled with a year that only exists for one or two months is a
    stub or a mislabel, not a comparison period; it stays visible but is not
    used as the basis of a comparison.
    """

    if not integration.periods:
        return []
    coverage = {period: len(integration.period_months(period)) for period in integration.periods}
    if not any(coverage.values()):
        # Year/quarter data has no month coverage; it is not a mislabelled
        # monthly period and must not be marked suspicious.
        return []
    main = integration.main_period()
    threshold = max(2, coverage.get(main, 0) // 2)
    return [
        period
        for period in integration.periods
        if period != main and coverage.get(period, 0) < threshold
    ]


def _ordered_periods(values: Iterable[str]) -> list[str]:
    def key(value: str) -> tuple[int, str]:
        digits = re.sub(r"\D", "", value)
        return (int(digits) if digits else 0, value)

    return sorted(set(values), key=key)


def _ordered_months(values: Iterable[str]) -> list[str]:
    known = set(values)
    ordered = [name for name in JALALI_MONTHS if name in known]
    return ordered + sorted(known - set(ordered))


def _decimal_total(value: Any) -> Decimal | None:
    """Read a month-row value as ``Decimal`` (in-memory or already serialized)."""

    if isinstance(value, Decimal):
        return value
    if value is None or isinstance(value, bool):
        return None
    try:
        return Decimal(str(value))
    except (InvalidOperation, ValueError):
        return None


def _text(value: Decimal | None) -> str | None:
    if value is None:
        return None
    if value == value.to_integral_value():
        return str(int(value))
    return format(value.normalize(), "f")
