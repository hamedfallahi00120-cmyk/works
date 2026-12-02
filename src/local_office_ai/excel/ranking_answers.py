"""Deterministic ranking answers built from values Python already computed.

A ranking request ("which indicator has the highest count", "which month has the
highest accident count", "rank the regions by total violations") is an
operation, not a metric.  This module answers it from four existing evidence
sources and never invents a value:

* the monthly period matrix (:class:`PeriodIntegration`) for month rankings,
* the row-oriented indicator observations
  (:mod:`local_office_ai.excel.indicator_observations`) for indicator rankings,
* the normalized rows of the primary table for label (row) rankings,
* comparable cross-source values (:class:`MultiSourceReport`) for source
  rankings.

Every entry keeps the worksheet, block and cell address it came from.  Values
stay :class:`~decimal.Decimal`.  A tie is recorded as a shared rank, never
broken by row order.  A ranking that cannot be proven (unknown metric, mixed
units, mixed periods, a single candidate, only incomplete months) returns an
explicit failure status instead of an empty success.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal
from typing import Any, Iterable

from local_office_ai.ai.request_analyzer import (
    DIMENSION_INDICATOR,
    DIMENSION_MONTH,
    DIMENSION_ROW,
    DIMENSION_SOURCE,
    SCOPE_RANKING,
    RequestIntent,
)
from local_office_ai.excel.comparison_answers import format_number, select_metrics
from local_office_ai.excel.normalization import normalize_digits, normalize_text
from local_office_ai.excel.semantic_vocabulary import (
    has_descriptive_word,
    has_identifier_word,
)

MAX_RANKINGS = 5
MAX_ENTRIES = 25
ZERO = Decimal("0")

RANKED = "ranked"
NO_DATA = "no_data"
METRIC_NOT_FOUND = "metric_not_found"
UNIT_CONFLICT = "unit_conflict"
PERIOD_CONFLICT = "period_conflict"
SCOPE_CONFLICT = "scope_conflict"
NOT_COMPARABLE = "not_comparable"
SINGLE_CANDIDATE = "single_candidate"
INCOMPLETE_PERIOD = "incomplete_period"

STATUS_FA = {
    RANKED: "رتبه‌بندی انجام شد",
    NO_DATA: "داده قابل رتبه‌بندی پیدا نشد",
    METRIC_NOT_FOUND: "شاخص خواسته‌شده در داده‌ها پیدا نشد",
    UNIT_CONFLICT: "واحد مقادیر یکسان نیست؛ رتبه‌بندی انجام نشد",
    PERIOD_CONFLICT: "دوره مقادیر یکسان نیست؛ رتبه‌بندی انجام نشد",
    SCOPE_CONFLICT: "محدوده مقادیر یکسان نیست؛ رتبه‌بندی انجام نشد",
    NOT_COMPARABLE: "مقادیر از نظر شاخص/دوره/واحد قابل رتبه‌بندی نیستند",
    SINGLE_CANDIDATE: "برای رتبه‌بندی حداقل دو مقدار لازم است",
    INCOMPLETE_PERIOD: "همه ماه‌های دوره ناقص‌اند؛ رتبه‌بندی انجام نشد",
}

DIMENSION_FA = {
    DIMENSION_MONTH: "ماه",
    DIMENSION_INDICATOR: "شاخص",
    DIMENSION_ROW: "برچسب ردیف",
    DIMENSION_SOURCE: "منبع",
    "": "برچسب",
}

DIRECTION_HIGHEST = "highest"
DIRECTION_LOWEST = "lowest"


def _text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, Decimal):
        return format(value, "f")
    return str(value)


def _norm(value: Any) -> str:
    return normalize_text(normalize_digits(str(value or ""))).strip()


def _tokens(value: Any) -> list[str]:
    return [token for token in _norm(value).split(" ") if token]


def _singular(token: str) -> str:
    for suffix in ("های", "ها", "ات", "ان"):
        if token.endswith(suffix) and len(token) - len(suffix) >= 3:
            return token[: -len(suffix)]
    return token


def _matches(phrase: str, label: str) -> bool:
    """A phrase matches a label when their meaningful tokens agree."""

    left = {_singular(token) for token in _tokens(phrase) if len(token) > 1}
    right = {_singular(token) for token in _tokens(label) if len(token) > 1}
    if not left or not right:
        return False
    if _norm(phrase) in _norm(label) or _norm(label) in _norm(phrase):
        return True
    return bool(left & right)


def _source(sheet: str, address: str, fallback: str = "") -> str:
    if sheet and address:
        return f"{sheet}!{address}"
    return address or fallback


@dataclass
class RankingEntry:
    """One ranked value with the exact cell it came from."""

    label: str
    value: Decimal
    rank: int = 0
    filename: str = ""
    sheet: str = ""
    block: str = ""
    address: str = ""
    unit: str = ""
    period: str = ""
    scope: str = ""
    tied: bool = False
    addresses: list[str] = field(default_factory=list)

    @property
    def source(self) -> str:
        if self.addresses:
            return "؛ ".join(
                _source(self.sheet, address) if self.sheet else address
                for address in self.addresses
            )
        return _source(self.sheet, self.address)

    def to_dict(self) -> dict[str, Any]:
        return {
            "rank": self.rank,
            "label": self.label,
            "filename": self.filename,
            "value": _text(self.value),
            "unit": self.unit,
            "period": self.period,
            "scope": self.scope,
            "sheet": self.sheet,
            "block": self.block,
            "address": self.address,
            "addresses": list(self.addresses),
            "source": self.source,
            "tied": self.tied,
        }


@dataclass
class RankingResult:
    """One ranking of one metric along one dimension."""

    metric: str
    dimension: str
    direction: str = DIRECTION_HIGHEST
    basis: str = ""
    status: str = RANKED
    unit: str = ""
    period: str = ""
    scope: str = ""
    entries: list[RankingEntry] = field(default_factory=list)
    excluded: list[dict[str, Any]] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    source: str = ""

    @property
    def ok(self) -> bool:
        return self.status == RANKED and len(self.entries) >= 2

    @property
    def status_label(self) -> str:
        return STATUS_FA.get(self.status, self.status)

    @property
    def dimension_label(self) -> str:
        return DIMENSION_FA.get(self.dimension, self.dimension)

    @property
    def top(self) -> list[RankingEntry]:
        return [entry for entry in self.entries if entry.rank == 1]

    @property
    def bottom(self) -> list[RankingEntry]:
        last = max((entry.rank for entry in self.entries), default=0)
        return [entry for entry in self.entries if entry.rank == last]

    @property
    def ties(self) -> list[RankingEntry]:
        return [entry for entry in self.entries if entry.tied]

    @property
    def identity(self) -> tuple[str, str, str]:
        return (_norm(self.metric), self.dimension, self.period)

    def failure(self, status: str, reason: str) -> "RankingResult":
        self.status = status
        self.warnings.append(reason)
        self.entries = []
        return self

    def summary_fa(self, *, limit: int = 5) -> str:
        """One Persian sentence that names the ranking and its addresses."""

        if not self.ok:
            return (
                f"رتبه‌بندی «{self.metric or 'شاخص درخواستی'}» انجام نشد: "
                f"{self.status_label}."
            )
        unit = f" {self.unit}" if self.unit else ""
        parts = [
            f"رتبه {entry.rank} «{entry.label}» با {format_number(entry.value)}{unit}"
            for entry in self.entries[:limit]
        ]
        text = (
            f"رتبه‌بندی «{self.metric}» بر اساس {self.dimension_label}"
            + (f" در دوره {self.period}" if self.period else "")
            + ": "
            + "؛ ".join(parts)
            + f". {len(self.entries)} مقدار مقایسه شد"
        )
        if self.ties:
            labels = "، ".join(entry.label for entry in self.top)
            text += f"؛ رتبه یکم بین «{labels}» برابر است"
        return text + "."

    def to_dict(self) -> dict[str, Any]:
        return {
            "metric": self.metric,
            "dimension": self.dimension,
            "dimension_label": self.dimension_label,
            "direction": self.direction,
            "basis": self.basis,
            "status": self.status,
            "status_label": self.status_label,
            "unit": self.unit,
            "period": self.period,
            "scope": self.scope,
            "entries": [entry.to_dict() for entry in self.entries],
            "excluded": list(self.excluded),
            "warnings": list(self.warnings),
            "source": self.source,
        }


@dataclass
class RankingReport:
    """Every ranking attempt for one request, including the failures."""

    requested: bool = False
    results: list[RankingResult] = field(default_factory=list)
    metric_phrase: str = ""
    available_metrics: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def ranked(self) -> list[RankingResult]:
        return [item for item in self.results if item.ok]

    @property
    def failures(self) -> list[RankingResult]:
        return [item for item in self.results if not item.ok]

    @property
    def ok(self) -> bool:
        return bool(self.ranked)

    @property
    def status(self) -> str:
        if not self.requested:
            return ""
        return RANKED if self.ok else (self.results[0].status if self.results else NO_DATA)

    def to_dict(self) -> dict[str, Any]:
        return {
            "requested": self.requested,
            "status": self.status,
            "metric_phrase": self.metric_phrase,
            "available_metrics": list(self.available_metrics),
            "results": [item.to_dict() for item in self.results],
            "warnings": list(self.warnings),
        }


# --------------------------------------------------------------------------- #
# Ordering and ties
# --------------------------------------------------------------------------- #
def order_entries(entries: list[RankingEntry], direction: str) -> list[RankingEntry]:
    """Sort by value and assign competition ranks; equal values share a rank."""

    # A stable sort keeps the source order inside a tie, so equal values are
    # displayed as they appear in the workbook instead of by an invented rule.
    ordered = sorted(
        entries,
        key=lambda entry: entry.value,
        reverse=direction == DIRECTION_HIGHEST,
    )
    rank = 0
    previous: Decimal | None = None
    for position, entry in enumerate(ordered, start=1):
        if previous is None or entry.value != previous:
            rank = position
            previous = entry.value
        entry.rank = rank
    counts: dict[int, int] = {}
    for entry in ordered:
        counts[entry.rank] = counts.get(entry.rank, 0) + 1
    for entry in ordered:
        entry.tied = counts.get(entry.rank, 0) > 1
    return ordered


def _direction(intent: RequestIntent) -> str:
    return DIRECTION_LOWEST if getattr(intent, "ranking_wants_least", False) else DIRECTION_HIGHEST


def _finalise(result: RankingResult, entries: list[RankingEntry]) -> RankingResult:
    if len(entries) < 2:
        return result.failure(
            SINGLE_CANDIDATE,
            "برای رتبه‌بندی حداقل دو مقدار با هویت یکسان لازم است.",
        )
    units = {entry.unit for entry in entries if entry.unit}
    if len(units) > 1:
        return result.failure(
            UNIT_CONFLICT,
            "واحد مقادیر یکسان نیست: " + "، ".join(sorted(units)),
        )
    periods = {entry.period for entry in entries if entry.period}
    if len(periods) > 1:
        return result.failure(
            PERIOD_CONFLICT,
            "مقادیر به دوره‌های مختلف تعلق دارند: " + "، ".join(sorted(periods)),
        )
    scopes = {entry.scope for entry in entries if entry.scope}
    if len(scopes) > 1:
        return result.failure(
            SCOPE_CONFLICT,
            "مقادیر به محدوده‌های مختلف تعلق دارند: " + "، ".join(sorted(scopes)),
        )
    result.unit = next(iter(units), "")
    result.period = next(iter(periods), "") or result.period
    result.scope = next(iter(scopes), "")
    result.entries = order_entries(entries, result.direction)
    result.status = RANKED
    return result


# --------------------------------------------------------------------------- #
# Source 1: monthly period matrix
# --------------------------------------------------------------------------- #
def rank_months(intent: RequestIntent, integration: Any) -> list[RankingResult]:
    """Rank complete months of the requested period for each target metric."""

    if integration is None or not getattr(integration, "is_usable", False):
        return []
    period = _ranking_period(intent, integration)
    if not period:
        return []
    results: list[RankingResult] = []
    for series in select_metrics(intent, integration):
        entries: list[RankingEntry] = []
        excluded: list[dict[str, Any]] = []
        for cell in getattr(series, "cells", []) or []:
            if getattr(cell, "period", "") != period:
                continue
            if getattr(cell, "total", None) is None:
                continue
            if not getattr(cell, "complete", True):
                excluded.append(
                    {
                        "label": getattr(cell, "month", ""),
                        "reason": "ماه ناقص است و در رتبه‌بندی وارد نشد.",
                        "address": _source(
                            str(getattr(cell, "source", "") or ""),
                            str(getattr(cell, "total_address", "") or ""),
                        ),
                    }
                )
                continue
            entries.append(
                RankingEntry(
                    label=str(getattr(cell, "month", "") or getattr(cell, "bucket", "")),
                    value=cell.total,
                    sheet=str(getattr(cell, "source", "") or ""),
                    address=str(getattr(cell, "total_address", "") or ""),
                    period=str(getattr(cell, "period", "") or ""),
                )
            )
        result = RankingResult(
            metric=str(getattr(series, "metric", "") or ""),
            dimension=DIMENSION_MONTH,
            direction=_direction(intent),
            basis="جمع ماهانه ستون هم‌تعریف؛ فقط ماه‌های کامل",
            period=period,
            excluded=excluded,
            source="ماتریس دوره‌های فایل",
        )
        if len(entries) < 2 and excluded:
            result.failure(
                INCOMPLETE_PERIOD,
                f"در دوره {period} تنها {len(entries)} ماه کامل برای رتبه‌بندی وجود دارد.",
            )
            results.append(result)
            continue
        results.append(_finalise(result, entries))
    return results


def _ranking_period(intent: RequestIntent, integration: Any) -> str:
    periods = list(getattr(integration, "periods", []) or [])
    requested = [
        year for year in getattr(intent, "years", []) or [] if year in periods
    ]
    if requested:
        return max(
            requested,
            key=lambda year: (len(integration.period_months(year)), year),
        )
    try:
        return integration.main_period()
    except (AttributeError, KeyError, TypeError, ValueError):  # pragma: no cover - defensive; boundary: defensive
        return periods[-1] if periods else ""


# --------------------------------------------------------------------------- #
# Source 2: row-oriented indicator observations
# --------------------------------------------------------------------------- #
def rank_indicators(intent: RequestIntent, report: Any) -> list[RankingResult]:
    """Rank indicator rows that share one measure, period, scope and unit."""

    observations = [
        item
        for item in getattr(report, "observations", []) or []
        if getattr(item, "is_definite", True)
        and getattr(item, "value", None) is not None
        and getattr(item, "comparison_eligible", True)
    ]
    if not observations:
        return []
    wanted = [name for name in (getattr(intent, "matched_metrics", None) or []) if name]
    phrase = str(getattr(intent, "target_metric", "") or "")
    periods = list(getattr(report, "periods", []) or [])
    requested = [year for year in getattr(intent, "years", []) or [] if year in periods]
    period = requested[-1] if requested else (periods[-1] if periods else "")

    groups: dict[tuple[str, str, str, str, str, str], list[Any]] = {}
    excluded: list[dict[str, Any]] = []
    for item in observations:
        if period and getattr(item, "period", "") and getattr(item, "period", "") != period:
            continue
        if str(getattr(item, "role", "") or "") in {"total", "subtotal"}:
            excluded.append(
                {
                    "label": str(getattr(item, "indicator", "") or ""),
                    "reason": "ردیف جمع/جمع جزء است و در رتبه‌بندی شاخص‌ها وارد نشد.",
                    "address": _source(
                        str(getattr(item, "sheet", "") or ""),
                        str(getattr(item, "address", "") or ""),
                    ),
                }
            )
            continue
        key = (
            str(getattr(item, "source", "") or ""),
            str(getattr(item, "sheet", "") or ""),
            str(getattr(item, "block", "") or ""),
            str(getattr(item, "measure", "") or ""),
            str(getattr(item, "scope", "") or ""),
            str(getattr(item, "unit", "") or ""),
        )
        groups.setdefault(key, []).append(item)

    results: list[RankingResult] = []
    for (_source_name, sheet, block, measure, scope, unit), items in groups.items():
        metric = measure or "مقدار شاخص"
        if phrase and not any(
            _matches(phrase, str(getattr(item, "indicator", "") or ""))
            or _matches(phrase, measure)
            for item in items
        ):
            # A measure phrase («تعداد») matches every row; a metric phrase that
            # names none of the indicators belongs to another source.
            if not wanted:
                continue
        entries = [
            RankingEntry(
                label=str(getattr(item, "indicator", "") or ""),
                value=item.value,
                filename=str(getattr(item, "source", "") or ""),
                sheet=str(getattr(item, "sheet", "") or ""),
                block=block,
                address=str(getattr(item, "address", "") or ""),
                unit=unit,
                period=str(getattr(item, "period", "") or ""),
                scope=scope,
            )
            for item in items
        ]
        result = RankingResult(
            metric=metric,
            dimension=DIMENSION_INDICATOR,
            direction=_direction(intent),
            basis="مقدار ثبت‌شده هر شاخص در یک دوره، یک محدوده و یک واحد",
            period=period,
            scope=scope,
            excluded=list(excluded),
            source=f"{sheet}!{block}" if sheet else "",
        )
        results.append(_finalise(result, entries))
    return results


# --------------------------------------------------------------------------- #
# Source 3: normalized rows of the primary table
# --------------------------------------------------------------------------- #
def rank_rows(intent: RequestIntent, analysis: Any) -> list[RankingResult]:
    """Rank the labels of the primary table by one numeric measure column."""

    rows = list(getattr(analysis, "normalized_rows", []) or [])
    generic = getattr(analysis, "generic", None)
    if not rows or generic is None:
        return []
    columns = [
        column
        for column in getattr(generic, "columns", []) or []
        if column.is_numeric
        and not column.is_identifier
        and not column.is_temporal_key
        and not getattr(column, "is_percentage", False)
    ]
    if not columns:
        return []
    wanted = [name for name in (getattr(intent, "matched_metrics", None) or []) if name]
    phrase = str(getattr(intent, "target_metric", "") or "")
    if wanted:
        measures = [
            column
            for column in columns
            if column.additive and any(_matches(name, column.header) for name in wanted)
        ]
        if not measures:
            measures = [column for column in columns if column.additive]
    elif phrase:
        measures = [
            column
            for column in columns
            if column.additive and _matches(phrase, column.header)
        ]
        if not measures:
            measures = [column for column in columns if column.additive]
    else:
        measures = [column for column in columns if column.additive]
    label_column = _label_column(intent, generic, rows)
    if label_column is None:
        return []

    results: list[RankingResult] = []
    for column in measures[:MAX_RANKINGS]:
        result = RankingResult(
            metric=str(column.header),
            dimension=DIMENSION_ROW,
            direction=_direction(intent),
            basis=(
                "مقدار ستون عددی هر ردیف؛ ردیف‌های جمع، جمع جزء، درصد و یادداشت "
                "از قبل کنار گذاشته شده‌اند."
            ),
            unit=str(getattr(column, "unit", "") or ""),
            source=f"{getattr(generic, 'table_sheet', '')}!{getattr(generic, 'table_address', '')}",
        )
        grouped: dict[str, list[tuple[Decimal, str]]] = {}
        excluded: list[dict[str, Any]] = []
        for row in rows:
            label = _cell_text(row, label_column.header)
            value = _cell_value(row, column.header)
            if not label:
                excluded.append(
                    {
                        "label": "",
                        "reason": "برچسب ردیف خالی است؛ رتبه‌بندی آن ممکن نیست.",
                        "address": str(row.get("source_row", "") or ""),
                    }
                )
                continue
            if value is None:
                excluded.append(
                    {
                        "label": label,
                        "reason": "مقدار این ردیف خالی است و صفر فرض نشد.",
                        "address": str(row.get("source_row", "") or ""),
                    }
                )
                continue
            address = _row_address(row, column.letter)
            grouped.setdefault(label, []).append((value, address))
        entries: list[RankingEntry] = []
        for label, values in grouped.items():
            if len(values) > 1 and not column.additive:
                excluded.append(
                    {
                        "label": label,
                        "reason": "برچسب تکراری است و ستون جمع‌پذیر نیست؛ رتبه‌بندی انجام نشد.",
                        "address": "؛ ".join(address for _, address in values),
                    }
                )
                continue
            entries.append(
                RankingEntry(
                    label=label,
                    value=sum((value for value, _ in values), ZERO),
                    sheet=str(getattr(generic, "table_sheet", "") or ""),
                    block=str(getattr(generic, "table_address", "") or ""),
                    address=values[0][1],
                    addresses=[address for _, address in values] if len(values) > 1 else [],
                    unit=str(getattr(column, "unit", "") or ""),
                )
            )
        result.excluded = excluded
        if len(entries) > MAX_ENTRIES:
            result.warnings.append(
                f"فقط {MAX_ENTRIES} ردیف نخست نمایش داده می‌شود؛ رتبه‌بندی روی همه "
                f"{len(entries)} برچسب انجام شد."
            )
        results.append(_finalise(result, entries))
    return results


_LABEL_WORDS = (
    "منطقه",
    "ناحیه",
    "استان",
    "شهرستان",
    "شهر",
    "بخش",
    "کلانتری",
    "شعبه",
    "اداره",
    "سازمان",
    "واحد",
    "گروه",
    "دسته",
    "طبقه",
    "نوع",
    "وضعیت",
    "جنسیت",
    "مقطع",
    "رشته",
    "پایگاه",
    "منبع",
    "فایل",
    "برگه",
    "label",
    "category",
    "group",
    "region",
    "type",
    "status",
)


def _label_column(intent: RequestIntent, generic: Any, rows: list[dict[str, Any]]) -> Any:
    """Pick the label column a row ranking groups by.

    A text key such as «منطقه» is a valid label even though it is an
    identifier.  A record number («شماره پرونده») is not a meaningful ranking
    label, and a descriptive column («توضیح») never is.
    """

    text_columns = [
        column
        for column in getattr(generic, "columns", []) or []
        if not column.is_numeric
        and not column.is_temporal_key
        and not has_descriptive_word(column.header)
    ]
    if not text_columns:
        return None
    dimension = str(getattr(intent, "grouping_dimension", "") or "")
    if dimension:
        for column in text_columns:
            if _matches(dimension, column.header):
                return column
    labelled = [
        column
        for column in text_columns
        if any(_matches(word, column.header) for word in _LABEL_WORDS)
    ]
    candidates = labelled or [
        column
        for column in text_columns
        if not has_identifier_word(column.header) or not column.is_identifier
    ]
    if not candidates:
        return None

    def score(column: Any) -> tuple[int, int, int]:
        present = sum(1 for row in rows if _cell_text(row, column.header))
        return (present, 1 if column in labelled else 0, -int(getattr(column, "distinct", 0) or 0))

    return max(candidates, key=score)


def _cell(row: dict[str, Any], header: str) -> dict[str, Any] | None:
    for cell in row.get("cells", []) or []:
        if cell.get("header") == header:
            return cell
    return None


def _cell_text(row: dict[str, Any], header: str) -> str:
    cell = _cell(row, header)
    if cell is None:
        return ""
    value = cell.get("value")
    return str(value).strip() if value is not None else ""


def _cell_value(row: dict[str, Any], header: str) -> Decimal | None:
    cell = _cell(row, header)
    if cell is None:
        return None
    value = cell.get("value")
    if isinstance(value, Decimal):
        return value
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    return None


def _row_address(row: dict[str, Any], letter: str) -> str:
    """The bare cell of this row in ``letter``; the entry keeps the sheet."""

    source_row = str(row.get("source_row", "") or "")
    address = source_row.partition("!")[2] or source_row
    digits = "".join(character for character in address if character.isdigit())
    return f"{letter}{digits}" if digits else address


# --------------------------------------------------------------------------- #
# Source 4: comparable cross-source values
# --------------------------------------------------------------------------- #
def rank_sources(intent: RequestIntent, multi_source: Any) -> list[RankingResult]:
    """Rank sources that reported the same indicator in the same period and unit."""

    comparisons = list(getattr(multi_source, "comparisons", []) or [])
    if not comparisons:
        return []
    groups: dict[tuple[str, str, str, str], list[Any]] = {}
    excluded: list[dict[str, Any]] = []
    for item in comparisons:
        if str(getattr(item, "kind", "")) != "shared_indicator":
            continue
        if not getattr(item, "comparable", True):
            excluded.append(
                {
                    "label": str(getattr(item, "indicator", "") or ""),
                    "reason": "مقایسه دو منبع قابل رتبه‌بندی نیست: "
                    + "؛ ".join(getattr(item, "reasons", []) or []),
                    "address": str(getattr(item, "address_a", "") or ""),
                }
            )
            continue
        period_a = str(getattr(item, "period_a", "") or "")
        period_b = str(getattr(item, "period_b", "") or "")
        if period_a and period_b and period_a != period_b:
            excluded.append(
                {
                    "label": str(getattr(item, "indicator", "") or ""),
                    "reason": "دو منبع دوره یکسان ندارند؛ رتبه‌بندی بین دوره‌ها انجام نشد.",
                    "address": str(getattr(item, "address_a", "") or ""),
                }
            )
            continue
        key = (
            _norm(getattr(item, "indicator", "")),
            period_a or period_b,
            str(getattr(item, "unit", "") or ""),
            str(getattr(item, "scope", "") or ""),
        )
        groups.setdefault(key, []).append(item)

    wanted = [name for name in (getattr(intent, "matched_metrics", None) or []) if name]
    phrase = str(getattr(intent, "target_metric", "") or "")
    results: list[RankingResult] = []
    for (_indicator, period, unit, scope), items in groups.items():
        indicator = str(getattr(items[0], "indicator", "") or "")
        if phrase and not _matches(phrase, indicator) and not wanted:
            continue
        if wanted and not any(_matches(name, indicator) for name in wanted):
            continue
        values: dict[str, tuple[Decimal, str, str]] = {}
        for item in items:
            for source, value, address, sheet in (
                (
                    str(getattr(item, "source_a", "") or ""),
                    getattr(item, "value_a", None),
                    str(getattr(item, "address_a", "") or ""),
                    str(getattr(item, "sheet_a", "") or ""),
                ),
                (
                    str(getattr(item, "source_b", "") or ""),
                    getattr(item, "value_b", None),
                    str(getattr(item, "address_b", "") or ""),
                    str(getattr(item, "sheet_b", "") or ""),
                ),
            ):
                if not source or value is None:
                    continue
                values.setdefault(source, (value, address, sheet))
        entries = [
            RankingEntry(
                label=source,
                value=value,
                filename=source,
                sheet=sheet,
                address=address,
                unit=unit,
                period=period,
                scope=scope,
            )
            for source, (value, address, sheet) in values.items()
        ]
        result = RankingResult(
            metric=indicator,
            dimension=DIMENSION_SOURCE,
            direction=_direction(intent),
            basis="مقدار قابل‌مقایسه همان شاخص در همان دوره و واحد، در منابع مختلف",
            period=period,
            scope=scope,
            unit=unit,
            excluded=list(excluded),
            source="مقایسه چندمنبعی",
        )
        results.append(_finalise(result, entries))
    return results


# --------------------------------------------------------------------------- #
# Orchestration
# --------------------------------------------------------------------------- #
def build_rankings(
    intent: RequestIntent | None,
    analysis: Any = None,
    integration: Any = None,
    *,
    multi_source: Any = None,
) -> RankingReport:
    """Every ranking the request asked for, with explicit failures kept."""

    report = RankingReport(requested=False)
    if intent is None:
        return report
    ranking_requested = intent.has(SCOPE_RANKING)
    summary_ranking = (
        not intent.scopes or intent.primary_scope == "summary"
    )
    if not ranking_requested and not summary_ranking:
        return report
    report.requested = ranking_requested
    report.metric_phrase = str(getattr(intent, "target_metric", "") or "")
    if integration is None and analysis is not None:
        integration = getattr(analysis, "integration", None)
    if multi_source is None and analysis is not None:
        multi_source = getattr(analysis, "multi_source", None)

    candidates: list[RankingResult] = []
    candidates.extend(rank_months(intent, integration))
    if analysis is not None:
        candidates.extend(rank_indicators(intent, getattr(analysis, "indicator_periods", None)))
        candidates.extend(rank_rows(intent, analysis))
    if multi_source is not None:
        candidates.extend(rank_sources(intent, multi_source))

    report.available_metrics = _unique(
        [item.metric for item in candidates if item.metric]
        + _available_metric_names(integration, analysis, multi_source)
    )
    if summary_ranking and not ranking_requested:
        # A plain summary keeps the previous month ranking only; it is not a
        # ranking request and must not fail the run when it is unavailable.
        candidates = [item for item in candidates if item.dimension == DIMENSION_MONTH]

    wanted = [name for name in (getattr(intent, "matched_metrics", None) or []) if name]
    phrase = str(getattr(intent, "target_metric", "") or "")
    preferred = _preferred_dimension(intent)
    hint = str(getattr(intent, "measure_hint", "") or "")
    if hint and not wanted and not phrase:
        # «بیشترین تعداد» names a kind of figure: prefer the count metrics and
        # keep every candidate when no header carries that word.
        hinted = [item for item in candidates if item.metric and _matches(hint, item.metric)]
        if hinted:
            candidates = hinted
    if wanted or phrase:
        matched = [
            item
            for item in candidates
            if any(_matches(name, item.metric) for name in wanted)
            or (phrase and _matches(phrase, item.metric))
        ]
        if matched:
            candidates = matched
        elif candidates and ranking_requested:
            reason = (
                f"شاخص «{phrase or '، '.join(wanted)}» با ستون قابل رتبه‌بندی "
                "هم‌خوانی نداشت؛ رتبه‌بندی حدسی انجام نشد."
            )
            report.results = [
                RankingResult(
                    metric=phrase or "، ".join(wanted),
                    dimension=preferred or "",
                    direction=_direction(intent),
                    basis="",
                    status=METRIC_NOT_FOUND,
                    warnings=[reason],
                )
            ]
            report.warnings.append(reason)
            return report

    ranked = [item for item in candidates if item.ok]
    failed = [item for item in candidates if not item.ok]
    if preferred:
        preferred_ranked = [item for item in ranked if item.dimension == preferred]
        if preferred_ranked:
            ranked = preferred_ranked
    # A failure is only reported when nothing could be ranked at all.
    report.results = ranked[:MAX_RANKINGS] if ranked else failed[:MAX_RANKINGS]
    if not report.results:
        report.results = [
            RankingResult(
                metric=phrase or "",
                dimension=preferred or "",
                direction=_direction(intent),
                status=NO_DATA,
                warnings=[
                    "هیچ مقدار قابل رتبه‌بندی در ماتریس دوره‌ها، شاخص‌های ردیفی، "
                    "جدول اصلی یا منابع چندگانه پیدا نشد."
                ],
            )
        ]
    if not report.ok and ranking_requested:
        report.warnings.extend(item.status_label for item in report.results)
    return report


def _preferred_dimension(intent: RequestIntent) -> str:
    dimension = str(getattr(intent, "ranking_dimension", "") or "")
    if dimension:
        return dimension
    if getattr(intent, "grouping_dimension", ""):
        return DIMENSION_ROW
    return ""


def _available_metric_names(
    integration: Any, analysis: Any, multi_source: Any
) -> list[str]:
    names: list[str] = []
    for item in getattr(integration, "series", []) or []:
        names.append(str(getattr(item, "metric", "") or ""))
    report = getattr(analysis, "indicator_periods", None) if analysis is not None else None
    names.extend(list(getattr(report, "metric_names", []) or []))
    generic = getattr(analysis, "generic", None) if analysis is not None else None
    for column in getattr(generic, "columns", []) or []:
        if getattr(column, "is_numeric", False):
            names.append(str(getattr(column, "header", "") or ""))
    for item in getattr(multi_source, "comparisons", []) or []:
        names.append(str(getattr(item, "indicator", "") or ""))
    return _unique([name for name in names if name])


def _unique(values: Iterable[str]) -> list[str]:
    seen: set[str] = set()
    result: list[str] = []
    for value in values:
        if value and value not in seen:
            seen.add(value)
            result.append(value)
    return result
