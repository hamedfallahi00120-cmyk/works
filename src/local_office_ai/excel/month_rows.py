"""Month labels stored as rows inside one worksheet.

Administrative workbooks normally repeat one worksheet per month, and
:mod:`local_office_ai.excel.period_integration` merges those sheets into a
month x period matrix.  Some workbooks instead keep every month as a row of a
single table::

    ماه        تعداد
    فروردین    100
    اردیبهشت   150
    خرداد     120
    تیر       130

Those rows are real monthly observations, but a column total over them is one
annual figure, so the matrix saw ``months = []`` and a single year bucket.

This module records that layout as explicit evidence: one :class:`MonthRow` per
month label with its original label, its cell address, the ``Decimal`` value and
a canonical :class:`PeriodKey` (one year plus one Jalali month).  The year is
only taken from reliable evidence - an explicit year column, the month label
itself, the table title, the worksheet name or the file name - and a missing or
conflicting year is reported as ambiguous instead of guessed.  Duplicate month
labels and months without a numeric value are named, never summed or zero-filled.

Nothing is aggregated here; ``PeriodIntegrator`` turns the rows into monthly
cells.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from decimal import Decimal
from typing import Any

from local_office_ai.core.models import ColumnRole, DataRole, ValueKind
from local_office_ai.excel.normalization import (
    normalize_digits,
    normalize_text,
    parse_value,
)
from local_office_ai.excel.period_alignment import (
    JALALI_MONTHS,
    NormalizedPeriod,
    parse_period,
)
from local_office_ai.excel.row_classification import (
    ROW_CATEGORY,
    ROW_DATA,
    ROW_DATA_MISSING,
    ROW_GROUP_HEADING,
)

STATUS_RESOLVED = "resolved"
STATUS_AMBIGUOUS = "ambiguous"

AMBIGUITY_NONE = "none"
AMBIGUITY_YEAR_MISSING = "year_missing"
AMBIGUITY_YEAR_CONFLICT = "year_conflict"
AMBIGUITY_YEAR_INVALID = "year_invalid"
AMBIGUITY_NO_MEASURE = "no_measure"

AMBIGUITY_FA = {
    AMBIGUITY_NONE: "بدون ابهام",
    AMBIGUITY_YEAR_MISSING: "سال دوره مشخص نیست",
    AMBIGUITY_YEAR_CONFLICT: "سال دوره در منابع مختلف ناهم‌خوان است",
    AMBIGUITY_YEAR_INVALID: "سال دوره معتبر نیست",
    AMBIGUITY_NO_MEASURE: "ستون اندازه عددی کنار برچسب ماه وجود ندارد",
}

MONTH_INDEX = {name: index for index, name in enumerate(JALALI_MONTHS, start=1)}

_MEASURE_ROLES = {
    DataRole.NUMERIC_MEASURE,
    DataRole.PERIOD_MEASURE,
    DataRole.CALCULATED,
}
_ELIGIBLE_ROLES = {ROW_DATA, ROW_DATA_MISSING, ROW_CATEGORY, ROW_GROUP_HEADING}
_YEAR_HEADER_WORDS = ("سال", "year")
_MONTH_HEADER_WORDS = {
    "ماه",
    "ماه‌ها",
    "ماهها",
    "دوره",
    "ماهانه",
    "ماه میلادی",
    "ماه شمسی",
    "month",
    "months",
    "period",
}
# ``ماه شروع`` / ``ماه پایان`` describe a range, not a month list.
_MONTH_HEADER_BLOCKERS = {
    "شروع",
    "پایان",
    "ابتدا",
    "انتها",
    "از",
    "تا",
    "start",
    "end",
    "from",
    "to",
}
_SINGLE_YEAR = re.compile(r"^(?:1[1-6]\d{2}|1[7-9]\d{2}|20\d{2}|21\d{2})$")
_MONTH_LABEL = re.compile(
    r"^(?P<month>" + "|".join(JALALI_MONTHS) + r")(?:\s*ماه)?(?:\s+(?P<year>\d{4}))?$"
)


@dataclass(frozen=True)
class PeriodKey:
    """Canonical reporting period: one year plus one Jalali month.

    The key wraps :class:`~local_office_ai.excel.period_alignment.NormalizedPeriod`,
    so a month read from a row label is the same period object the rest of the
    engine already aligns and compares.  ``parse_period`` stays the only
    calendar authority: a month name paired with an out-of-band year yields no
    key instead of a guessed date.
    """

    year: str
    month: str
    month_index: int
    label: str
    period: NormalizedPeriod
    granularity: str = "month"

    @classmethod
    def create(cls, year: Any, month: str) -> "PeriodKey | None":
        if month not in MONTH_INDEX:
            return None
        token = normalize_digits(str(year or "")).strip()
        if not _SINGLE_YEAR.match(token):
            return None
        parsed = parse_period(f"{month} {token}")
        if parsed is None or parsed.year is None or parsed.month is None:
            return None
        if parsed.granularity != "month":
            return None
        return cls(
            year=token,
            month=month,
            month_index=MONTH_INDEX[month],
            label=parsed.label or f"{month} {token}",
            period=parsed,
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "year": self.year,
            "month": self.month,
            "month_index": self.month_index,
            "label": self.label,
            "granularity": self.granularity,
            "start": self.period.start.isoformat() if self.period.start else None,
            "end": self.period.end.isoformat() if self.period.end else None,
        }


@dataclass
class MonthRow:
    """One month label and the measure value recorded on the same row."""

    month: str
    month_index: int
    label: str
    address: str
    row: int
    value: Decimal | None
    label_address: str = ""
    raw: Any = None
    period_label: str = ""
    note: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "month": self.month,
            "month_index": self.month_index,
            "label": self.label,
            "label_address": self.label_address,
            "address": self.address,
            "row": self.row,
            "value": self.value,
            "raw": self.raw if isinstance(self.raw, (str, int, float)) or self.raw is None else str(self.raw),
            "period_label": self.period_label,
            "note": self.note,
        }


@dataclass
class MonthRowSeries:
    """Month rows of one measure column for one year."""

    sheet: str
    metric: str
    column: str
    label_column: str
    year: str = ""
    year_source: str = ""
    year_column: str = ""
    period: PeriodKey | None = None
    status: str = STATUS_AMBIGUOUS
    ambiguity: str = AMBIGUITY_YEAR_MISSING
    confidence: float = 0.0
    months: list[MonthRow] = field(default_factory=list)
    duplicates: list[dict[str, Any]] = field(default_factory=list)
    months_without_value: list[dict[str, Any]] = field(default_factory=list)
    rows_without_year: list[dict[str, Any]] = field(default_factory=list)
    missing_months: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)

    @property
    def resolved(self) -> bool:
        return self.status == STATUS_RESOLVED and self.period is not None and bool(self.months)

    def to_dict(self) -> dict[str, Any]:
        return {
            "sheet": self.sheet,
            "metric": self.metric,
            "column": self.column,
            "label_column": self.label_column,
            "year_column": self.year_column,
            "year": self.year,
            "year_source": self.year_source,
            "status": self.status,
            "ambiguity": self.ambiguity,
            "ambiguity_label": AMBIGUITY_FA.get(self.ambiguity, self.ambiguity),
            "confidence": round(self.confidence, 3),
            "period": self.period.to_dict() if self.period else None,
            "months": [item.to_dict() for item in self.months],
            "duplicates": [dict(item) for item in self.duplicates],
            "months_without_value": [dict(item) for item in self.months_without_value],
            "rows_without_year": [dict(item) for item in self.rows_without_year],
            "missing_months": list(self.missing_months),
            "warnings": list(self.warnings),
            "notes": list(self.notes),
        }


# --------------------------------------------------------------------------- #
# Label / value helpers
# --------------------------------------------------------------------------- #
def _text(raw: Any) -> str:
    if raw is None or isinstance(raw, bool):
        return ""
    return normalize_text(normalize_digits(str(raw)))


def parse_month_label(raw: Any) -> tuple[str, int, str] | None:
    """Return ``(month, month_index, year_token)`` for an exact month label.

    Only a whole-cell month name qualifies (optionally followed by ``ماه`` and a
    four-digit year).  ``پرونده‌های فروردین``, ``جمع فروردین`` and ``ردیف 1`` are
    ordinary labels and never become months.
    """

    if raw is None or isinstance(raw, bool) or isinstance(raw, (int, float)):
        return None
    text = _text(raw)
    if not text:
        return None
    match = _MONTH_LABEL.match(text)
    if match is None:
        return None
    month = match.group("month")
    return month, MONTH_INDEX[month], match.group("year") or ""


def _single_year(raw: Any) -> str:
    if raw is None or isinstance(raw, bool):
        return ""
    if isinstance(raw, (int, float)):
        if float(raw) != int(raw):
            return ""
        token = str(int(raw))
    else:
        token = _text(raw)
    return token if _SINGLE_YEAR.match(token) else ""


def _decimal_value(raw: Any) -> Decimal | None:
    parsed = parse_value(raw, kind_hint=ValueKind.NUMBER)
    return parsed.value if isinstance(parsed.value, Decimal) else None


# --------------------------------------------------------------------------- #
# Column selection
# --------------------------------------------------------------------------- #
def _label_column(
    grid: Any, columns: list[Any], rows: list[int]
) -> tuple[Any | None, dict[int, tuple[str, int, str]]]:
    best: tuple[Any, dict[int, tuple[str, int, str]]] | None = None
    for column in columns:
        if getattr(column, "statistical_role", None) in _MEASURE_ROLES:
            continue
        if getattr(column, "role", None) in {ColumnRole.ID, ColumnRole.DATE}:
            continue
        labels: dict[int, tuple[str, int, str]] = {}
        for row in rows:
            cell = grid.get(row, column.index)
            if cell is None:
                continue
            parsed = parse_month_label(cell.value)
            if parsed is not None:
                labels[row] = parsed
        if len({item[0] for item in labels.values()}) < 2:
            continue
        if not (_is_month_header(column) or _chronological(labels)):
            continue
        if best is None or len(labels) > len(best[1]):
            best = (column, labels)
    if best is None:
        return None, {}
    return best


def _is_month_header(column: Any) -> bool:
    header = _text(getattr(column, "header", "") or "").lower()
    words = {word for word in re.split(r"[^\w\u0600-\u06FF]+", header) if word}
    if words & _MONTH_HEADER_BLOCKERS:
        return False
    return bool(words & _MONTH_HEADER_WORDS)


def _chronological(labels: dict[int, tuple[str, int, str]]) -> bool:
    """Three or more months in calendar order — a month list, not a range."""

    indexes = [labels[row][1] for row in sorted(labels)]
    if len(set(indexes)) < 3:
        return False
    return all(previous <= current for previous, current in zip(indexes, indexes[1:]))


def _has_numeric(grid: Any, column: Any, rows: list[int]) -> bool:
    for row in rows:
        cell = grid.get(row, column.index)
        if cell is not None and _decimal_value(cell.value) is not None:
            return True
    return False


def _is_year_header(column: Any) -> bool:
    header = _text(getattr(column, "header", "") or "").lower()
    return any(word in header for word in _YEAR_HEADER_WORDS)


def _measure_columns(
    grid: Any, columns: list[Any], rows: list[int], label_column: Any
) -> list[Any]:
    chosen: list[Any] = []
    for column in columns:
        if column is label_column:
            continue
        if _is_year_header(column):
            continue
        # A numeric identifier or a temporal key is not a measure, even when
        # every cell is a number.
        if getattr(column, "statistical_role", None) in {
            DataRole.IDENTIFIER,
            DataRole.TEMPORAL_KEY,
        }:
            continue
        if getattr(column, "role", None) in {ColumnRole.ID, ColumnRole.DATE}:
            continue
        if getattr(column, "statistical_role", None) in _MEASURE_ROLES:
            chosen.append(column)
            continue
        if (
            getattr(column, "data_type", None) is ValueKind.NUMBER
            and float(getattr(column, "numeric_ratio", 0.0) or 0.0) >= 0.5
        ):
            chosen.append(column)
    return [column for column in chosen if _has_numeric(grid, column, rows)]


def _year_column(
    grid: Any, columns: list[Any], rows: list[int], *skipped: Any
) -> tuple[Any | None, dict[int, str], str]:
    for column in columns:
        if any(column is item for item in skipped):
            continue
        if not _is_year_header(column) and getattr(column, "statistical_role", None) is not DataRole.TEMPORAL_KEY:
            continue
        values: dict[int, str] = {}
        for row in rows:
            cell = grid.get(row, column.index)
            token = _single_year(cell.value) if cell is not None else ""
            if token:
                values[row] = token
        if values:
            header = str(getattr(column, "header", "") or column.letter)
            return column, values, f"ستون «{header}»"
    return None, {}, ""


def _sheet_year_candidates(intel: Any) -> dict[str, list[str]]:
    """Year tokens found in the table title, the sheet name and the file name."""

    candidates: dict[str, list[str]] = {}
    title = str(getattr(intel, "title", "") or "")
    for year in getattr(intel, "title_years", []) or []:
        candidates.setdefault(str(year), []).append(f"عنوان جدول «{title}»")
    for year in getattr(intel, "sheet_years", []) or []:
        candidates.setdefault(str(year), []).append("نام برگه")
    for year in getattr(intel, "filename_years", []) or []:
        candidates.setdefault(str(year), []).append("نام فایل")
    return candidates


def _describe(sources: dict[str, list[str]]) -> str:
    return "؛ ".join(
        f"{year} از {sources[year][0]}" for year in sorted(sources)
    )


# --------------------------------------------------------------------------- #
# Detection
# --------------------------------------------------------------------------- #
def detect_month_rows(
    grid: Any,
    table: Any,
    intel: Any,
    *,
    row_roles: list[dict[str, Any]] | None = None,
) -> list[dict[str, Any]]:
    """Detect month labels stored in rows and return one record per measure column.

    Returns ``[]`` when no exact month label column exists, so an arbitrary row
    label is never converted into a month.  A detected layout that cannot be
    placed in a year is returned with ``status="ambiguous"`` and an explicit
    warning; it is never given a guessed year.
    """

    columns = [
        column
        for column in (getattr(intel, "columns", []) or [])
        if getattr(column, "letter", "")
    ]
    if grid is None or table is None or not columns:
        return []
    roles = {
        int(item["row"]): str(item.get("role") or "")
        for item in (row_roles or getattr(intel, "row_roles", []) or [])
        if isinstance(item, dict) and "row" in item
    }
    first = int(getattr(table, "first_data_row", 0) or 0)
    last = int(getattr(table, "last_data_row", 0) or 0)
    if not first or last < first:
        return []
    rows = [
        row
        for row in range(first, last + 1)
        if roles.get(row, ROW_DATA) in _ELIGIBLE_ROLES
    ]
    if len(rows) < 2:
        return []

    label_column, labels = _label_column(grid, columns, rows)
    if label_column is None:
        return []

    sheet = str(getattr(intel, "sheet", "") or getattr(grid, "sheet_name", ""))
    measure_columns = _measure_columns(grid, columns, rows, label_column)
    if not measure_columns:
        series = MonthRowSeries(
            sheet=sheet,
            metric="",
            column="",
            label_column=label_column.letter,
            status=STATUS_AMBIGUOUS,
            ambiguity=AMBIGUITY_NO_MEASURE,
            confidence=0.5,
        )
        series.warnings.append(
            f"در برگه «{sheet}» برچسب ماه در ردیف‌ها وجود دارد اما ستون اندازه عددی کنار آن نیست؛ "
            "دوره ماهانه ساخته نشد."
        )
        return [series.to_dict()]

    results: list[MonthRowSeries] = []
    for column in measure_columns:
        results.extend(_build_series(grid, intel, sheet, label_column, column, labels, rows))
    return [item.to_dict() for item in results]


def _build_series(
    grid: Any,
    intel: Any,
    sheet: str,
    label_column: Any,
    column: Any,
    labels: dict[int, tuple[str, int, str]],
    rows: list[int],
) -> list[MonthRowSeries]:
    metric = str(getattr(column, "header", "") or getattr(column, "letter", ""))
    year_column, row_years, year_column_source = _year_column(
        grid, list(getattr(intel, "columns", []) or []), rows, label_column, column
    )
    sheet_years = _sheet_year_candidates(intel)

    label_years: dict[int, str] = {}
    conflicts: dict[int, tuple[str, str]] = {}
    for row in sorted(labels):
        label_year = labels[row][2]
        column_year = row_years.get(row, "")
        if label_year and column_year and label_year != column_year:
            # Two reliable sources disagree for this row: keep neither.
            conflicts[row] = (label_year, column_year)
            continue
        token = label_year or column_year
        if token:
            label_years[row] = token

    def ambiguous(reason: str, warning: str, confidence: float = 0.4) -> MonthRowSeries:
        series = MonthRowSeries(
            sheet=sheet,
            metric=metric,
            column=column.letter,
            label_column=label_column.letter,
            status=STATUS_AMBIGUOUS,
            ambiguity=reason,
            confidence=confidence,
        )
        series.warnings.append(warning)
        return series

    if label_years:
        conflicting = sorted(set(sheet_years) - set(label_years.values()))
        if conflicting:
            return [
                ambiguous(
                    AMBIGUITY_YEAR_CONFLICT,
                    f"برگه «{sheet}»: سال ماه‌های ردیف‌ها {_describe({year: [year_column_source or 'برچسب ماه'] for year in set(label_years.values())})} "
                    f"است اما {_describe({year: sheet_years[year] for year in conflicting})}؛ "
                    "هیچ سالی ترجیح داده نشد و دوره ماهانه ساخته نشد.",
                )
            ]
        groups: dict[str, dict[int, str]] = {}
        for row, token in label_years.items():
            groups.setdefault(token, {})[row] = token
        source = year_column_source or "برچسب ماه"
        confidence = 0.9
    elif sheet_years:
        if len(sheet_years) > 1:
            return [
                ambiguous(
                    AMBIGUITY_YEAR_CONFLICT,
                    f"برگه «{sheet}» چند سال ناهم‌خوان برای یک جدول ماهانه دارد ({_describe(sheet_years)}); "
                    "هیچ سالی ترجیح داده نشد و دوره ماهانه ساخته نشد.",
                )
            ]
        year = next(iter(sheet_years))
        groups = {year: {row: year for row in labels}}
        source = sheet_years[year][0]
        confidence = 0.7 if source == "نام فایل" else 0.9
    else:
        return [
            ambiguous(
                AMBIGUITY_YEAR_MISSING,
                f"برگه «{sheet}»: برچسب ماه در ردیف‌ها شناسایی شد اما هیچ سال معتبری در عنوان جدول، "
                "نام برگه، نام فایل یا ستون سال وجود ندارد؛ سال حدس زده نشد و دوره ماهانه ساخته نشد.",
                confidence=0.3,
            )
        ]

    return [
        _series_for_year(
            grid,
            sheet,
            metric,
            label_column,
            column,
            labels,
            rows_for_year,
            year,
            source,
            confidence,
            year_column=getattr(year_column, "letter", "") if year_column is not None else "",
            conflicts=conflicts,
        )
        for year, rows_for_year in sorted(groups.items())
    ]


def _series_for_year(
    grid: Any,
    sheet: str,
    metric: str,
    label_column: Any,
    column: Any,
    labels: dict[int, tuple[str, int, str]],
    rows_for_year: dict[int, str],
    year: str,
    year_source: str,
    confidence: float,
    *,
    year_column: str = "",
    conflicts: dict[int, tuple[str, str]] | None = None,
) -> MonthRowSeries:
    series = MonthRowSeries(
        sheet=sheet,
        metric=metric,
        column=column.letter,
        label_column=label_column.letter,
        year=year,
        year_source=year_source,
        year_column=year_column,
        confidence=confidence,
    )
    for row in sorted(row for row in labels if row not in rows_for_year):
        cell = grid.get(row, label_column.index)
        address = cell.address if cell is not None else ""
        conflict = (conflicts or {}).get(row)
        if conflict is not None:
            note = (
                f"سال برچسب ماه ({conflict[0]}) با ستون سال ({conflict[1]}) ناهم‌خوان است؛ "
                "هیچ‌کدام ترجیح داده نشد و این ردیف در دوره ماهانه استفاده نشد."
            )
            series.warnings.append(f"برگه «{sheet}»: ردیف {row} — {note}")
        else:
            note = "سال این ردیف از هیچ منبع معتبری مشخص نشد و در دوره ماهانه استفاده نشد."
        series.rows_without_year.append(
            {
                "row": row,
                "month": labels[row][0],
                "address": address,
                "note": note,
            }
        )

    by_month: dict[str, list[tuple[int, str]]] = {}
    for row in sorted(rows_for_year):
        month = labels[row][0]
        cell = grid.get(row, column.index)
        by_month.setdefault(month, []).append((row, cell.address if cell is not None else ""))

    for month, entries in by_month.items():
        if len(entries) > 1:
            series.duplicates.append(
                {
                    "month": month,
                    "rows": [row for row, _ in entries],
                    "addresses": [address for _, address in entries],
                    "note": "برچسب ماه تکراری است؛ هیچ‌یک از مقادیر انتخاب یا جمع نشد.",
                }
            )
            series.warnings.append(
                f"برگه «{sheet}»: برچسب «{month}» در {len(entries)} ردیف تکرار شده است "
                f"({', '.join(address for _, address in entries)}); مقدار هیچ‌کدام انتخاب و جمع نشد."
            )
            continue
        row, _ = entries[0]
        cell = grid.get(row, column.index)
        raw = cell.value if cell is not None else None
        value = _decimal_value(raw)
        label_cell = grid.get(row, label_column.index)
        key = PeriodKey.create(year, month)
        if key is None:
            series.status = STATUS_AMBIGUOUS
            series.ambiguity = AMBIGUITY_YEAR_INVALID
            series.months = []
            series.warnings.append(
                f"برگه «{sheet}»: سال {year} برای ماه «{month}» یک دوره معتبر نمی‌سازد؛ "
                "دوره ماهانه ساخته نشد."
            )
            return series
        if value is None:
            series.months_without_value.append(
                {
                    "month": month,
                    "address": cell.address if cell is not None else "",
                    "raw": raw if isinstance(raw, (str, int, float)) or raw is None else str(raw),
                    "note": "مقدار این ماه خالی یا غیرعددی است؛ به صفر تبدیل نشد.",
                }
            )
            continue
        series.months.append(
            MonthRow(
                month=month,
                month_index=key.month_index,
                label=str(label_cell.value) if label_cell is not None else month,
                address=cell.address if cell is not None else "",
                label_address=label_cell.address if label_cell is not None else "",
                row=row,
                value=value,
                raw=raw,
                period_label=key.label,
            )
        )

    if not series.months:
        series.status = STATUS_AMBIGUOUS
        series.warnings.append(
            f"برگه «{sheet}»: هیچ ماه دارای مقدار عددی برای دوره {year} باقی نماند؛ دوره ماهانه ساخته نشد."
        )
        return series

    series.months.sort(key=lambda item: item.month_index)
    present = {item.month for item in series.months}
    series.missing_months = [name for name in JALALI_MONTHS if name not in present]
    series.status = STATUS_RESOLVED
    series.ambiguity = AMBIGUITY_NONE
    series.period = PeriodKey.create(year, series.months[0].month)
    series.notes.append(
        f"{len(series.months)} ماه برای سال {year} از برچسب ردیف‌ها شناسایی شد؛ "
        "ماه‌های غایب صفر نشدند."
    )
    return series
