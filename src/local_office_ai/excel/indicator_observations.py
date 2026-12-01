"""Canonical row-oriented indicator observations.

Administrative workbooks store a metric either as one column per reporting
period (``شاخص | 1404 | 1405``) or as a single measure column next to an
indicator label (``نوع شاخص | تعداد``).  Both layouts produce the same thing:
one observation per indicator cell.

This module is the single extraction model for that evidence.  It records the
original label, a normalized metric identity, the ``Decimal`` value, the unit,
the reporting period, the geographic/organizational scope, the source file,
worksheet, block and cell address, a classification confidence and an explicit
ambiguity status.

The model is domain-neutral.  Accident/violation meaning is applied by
:mod:`local_office_ai.excel.accident_semantics`, never here.  A layout that
cannot be proven to be a row-indicator table is either skipped or recorded as
ambiguous; it is never promoted to a definite metric.  Nothing is summed.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Iterable

from local_office_ai.core.models import DataRole, ValueKind
from local_office_ai.excel.normalization import (
    normalize_digits,
    normalize_text,
    parse_value,
)
from local_office_ai.excel.period_alignment import (
    GREGORIAN_MONTHS,
    JALALI_MONTHS,
    RELATION_CONTAINS,
    RELATION_EQUIVALENT,
    RELATION_WITHIN,
    NormalizedPeriod,
    compare_periods,
    parse_period,
)
from local_office_ai.excel.row_classification import (
    ROW_BLANK,
    ROW_CATEGORY,
    ROW_DATA,
    ROW_DATA_MISSING,
    ROW_DIFFERENCE,
    ROW_FOOTER,
    ROW_GROUP_HEADING,
    ROW_HEADER,
    ROW_NOTE,
    ROW_PERCENTAGE,
    ROW_SUBHEADER,
    ROW_SUBTOTAL,
    ROW_TITLE,
    ROW_TOTAL,
)
from local_office_ai.excel.semantic_vocabulary import (
    MEASURE_WORDS,
    has_identifier_word,
    has_measure_word,
    has_word,
)
from local_office_ai.excel.sheet_analyzer import summary_label_role
from local_office_ai.excel.units import detect_unit

AMBIGUITY_NONE = "none"
AMBIGUITY_MISSING_LABEL = "missing_label"
AMBIGUITY_NON_TEXT_LABEL = "non_text_label"
AMBIGUITY_DUPLICATE_IDENTITY = "duplicate_identity"
AMBIGUITY_UNCONFIRMED_LAYOUT = "unconfirmed_layout"
AMBIGUITY_UNRESOLVED_RELATION = "unresolved_relation"

AMBIGUITY_FA = {
    AMBIGUITY_NONE: "بدون ابهام",
    AMBIGUITY_MISSING_LABEL: "برچسب موجود نیست",
    AMBIGUITY_NON_TEXT_LABEL: "برچسب عددی/کدی است",
    AMBIGUITY_DUPLICATE_IDENTITY: "هویت شاخص تکراری و متناقض است",
    AMBIGUITY_UNCONFIRMED_LAYOUT: "چیدمان شاخص ردیفی قطعی نیست",
    AMBIGUITY_UNRESOLVED_RELATION: "رابطه والد/فرزند حل‌نشده است",
}

_MEASURE_ROLES = {
    DataRole.NUMERIC_MEASURE.value,
    DataRole.PERIOD_MEASURE.value,
    DataRole.CALCULATED.value,
}
_LABEL_ROLES = {
    DataRole.GROUP.value,
    DataRole.CATEGORICAL.value,
    DataRole.TEXT.value,
    DataRole.IDENTIFIER.value,
}
_STRUCTURAL_ROLES = {
    DataRole.IDENTIFIER.value,
    DataRole.TEMPORAL_KEY.value,
    DataRole.GROUP.value,
    DataRole.TEXT.value,
}
_EXCLUDED_ROW_ROLES = {
    ROW_HEADER,
    ROW_SUBHEADER,
    ROW_TITLE,
    ROW_NOTE,
    ROW_FOOTER,
    ROW_PERCENTAGE,
    ROW_DIFFERENCE,
    ROW_BLANK,
    ROW_GROUP_HEADING,
    "empty",
}
_ALLOWED_ROW_ROLES = {ROW_DATA, ROW_DATA_MISSING, ROW_CATEGORY, ROW_TOTAL, ROW_SUBTOTAL}

_PERCENT_WORDS = ("درصد", "percent", "ratio", "سهم", "نرخ")
_DIFFERENCE_WORDS = ("اختلاف", "تفاضل", "difference", "تغییر", "change")
_PERIOD_TOKEN = re.compile(r"(?<!\d)(?:1[34]\d{2}|19\d{2}|20\d{2})(?!\d)")

_INDICATOR_HEADER_WORDS = (
    "شاخص",
    "شاخص‌ها",
    "شاخصها",
    "شاخص‌های",
    "indicator",
    "indicators",
    "metric",
    "metrics",
    "kpi",
    "آماره",
)
_CATEGORY_HEADER_WORDS = (
    "نوع",
    "دسته",
    "گروه",
    "طبقه",
    "بخش",
    "category",
    "type",
    "kind",
    "group",
    "class",
)
_DESCRIPTIVE_HEADER_WORDS = (
    "شرح",
    "توضیح",
    "توضیحات",
    "ملاحظات",
    "یادداشت",
    "آدرس",
    "عنوان",
    "description",
    "comment",
    "note",
    "notes",
)
_ENTITY_HEADER_WORDS = (
    "شعبه",
    "نام",
    "کارمند",
    "پرسنل",
    "employee",
    "staff",
    "branch",
    "name",
)
_PLACE_HEADER_WORDS = (
    "منطقه",
    "ناحیه",
    "استان",
    "شهر",
    "شهرستان",
    "معبر",
    "خیابان",
    "جاده",
    "مسیر",
    "بلوار",
    "روستا",
    "region",
    "district",
    "city",
    "province",
    "street",
    "road",
    "route",
    "zone",
    "area",
)
_ORGANIZATIONAL_SCOPE_WORDS = (
    "شعبه",
    "واحد",
    "اداره",
    "سازمان",
    "branch",
    "unit",
    "department",
    "office",
)
_GENERIC_MEASURE_MODIFIERS = {
    "کل",
    "جمع",
    "مجموع",
    "total",
    "sum",
    "all",
}
_EXTRA_MEASURE_WORDS = {"نمره", "score"}
_MEASURE_WORD_SET = {word.casefold() for word in MEASURE_WORDS} | _EXTRA_MEASURE_WORDS

CONFIRMED_LAYOUT_THRESHOLD = 0.5
MINIMUM_LAYOUT_THRESHOLD = 0.35
_PREVIEW_ROWS = 200
_MAX_SCOPE_CHARS = 160


def _text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, Decimal):
        return format(value, "f")
    return str(value)


def decimal_value(value: Any) -> Decimal | None:
    """Parse one cell into ``Decimal`` without inventing a zero."""

    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    parsed = parse_value(value)
    if parsed.kind is ValueKind.NUMBER and parsed.value is not None:
        number = parsed.value
        if isinstance(number, Decimal):
            return number
        try:
            return Decimal(str(number))
        except (InvalidOperation, ValueError):
            return None
    return None


def period_label(period: NormalizedPeriod | None) -> str:
    if period is None:
        return ""
    if period.granularity == "year" and period.year:
        return str(period.year)
    if period.granularity == "month" and period.year and period.month:
        return f"{period.year}/{period.month:02d}"
    if period.granularity == "day" and period.start:
        return period.start.isoformat()
    return (period.label or "").strip()


def period_sort_key(label: str) -> tuple[int, str]:
    match = re.match(r"^(\d{4})(?:/(\d{1,2}))?(?:/(\d{1,2}))?$", label)
    if not match:
        return (9999, label)
    return (int(match.group(1)), label)


def base_label(header: str, period: NormalizedPeriod | None) -> str:
    text = normalize_text(normalize_digits(header or "")).strip()
    if period is not None and period.year:
        text = _PERIOD_TOKEN.sub(" ", text)
    text = re.sub(r"\s+", " ", text).strip(" -_/،:؛")
    return text


def is_percent_or_difference(header: str, role: str) -> bool:
    text = normalize_text(normalize_digits(header or "")).lower()
    if any(word in text for word in _PERCENT_WORDS):
        return True
    if role == DataRole.CALCULATED.value and any(
        word in text for word in _DIFFERENCE_WORDS
    ):
        return True
    return False


def cells_by_address(block: Any) -> dict[tuple[int, int], Any]:
    return {(cell.row, cell.column): cell for cell in getattr(block, "cells", [])}


def row_roles(block: Any) -> dict[int, str]:
    roles: dict[int, str] = {}
    for item in getattr(block, "row_roles", []) or []:
        if isinstance(item, dict) and item.get("row") is not None:
            roles[int(item["row"])] = str(item.get("role") or "")
    return roles


def _raw_cell_text(cell: Any) -> str:
    if cell is None:
        return ""
    value = getattr(cell, "value", None)
    if value is None:
        return ""
    return str(value).strip()


def _normalized_label(value: Any) -> str:
    return normalize_text(normalize_digits(str(value or ""))).strip()


def _metric_key(indicator: str) -> str:
    text = _normalized_label(indicator)
    text = re.sub(r"\s+", " ", text).strip(" -_/،:؛")
    return text


def _is_non_text_label(text: str) -> bool:
    prepared = normalize_digits(str(text or "")).strip()
    if not prepared:
        return False
    return re.fullmatch(r"[\d\s.,/:\-]+", prepared) is not None


def _tokens(text: str) -> list[str]:
    return [token for token in re.split(r"[^\w\u0600-\u06FF]+", text) if token]


def is_generic_measure_header(header: str) -> bool:
    """A measure header that names the measurement, not the indicator.

    ``تعداد``, ``مبلغ (ریال)`` and ``count`` are generic; ``تعداد پرونده`` and
    ``تعداد تصادف 1404`` carry a metric noun and therefore identify the column
    itself, so their rows are records, not indicators.
    """

    text = normalize_text(normalize_digits(str(header or ""))).casefold()
    tokens = _tokens(text)
    if not tokens:
        return False
    content: list[str] = []
    for token in tokens:
        if token in _GENERIC_MEASURE_MODIFIERS:
            continue
        # "امتیاز" and "score" are both measure words and unit aliases; the
        # measure meaning wins when the header names no other noun.
        if token in _MEASURE_WORD_SET:
            content.append(token)
            continue
        if detect_unit(token).unit:
            continue
        return False
    return bool(content)


def _metric_like(label: str) -> bool:
    if not label:
        return False
    if has_measure_word(label) or summary_label_role(label) is not None:
        return True
    tokens = [token for token in _tokens(label) if not token.isdigit()]
    if len(tokens) < 2:
        return False
    if has_identifier_word(label) or has_word(label, _PLACE_HEADER_WORDS):
        return False
    return True


def _preview_labels(
    block: Any, column: Any, first_row: int, last_row: int
) -> dict[int, tuple[str, str]]:
    cells = cells_by_address(block)
    preview: dict[int, tuple[str, str]] = {}
    for row in range(first_row, min(last_row, first_row + _PREVIEW_ROWS) + 1):
        cell = cells.get((row, int(column.index)))
        original = _raw_cell_text(cell)
        if not original:
            continue
        preview[row] = (original, _normalized_label(original))
    return preview


def _label_column_score(column: Any, labels: dict[int, tuple[str, str]], max_index: int) -> float:
    header = str(getattr(column, "header", "") or "")
    score = 0.0
    if has_word(header, _INDICATOR_HEADER_WORDS):
        score += 4.0
    elif has_word(header, _CATEGORY_HEADER_WORDS):
        score += 2.0
    if (
        has_word(header, _DESCRIPTIVE_HEADER_WORDS)
        or has_word(header, _ENTITY_HEADER_WORDS)
        or has_word(header, _PLACE_HEADER_WORDS)
        or has_identifier_word(header)
    ):
        score -= 2.0
    role = str(getattr(column, "semantic_role", "") or "")
    if role in {DataRole.GROUP.value, DataRole.CATEGORICAL.value}:
        score += 1.0
    elif role == DataRole.TEXT.value:
        score += 0.5
    elif role == DataRole.IDENTIFIER.value:
        score += 0.2
    values = [normalized for _original, normalized in labels.values() if normalized]
    if values:
        score += (len(set(values)) / len(values)) * 2.0
    if max_index > 0:
        score += (int(getattr(column, "index", 0) or 0) / max_index) * 0.1
    return score


def select_label_column(
    candidates: list[Any], block: Any, first_row: int, last_row: int
) -> Any | None:
    if not candidates:
        return None
    max_index = max(int(getattr(column, "index", 0) or 0) for column in candidates) or 1
    best: tuple[float, Any] | None = None
    for column in candidates:
        labels = _preview_labels(block, column, first_row, last_row)
        score = _label_column_score(column, labels, max_index)
        if best is None or score > best[0]:
            best = (score, column)
    return best[1] if best is not None else None


def _month_hint(token: str) -> tuple[str, int] | None:
    text = normalize_text(normalize_digits(str(token or ""))).strip()
    text = re.sub(r"\s*ماه$", "", text).strip()
    if text in JALALI_MONTHS:
        return "jalali", JALALI_MONTHS.index(text) + 1
    lowered = text.lower()
    if lowered in GREGORIAN_MONTHS:
        return "gregorian", GREGORIAN_MONTHS.index(lowered) + 1
    return None


def _period_span(period: NormalizedPeriod) -> int:
    if period.start is None or period.end is None:
        return 10**9
    return (period.end - period.start).days


def _single_period_token(entries: Iterable[Any]) -> str:
    """Resolve period evidence to one canonical token when the evidence agrees.

    A sheet name may say only ``مرداد`` while the table title says
    ``مرداد 1404``.  Refusing both tokens would drop a reliable month-year;
    accepting contradictory periods would invent one.  Detected periods must
    therefore be equivalent or nested, and the most specific (shortest range)
    wins.  A bare month name is checked against the chosen period's month, so a
    conflicting sheet name is never silently overridden.
    """

    tokens = set()
    for entry in entries or []:
        token = entry.get("token") if isinstance(entry, dict) else getattr(entry, "token", "")
        token = str(token or "").strip()
        if token:
            tokens.add(token)
    if not tokens:
        return ""
    if len(tokens) == 1:
        return next(iter(tokens))

    detected: list[tuple[str, NormalizedPeriod]] = []
    undetected: list[str] = []
    for token in tokens:
        period = parse_period(token)
        if period is not None and period.detected:
            detected.append((token, period))
        else:
            undetected.append(token)
    if not detected:
        return ""

    for index, (_token, period) in enumerate(detected):
        for _other_token, other in detected[index + 1 :]:
            relation = compare_periods(period, other).relation
            if relation not in {RELATION_EQUIVALENT, RELATION_CONTAINS, RELATION_WITHIN}:
                return ""

    chosen_token, chosen_period = detected[0]
    for token, period in detected[1:]:
        if (_period_span(period), -len(token)) < (
            _period_span(chosen_period),
            -len(chosen_token),
        ):
            chosen_token, chosen_period = token, period

    chosen_month = _month_hint(chosen_token)
    if chosen_period.month is not None and chosen_month is not None:
        for token in undetected:
            hint = _month_hint(token)
            if (
                hint is not None
                and hint[0] == chosen_month[0]
                and hint[1] != chosen_period.month
            ):
                return ""
    return chosen_token


def _layout_score(
    label_column: Any,
    labels: dict[int, tuple[str, str]],
    measure_columns: list[Any],
) -> tuple[float, list[str]]:
    header = str(getattr(label_column, "header", "") or "")
    reasons: list[str] = []
    score = 0.0
    if has_word(header, _INDICATOR_HEADER_WORDS):
        score += 0.45
        reasons.append("عنوان ستون برچسب واژه شاخص دارد")
    elif has_word(header, _CATEGORY_HEADER_WORDS):
        score += 0.20
        reasons.append("عنوان ستون برچسب واژه دسته/نوع دارد")
    if (
        has_word(header, _DESCRIPTIVE_HEADER_WORDS)
        or has_word(header, _ENTITY_HEADER_WORDS)
        or has_word(header, _PLACE_HEADER_WORDS)
        or has_identifier_word(header)
    ):
        score -= 0.35
        reasons.append("عنوان ستون برچسب به شناسه/توصیف/مکان شبیه است")
    if measure_columns and all(
        is_generic_measure_header(str(getattr(column, "header", "") or ""))
        for column in measure_columns
    ):
        score += 0.25
        reasons.append("ستون اندازه‌گیری فقط نوع اندازه را بیان می‌کند")
    values = [normalized for _original, normalized in labels.values() if normalized]
    if values:
        ratio = sum(1 for value in values if _metric_like(value)) / len(values)
        score += 0.20 * ratio
        if ratio >= 0.5:
            reasons.append("بیشتر برچسب‌ها به نام شاخص شبیه‌اند")
        unique_ratio = len(set(values)) / len(values)
        if unique_ratio >= 0.8:
            score += 0.15
            reasons.append("برچسب‌های ردیف یکتا هستند")
    return max(0.0, min(1.0, score)), reasons


def is_scope_column(column: Any) -> bool:
    """A geographic/organizational dimension, not a description or a person."""

    header = str(getattr(column, "header", "") or "")
    if has_word(header, _DESCRIPTIVE_HEADER_WORDS):
        return False
    if has_word(header, _PLACE_HEADER_WORDS) or has_word(
        header, _ORGANIZATIONAL_SCOPE_WORDS
    ):
        return True
    if has_word(header, _ENTITY_HEADER_WORDS) or has_identifier_word(header):
        return False
    return str(getattr(column, "semantic_role", "") or "") in {
        DataRole.GROUP.value,
        DataRole.CATEGORICAL.value,
    }


def _scope_text(
    block: Any,
    row: int,
    scope_columns: list[Any],
    cells: dict[tuple[int, int], Any],
) -> str:
    parts: list[str] = []
    for column in scope_columns:
        cell = cells.get((row, int(column.index)))
        value = _normalized_label(getattr(cell, "value", None))
        if not value or summary_label_role(value) is not None:
            continue
        if _is_non_text_label(value):
            # A row number or code is not a geographic/organizational scope.
            continue
        header = _normalized_label(getattr(column, "header", ""))
        parts.append(f"{header}: {value}" if header else value)
    text = " | ".join(parts)
    return text[:_MAX_SCOPE_CHARS]


def _has_numeric_value(row: int, columns: list[Any], cells: dict[tuple[int, int], Any]) -> bool:
    for column in columns:
        cell = cells.get((row, int(column.index)))
        if cell is not None and decimal_value(getattr(cell, "value", None)) is not None:
            return True
    return False


def _component_policy(
    block: Any,
    columns: list[Any],
    component_set: Any,
) -> tuple[dict[int, str], list[str]]:
    excluded: dict[int, str] = {}
    unresolved: list[str] = []
    if component_set is None:
        return excluded, unresolved
    boundaries = getattr(block, "boundaries", {}) or {}
    block_address = str(
        boundaries.get("address") or getattr(block, "block_id", "") or ""
    )
    for column in columns:
        try:
            decision = component_set.decision(
                getattr(block, "sheet", ""),
                block_address,
                header=str(getattr(column, "header", "") or ""),
                column_index=int(getattr(column, "index", 0) or 0),
            )
        except AttributeError:
            decision = None
        if decision is None:
            continue
        if not getattr(decision, "authoritative", True):
            unresolved.append(str(getattr(column, "header", "") or ""))
        for item in getattr(decision, "excluded_rows", []) or []:
            excluded.setdefault(
                int(item.row),
                "ردیف والد تأییدشده است و در مقایسه شاخص دوباره شمرده نمی‌شود.",
            )
        for item in getattr(decision, "ambiguous_rows", []) or []:
            excluded.setdefault(
                int(item.row),
                "رابطه والد/فرزند این ردیف حل‌نشده است؛ مقدار آن به‌عنوان "
                "شاخص قطعی منتشر نشد.",
            )
    return excluded, unresolved


@dataclass
class IndicatorObservation:
    """One indicator cell with its identity, value, period, scope and address."""

    original_label: str = ""
    indicator: str = ""
    metric_key: str = ""
    measure: str = ""
    value: Decimal | None = None
    period: str = ""
    scope: str = ""
    unit: str = ""
    source: str = ""
    sheet: str = ""
    block: str = ""
    address: str = ""
    row: int = 0
    column: int = 0
    column_header: str = ""
    row_label: str = ""
    role: str = "data"
    confidence: float = 0.0
    ambiguity: str = AMBIGUITY_NONE
    comparison_eligible: bool = True

    @property
    def ambiguity_label(self) -> str:
        return AMBIGUITY_FA.get(self.ambiguity, self.ambiguity)

    @property
    def is_definite(self) -> bool:
        return self.ambiguity == AMBIGUITY_NONE and bool(self.metric_key)

    def to_dict(self) -> dict[str, Any]:
        return {
            "original_label": self.original_label,
            "indicator": self.indicator,
            "metric_key": self.metric_key,
            "measure": self.measure,
            "row_label": self.row_label,
            "value": _text(self.value),
            "period": self.period,
            "scope": self.scope,
            "unit": self.unit,
            "source": self.source,
            "sheet": self.sheet,
            "block": self.block,
            "address": self.address,
            "row": self.row,
            "column": self.column,
            "column_header": self.column_header,
            "role": self.role,
            "confidence": round(self.confidence, 3),
            "ambiguity": self.ambiguity,
            "ambiguity_label": self.ambiguity_label,
            "comparison_eligible": self.comparison_eligible,
        }


@dataclass
class IndicatorObservationReport:
    source: str = ""
    observations: list[IndicatorObservation] = field(default_factory=list)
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

    @property
    def periods(self) -> list[str]:
        return sorted(
            {item.period for item in self.confirmed_observations if item.period},
            key=period_sort_key,
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "source": self.source,
            "periods": self.periods,
            "metric_names": self.metric_names,
            "observations": [item.to_dict() for item in self.observations],
            "excluded_rows": list(self.excluded_rows),
            "blocked_blocks": list(self.blocked_blocks),
            "warnings": list(self.warnings),
        }


def _resolved_month_rows(analysis: Any) -> dict[tuple[str, str], list[dict[str, Any]]]:
    """Resolved month-row series of every sheet, keyed by sheet and label column.

    A ``ماه | تعداد`` table is a monthly period series, not an unconfirmed row
    indicator: :mod:`local_office_ai.excel.month_rows` already proved the month
    labels and resolved their year.
    """

    index: dict[tuple[str, str], list[dict[str, Any]]] = {}
    intelligence = getattr(analysis, "intelligence", None)
    for sheet in getattr(intelligence, "sheets", []) or []:
        for item in getattr(sheet, "month_rows", []) or []:
            if str(item.get("status") or "") != "resolved" or not item.get("year"):
                continue
            key = (str(item.get("sheet") or ""), str(item.get("label_column") or ""))
            index.setdefault(key, []).append(item)
    return index


def build_indicator_observations(
    analysis: Any,
    *,
    source: str = "",
    component_set: Any = None,
) -> IndicatorObservationReport:
    """Extract canonical observations from every analyzable block."""

    report = IndicatorObservationReport(source=source)
    month_rows = _resolved_month_rows(analysis)
    if component_set is None:
        component_set = getattr(analysis, "component_set", None)
    extraction = getattr(analysis, "extraction", None)
    if extraction is None:
        report.warnings.append("مدل استخراج در دسترس نیست؛ شاخص ردیفی استخراج نشد.")
        return report
    if not report.source:
        report.source = str(
            getattr(extraction, "source_filename", "")
            or Path(str(getattr(getattr(analysis, "meta", None), "path", "") or "")).name
            or ""
        )
    for sheet in getattr(extraction, "sheets", []) or []:
        sheet_period = _single_period_token(getattr(sheet, "periods", []) or [])
        for block in getattr(sheet, "blocks", []) or []:
            _collect_block(
                block,
                report,
                source=report.source,
                sheet_period=sheet_period,
                component_set=component_set,
                month_rows=month_rows,
            )
    _mark_duplicate_identities(report)
    if not report.observations and not report.blocked_blocks and not report.excluded_rows:
        report.warnings.append(
            "هیچ بلوکی با شاخص ردیفی و مقدار عددی قابل استخراج پیدا نشد."
        )
    return report


def _month_row_series(
    month_rows: dict[tuple[str, str], list[dict[str, Any]]] | None,
    sheet: str,
    label_column: Any,
    measure_candidates: list[Any],
) -> list[dict[str, Any]]:
    """Resolved month-row series of this block (one per measure column and year)."""

    if not month_rows:
        return []
    candidates = month_rows.get((sheet, str(getattr(label_column, "letter", "") or "")))
    if not candidates:
        return []
    letters = {str(getattr(column, "letter", "") or "") for column in measure_candidates}
    return [item for item in candidates if str(item.get("column") or "") in letters]


def _collect_block(
    block: Any,
    report: IndicatorObservationReport,
    *,
    source: str,
    sheet_period: str,
    component_set: Any,
    month_rows: dict[tuple[str, str], list[dict[str, Any]]] | None = None,
) -> None:
    columns = list(getattr(block, "columns", []) or [])
    sheet = str(getattr(block, "sheet", "") or "")
    block_id = str(getattr(block, "block_id", "") or "")
    label_candidates = [
        column
        for column in columns
        if str(getattr(column, "semantic_role", "") or "") in _LABEL_ROLES
        and not is_percent_or_difference(
            str(getattr(column, "header", "") or ""),
            str(getattr(column, "semantic_role", "") or ""),
        )
    ]
    measure_candidates = [
        column
        for column in columns
        if str(getattr(column, "semantic_role", "") or "") in _MEASURE_ROLES
        and not is_percent_or_difference(
            str(getattr(column, "header", "") or ""),
            str(getattr(column, "semantic_role", "") or ""),
        )
    ]
    if not measure_candidates:
        return
    boundaries = getattr(block, "boundaries", {}) or {}
    first_row = int(boundaries.get("first_data_row") or 0)
    last_row = int(
        boundaries.get("block_end_row") or boundaries.get("last_data_row") or 0
    )
    if not first_row or not last_row:
        if label_candidates:
            report.blocked_blocks.append(
                {
                    "sheet": sheet,
                    "block": block_id,
                    "reason": "محدوده ردیف‌های داده مشخص نیست.",
                }
            )
        return

    period_columns: list[tuple[Any, NormalizedPeriod]] = []
    for column in measure_candidates:
        header = str(getattr(column, "header", "") or "")
        period = parse_period(str(getattr(column, "period", "") or "") or header)
        if period is None or period.year is None:
            continue
        period_columns.append((column, period))
    distinct_periods = {period_label(period) for _column, period in period_columns}
    period_mode = len(period_columns) >= 2 and len(distinct_periods) >= 2

    label_column = select_label_column(label_candidates, block, first_row, last_row)
    if label_column is None:
        if period_mode:
            report.blocked_blocks.append(
                {
                    "sheet": sheet,
                    "block": block_id,
                    "reason": "ستون برچسب ردیف شناسایی نشد؛ مقدار هر ردیف به شاخص نسبت داده نشد.",
                }
            )
        return

    month_row_series = _month_row_series(
        month_rows, sheet, label_column, measure_candidates
    )
    if month_row_series:
        # The month labels are a monthly period series already recorded by
        # ``month_rows``/``PeriodIntegration``; repeating them as row
        # indicators would publish the same cells under a second identity.
        excluded_labels = _preview_labels(block, label_column, first_row, last_row)
        excluded_roles = row_roles(block)
        years = "، ".join(
            dict.fromkeys(str(item.get("year") or "") for item in month_row_series)
        )
        for row in range(first_row, last_row + 1):
            if row not in excluded_labels:
                continue
            report.excluded_rows.append(
                {
                    "sheet": sheet,
                    "block": block_id,
                    "row": row,
                    "role": excluded_roles.get(row, ROW_DATA),
                    "label": excluded_labels[row][0],
                    "reason": (
                        f"برچسب ماه است و به‌عنوان دوره ماهانه سال {years} در ماتریس "
                        "دوره‌ها ثبت شده؛ به‌عنوان شاخص ردیفی تکرار نمی‌شود."
                    ),
                }
            )
        return

    layout_confidence = 1.0
    layout_ambiguity = AMBIGUITY_NONE
    if period_mode:
        active = list(period_columns)
    else:
        if not all(
            is_generic_measure_header(str(getattr(column, "header", "") or ""))
            for column in measure_candidates
        ):
            # The header names the metric, so the rows are records, not indicators.
            return
        active = [
            (
                column,
                parse_period(
                    str(getattr(column, "period", "") or "")
                    or str(getattr(column, "header", "") or "")
                ),
            )
            for column in measure_candidates
        ]
        labels = _preview_labels(block, label_column, first_row, last_row)
        score, reasons = _layout_score(label_column, labels, measure_candidates)
        if score < MINIMUM_LAYOUT_THRESHOLD:
            return
        layout_confidence = score
        if score < CONFIRMED_LAYOUT_THRESHOLD:
            layout_ambiguity = AMBIGUITY_UNCONFIRMED_LAYOUT
            report.warnings.append(
                f"چیدمان شاخص ردیفی در «{sheet}»/«{block_id}» قطعی نیست "
                f"(اطمینان {score:.0%}؛ {'؛ '.join(reasons) or 'شاهد کافی نیست'})؛ "
                "مقادیر فقط به‌عنوان شاهد ثبت شدند و به‌عنوان شاخص قطعی مقایسه نشدند."
            )

    scope_columns = [
        column
        for column in label_candidates
        if column is not label_column and is_scope_column(column)
    ]

    labels = _preview_labels(block, label_column, first_row, last_row)
    roles = row_roles(block)
    cells = cells_by_address(block)
    excluded_by_policy, unresolved_measures = _component_policy(
        block, [column for column, _period in active], component_set
    )
    if unresolved_measures:
        report.warnings.append(
            "استخراج برخی شاخص‌ها به‌عنوان مقدار قطعی منتشر نشد؛ مجموعه اجزای معتبر "
            "برای ستون‌های "
            + "، ".join(dict.fromkeys(unresolved_measures))
            + " حل‌نشده است."
        )

    block_period = _single_period_token(getattr(block, "periods", []) or []) or sheet_period
    measure_labels = {
        int(getattr(column, "index", 0) or 0): base_label(
            str(getattr(column, "header", "") or ""), period
        )
        for column, period in active
    }
    period_by_column = {
        int(getattr(column, "index", 0) or 0): (
            period_label(period) if period is not None and period.year else block_period
        )
        for column, period in active
    }
    single_measure = len(active) == 1

    for row in range(first_row, last_row + 1):
        if row in excluded_by_policy:
            report.excluded_rows.append(
                {
                    "sheet": sheet,
                    "block": block_id,
                    "row": row,
                    "role": roles.get(row, ROW_DATA),
                    "label": labels.get(row, ("", ""))[0],
                    "reason": excluded_by_policy[row],
                }
            )
            continue
        role = roles.get(row, ROW_DATA)
        if role in _EXCLUDED_ROW_ROLES:
            report.excluded_rows.append(
                {
                    "sheet": sheet,
                    "block": block_id,
                    "row": row,
                    "role": role,
                    "label": labels.get(row, ("", ""))[0],
                    "reason": "ردیف ساختاری/درصد/توضیح در شاخص ردیفی وارد نمی‌شود.",
                }
            )
            continue
        if role not in _ALLOWED_ROW_ROLES:
            report.excluded_rows.append(
                {
                    "sheet": sheet,
                    "block": block_id,
                    "row": row,
                    "role": role,
                    "label": labels.get(row, ("", ""))[0],
                    "reason": "نقش این ردیف برای شاخص ردیفی پشتیبانی نمی‌شود.",
                }
            )
            continue
        original, label = labels.get(row, ("", ""))
        if not label:
            report.excluded_rows.append(
                {
                    "sheet": sheet,
                    "block": block_id,
                    "row": row,
                    "role": role,
                    "label": original,
                    "reason": "برچسب شاخص خالی است؛ مقدار بدون هویت منتشر نمی‌شود.",
                }
            )
            continue
        if not _has_numeric_value(row, [column for column, _period in active], cells):
            continue
        scope = _scope_text(block, row, scope_columns, cells)
        row_ambiguity = layout_ambiguity
        if _is_non_text_label(original):
            row_ambiguity = AMBIGUITY_NON_TEXT_LABEL
        row_role = (
            "total"
            if role == ROW_TOTAL
            else "subtotal"
            if role == ROW_SUBTOTAL
            else "category"
            if role == ROW_CATEGORY
            else "data"
        )
        comparison_eligible = role != ROW_SUBTOTAL
        for column, period in active:
            cell = cells.get((row, int(column.index)))
            value = decimal_value(getattr(cell, "value", None)) if cell is not None else None
            if not period_mode and value is None:
                continue
            measure = measure_labels.get(int(column.index), "")
            if period_mode:
                indicator = (
                    label
                    if not measure or measure == label
                    else f"{label} - {measure}"
                )
            elif single_measure:
                indicator = label
            else:
                indicator = (
                    label
                    if not measure or measure == label
                    else f"{label} - {measure}"
                )
            observation = IndicatorObservation(
                original_label=original,
                indicator=indicator,
                metric_key=_metric_key(indicator),
                measure=measure,
                value=value,
                period=period_by_column.get(int(column.index), ""),
                scope=scope,
                unit=str(getattr(column, "unit", "") or "")
                or detect_unit(str(getattr(column, "header", "") or "")).unit,
                source=source,
                sheet=sheet,
                block=block_id,
                address=str(getattr(cell, "address", "") or "") if cell is not None else "",
                row=row,
                column=int(getattr(column, "index", 0) or 0),
                column_header=str(getattr(column, "header", "") or ""),
                row_label=label,
                role=row_role,
                confidence=layout_confidence,
                ambiguity=row_ambiguity,
                comparison_eligible=comparison_eligible,
            )
            report.observations.append(observation)


def _mark_duplicate_identities(report: IndicatorObservationReport) -> None:
    grouped: dict[tuple[str, str, str, str, str, str], list[IndicatorObservation]] = {}
    for item in report.observations:
        if not item.is_definite:
            continue
        grouped.setdefault(
            (
                item.source,
                item.sheet,
                item.block,
                item.metric_key,
                item.period,
                item.scope,
            ),
            [],
        ).append(item)
    for key, items in grouped.items():
        values = {item.value for item in items if item.value is not None}
        if len(values) <= 1:
            continue
        for item in items:
            item.ambiguity = AMBIGUITY_DUPLICATE_IDENTITY
        report.warnings.append(
            f"شاخص «{items[0].indicator}» در «{items[0].sheet}»/«{items[0].block}» "
            "با همان دوره و محدوده بیش از یک مقدار دارد؛ هویت آن قطعی نیست و مقایسه نشد."
        )


def combine_indicator_observations(
    reports: Iterable[IndicatorObservationReport],
) -> IndicatorObservationReport:
    combined = IndicatorObservationReport(source="folder")
    for report in reports:
        combined.observations.extend(report.observations)
        combined.excluded_rows.extend(report.excluded_rows)
        combined.blocked_blocks.extend(report.blocked_blocks)
        combined.warnings.extend(
            warning for warning in report.warnings if warning not in combined.warnings
        )
    return combined
