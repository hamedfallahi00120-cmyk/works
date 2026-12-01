"""Cross-source intelligence over already-analyzed administrative sources.

This engine never re-parses a cell and never recalculates an aggregate.  It
reads the evidence Python already produced (semantic matching, indicator
periods, accident semantics, duplicate control, statistical reconciliation and
the period matrix) and answers the multi-source questions:

* which source is primary, secondary, or only a report pattern;
* which fields mean the same thing and which only look alike;
* which indicators are comparable across periods and which are not;
* where two sources disagree on a value, a unit or a period;
* which indicator is absent from a source (coverage gap);
* whether the geographic scope (zone/passage) is the same;
* which duplicate/total/subtotal relation already blocks aggregation.

Every ambiguity is a ``REVIEW`` item for a human.  Nothing is deleted, merged or
summed here, and no model decision is accepted as a data edit.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path
from typing import Any, Iterable, Sequence

from local_office_ai.core.logging_config import get_logger
from local_office_ai.excel.period_alignment import (
    TEMPORAL_CONSECUTIVE,
    TEMPORAL_SAME_PERIOD,
    compare_temporal_periods,
    parse_period,
)

LOGGER = get_logger(__name__)

ROLE_PRIMARY = "primary"
ROLE_SECONDARY = "secondary"
ROLE_PATTERN = "pattern_only"
ROLE_SUPPORTING = "supporting_document"
ROLE_UNKNOWN = "unknown"

ROLE_FA = {
    ROLE_PRIMARY: "منبع اصلی",
    ROLE_SECONDARY: "منبع فرعی",
    ROLE_PATTERN: "الگوی گزارش (منبع آمار نیست)",
    ROLE_SUPPORTING: "سند پشتیبان",
    ROLE_UNKNOWN: "نامشخص",
}

STATUS_PASS = "PASS"
STATUS_WARNING = "WARNING"
STATUS_FAIL = "FAIL"
STATUS_REVIEW = "REVIEW"

KIND_PERIOD_CHANGE = "period_change"
KIND_SHARED_INDICATOR = "shared_indicator"
KIND_CONSECUTIVE_PERIOD = "consecutive_period"
KIND_TEMPORAL_COMPARISON = "temporal_comparison"

ZERO = Decimal("0")
HUNDRED = Decimal("100")


def _text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, Decimal):
        return format(value.normalize(), "f") if value != value.to_integral_value() else str(int(value))
    return str(value)


def _decimal(value: Any) -> Decimal | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, Decimal):
        return value
    try:
        return Decimal(str(value))
    except (ArithmeticError, TypeError, ValueError):
        return None


@dataclass
class SourceProfile:
    name: str
    path: str = ""
    file_type: str = "xlsx"
    domain: str = ""
    domain_label: str = ""
    sheets: int = 0
    rows: int = 0
    metrics: list[str] = field(default_factory=list)
    periods: list[str] = field(default_factory=list)
    units: dict[str, str] = field(default_factory=dict)
    indicator_observations: int = 0
    has_tables: bool = False
    is_report_pattern: bool = False
    status: str = "unknown"
    notes: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "name": self.name,
            "path": self.path,
            "file_type": self.file_type,
            "domain": self.domain,
            "domain_label": self.domain_label,
            "sheets": self.sheets,
            "rows": self.rows,
            "metrics": list(self.metrics),
            "periods": list(self.periods),
            "units": dict(self.units),
            "indicator_observations": self.indicator_observations,
            "has_tables": self.has_tables,
            "is_report_pattern": self.is_report_pattern,
            "status": self.status,
            "notes": list(self.notes),
        }


@dataclass
class SourceRole:
    source: str
    role: str
    score: float = 0.0
    reasons: list[str] = field(default_factory=list)

    @property
    def label_fa(self) -> str:
        return ROLE_FA.get(self.role, self.role)

    def to_dict(self) -> dict[str, Any]:
        return {
            "source": self.source,
            "role": self.role,
            "label_fa": self.label_fa,
            "score": round(self.score, 3),
            "reasons": list(self.reasons),
        }


@dataclass
class FieldMatch:
    source_a: str
    field_a: str
    source_b: str
    field_b: str
    decision: str
    comparable: bool = False
    period_a: str = ""
    period_b: str = ""
    unit_a: str = ""
    unit_b: str = ""
    reasons: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_a": self.source_a,
            "field_a": self.field_a,
            "source_b": self.source_b,
            "field_b": self.field_b,
            "decision": self.decision,
            "comparable": self.comparable,
            "period_a": self.period_a,
            "period_b": self.period_b,
            "unit_a": self.unit_a,
            "unit_b": self.unit_b,
            "reasons": list(self.reasons),
        }


@dataclass
class CrossSourceComparison:
    indicator: str
    source_a: str
    source_b: str
    period_a: str
    period_b: str
    value_a: Decimal | None = None
    value_b: Decimal | None = None
    difference: Decimal | None = None
    percent: Decimal | None = None
    address_a: str = ""
    address_b: str = ""
    status: str = ""
    note: str = ""
    scope: str = ""
    # ``period_change`` is the within-source previous/current change;
    # ``shared_indicator`` compares the same indicator in two sources;
    # ``consecutive_period`` / ``temporal_comparison`` compare two different,
    # non-overlapping periods carried by two different files.
    kind: str = KIND_PERIOD_CHANGE
    comparable: bool = True
    period_relation: str = ""
    reasons: list[str] = field(default_factory=list)
    sheet_a: str = ""
    sheet_b: str = ""
    block_a: str = ""
    block_b: str = ""
    unit: str = ""
    role_a: str = "data"
    role_b: str = "data"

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
            "source_a": self.source_a,
            "source_b": self.source_b,
            "period_a": self.period_a,
            "period_b": self.period_b,
            "value_a": _text(self.value_a),
            "value_b": _text(self.value_b),
            "difference": _text(self.difference),
            "percent": _text(self.percent),
            "direction": self.direction,
            "address_a": self.address_a,
            "address_b": self.address_b,
            "status": self.status,
            "note": self.note,
            "scope": self.scope,
            "kind": self.kind,
            "comparable": self.comparable,
            "period_relation": self.period_relation,
            "reasons": list(self.reasons),
            "sheet_a": self.sheet_a,
            "sheet_b": self.sheet_b,
            "block_a": self.block_a,
            "block_b": self.block_b,
            "unit": self.unit,
            "role_a": self.role_a,
            "role_b": self.role_b,
        }


@dataclass
class SourceConflict:
    kind: str
    sources: list[str]
    detail: str
    severity: str = STATUS_WARNING
    values: dict[str, Any] = field(default_factory=dict)
    review_required: bool = True
    addresses: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "kind": self.kind,
            "sources": list(self.sources),
            "detail": self.detail,
            "severity": self.severity,
            "values": {key: _text(value) for key, value in self.values.items()},
            "review_required": self.review_required,
            "addresses": list(self.addresses),
        }


@dataclass
class CoverageGap:
    indicator: str
    source: str
    other_sources: list[str] = field(default_factory=list)
    detail: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "indicator": self.indicator,
            "source": self.source,
            "other_sources": list(self.other_sources),
            "detail": self.detail,
        }


@dataclass
class GeographicDifference:
    dimension: str
    source_a: str
    source_b: str
    values_a: list[str] = field(default_factory=list)
    values_b: list[str] = field(default_factory=list)
    common: list[str] = field(default_factory=list)
    only_a: list[str] = field(default_factory=list)
    only_b: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "dimension": self.dimension,
            "source_a": self.source_a,
            "source_b": self.source_b,
            "values_a": list(self.values_a),
            "values_b": list(self.values_b),
            "common": list(self.common),
            "only_a": list(self.only_a),
            "only_b": list(self.only_b),
        }


@dataclass
class DuplicateEvidence:
    kind: str
    detail: str
    sources: list[str] = field(default_factory=list)
    status: str = STATUS_REVIEW
    safe_to_aggregate: bool = False

    def to_dict(self) -> dict[str, Any]:
        return {
            "kind": self.kind,
            "detail": self.detail,
            "sources": list(self.sources),
            "status": self.status,
            "safe_to_aggregate": self.safe_to_aggregate,
        }


@dataclass
class MultiSourceReport:
    sources: list[SourceProfile] = field(default_factory=list)
    roles: list[SourceRole] = field(default_factory=list)
    matches: list[FieldMatch] = field(default_factory=list)
    comparisons: list[CrossSourceComparison] = field(default_factory=list)
    conflicts: list[SourceConflict] = field(default_factory=list)
    coverage_gaps: list[CoverageGap] = field(default_factory=list)
    geography: list[GeographicDifference] = field(default_factory=list)
    duplicates: list[DuplicateEvidence] = field(default_factory=list)
    aggregation_relations: list[dict[str, Any]] = field(default_factory=list)
    review_items: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    status: str = STATUS_PASS

    @property
    def primary_source(self) -> SourceProfile | None:
        for role in self.roles:
            if role.role == ROLE_PRIMARY:
                return self.source(role.source)
        return self.sources[0] if self.sources else None

    def source(self, name: str) -> SourceProfile | None:
        for item in self.sources:
            if item.name == name:
                return item
        return None

    def to_dict(self) -> dict[str, Any]:
        return {
            "status": self.status,
            "sources": [item.to_dict() for item in self.sources],
            "roles": [item.to_dict() for item in self.roles],
            "matches": [item.to_dict() for item in self.matches],
            "comparisons": [item.to_dict() for item in self.comparisons],
            "conflicts": [item.to_dict() for item in self.conflicts],
            "coverage_gaps": [item.to_dict() for item in self.coverage_gaps],
            "geography": [item.to_dict() for item in self.geography],
            "duplicates": [item.to_dict() for item in self.duplicates],
            "aggregation_relations": list(self.aggregation_relations),
            "review_items": list(self.review_items),
            "warnings": list(self.warnings),
        }


class MultiSourceEngine:
    """Build one traceable cross-source report from analyzed sources."""

    def __init__(self, settings: Any = None) -> None:
        self.settings = settings

    def analyze(
        self,
        sources: Sequence[tuple[str, Any]],
        *,
        documents: Iterable[Any] = (),
        matching: Any = None,
        duplicate_control: Any = None,
        indicator_periods: Any = None,
        accident_semantics: Any = None,
    ) -> MultiSourceReport:
        report = MultiSourceReport()
        data_sources = [(name, analysis) for name, analysis in sources if analysis is not None]
        if indicator_periods is None:
            from local_office_ai.excel.indicator_periods import (
                combine_indicator_periods,
            )

            per_source = [
                getattr(analysis, "indicator_periods", None)
                for _name, analysis in data_sources
            ]
            per_source = [item for item in per_source if item is not None]
            if per_source:
                indicator_periods = combine_indicator_periods(per_source)
        for name, analysis in data_sources:
            report.sources.append(self._profile(name, analysis))
        for index, document in enumerate(documents):
            report.sources.append(self._document_profile(document, index))
        self._assign_roles(report)
        self._field_matches(report, matching)
        self._cross_source_comparisons(report, indicator_periods)
        self._temporal_comparisons(report, indicator_periods, duplicate_control)
        self._conflicts(report, data_sources, matching)
        self._non_comparable(report, indicator_periods)
        self._coverage_gaps(report, indicator_periods, accident_semantics)
        self._geography(report, accident_semantics, data_sources)
        self._duplicate_evidence(report, duplicate_control)
        self._finalize(report)
        return report

    # ------------------------------------------------------------------ #
    def _profile(self, name: str, analysis: Any) -> SourceProfile:
        meta = getattr(analysis, "meta", None)
        domain = getattr(analysis, "domain", None)
        generic = getattr(analysis, "generic", None)
        integration = getattr(analysis, "integration", None)
        indicators = getattr(analysis, "indicator_periods", None)
        units: dict[str, str] = {}
        for column in getattr(generic, "columns", []) or []:
            header = getattr(column, "header", "") or ""
            unit = getattr(column, "unit", "") or ""
            if header and unit:
                units[header] = unit
        metrics = list(getattr(integration, "metric_names", None) or [])
        indicator_metrics = list(getattr(indicators, "metric_names", None) or [])
        if not indicator_metrics:
            indicator_metrics = [
                item.indicator
                for item in getattr(indicators, "observations", []) or []
                if getattr(item, "is_definite", True)
            ]
        for item in indicator_metrics:
            if item not in metrics:
                metrics.append(item)
        confirmed = [
            item
            for item in getattr(indicators, "observations", []) or []
            if getattr(item, "is_definite", True)
        ]
        profile = SourceProfile(
            name=name,
            path=str(getattr(meta, "path", "") or ""),
            file_type="xlsx",
            domain=getattr(domain, "primary", "") or "",
            domain_label=getattr(domain, "label_fa", "") or "",
            sheets=len(getattr(meta, "sheets", None) or []),
            rows=int(getattr(generic, "row_count", 0) or 0),
            metrics=metrics,
            periods=list(getattr(integration, "periods", None) or []) or list(getattr(indicators, "periods", None) or []),
            units=units,
            indicator_observations=len(confirmed),
            has_tables=bool(getattr(analysis, "tables", None)),
            status="analyzed",
        )
        if not profile.metrics:
            profile.notes.append("هیچ شاخص عددی قابل مقایسه در این منبع شناسایی نشد.")
        return profile

    def _document_profile(self, document: Any, index: int) -> SourceProfile:
        source = Path(str(getattr(document, "source", "") or ""))
        name = (
            getattr(document, "name", None)
            or getattr(document, "filename", None)
            or (source.name if source else f"document-{index + 1}")
        )
        kind = str(getattr(document, "kind", "") or getattr(document, "file_type", "") or "document")
        file_type = Path(str(getattr(document, "file_type", "") or "")).suffix.lower().lstrip(".") or kind.lower()
        tables = list(getattr(document, "tables", None) or [])
        numeric_rows = 0
        for table in tables:
            for row in getattr(table, "rows", None) or []:
                if any(_decimal(value) is not None for value in row if value not in (None, "")):
                    numeric_rows += 1
        has_numeric_tables = numeric_rows > 0
        # Word is a report pattern/supporting document even when it contains
        # historical numeric tables.  Its figures are never current data.
        is_pattern = file_type in {"docx", "word", "doc"}
        notes: list[str] = []
        if is_pattern and tables:
            notes.append(
                "سند Word جدول دارد اما فقط الگو/سند پشتیبان است؛ اعداد آن "
                "منبع آمار جاری نیست."
            )
        elif is_pattern:
            notes.append("سند Word الگوی ساختار گزارش است و منبع آمار جاری نیست.")
        elif not has_numeric_tables:
            notes.append("متن سند خوانده شد؛ جدول عددی معتبری برای آمار پیدا نشد.")

        from local_office_ai.excel.domain_profiles import detect_domain_from_texts

        title = str(getattr(document, "title", "") or "")
        text_blocks = list(getattr(document, "text_blocks", None) or [])
        evidence_items: list[tuple[Any, str, str, bool]] = []
        if title:
            evidence_items.append((title, "title", str(name), False))
        for location, text in text_blocks[:20]:
            if text:
                evidence_items.append((text[:4000], "content", str(location), False))
        for table in tables:
            header_text = "، ".join(str(item) for item in table.headers if item)
            if header_text:
                evidence_items.append((header_text, "header", str(table.title or table.location), True))
        detected = detect_domain_from_texts(evidence_items)
        return SourceProfile(
            name=str(name),
            path=str(source or getattr(document, "path", "") or ""),
            file_type=file_type,
            domain=detected.primary if detected.status != "not_detected" else "",
            domain_label=detected.label_fa if detected.status != "not_detected" else "",
            rows=numeric_rows,
            has_tables=bool(tables),
            is_report_pattern=is_pattern,
            status="pattern" if is_pattern else "supporting",
            notes=notes,
        )

    def _assign_roles(self, report: MultiSourceReport) -> None:
        scored: list[tuple[float, SourceProfile]] = []
        for source in report.sources:
            score = (
                len(source.metrics) * 2
                + len(source.periods)
                + (2 if source.has_tables else 0)
                + min(source.rows, 500) / 500
            )
            if source.is_report_pattern:
                score = -1
            scored.append((score, source))
        scored.sort(key=lambda item: (-item[0], item[1].name))
        data_sources = [item for item in scored if not item[1].is_report_pattern]
        for index, (score, source) in enumerate(scored):
            if source.is_report_pattern:
                role = ROLE_PATTERN
                reasons = list(source.notes) or ["فایل Word؛ فقط الگوی گزارش و نه منبع آمار جاری."]
            elif source.file_type not in {"xlsx", "xlsm"}:
                role = ROLE_SUPPORTING
                reasons = ["سند پشتیبان غیر Excel؛ برای زمینه/الگو استفاده می‌شود و منبع آمار جاری نیست."]
            elif index == 0 and source.has_tables:
                role = ROLE_PRIMARY
                reasons = ["بیشترین شاخص/دوره و جدول قابل تحلیل در میان منابع داده Excel."]
            elif source.has_tables:
                role = ROLE_SECONDARY
                reasons = ["منبع داده دوم؛ برای مقایسه و تطبیق استفاده می‌شود."]
            else:
                role = ROLE_SUPPORTING
                reasons = list(source.notes) or ["سند بدون جدول عددی قابل اتکا."]
            report.roles.append(SourceRole(source=source.name, role=role, score=max(score, 0), reasons=reasons))
        primary = next((role for role in report.roles if role.role == ROLE_PRIMARY), None)
        if primary is None and data_sources:
            report.warnings.append("منبع اصلی با جدول عددی شناسایی نشد؛ نتیجه فقط توصیفی است.")

    @staticmethod
    def _matching_pairs(matching: Any) -> list[tuple[Any, Any, str, bool, list[str]]]:
        """Yield (left, right, decision, comparable, reasons) from a matching report."""

        pairs: list[tuple[Any, Any, str, bool, list[str]]] = []
        for name in ("matches", "probable", "ambiguities"):
            for match in getattr(matching, name, None) or []:
                members = list(getattr(match, "members", None) or [])
                if len(members) < 2:
                    continue
                status = getattr(getattr(match, "status", None), "value", str(getattr(match, "status", "")))
                reasons = list(getattr(match, "evidence", None) or [])
                if getattr(match, "reason", ""):
                    reasons.append(str(match.reason))
                pairs.append((members[0], members[1], status, bool(getattr(match, "comparable", False)), reasons))
        for rejection in getattr(matching, "rejections", None) or []:
            left = getattr(rejection, "left", None)
            right = getattr(rejection, "right", None)
            if left is None or right is None:
                continue
            pairs.append(
                (left, right, "rejected", False, [str(getattr(rejection, "reason", "") or "دلیل رد ثبت شده است.")])
            )
        return pairs

    def _field_matches(self, report: MultiSourceReport, matching: Any) -> None:
        for left, right, decision, comparable, reasons in self._matching_pairs(matching):
            report.matches.append(
                FieldMatch(
                    source_a=str(getattr(left, "source", "")),
                    field_a=str(getattr(left, "header", "")),
                    source_b=str(getattr(right, "source", "")),
                    field_b=str(getattr(right, "header", "")),
                    decision=decision,
                    comparable=comparable,
                    period_a="، ".join(getattr(left, "period_labels", None) or []),
                    period_b="، ".join(getattr(right, "period_labels", None) or []),
                    unit_a=getattr(getattr(left, "unit", None), "canonical", "") or "",
                    unit_b=getattr(getattr(right, "unit", None), "canonical", "") or "",
                    reasons=reasons,
                )
            )
        for match in getattr(matching, "ambiguities", None) or []:
            report.review_items.append(
                f"تطبیق «{getattr(match, 'normalized_label', '')}» مبهم است و به تأیید انسانی نیاز دارد."
            )

    def _cross_source_comparisons(self, report: MultiSourceReport, indicators: Any) -> None:
        comparisons = getattr(indicators, "comparisons", None) or []
        for item in comparisons:
            source = str(getattr(item, "source", "") or "")
            report.comparisons.append(
                CrossSourceComparison(
                    indicator=getattr(item, "indicator", ""),
                    source_a=source,
                    source_b=source,
                    period_a=getattr(item, "previous_period", ""),
                    period_b=getattr(item, "current_period", ""),
                    value_a=getattr(item, "previous", None),
                    value_b=getattr(item, "current", None),
                    difference=getattr(item, "difference", None),
                    percent=getattr(item, "percent", None),
                    address_a=getattr(item, "previous_address", ""),
                    address_b=getattr(item, "current_address", ""),
                    status=getattr(item, "status", ""),
                    note=getattr(item, "note", ""),
                    scope=getattr(item, "scope", ""),
                    kind=KIND_PERIOD_CHANGE,
                )
            )
        self._shared_indicator_comparisons(report, indicators)

    @staticmethod
    def _indicator_key(value: Any) -> str:
        from local_office_ai.excel.normalization import normalize_digits, normalize_text

        return normalize_text(normalize_digits(str(value or ""))).strip()

    @staticmethod
    def _period_identity(value: Any) -> str:
        raw = str(value or "")
        period = parse_period(raw)
        return period.key if period is not None and period.detected else raw

    def _shared_indicator_comparisons(self, report: MultiSourceReport, indicators: Any) -> None:
        """Compare the same row indicator when two different sources carry it.

        This consumes the observations Python already extracted.  It never
        re-reads a cell and never pools two files into one total.
        """

        observations = list(getattr(indicators, "observations", None) or [])
        grouped: dict[tuple[str, str, str, str], list[Any]] = {}
        for item in observations:
            if not getattr(item, "is_definite", True):
                continue
            if not getattr(item, "comparison_eligible", True):
                continue
            key = self._indicator_key(
                getattr(item, "metric_key", "")
                or getattr(item, "indicator", "")
                or getattr(item, "row_label", "")
            )
            period = str(getattr(item, "period", "") or "")
            value = _decimal(getattr(item, "value", None))
            source = str(getattr(item, "source", "") or "")
            if not key or not period or value is None or not source:
                continue
            grouped.setdefault(
                (
                    key,
                    self._period_identity(period),
                    str(getattr(item, "unit", "") or ""),
                    str(getattr(item, "scope", "") or ""),
                ),
                [],
            ).append(item)
        seen_pairs: set[tuple[str, str, str, str, str, str]] = set()
        for (key, period_identity, unit, scope), items in grouped.items():
            for index, first in enumerate(items):
                for second in items[index + 1:]:
                    source_a = str(getattr(first, "source", "") or "")
                    source_b = str(getattr(second, "source", "") or "")
                    if source_a == source_b:
                        continue
                    pair_key = tuple(sorted((source_a, source_b))) + (
                        key,
                        period_identity,
                        unit,
                        scope,
                    )
                    if pair_key in seen_pairs:
                        continue
                    seen_pairs.add(pair_key)
                    value_a = _decimal(getattr(first, "value", None))
                    value_b = _decimal(getattr(second, "value", None))
                    if value_a is None or value_b is None:
                        continue
                    difference = value_b - value_a
                    status = "same_value" if difference == 0 else "different_value"
                    note = (
                        "هر دو منبع همین شاخص را در همین دوره و محدوده ثبت کرده‌اند."
                        if difference == 0
                        else "مقدار ثبت‌شده دو منبع برای همین شاخص، دوره و محدوده یکسان نیست."
                    )
                    reasons = [
                        "بازه گزارش‌دهی دو منبع یکسان است؛ این مقایسه تغییر زمانی نیست.",
                    ]
                    if unit:
                        reasons.append(f"واحد هر دو سوی مقایسه «{unit}» است.")
                    if scope:
                        reasons.append(f"محدوده هر دو سوی مقایسه «{scope}» است.")
                    report.comparisons.append(
                        CrossSourceComparison(
                            indicator=str(getattr(first, "indicator", "") or getattr(first, "row_label", "")),
                            source_a=source_a,
                            source_b=source_b,
                            period_a=str(getattr(first, "period", "") or period_identity),
                            period_b=str(getattr(second, "period", "") or period_identity),
                            value_a=value_a,
                            value_b=value_b,
                            difference=difference,
                            percent=None,
                            address_a=str(getattr(first, "address", "") or ""),
                            address_b=str(getattr(second, "address", "") or ""),
                            status=status,
                            note=note,
                            scope=scope,
                            kind=KIND_SHARED_INDICATOR,
                            period_relation=TEMPORAL_SAME_PERIOD,
                            reasons=reasons,
                            sheet_a=str(getattr(first, "sheet", "") or ""),
                            sheet_b=str(getattr(second, "sheet", "") or ""),
                            block_a=str(getattr(first, "block", "") or ""),
                            block_b=str(getattr(second, "block", "") or ""),
                            unit=unit,
                            role_a=str(getattr(first, "role", "") or "data"),
                            role_b=str(getattr(second, "role", "") or "data"),
                        )
                    )

    @staticmethod
    def _identical_source_pairs(duplicate_control: Any) -> set[frozenset[str]]:
        """Source pairs that duplicate control proved content-identical."""

        pairs: set[frozenset[str]] = set()
        for group in getattr(duplicate_control, "duplicate_groups", None) or []:
            if not getattr(group, "identical", False):
                continue
            sources = sorted(
                {
                    str(getattr(member, "source", "") or "")
                    for member in getattr(group, "members", None) or []
                }
                - {""}
            )
            for index, first in enumerate(sources):
                for second in sources[index + 1 :]:
                    pairs.add(frozenset((first, second)))
        return pairs

    def _temporal_comparisons(
        self,
        report: MultiSourceReport,
        indicators: Any,
        duplicate_control: Any = None,
    ) -> None:
        """Compare one canonical indicator across two files with different periods.

        Each source must carry exactly one reliable period for the indicator.
        The periods must be different, use the same calendar and granularity,
        and not overlap.  Values are paired earlier → later; the result is a
        difference and (when the baseline is non-zero) a percentage change.
        Two files are never summed, and a same-period pair is left to the
        shared-indicator/conflict path.
        """

        observations = list(getattr(indicators, "observations", None) or [])
        if not observations:
            return
        duplicate_pairs = self._identical_source_pairs(duplicate_control)
        grouped: dict[tuple[str, str, str, str], list[tuple[Any, Any]]] = {}
        for item in observations:
            if not getattr(item, "is_definite", True):
                continue
            if not getattr(item, "comparison_eligible", True):
                continue
            value = _decimal(getattr(item, "value", None))
            source = str(getattr(item, "source", "") or "")
            key = self._indicator_key(
                getattr(item, "metric_key", "")
                or getattr(item, "indicator", "")
                or getattr(item, "row_label", "")
            )
            period = parse_period(str(getattr(item, "period", "") or ""))
            if value is None or not source or not key or period is None or not period.detected:
                continue
            grouped.setdefault(
                (
                    key,
                    str(getattr(item, "unit", "") or ""),
                    str(getattr(item, "scope", "") or ""),
                    source,
                ),
                [],
            ).append((period, item))

        per_metric: dict[tuple[str, str, str], dict[str, tuple[Any, Any]]] = {}
        for (key, unit, scope, source), entries in grouped.items():
            if len({period.key for period, _item in entries}) != 1:
                continue
            if len({_decimal(getattr(item, "value", None)) for _period, item in entries}) != 1:
                continue
            per_metric.setdefault((key, unit, scope), {})[source] = entries[0]

        for (key, unit, scope), by_source in per_metric.items():
            sources = sorted(by_source)
            for index, source_a in enumerate(sources):
                for source_b in sources[index + 1 :]:
                    if frozenset((source_a, source_b)) in duplicate_pairs:
                        continue
                    period_a, item_a = by_source[source_a]
                    period_b, item_b = by_source[source_b]
                    decision = compare_temporal_periods(period_a, period_b)
                    if not decision.comparable:
                        continue
                    if decision.ordered:
                        earlier_period, earlier_item = period_a, item_a
                        later_period, later_item = period_b, item_b
                    else:
                        earlier_period, earlier_item = period_b, item_b
                        later_period, later_item = period_a, item_a
                    value_a = _decimal(getattr(earlier_item, "value", None))
                    value_b = _decimal(getattr(later_item, "value", None))
                    if value_a is None or value_b is None:
                        continue
                    difference = value_b - value_a
                    percent: Decimal | None = None
                    status = "compared"
                    if value_a == ZERO:
                        status = "zero_baseline"
                    else:
                        percent = (difference / abs(value_a) * HUNDRED).quantize(
                            Decimal("0.01")
                        )
                    kind = (
                        KIND_CONSECUTIVE_PERIOD
                        if decision.relation == TEMPORAL_CONSECUTIVE
                        else KIND_TEMPORAL_COMPARISON
                    )
                    reasons = list(decision.reasons)
                    if unit:
                        reasons.append(f"واحد هر دو سوی مقایسه «{unit}» است.")
                    else:
                        reasons.append("هیچ واحدی برای این شاخص ثبت نشده و هیچ تبدیلی اعمال نشد.")
                    if scope:
                        reasons.append(f"محدوده هر دو سوی مقایسه «{scope}» است.")
                    reasons.append(
                        "مقدار هر منبع از سلول خودش خوانده شده و هیچ جمع بین‌فایلی ساخته نشد."
                    )
                    report.comparisons.append(
                        CrossSourceComparison(
                            indicator=str(
                                getattr(earlier_item, "indicator", "")
                                or getattr(earlier_item, "row_label", "")
                                or key
                            ),
                            source_a=str(getattr(earlier_item, "source", "") or source_a),
                            source_b=str(getattr(later_item, "source", "") or source_b),
                            period_a=str(
                                getattr(earlier_item, "period", "") or earlier_period.label
                            ),
                            period_b=str(
                                getattr(later_item, "period", "") or later_period.label
                            ),
                            value_a=value_a,
                            value_b=value_b,
                            difference=difference,
                            percent=percent,
                            address_a=str(getattr(earlier_item, "address", "") or ""),
                            address_b=str(getattr(later_item, "address", "") or ""),
                            status=status,
                            note=(
                                f"شاخص «{getattr(earlier_item, 'indicator', '') or key}» در دوره "
                                f"«{earlier_period.label}» و دوره «{later_period.label}» از دو فایل "
                                "مستقل مقایسه شد؛ این یک تفاضل است، نه جمع."
                            ),
                            scope=scope,
                            kind=kind,
                            comparable=True,
                            period_relation=decision.relation,
                            reasons=reasons,
                            sheet_a=str(getattr(earlier_item, "sheet", "") or ""),
                            sheet_b=str(getattr(later_item, "sheet", "") or ""),
                            block_a=str(getattr(earlier_item, "block", "") or ""),
                            block_b=str(getattr(later_item, "block", "") or ""),
                            unit=unit,
                            role_a=str(getattr(earlier_item, "role", "") or "data"),
                            role_b=str(getattr(later_item, "role", "") or "data"),
                        )
                    )

    @staticmethod
    def _cell_reference(item: Any) -> str:
        sheet = str(getattr(item, "sheet", "") or "")
        address = str(getattr(item, "address", "") or "")
        if sheet and address:
            return f"{sheet}!{address}"
        return address or sheet

    @staticmethod
    def _period_keys(items: list[Any]) -> set[str]:
        keys: set[str] = set()
        for item in items:
            period = parse_period(str(getattr(item, "period", "") or ""))
            if period is not None and period.detected:
                keys.add(period.key)
        return keys

    def _non_comparable(
        self, report: MultiSourceReport, indicators: Any
    ) -> None:
        """Record why a shared indicator was not compared across two sources.

        A pair that is blocked by a unit, scope or period mismatch is not a
        numeric comparison.  It is kept as a reviewable conflict with both cell
        addresses, so the report does not silently omit a requested comparison.
        """

        observations = list(getattr(indicators, "observations", None) or [])
        if not observations:
            return
        grouped: dict[str, dict[str, list[Any]]] = {}
        for item in observations:
            if not getattr(item, "is_definite", True):
                continue
            if not getattr(item, "comparison_eligible", True):
                continue
            value = _decimal(getattr(item, "value", None))
            source = str(getattr(item, "source", "") or "")
            key = self._indicator_key(
                getattr(item, "metric_key", "")
                or getattr(item, "indicator", "")
                or getattr(item, "row_label", "")
            )
            if value is None or not source or not key:
                continue
            grouped.setdefault(key, {}).setdefault(source, []).append(item)
        existing_unit_pairs = {
            frozenset(str(name) for name in getattr(conflict, "sources", []) or [])
            for conflict in report.conflicts
            if getattr(conflict, "kind", "") == "unit_conflict"
        }
        seen: set[tuple[frozenset[str], str]] = set()
        for key, by_source in grouped.items():
            sources = sorted(by_source)
            for index, source_a in enumerate(sources):
                for source_b in sources[index + 1 :]:
                    pair = frozenset((source_a, source_b))
                    if (pair, key) in seen:
                        continue
                    seen.add((pair, key))
                    first_items = by_source[source_a]
                    second_items = by_source[source_b]
                    period_keys_a = self._period_keys(first_items)
                    period_keys_b = self._period_keys(second_items)
                    period_ambiguous = len(period_keys_a) != 1 or len(period_keys_b) != 1
                    same_identity = [
                        (first, second)
                        for first in first_items
                        for second in second_items
                        if str(getattr(first, "unit", "") or "")
                        == str(getattr(second, "unit", "") or "")
                        and str(getattr(first, "scope", "") or "")
                        == str(getattr(second, "scope", "") or "")
                    ]
                    same_period_handled = False
                    comparable_handled = False
                    incompatible: list[tuple[Any, Any, Any]] = []
                    for first, second in same_identity:
                        left = parse_period(str(getattr(first, "period", "") or ""))
                        right = parse_period(str(getattr(second, "period", "") or ""))
                        if (
                            left is None
                            or right is None
                            or not left.detected
                            or not right.detected
                        ):
                            continue
                        decision = compare_temporal_periods(left, right)
                        if decision.relation == TEMPORAL_SAME_PERIOD:
                            same_period_handled = True
                            break
                        if decision.comparable and not period_ambiguous:
                            comparable_handled = True
                            break
                        if not decision.comparable:
                            incompatible.append((first, second, decision))
                    if same_period_handled or comparable_handled:
                        continue

                    first = first_items[0]
                    second = second_items[0]
                    reasons: list[str] = []
                    if period_ambiguous:
                        if not period_keys_a:
                            reasons.append(
                                f"دوره گزارش‌دهی برای شاخص «{key}» در «{source_a}» مشخص نیست."
                            )
                        elif len(period_keys_a) > 1:
                            reasons.append(
                                f"برای شاخص «{key}» در «{source_a}» بیش از یک دوره شناسایی شد."
                            )
                        if not period_keys_b:
                            reasons.append(
                                f"دوره گزارش‌دهی برای شاخص «{key}» در «{source_b}» مشخص نیست."
                            )
                        elif len(period_keys_b) > 1:
                            reasons.append(
                                f"برای شاخص «{key}» در «{source_b}» بیش از یک دوره شناسایی شد."
                            )
                    elif incompatible:
                        first, second, decision = incompatible[0]
                        reasons.append(
                            f"دوره «{getattr(first, 'period', '')}» با "
                            f"«{getattr(second, 'period', '')}» قابل مقایسه نیست."
                        )
                        reasons.extend(decision.reasons)
                    if not same_identity:
                        unit_a = str(getattr(first, "unit", "") or "")
                        unit_b = str(getattr(second, "unit", "") or "")
                        scope_a = str(getattr(first, "scope", "") or "")
                        scope_b = str(getattr(second, "scope", "") or "")
                        if unit_a != unit_b and pair not in existing_unit_pairs:
                            if unit_a and unit_b:
                                reasons.append(f"واحد «{unit_a}» با «{unit_b}» یکسان نیست.")
                            else:
                                reasons.append(
                                    "واحد اندازه‌گیری در یکی از منابع ثبت نشده و مقایسه قطعی نیست."
                                )
                        if scope_a != scope_b:
                            if scope_a and scope_b:
                                reasons.append(
                                    f"محدوده «{scope_a}» با «{scope_b}» یکسان نیست."
                                )
                            else:
                                reasons.append(
                                    "محدوده/دامنه در یکی از منابع ثبت نشده و مقایسه قطعی نیست."
                                )
                    if not reasons:
                        continue
                    reasons.append("به همین دلیل مقایسه عددی بین دو منبع انجام نشد.")
                    self._add_non_comparable(
                        report, key, source_a, source_b, first, second, reasons
                    )

    def _add_non_comparable(
        self,
        report: MultiSourceReport,
        key: str,
        source_a: str,
        source_b: str,
        first: Any,
        second: Any,
        reasons: list[str],
    ) -> None:
        label = str(
            getattr(first, "indicator", "")
            or getattr(first, "row_label", "")
            or key
        )
        addresses = [
            address
            for address in (self._cell_reference(first), self._cell_reference(second))
            if address
        ]
        report.conflicts.append(
            SourceConflict(
                kind="non_comparable",
                sources=[source_a, source_b],
                detail=f"شاخص «{label}»: " + " ".join(reasons),
                severity=STATUS_WARNING,
                values={
                    "indicator": label,
                    "period_a": str(getattr(first, "period", "") or ""),
                    "period_b": str(getattr(second, "period", "") or ""),
                    "unit_a": str(getattr(first, "unit", "") or ""),
                    "unit_b": str(getattr(second, "unit", "") or ""),
                    "scope_a": str(getattr(first, "scope", "") or ""),
                    "scope_b": str(getattr(second, "scope", "") or ""),
                },
                addresses=addresses,
            )
        )

    def _conflicts(
        self, report: MultiSourceReport, data_sources: list[tuple[str, Any]], matching: Any
    ) -> None:
        # Same concept with a different unit is a comparison blocker.
        for left, right, decision, _comparable, _reasons in self._matching_pairs(matching):
            if decision == "rejected":
                continue
            unit_a = getattr(getattr(left, "unit", None), "canonical", "") or ""
            unit_b = getattr(getattr(right, "unit", None), "canonical", "") or ""
            if unit_a and unit_b and unit_a != unit_b:
                report.conflicts.append(
                    SourceConflict(
                        kind="unit_conflict",
                        sources=[str(getattr(left, "source", "")), str(getattr(right, "source", ""))],
                        detail=(
                            f"واحد «{getattr(left, 'header', '')}» ({unit_a}) با "
                            f"«{getattr(right, 'header', '')}» ({unit_b}) یکسان نیست؛ "
                            "این دو شاخص در یک آمار ادغام نمی‌شوند."
                        ),
                        values={"unit_a": unit_a, "unit_b": unit_b},
                    )
                )
        # Metadata conflicts kept by each analysis (year label vs title/sheet).
        for name, analysis in data_sources:
            intelligence = getattr(analysis, "intelligence", None)
            for sheet in getattr(intelligence, "sheets", []) or []:
                for conflict in getattr(sheet, "metadata_conflicts", None) or []:
                    report.conflicts.append(
                        SourceConflict(
                            kind="metadata_conflict",
                            sources=[name],
                            detail=getattr(conflict, "message", str(conflict)),
                            values={},
                        )
                    )
        # Two sources with the same indicator in the same period and scope but
        # different values.  The identity includes the unit and the scope, so a
        # zone breakdown is never compared with another zone or another unit.
        by_identity: dict[
            tuple[str, str, str, str],
            dict[str, tuple[Decimal, str, str, str]],
        ] = {}
        for name, analysis in data_sources:
            indicators = getattr(analysis, "indicator_periods", None)
            for observation in getattr(indicators, "observations", None) or []:
                if not getattr(observation, "is_definite", True):
                    continue
                if not getattr(observation, "comparison_eligible", True):
                    continue
                value = _decimal(getattr(observation, "value", None))
                if value is None:
                    continue
                key = str(
                    getattr(observation, "metric_key", "")
                    or getattr(observation, "indicator", "")
                    or ""
                )
                period = str(getattr(observation, "period", "") or "")
                if not key or not period:
                    continue
                parsed = parse_period(period)
                identity = (
                    key,
                    parsed.key if parsed is not None and parsed.detected else period,
                    str(getattr(observation, "unit", "") or ""),
                    str(getattr(observation, "scope", "") or ""),
                )
                per_source = by_identity.setdefault(identity, {})
                if name in per_source:
                    continue
                address = str(getattr(observation, "address", "") or "")
                sheet = str(getattr(observation, "sheet", "") or "")
                per_source[name] = (
                    value,
                    f"{sheet}!{address}" if sheet and address else address,
                    str(getattr(observation, "indicator", "") or key),
                    parsed.label if parsed is not None and parsed.detected else period,
                )
        for (_key, _period_identity, _unit, _scope), per_source in by_identity.items():
            names = list(per_source)
            for index, first_name in enumerate(names):
                for second_name in names[index + 1:]:
                    first_value, first_address, first_label, period_label = per_source[first_name]
                    second_value, second_address, _second_label, second_period_label = per_source[
                        second_name
                    ]
                    if first_value == second_value:
                        continue
                    display_period = period_label or second_period_label
                    report.conflicts.append(
                        SourceConflict(
                            kind="value_conflict",
                            sources=[first_name, second_name],
                            detail=(
                                f"شاخص «{first_label}» در دوره {display_period} در «{first_name}» مقدار "
                                f"{_text(first_value)} و در «{second_name}» مقدار "
                                f"{_text(second_value)} دارد."
                            ),
                            severity=STATUS_FAIL,
                            values={
                                "period": display_period,
                                "value_a": first_value,
                                "value_b": second_value,
                            },
                            addresses=[first_address, second_address],
                        )
                    )
        # Documented periods that do not agree across sources.
        period_sets = {
            name: set(str(item) for item in (getattr(getattr(analysis, "integration", None), "periods", None) or []))
            for name, analysis in data_sources
        }
        period_sets = {name: periods for name, periods in period_sets.items() if periods}
        if len(period_sets) >= 2:
            names = list(period_sets)
            for index, first in enumerate(names):
                for second in names[index + 1:]:
                    if period_sets[first] != period_sets[second]:
                        report.conflicts.append(
                            SourceConflict(
                                kind="period_coverage_difference",
                                sources=[first, second],
                                detail=(
                                    f"دوره‌های «{first}» ({'، '.join(sorted(period_sets[first]))}) با "
                                    f"«{second}» ({'، '.join(sorted(period_sets[second]))}) یکسان نیست."
                                ),
                                severity=STATUS_WARNING,
                            )
                        )

    def _coverage_gaps(
        self, report: MultiSourceReport, indicators: Any, accident_semantics: Any
    ) -> None:
        per_source: dict[str, set[str]] = {}
        observations = [
            item
            for item in getattr(indicators, "observations", None) or []
            if getattr(item, "is_definite", True)
        ]
        for source in report.sources:
            if source.is_report_pattern or not source.has_tables:
                continue
            per_source[source.name] = {
                str(getattr(item, "indicator", "") or "")
                for item in observations
                if str(getattr(item, "source", "") or "") == source.name
            }
        # Keep the profile's monthly metrics as well as the row indicators.
        for source in report.sources:
            if source.name in per_source:
                per_source[source.name] |= set(source.metrics)
        names = [name for name, values in per_source.items() if values]
        for name in names:
            others = [other for other in names if other != name]
            if not others:
                continue
            union = set().union(*(per_source[other] for other in others))
            for indicator in sorted(union - per_source[name]):
                report.coverage_gaps.append(
                    CoverageGap(
                        indicator=indicator,
                        source=name,
                        other_sources=others,
                        detail=f"شاخص «{indicator}» در «{name}» ثبت نشده است.",
                    )
                )
        for source in report.sources:
            if source.is_report_pattern:
                continue
            if not source.metrics and not source.has_tables:
                report.warnings.append(f"«{source.name}» شاخص عددی برای پوشش دادن ندارد.")

    def _geography(
        self, report: MultiSourceReport, accident_semantics: Any, data_sources: list[tuple[str, Any]]
    ) -> None:
        places: dict[str, dict[str, set[str]]] = {}
        combined = accident_semantics
        # Per-analysis reports give the real per-source geography.
        for name, analysis in data_sources:
            item = getattr(analysis, "accident_semantics", None)
            if item is None:
                continue
            places[name] = {
                "zone": set(getattr(item, "zones", None) or []),
                "passage": set(getattr(item, "passages", None) or []),
            }
        if combined is not None and not places:
            places["accident"] = {
                "zone": set(getattr(combined, "zones", None) or []),
                "passage": set(getattr(combined, "passages", None) or []),
            }
        names = [name for name, values in places.items() if values["zone"] or values["passage"]]
        for index, first in enumerate(names):
            for second in names[index + 1:]:
                for dimension in ("zone", "passage"):
                    values_a = places[first][dimension]
                    values_b = places[second][dimension]
                    if not values_a and not values_b:
                        continue
                    report.geography.append(
                        GeographicDifference(
                            dimension=dimension,
                            source_a=first,
                            source_b=second,
                            values_a=sorted(values_a),
                            values_b=sorted(values_b),
                            common=sorted(values_a & values_b),
                            only_a=sorted(values_a - values_b),
                            only_b=sorted(values_b - values_a),
                        )
                    )

    def _duplicate_evidence(self, report: MultiSourceReport, duplicate_control: Any) -> None:
        for group in getattr(duplicate_control, "duplicate_groups", None) or []:
            members = list(getattr(group, "members", None) or [])
            sources = list(dict.fromkeys(getattr(member, "source", "") for member in members))
            report.duplicates.append(
                DuplicateEvidence(
                    kind=str(getattr(group, "kind", "duplicate")),
                    detail=getattr(group, "reason", "") or "گروه محتوای تکراری/مشابه شناسایی شد.",
                    sources=[source for source in sources if source],
                    safe_to_aggregate=bool(getattr(group, "safe_to_aggregate", False)),
                )
            )
        for record in getattr(duplicate_control, "record_duplicates", None) or []:
            keys = "، ".join(getattr(record, "key_values", None) or [])
            rows = "، ".join(str(item) for item in (getattr(record, "row_numbers", None) or []))
            kind = str(getattr(record, "kind", "identical"))
            report.duplicates.append(
                DuplicateEvidence(
                    kind=f"record_{kind}",
                    detail=(
                        f"رکورد تکراری در «{getattr(record, 'source', '')}/{getattr(record, 'sheet', '')}» "
                        f"با کلید {keys or '—'} در ردیف‌های {rows or '—'}؛ هیچ ردیفی حذف نشد."
                    ),
                    sources=[str(getattr(record, "source", ""))] if getattr(record, "source", "") else [],
                    status=STATUS_REVIEW,
                    safe_to_aggregate=False,
                )
            )
            if kind != "identical":
                report.review_items.append(
                    f"رکورد مشابه با کلید {keys or '—'} در «{getattr(record, 'source', '')}» "
                    "تکراری قطعی نیست و به تأیید انسانی نیاز دارد."
                )
        for relation in getattr(duplicate_control, "category_relations", None) or []:
            kind = getattr(relation, "kind", "")
            report.aggregation_relations.append(
                {
                    "kind": getattr(kind, "value", kind),
                    "source": getattr(relation, "source", ""),
                    "sheet": getattr(relation, "sheet", ""),
                    "block": getattr(relation, "block", ""),
                    "parent": getattr(relation, "parent_label", ""),
                    "children": list(getattr(relation, "child_labels", None) or []),
                    "confirmed": bool(getattr(relation, "confirmed", False)),
                }
            )
        for decision in getattr(duplicate_control, "decisions", None) or []:
            status = getattr(getattr(decision, "status", None), "value", getattr(decision, "status", ""))
            if status and status != "allowed":
                report.review_items.append(
                    f"تجمیع/تطبیق «{getattr(decision, 'metric', '')}» وضعیت {status} دارد و به تأیید انسانی نیاز دارد."
                    + (" " + "؛ ".join(getattr(decision, "reasons", None) or []) if getattr(decision, "reasons", None) else "")
                )

    def _finalize(self, report: MultiSourceReport) -> None:
        for conflict in report.conflicts:
            if conflict.review_required:
                report.review_items.append(conflict.detail)
        for gap in report.coverage_gaps:
            report.review_items.append(gap.detail)
        if any(item.severity == STATUS_FAIL for item in report.conflicts):
            report.status = STATUS_FAIL
        elif report.conflicts or report.coverage_gaps or report.review_items:
            report.status = STATUS_WARNING
        else:
            report.status = STATUS_PASS
        report.review_items = list(dict.fromkeys(report.review_items))


def analyze_multi_source(
    sources: Sequence[tuple[str, Any]],
    *,
    settings: Any = None,
    documents: Iterable[Any] = (),
    matching: Any = None,
    duplicate_control: Any = None,
    indicator_periods: Any = None,
    accident_semantics: Any = None,
) -> MultiSourceReport:
    return MultiSourceEngine(settings).analyze(
        sources,
        documents=documents,
        matching=matching,
        duplicate_control=duplicate_control,
        indicator_periods=indicator_periods,
        accident_semantics=accident_semantics,
    )
