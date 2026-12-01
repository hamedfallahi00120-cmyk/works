"""Deterministic understanding of a Persian analysis request.

The user writes one or two sentences ("مقایسه ماهانه شاخص‌های تردد و گزارش
مدیریتی بده") and the engine must decide which analysis and which sheets are
actually needed.  This module only *classifies* the request: no figure is ever
produced or changed here.  Everything numeric still comes from Python.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any, Iterable

from local_office_ai.excel.normalization import normalize_digits, normalize_text
from local_office_ai.excel.period_alignment import GREGORIAN_MONTHS, JALALI_MONTHS

# --------------------------------------------------------------------------- #
# Intent vocabulary
# --------------------------------------------------------------------------- #
# The requested operation is separate from the metric, the period and the
# grouping dimension.  A ranking request names an operation ("highest"), not a
# metric, so the operation words must never leak into the metric phrase.
OPERATION_RANK_HIGHEST = "rank_highest"
OPERATION_RANK_LOWEST = "rank_lowest"
OPERATION_COMPARE = "compare"
OPERATION_TREND = "trend"
OPERATION_QUALITY = "data_quality"
OPERATION_DISCREPANCY = "discrepancy"
OPERATION_GROUP = "group_comparison"
OPERATION_CORRELATION = "correlation"
OPERATION_DISTRIBUTION = "distribution"
OPERATION_SUMMARY = "summary"

OPERATION_FA = {
    OPERATION_RANK_HIGHEST: "رتبه‌بندی از بیشترین به کمترین",
    OPERATION_RANK_LOWEST: "رتبه‌بندی از کمترین به بیشترین",
    OPERATION_COMPARE: "مقایسه دوره‌ها",
    OPERATION_TREND: "روند زمانی",
    OPERATION_QUALITY: "کیفیت داده",
    OPERATION_DISCREPANCY: "کنترل مغایرت و جمع",
    OPERATION_GROUP: "مقایسه گروه‌ها",
    OPERATION_CORRELATION: "همبستگی",
    OPERATION_DISTRIBUTION: "توزیع فراوانی",
    OPERATION_SUMMARY: "خلاصه و تحلیل کلی",
}

# Ranking dimension the request asks about, not the operation itself.
DIMENSION_MONTH = "month"
DIMENSION_INDICATOR = "indicator"
DIMENSION_ROW = "row"
DIMENSION_SOURCE = "source"

# Measure words name a *kind* of figure, not a metric.  They only hint which
# numeric column the request is about; the real metric comes from the data.
_MEASURE_HINTS = (
    "تعداد کل",
    "تعداد",
    "مجموع",
    "جمع",
    "مبلغ",
    "میانگین",
    "مقدار",
    "درصد",
    "count",
    "total",
    "sum",
    "amount",
    "average",
)

RANKING_DIMENSION_FA = {
    DIMENSION_MONTH: "ماه",
    DIMENSION_INDICATOR: "شاخص",
    DIMENSION_ROW: "برچسب ردیف",
    DIMENSION_SOURCE: "منبع (فایل)",
}

SCOPE_SUMMARY = "summary"
SCOPE_COMPARISON = "period_comparison"
SCOPE_TREND = "trend"
SCOPE_RANKING = "ranking"
SCOPE_QUALITY = "data_quality"
SCOPE_GROUP = "group_comparison"
SCOPE_CORRELATION = "correlation"
SCOPE_DISTRIBUTION = "distribution"
SCOPE_DISCREPANCY = "discrepancy"

SCOPE_FA = {
    SCOPE_SUMMARY: "خلاصه و تحلیل کلی",
    SCOPE_COMPARISON: "مقایسه دوره‌ها",
    SCOPE_TREND: "روند زمانی",
    SCOPE_RANKING: "رتبه‌بندی و بیشترین/کمترین",
    SCOPE_QUALITY: "کیفیت داده",
    SCOPE_GROUP: "مقایسه گروه‌ها",
    SCOPE_CORRELATION: "همبستگی",
    SCOPE_DISTRIBUTION: "توزیع فراوانی",
    SCOPE_DISCREPANCY: "مغایرت‌ها و کنترل جمع",
}

_PATTERNS: dict[str, tuple[str, ...]] = {
    SCOPE_COMPARISON: (
        "مقایسه", "مقایسه‌ای", "نسبت به", "در برابر", "تفاوت", "اختلاف",
        "درصد تغییر", "رشد", "کاهش", "افزایش", "سال قبل", "سال گذشته", "دوره قبل",
    ),
    SCOPE_TREND: ("روند", "رویه", "تغییرات زمانی", "سیر", "طی ماه", "طی سال", "trend"),
    SCOPE_RANKING: (
        "بیشترین", "کمترین", "رتبه", "رتبه‌بندی", "بهترین", "بدترین",
        "بالاترین", "پایین‌ترین", "اول", "top", "rank",
    ),
    SCOPE_QUALITY: (
        "کیفیت", "ناقص", "تکراری", "خالی", "نامعتبر", "خطا", "کنترل کیفیت",
        "اعتبارسنجی", "پاکسازی",
    ),
    SCOPE_GROUP: ("گروه", "به تفکیک", "بر اساس", "دسته", "طبقه"),
    SCOPE_CORRELATION: ("همبستگی", "رابطه", "correlation"),
    SCOPE_DISTRIBUTION: ("توزیع", "فراوانی", "بازه", "هیستوگرام"),
    SCOPE_DISCREPANCY: (
        "مغایرت", "تطبیق", "جمع کل", "کنترل جمع", "حسابرسی", "اختلاف جمع",
    ),
}

_PERIOD_WORDS = {
    "ماهانه": "month",
    "ماهی": "month",
    "روزانه": "day",
    "روزی": "day",
    "سالانه": "year",
    "سال": "year",
    "فصلی": "quarter",
}

_AGGREGATION_WORDS = {
    "جمع": "sum",
    "مجموع": "sum",
    "میانگین": "mean",
    "میانه": "median",
    "تعداد": "count",
    "درصد": "percent",
}

_OUTPUT_HINTS = {
    "table_only": ("فقط جدول", "فقط یک جدول", "جدول بده", "فقط خروجی جدولی", "table only"),
    "dashboard": ("داشبورد", "dashboard"),
    "chart": ("نمودار", "چارت", "char", "بصری", "گراف"),
    "management": ("گزارش مدیریتی", "گزارش مدیران", "خلاصه مدیریتی", "مدیریتی"),
    "report": ("گزارش", "report"),
    "audit": ("حسابرسی کامل", "جزئیات فنی", "audit", "ردیابی منبع", "داده خام"),
}

# Words that carry no discriminating power when matching a metric header.
_STOPWORDS = {
    "تعداد", "کل", "مجموع", "جمع", "مقدار", "درصد", "نسبت", "شاخص", "میزان",
    "و", "در", "به", "از", "برای", "با", "که", "را", "های", "ها", "یک", "دو",
    "ماه", "ماهه", "سال", "روز", "روزانه", "کل", "ساز", "عملکرد",
    "لطفا", "لطفاً", "می", "خواهم", "بده", "بدهید", "تهیه", "کن", "کنید",
}

# Operation, question and ranking words.  They describe what to do with a
# metric; they never identify one.
_OPERATION_TOKENS = {
    "بیشترین", "کمترین", "بیشتر", "کمتر", "بالاترین", "پایین‌ترین", "پایینترین",
    "بالاتر", "پایین‌تر", "بهترین", "بدترین", "رتبه", "رتبه‌بندی", "رتبهبندی",
    "اول", "دوم", "سوم", "top", "rank", "highest", "lowest", "most", "least",
    "مقایسه", "مقایسه‌ای", "روند", "توزیع", "فراوانی", "همبستگی", "رابطه",
    "کدام", "کدامیک", "چند", "چقدر", "چیست", "چه", "دارد", "دارند", "دارای",
    "است", "هست", "شود", "شد", "باشد", "کنید", "کن", "بده", "بدهید",
    "بر", "اساس", "تفکیک", "سطح", "بین", "طی", "دوره", "دوره‌ای", "قبل",
    "گذشته", "جاری", "کنونی", "نسبت", "برابر", "اختلاف", "تفاوت", "درصد",
    "تغییر", "رشد", "کاهش", "افزایش", "کنترل", "مغایرت", "تطبیق",
    "گزارش", "تحلیل", "جدول", "نمودار", "داشبورد", "مدیریتی", "بدهید",
    "بندی", "اساس", "مبنای", "حسب", "نظر", "میزان",
}

# Period words are periods, never metric names.
_PERIOD_TOKENS = set(JALALI_MONTHS) | set(GREGORIAN_MONTHS) | {
    "ماه", "ماهه", "ماهانه", "سال", "سالانه", "روز", "روزانه", "فصل",
    "فصلی", "سه", "شش", "نه", "نیمه", "بهار", "تابستان", "پایان", "زمستان",
}

_YEAR_TOKEN = re.compile(r"^(?:1[34]\d{2}|19\d{2}|20\d{2})$")

# Words that name the ranking/grouping dimension rather than a measure.
_DIMENSION_TOKENS = {
    "فایل", "فایل‌ها", "فایلها", "منبع", "منابع", "پوشه", "پوشه‌ها",
    "شاخص", "شاخص‌ها", "شاخصها", "نماگر", "نماگرها", "indicator",
    "ماه", "ماه‌ها", "ماهها", "سال", "سال‌ها", "روز", "روزها",
    "ردیف", "ردیف‌ها", "ردیفها", "منطقه", "مناطق", "شهرستان", "شهرستان‌ها",
    "شهرستانها", "استان", "استان‌ها", "استانها", "واحد", "واحدها",
    "گروه", "گروه‌ها", "گروهها", "دسته", "دسته‌ها", "دستهها", "کلانتری",
    "کلانتری‌ها", "کلانتریها", "بخش", "بخش‌ها", "بخشها",
}



_SHEET_LANGUAGE = {
    "dashboard": "داشبورد",
    "management": "خلاصه مدیریتی",
    "request": "پاسخ درخواست",
    "monthly": "جدول ماهانه شاخص‌ها",
    "comparison": "مقایسه دوره‌ای شاخص‌ها",
    "descriptive": "آمار توصیفی",
    "frequency": "توزیع فراوانی",
    "groups": "تحلیل گروه‌ها",
    "trend": "روند و همبستگی",
    "quality": "کیفیت داده",
    "issues": "موارد نیازمند بررسی",
    "audit": "حسابرسی کامل",
}


@dataclass
class RequestIntent:
    """What the user asked for, with the evidence used to decide it."""

    text: str = ""
    normalized: str = ""
    scopes: list[str] = field(default_factory=list)
    requested_metrics: list[str] = field(default_factory=list)
    matched_metrics: list[str] = field(default_factory=list)
    period: str = ""
    aggregation: str = ""
    wants_table_only: bool = False
    wants_chart: bool = False
    wants_dashboard: bool = False
    wants_management: bool = False
    wants_audit: bool = False
    ranking_wants_least: bool = False
    years: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    # The request is split into independent pieces: what to do (operation),
    # which measure (target metric), which period and comparison period, and
    # which dimension to group or rank by.  None of them is inferred from
    # another: an operation word never becomes a metric, and a year never
    # becomes a metric or a grouping dimension.
    operation: str = ""
    target_metric: str = ""
    requested_period: str = ""
    comparison_period: str = ""
    period_month: str = ""
    grouping_dimension: str = ""
    basis_phrase: str = ""
    ranking_dimension: str = ""
    measure_hint: str = ""

    @property
    def primary_scope(self) -> str:
        return self.scopes[0] if self.scopes else SCOPE_SUMMARY

    @property
    def operation_label(self) -> str:
        return OPERATION_FA.get(self.operation, OPERATION_FA[OPERATION_SUMMARY])

    @property
    def ranking_dimension_label(self) -> str:
        return RANKING_DIMENSION_FA.get(self.ranking_dimension, "")

    def has(self, scope: str) -> bool:
        return scope in self.scopes

    @property
    def scope_labels(self) -> list[str]:
        return [SCOPE_FA.get(scope, scope) for scope in self.scopes]

    def needs_generic_trend_sheet(self) -> bool:
        """The per-day generic trend is only shown when explicitly asked."""

        return self.has(SCOPE_TREND) or self.has(SCOPE_CORRELATION)

    def wants(self, sheet_key: str) -> bool:
        return sheet_key == "audit" and self.wants_audit

    def to_dict(self) -> dict[str, Any]:
        return {
            "text": self.text,
            "normalized": self.normalized,
            "scopes": list(self.scopes),
            "scope_labels": self.scope_labels,
            "requested_metrics": list(self.requested_metrics),
            "matched_metrics": list(self.matched_metrics),
            "period": self.period,
            "aggregation": self.aggregation,
            "wants_table_only": self.wants_table_only,
            "wants_chart": self.wants_chart,
            "wants_dashboard": self.wants_dashboard,
            "wants_management": self.wants_management,
            "wants_audit": self.wants_audit,
            "ranking_wants_least": self.ranking_wants_least,
            "years": list(self.years),
            "notes": list(self.notes),
            "operation": self.operation,
            "operation_label": self.operation_label,
            "target_metric": self.target_metric,
            "requested_period": self.requested_period,
            "comparison_period": self.comparison_period,
            "period_month": self.period_month,
            "grouping_dimension": self.grouping_dimension,
            "basis_phrase": self.basis_phrase,
            "ranking_dimension": self.ranking_dimension,
            "ranking_dimension_label": self.ranking_dimension_label,
            "measure_hint": self.measure_hint,
        }


class RequestAnalyzer:
    """Classify a Persian request into scopes, target metrics and output shape."""

    def __init__(self) -> None:
        self._scope_order = [
            SCOPE_DISCREPANCY,
            SCOPE_QUALITY,
            SCOPE_RANKING,
            SCOPE_COMPARISON,
            SCOPE_TREND,
            SCOPE_GROUP,
            SCOPE_CORRELATION,
            SCOPE_DISTRIBUTION,
        ]

    # ------------------------------------------------------------------ #
    def parse(self, text: str, available_metrics: Iterable[str] = ()) -> RequestIntent:
        raw = (text or "").strip()
        normalized = self._normalize(raw)
        intent = RequestIntent(text=raw, normalized=normalized)
        if not normalized:
            intent.notes.append("درخواست خالی است؛ تحلیل استاندارد و کامل اجرا می‌شود.")
            return intent

        found = [
            scope
            for scope in self._scope_order
            if any(self._contains(normalized, word) for word in _PATTERNS[scope])
        ]
        intent.scopes = found or [SCOPE_SUMMARY]

        for word, period in _PERIOD_WORDS.items():
            if self._contains(normalized, word):
                intent.period = period
                break
        for word, aggregation in _AGGREGATION_WORDS.items():
            if self._contains(normalized, word):
                intent.aggregation = aggregation
                break

        for key, words in _OUTPUT_HINTS.items():
            if not any(self._contains(normalized, word) for word in words):
                continue
            if key == "table_only":
                intent.wants_table_only = True
            elif key == "dashboard":
                intent.wants_dashboard = True
            elif key == "chart":
                intent.wants_chart = True
            elif key == "management":
                intent.wants_management = True
            elif key == "audit":
                intent.wants_audit = True
            elif key == "report":
                intent.wants_management = True

        if any(self._contains(normalized, word) for word in ("کمترین", "پایین‌ترین", "بدترین")):
            intent.ranking_wants_least = True

        intent.years = self._extract_years(normalized)
        intent.operation = self._operation(intent)
        intent.period_month = self._extract_month(normalized)
        intent.requested_period = self._requested_period(intent)
        intent.comparison_period = self._comparison_period(intent)
        intent.grouping_dimension = self._extract_grouping_dimension(normalized)
        intent.basis_phrase = self._extract_basis_phrase(normalized)
        intent.ranking_dimension = self._extract_ranking_dimension(normalized)
        intent.measure_hint = self._extract_measure_hint(normalized)

        intent.requested_metrics = self._extract_metric_phrases(normalized)
        intent.target_metric = intent.requested_metrics[0] if intent.requested_metrics else ""
        intent.matched_metrics = self.bind_metrics(intent.requested_metrics, available_metrics)
        return intent

    # ------------------------------------------------------------------ #
    def bind_metrics(self, phrases: Iterable[str], available: Iterable[str]) -> list[str]:
        """Match requested phrases to real column headers (never invent one)."""

        headers = self._unique([self._normalize(header) for header in available if header])
        if not headers:
            return []
        matched: list[str] = []
        for phrase in phrases:
            score, best = self._best_header(phrase, headers)
            if best is not None and score >= 0.5:
                matched.append(best)
        return self._unique(matched)

    def resolve_metrics(self, intent: RequestIntent, available: Iterable[str]) -> None:
        headers = [self._normalize(header) for header in available if header]
        if intent.requested_metrics:
            intent.matched_metrics = self.bind_metrics(intent.requested_metrics, headers)
            if not intent.matched_metrics:
                intent.notes.append(
                    "شاخص خواسته‌شده در ستون‌های فایل پیدا نشد؛ تحلیل روی همه شاخص‌ها انجام شد."
                )
        elif headers:
            intent.matched_metrics = []

    # ------------------------------------------------------------------ #
    @staticmethod
    def _normalize(text: str) -> str:
        value = normalize_text(normalize_digits(str(text)))
        value = re.sub(r"[«»\"'`()\[\]{}،؛,.:!?؟…]+", " ", value)
        value = re.sub(r"\s+", " ", value)
        return value.strip()

    @staticmethod
    def _contains(haystack: str, needle: str) -> bool:
        needle = needle.strip()
        if not needle:
            return False
        if " " in needle:
            return needle in haystack
        return re.search(rf"(?<!\w){re.escape(needle)}(?!\w)", haystack) is not None

    @staticmethod
    def _unique(values: Iterable[str]) -> list[str]:
        seen: set[str] = set()
        result: list[str] = []
        for value in values:
            if value and value not in seen:
                seen.add(value)
                result.append(value)
        return result

    @staticmethod
    def _tokens(text: str) -> list[str]:
        tokens = [token for token in text.split(" ") if token]
        return [token for token in tokens if token not in _STOPWORDS and len(token) > 1]

    @staticmethod
    def _extract_years(normalized: str) -> list[str]:
        """Jalali years mentioned in the request, in numeric order."""

        found = {
            match
            for match in re.findall(r"(?<!\d)(1[34]\d{2})(?!\d)", normalized)
        }
        return sorted(found)

    @staticmethod
    def _operation(intent: RequestIntent) -> str:
        """One operation, chosen from the scopes the words actually prove."""

        if intent.has(SCOPE_RANKING):
            return OPERATION_RANK_LOWEST if intent.ranking_wants_least else OPERATION_RANK_HIGHEST
        for scope, operation in (
            (SCOPE_DISCREPANCY, OPERATION_DISCREPANCY),
            (SCOPE_QUALITY, OPERATION_QUALITY),
            (SCOPE_COMPARISON, OPERATION_COMPARE),
            (SCOPE_TREND, OPERATION_TREND),
            (SCOPE_CORRELATION, OPERATION_CORRELATION),
            (SCOPE_DISTRIBUTION, OPERATION_DISTRIBUTION),
            (SCOPE_GROUP, OPERATION_GROUP),
        ):
            if intent.has(scope):
                return operation
        return OPERATION_SUMMARY

    @staticmethod
    def _extract_month(normalized: str) -> str:
        for month in JALALI_MONTHS:
            if re.search(rf"(?<!\w){re.escape(month)}(?!\w)", normalized):
                return month
        return ""

    @staticmethod
    def _requested_period(intent: RequestIntent) -> str:
        """The concrete period the request names; never invented."""

        year = intent.years[-1] if intent.years else ""
        if intent.period_month and year:
            return f"{intent.period_month} {year}"
        return intent.period_month or year

    @staticmethod
    def _comparison_period(intent: RequestIntent) -> str:
        return intent.years[-2] if len(intent.years) >= 2 else ""

    def _extract_grouping_dimension(self, normalized: str) -> str:
        """The label dimension the ranking groups by, when the request names it.

        «به تفکیک منطقه», «در سطح استان», «رتبه‌بندی مناطق ...» and
        «کدام منطقه ...» name a label dimension.  «بر اساس مجموع تخلفات» may
        name either the measure or the dimension, so it is kept as a basis
        phrase and resolved against the real columns later.
        """

        question = re.search(
            r"(?:کدام|کدامیک|کدام\s*یک)\s+([^\s،؛.]{2,20})", normalized
        )
        if question:
            focus = question.group(1)
            if focus in _DIMENSION_TOKENS and focus not in {
                "ماه", "ماه‌ها", "ماهها", "ماهانه", "سال", "سال‌ها", "روز", "روزها",
                "شاخص", "شاخص‌ها", "شاخصها", "نماگر", "indicator",
                "فایل", "فایل‌ها", "فایلها", "منبع", "منابع", "پوشه",
            }:
                return focus
        patterns = (
            r"به\s*تفکیک\s+([^\d،؛.]{2,40})",
            r"در\s*سطح\s+([^\d،؛.]{2,40})",
            r"بر\s*حسب\s+([^\d،؛.]{2,40})",
            r"در\s*بین\s+([^\d،؛.]{2,40})",
            r"رتبه\s*بندی\s+([^\d،؛.]{2,40})",
        )
        for pattern in patterns:
            match = re.search(pattern, normalized)
            if not match:
                continue
            phrase = re.sub(
                r"^(?:بر\s*اساس|براساس|بر\s*مبنای|از\s*نظر|بر)\s+",
                "",
                match.group(1),
            )
            phrase = re.split(
                r"\s+(?:و|را|در|به|با|طی|برای|بر|از|نسبت|اساس)\s+",
                phrase,
                maxsplit=1,
            )[0]
            tokens = [
                token
                for token in phrase.split(" ")
                if token
                and token not in _OPERATION_TOKENS
                and not _YEAR_TOKEN.match(token)
                and token not in _PERIOD_TOKENS
            ]
            if tokens:
                return " ".join(tokens[:3]).strip()
        return ""

    def _extract_basis_phrase(self, normalized: str) -> str:
        """The phrase after «بر اساس»; the ranking engine decides its role."""

        match = re.search(
            r"(?:بر\s*اساس|براساس|بر\s*مبنای|از\s*نظر)\s+([^\d،؛.]{2,40})", normalized
        )
        if not match:
            return ""
        phrase = re.split(
            r"\s+(?:و|را|در|به|با|طی|برای|بر|از)\s+", match.group(1), maxsplit=1
        )[0]
        return self._clean_metric_phrase(phrase)

    def _extract_measure_hint(self, normalized: str) -> str:
        """The measure word the request used («تعداد», «مجموع», ...), if any.

        One word is a hint about the kind of figure, never a metric name.  Two
        different measure words leave the hint empty instead of guessing.
        """

        found = [
            word
            for word in _MEASURE_HINTS
            if self._contains(normalized, word)
        ]
        if not found:
            return ""
        longest = max(found, key=len)
        others = [
            word
            for word in found
            if word != longest and word not in longest and longest not in word
        ]
        return longest if not others else ""

    def _extract_ranking_dimension(self, normalized: str) -> str:
        """What the ranking is *about*: months, indicators, files or rows.

        The word right after a question word decides; a metric that happens to
        contain «شاخص» does not turn a file ranking into an indicator ranking.
        """

        question = re.search(
            r"(?:کدام|کدامیک|کدام\s*یک)\s+([^\s،؛.]{2,20})", normalized
        )
        focus = question.group(1) if question else ""
        if focus in {"ماه", "ماه‌ها", "ماهها", "ماهانه"}:
            return DIMENSION_MONTH
        if focus in {"فایل", "فایل‌ها", "فایلها", "منبع", "منابع", "پوشه"}:
            return DIMENSION_SOURCE
        if focus in {"شاخص", "شاخص‌ها", "شاخصها", "نماگر", "indicator"}:
            return DIMENSION_INDICATOR
        if self._extract_grouping_dimension(normalized):
            return DIMENSION_ROW
        if any(self._contains(normalized, word) for word in ("ماه", "ماهانه", "ماه‌ها", "ماهها")):
            return DIMENSION_MONTH
        if any(
            self._contains(normalized, word)
            for word in ("فایل", "فایل‌ها", "فایلها", "منبع", "منابع", "پوشه")
        ):
            return DIMENSION_SOURCE
        if any(
            self._contains(normalized, word)
            for word in ("شاخص", "شاخص‌ها", "شاخصها", "نماگر", "indicator")
        ):
            return DIMENSION_INDICATOR
        return ""

    @staticmethod
    def _is_non_metric_token(token: str) -> bool:
        """A token that cannot identify a metric: period, year, operation or dimension."""

        return (
            token in _OPERATION_TOKENS
            or token in _PERIOD_TOKENS
            or token in _DIMENSION_TOKENS
            or bool(_YEAR_TOKEN.match(token))
        )

    def _extract_metric_phrases(self, normalized: str) -> list[str]:
        """Pull metric noun phrases out of the request without inventing meaning.

        Years, month names and operation words are removed before a phrase is
        accepted, so «بالاترین» and «1404» can never become a metric name.
        """

        phrases: list[str] = []
        # A metric is usually introduced by a quantity word.
        for match in re.finditer(
            r"(?:تعداد|مقدار|مجموع|جمع|میانگین|شاخص|میزان|درصد)\s+([^،؛.]{2,60})", normalized
        ):
            candidate = match.group(0).strip()
            candidate = re.split(
                r"\s+(?:را|رو|در|برای|بین|از|به|با|طی|و)\s+", candidate, maxsplit=1
            )[0]
            cleaned = self._clean_metric_phrase(candidate)
            if cleaned:
                phrases.append(cleaned)
        if not phrases and self._basis_phrase(normalized):
            phrases.append(self._basis_phrase(normalized))
        if not phrases:
            cleaned = self._clean_metric_phrase(" ".join(self._tokens(normalized)[:6]))
            if cleaned:
                phrases.append(cleaned)
        return self._unique(phrases)

    def _basis_phrase(self, normalized: str) -> str:
        return self._extract_basis_phrase(normalized)

    def _clean_metric_phrase(self, phrase: str) -> str:
        tokens = [
            token
            for token in self._tokens(phrase)
            if not self._is_non_metric_token(token)
        ]
        return " ".join(tokens[:4]).strip()

    @staticmethod
    def _singular(token: str) -> str:
        """Strip a Persian/Arabic plural suffix for header matching only.

        «تخلفات» must match a «تعداد تخلف» header.  The original text is never
        rewritten; this value exists only for comparison.
        """

        for suffix in ("های", "ها", "ات", "ان"):
            if token.endswith(suffix) and len(token) - len(suffix) >= 3:
                return token[: -len(suffix)]
        return token

    def _best_header(self, phrase: str, headers: list[str]) -> tuple[float, str | None]:
        tokens = [self._singular(token) for token in self._tokens(phrase)]
        singular_phrase = self._singular(phrase.replace(" ", ""))
        best_score = 0.0
        best_header: str | None = None
        for header in headers:
            singular_header = self._singular(header.replace(" ", ""))
            if header in phrase or phrase in header:
                score = 1.0
            elif singular_phrase and (
                singular_phrase in singular_header or singular_header in singular_phrase
            ):
                score = 1.0
            else:
                header_tokens = [self._singular(token) for token in self._tokens(header)]
                if not header_tokens or not tokens:
                    continue
                shared = len(set(tokens) & set(header_tokens))
                score = shared / max(len(header_tokens), 1)
            if score > best_score:
                best_score, best_header = score, header
        return best_score, best_header

    # ------------------------------------------------------------------ #
    def sheet_plan(self, intent: RequestIntent, available: dict[str, bool]) -> list[str]:
        """Pick the sheets a clean delivery needs for this request.

        ``available`` maps a sheet key to whether the data supports it.  The
        order of the result is the order the sheets are written in.
        """

        if intent.wants_table_only:
            plan = ["request", "monthly", "comparison"]
            return [key for key in plan if available.get(key) or key == "request"]

        plan = ["request", "dashboard", "management"]
        for key in ("monthly", "comparison", "descriptive", "frequency", "groups"):
            if available.get(key):
                plan.append(key)
        if available.get("trend") and (intent.needs_generic_trend_sheet() or not available.get("monthly")):
            plan.append("trend")
        if available.get("quality"):
            plan.append("quality")
        if available.get("issues"):
            plan.append("issues")
        if intent.wants_audit and available.get("audit"):
            plan.append("audit")
        return self._unique(plan)


def describe_plan(plan: Iterable[str]) -> str:
    """Persian one-line description of the chosen sheets."""

    labels = [_SHEET_LANGUAGE.get(key, key) for key in plan]
    return "، ".join(labels)
