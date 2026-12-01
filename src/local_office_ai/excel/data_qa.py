"""Answer the user's question with numbers Python already computed.

This is the grounded layer behind the "پاسخ درخواست" sheet.  Every answer is
built from :class:`PeriodIntegration` or from the generic column profile, keeps
the cell it came from, and never accepts a number from a language model.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal
from typing import Any, Iterable

from local_office_ai.ai.request_analyzer import (
    SCOPE_COMPARISON,
    SCOPE_DISCREPANCY,
    SCOPE_QUALITY,
    SCOPE_RANKING,
    SCOPE_TREND,
    RequestIntent,
)
from local_office_ai.excel.comparison_answers import (
    MAX_METRICS,
    ComparisonAnswer,
    build_comparison_answers,
    comparison_pair,
    format_number,
    format_percent,
    select_metrics,
)
from local_office_ai.excel.period_integration import (
    MetricSeries,
    PeriodIntegration,
)
from local_office_ai.excel.ranking_answers import (
    DIMENSION_MONTH,
    RankingReport,
    RankingResult,
    build_rankings,
)


@dataclass
class RequestAnswer:
    kind: str
    title: str
    text: str
    value: str = ""
    source: str = ""
    detail: str = ""
    verified: bool | None = None
    comparison: ComparisonAnswer | None = None
    ranking: RankingResult | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "kind": self.kind,
            "title": self.title,
            "text": self.text,
            "value": self.value,
            "source": self.source,
            "detail": self.detail,
            "verified": self.verified,
            "comparison": (
                self.comparison.to_dict() if self.comparison is not None else None
            ),
            "ranking": self.ranking.to_dict() if self.ranking is not None else None,
        }


def answer_request(
    intent: RequestIntent,
    analysis: Any,
    integration: PeriodIntegration | None,
) -> list[RequestAnswer]:
    answers: list[RequestAnswer] = []
    answers.append(_scope_answer(intent, analysis, integration))

    intelligence = getattr(analysis, "intelligence", None)
    conflicts = list(getattr(intelligence, "metadata_conflicts", []) or [])
    if conflicts:
        answers.append(
            RequestAnswer(
                kind="integrity",
                title="ناسازگاری برچسب سال در فایل",
                text=(
                    f"{len(conflicts)} برگه نام سال و عنوان سال ناهم‌خوان دارند: "
                    + "، ".join(
                        f"{item.sheet} (نام برگه {_years(_years_of(item, 'sheet'))}، "
                        f"عنوان {_years(_years_of(item, 'title'))})"
                        for item in conflicts[:4]
                    )
                    + ". هیچ منبعی بر دیگری ترجیح داده نشد؛ دوره‌ها همان‌طور که در سرستون سال "
                    "نوشته شده تحلیل شدند و مقایسه فقط روی برگه‌هایی انجام شد که هر دو سال "
                    "درخواستی را دارند."
                ),
                value=f"{len(conflicts)} برگه",
                source="مقایسه نام برگه، عنوان اصلی و سرستون سال",
                verified=True,
            )
        )

    metrics: list[MetricSeries] = []
    ranking_report = build_rankings(intent, analysis, integration)
    if analysis is not None:
        # The quality gate and the report writers read the same ranking report.
        analysis.ranking = ranking_report
    if intent.has(SCOPE_RANKING) or not intent.scopes or intent.primary_scope == "summary":
        answers.extend(_ranking_answers(ranking_report))
    if integration is not None and integration.is_usable:
        metrics = select_metrics(intent, integration)
        period = ranking_period(intent, integration)
        if intent.has(SCOPE_COMPARISON) or intent.primary_scope == "summary":
            answers.extend(_comparison_answers(analysis, intent, integration, metrics))
        if intent.has(SCOPE_TREND):
            answers.extend(_trend_answers(metrics, period))
        if intent.primary_scope == "summary" and not intent.has(SCOPE_COMPARISON):
            answers.extend(_total_answers(metrics, period))
        answers.extend(_period_coverage_answers(integration, metrics, period))
    else:
        # A row-oriented year-column table has no monthly matrix.  Its
        # comparisons still answer a comparison request, so they are built from
        # the indicator report instead of being silently dropped.
        if intent.has(SCOPE_COMPARISON) or len(intent.years) >= 2:
            answers.extend(_comparison_answers(analysis, intent, integration, metrics))
        if analysis is not None:
            answers.extend(_generic_answers(analysis))

    # Row-oriented indicators are evidence in their own right, even when the
    # workbook also has a monthly matrix.
    if analysis is not None and not any(item.kind == "indicator" for item in answers):
        answers.extend(_indicator_answers(analysis))

    if intent.has(SCOPE_QUALITY):
        answers.extend(_quality_answers(analysis))
    if intent.has(SCOPE_DISCREPANCY) or intent.primary_scope == "summary":
        answers.extend(_integrity_answers(analysis, integration))
    return answers


# --------------------------------------------------------------------------- #
# Selection helpers
# --------------------------------------------------------------------------- #
def ranking_period(intent: RequestIntent, integration: PeriodIntegration) -> str:
    """The period the user asked about, else the best-covered period."""

    requested = [year for year in intent.years if year in integration.periods]
    if requested:
        return max(requested, key=lambda year: (len(integration.period_months(year)), year))
    return integration.main_period()


# --------------------------------------------------------------------------- #
# Answers
# --------------------------------------------------------------------------- #
def _scope_answer(
    intent: RequestIntent, analysis: Any, integration: PeriodIntegration | None
) -> RequestAnswer:
    parts: list[str] = []
    if analysis is not None:
        meta = getattr(analysis, "meta", None)
        if meta is not None:
            parts.append(f"{len(meta.sheets)} برگه")
    if integration is not None:
        if integration.months:
            parts.append(f"{len(integration.months)} ماه")
        period_labels = [
            f"{period} ({len(integration.period_months(period))} ماه)"
            for period in integration.periods
        ]
        if period_labels:
            parts.append(f"{len(integration.periods)} دوره: {'، '.join(period_labels)}")
        if integration.series:
            parts.append(f"{len(integration.series)} شاخص عددی")
    scope = "، ".join(intent.scope_labels) or "خلاصه و تحلیل کلی"
    text = f"دامنه تحلیل: {'، '.join(parts)}. نوع تحلیل: {scope}."
    if intent.matched_metrics:
        text += " شاخص‌های هدف: " + "، ".join(intent.matched_metrics) + "."
    monthly = len(integration.months) if integration is not None else 0
    return RequestAnswer(
        kind="scope",
        title="دامنه تحلیل و تفسیر درخواست",
        text=text,
        value=f"{monthly} ماه" if monthly else "دوره ماهانه شناسایی نشد",
        source="ساختار فایل و ستون‌های شناسایی‌شده",
    )


def _ranking_answers(report: RankingReport) -> list[RequestAnswer]:
    """One answer per ranking, and an explicit answer when none was possible."""

    answers: list[RequestAnswer] = []
    for result in getattr(report, "results", []) or []:
        if result.ok:
            answers.append(
                RequestAnswer(
                    kind="ranking",
                    title=_ranking_title(result),
                    text=_ranking_text(result),
                    value=_ranking_value(result),
                    source=_ranking_source(result),
                    detail=_ranking_detail(result),
                    verified=True,
                    ranking=result,
                )
            )
        elif report.requested:
            reason = " ".join(result.warnings) or result.status_label
            answers.append(
                RequestAnswer(
                    kind="ranking_unavailable",
                    title=f"رتبه‌بندی انجام نشد | {result.metric or 'شاخص درخواستی'}",
                    text=(
                        f"رتبه‌بندی درخواستی انجام نشد: {result.status_label}. {reason} "
                        "هیچ رتبه‌ای بدون مقدار معتبر و قابل مقایسه ساخته نشد."
                    ),
                    value="انجام نشد",
                    source="بررسی ماتریس دوره‌ها، شاخص‌های ردیفی و جدول اصلی",
                    detail=(
                        "شاخص‌های موجود: " + "، ".join(report.available_metrics[:12])
                        if report.available_metrics
                        else "شاخص عددی قابل رتبه‌بندی پیدا نشد."
                    ),
                    verified=False,
                    ranking=result,
                )
            )
    return answers


def _ranking_title(result: RankingResult) -> str:
    if result.dimension == DIMENSION_MONTH:
        return f"بیشترین و کمترین ماه | {result.metric}"
    return f"رتبه‌بندی {result.dimension_label} | {result.metric}"


def _ranking_text(result: RankingResult) -> str:
    if result.dimension == DIMENSION_MONTH:
        # The sentence names both ends of the range, so it stays correct for a
        # "lowest month" request as well.
        best = max(result.entries, key=lambda entry: entry.value)
        worst = min(result.entries, key=lambda entry: entry.value)
        gap = best.value - worst.value
        text = (
            f"در دوره {result.period}، بیشترین «{result.metric}» در ماه {best.label} با "
            f"{_fmt(best.value)} و کمترین در ماه {worst.label} با {_fmt(worst.value)} "
            f"ثبت شده است؛ اختلاف دو ماه {_fmt(gap)} است."
        )
        if result.ties:
            labels = "، ".join(entry.label for entry in result.top)
            text += f" مقدار رتبه یکم بین ماه‌های «{labels}» برابر است."
        return text
    return result.summary_fa()


def _ranking_value(result: RankingResult) -> str:
    top = result.top[0]
    if result.dimension == DIMENSION_MONTH:
        return f"{top.label}: {_fmt(top.value)}"
    return _fmt(top.value)


def _ranking_source(result: RankingResult) -> str:
    """Label and cell address of every displayed rank, so each value is traceable."""

    sources = [
        f"{entry.label} ({entry.source})" if entry.source else entry.label
        for entry in result.entries[:5]
    ]
    return "؛ ".join(sources)


def _ranking_detail(result: RankingResult) -> str:
    parts = [result.basis] if result.basis else []
    if result.ties:
        parts.append(
            "رتبه‌های برابر حفظ شدند و بر اساس ترتیب ردیف شکسته نشدند: "
            + "، ".join(f"{entry.label} (رتبه {entry.rank})" for entry in result.ties)
        )
    if result.excluded:
        parts.append(
            "کنار گذاشته‌شده: "
            + "، ".join(
                f"{item.get('label') or 'بدون برچسب'} — {item.get('reason', '')}"
                for item in result.excluded[:6]
            )
        )
    if result.warnings:
        parts.extend(result.warnings)
    parts.append(
        f"{len(result.entries)} مقدار در رتبه‌بندی شرکت کرد و هر مقدار نشانی سلول خود را دارد."
    )
    return " ".join(parts)


def _comparison_answers(
    analysis: Any,
    intent: RequestIntent,
    integration: PeriodIntegration | None,
    metrics: Iterable[MetricSeries] | None = None,
) -> list[RequestAnswer]:
    answers: list[RequestAnswer] = []
    for item in build_comparison_answers(
        analysis, intent=intent, integration=integration, metrics=metrics
    ):
        if not item.available:
            continue
        months = (
            f" در ماه‌های مشترک ({'، '.join(item.months_used)})"
            if item.months_used
            else ""
        )
        text = (
            f"«{item.metric}»{months} در دوره {item.compare_period} برابر "
            f"{format_number(item.compare_value)} و در دوره {item.base_period} برابر "
            f"{format_number(item.base_value)} بوده است؛ {item.direction} "
            f"{format_number(abs(item.difference))} واحد "
            f"({format_percent(item.percent)})."
        )
        answers.append(
            RequestAnswer(
                kind="comparison",
                title=f"مقایسه {item.base_period} و {item.compare_period} | {item.metric}",
                text=text,
                value=f"{item.direction} {format_percent(item.percent)}",
                source="؛ ".join(
                    part
                    for part in (item.base_source, item.compare_source)
                    if part
                ),
                detail=item.note,
                verified=True,
                comparison=item,
            )
        )
    return answers


def _trend_answers(metrics: Iterable[MetricSeries], period: str) -> list[RequestAnswer]:
    answers: list[RequestAnswer] = []
    for item in metrics:
        changes = item.month_changes(period)
        if len(changes) < 2:
            continue
        first_month, first_value, _, _ = changes[0]
        last_month, last_value, _, _ = changes[-1]
        difference = last_value - first_value
        percent = (
            (difference / abs(first_value) * Decimal(100)).quantize(Decimal("0.01"))
            if first_value != 0
            else None
        )
        direction = "افزایش" if difference > 0 else ("کاهش" if difference < 0 else "بدون تغییر")
        text = (
            f"«{item.metric}» از ماه {first_month} ({_fmt(first_value)}) تا ماه {last_month} "
            f"({_fmt(last_value)}) {direction} {_fmt(abs(difference))} واحد"
            + (f" معادل {percent}%." if percent is not None else ".")
        )
        answers.append(
            RequestAnswer(
                kind="trend",
                title=f"روند ماهانه | {item.metric}",
                text=text,
                value=direction,
                source=f"جمع ماهانه دوره {period}",
                detail="مقایسه ماه‌به‌ماه توصیفی است و علت‌ومعلول را اثبات نمی‌کند.",
                verified=True,
            )
        )
    return answers


def _total_answers(metrics: Iterable[MetricSeries], period: str) -> list[RequestAnswer]:
    answers: list[RequestAnswer] = []
    for item in metrics:
        total = item.total(period)
        if total is None:
            continue
        excluded = item.excluded_incomplete(period)
        detail = ""
        if excluded:
            detail = "ماه ناقص در جمع لحاظ نشد: " + "، ".join(excluded) + "."
        text = (
            f"جمع «{item.metric}» در ماه‌های کامل دوره {period} برابر {_fmt(total)} است "
            f"({len(item.months_used(period))} ماه)."
        )
        answers.append(
            RequestAnswer(
                kind="total",
                title=f"جمع دوره {period} | {item.metric}",
                text=text,
                value=_fmt(total),
                source="جمع ماهانه ستون‌های هم‌تعریف",
                detail=detail,
                verified=True,
            )
        )
    return answers


def _period_coverage_answers(
    integration: PeriodIntegration, metrics: Iterable[MetricSeries], period: str
) -> list[RequestAnswer]:
    answers: list[RequestAnswer] = []
    if integration.alignment:
        total_cells = sum(item["cells"] for item in integration.alignment)
        sample = integration.alignment[0]
        text = (
            f"برگه «{sample['summary_sheet']}» جمع خود را برای سال {sample['summary_period']} از "
            f"ستون {sample['referenced_column']} برگه «{sample['referenced_sheet']}» می‌خواند که "
            f"سال {sample['referenced_period']} است. این ناهم‌ترازی در {total_cells} سلول دیده شد؛ "
            "بنابراین جمع برگه خلاصه با جمع ماهانه هم‌تعریف نیست و مبنای گزارش قرار نگرفت."
        )
        answers.append(
            RequestAnswer(
                kind="integrity",
                title="ناهم‌ترازی سال در برگه خلاصه فایل",
                text=text,
                value=f"{total_cells} سلول",
                source="فرمول‌های برگه خلاصه در برابر برچسب سال برگه‌های ماهانه",
                verified=True,
            )
        )
    if integration.suspicious_periods:
        details = "، ".join(
            f"{period} ({len(integration.period_months(period))} ماه)" for period in integration.suspicious_periods
        )
        answers.append(
            RequestAnswer(
                kind="integrity",
                title="دوره با برچسب مشکوک",
                text=(
                    f"ستون‌های با برچسب {details} در فایل فقط برای یک ماه مقدار دارند و با نام برگه‌ها "
                    "هم‌خوان نیستند؛ این دوره‌ها مبنای مقایسه قرار نگرفتند و مقدارشان جداگانه نشان داده شده است."
                ),
                value="، ".join(integration.suspicious_periods),
                source="برچسب سال در سرستون در برابر نام برگه و پوشش داده",
                verified=True,
            )
        )
    excluded = [item for item in metrics if item.excluded_incomplete(period)]
    if excluded:
        names = "، ".join(item.metric for item in excluded[:5])
        answers.append(
            RequestAnswer(
                kind="coverage",
                title="دوره ناقص",
                text=(
                    f"در دوره {period} ماه ناقص وجود دارد؛ شاخص‌های «{names}» در جمع دوره و رتبه‌بندی "
                    "لحاظ نشدند و مقدار عددی آن‌ها فقط به‌صورت ثبت‌شده نمایش داده می‌شود."
                ),
                value="ماه ناقص کنار گذاشته شد",
                source="پوشش روزهای هر برگه",
                verified=True,
            )
        )
    return answers


def _indicator_answers(analysis: Any) -> list[RequestAnswer]:
    """Name the row-oriented indicator cells Python already extracted.

    The values are listed, never summed.  A metric that appears in two scopes is
    kept as two observations, and an ambiguous label is not listed as a
    definite administrative metric.
    """

    report = getattr(analysis, "indicator_periods", None)
    if report is None:
        return []
    unique: dict[tuple[str, str, str, str], Any] = {}
    for item in getattr(report, "observations", []) or []:
        if not getattr(item, "is_definite", True):
            continue
        if getattr(item, "value", None) is None:
            continue
        key = (
            str(getattr(item, "metric_key", "") or ""),
            str(getattr(item, "period", "") or ""),
            str(getattr(item, "scope", "") or ""),
            str(getattr(item, "unit", "") or ""),
        )
        if not key[0]:
            continue
        unique.setdefault(key, item)
    if not unique:
        return []
    ordered = sorted(
        unique.values(),
        key=lambda item: (item.value, item.indicator),
        reverse=True,
    )[:MAX_METRICS]
    parts: list[str] = []
    for item in ordered:
        period = f" در دوره {item.period}" if getattr(item, "period", "") else ""
        scope = f" ({item.scope})" if getattr(item, "scope", "") else ""
        parts.append(
            f"«{item.indicator}»{period}{scope}: {_fmt(item.value)} "
            f"[{getattr(item, 'sheet', '')}!{getattr(item, 'address', '')}]"
        )
    return [
        RequestAnswer(
            kind="indicator",
            title="شاخص‌های ردیفی استخراج‌شده",
            text="؛ ".join(parts) + ". مقادیر همان‌طور که در سلول ثبت شده‌اند فهرست شدند و با هم جمع نشدند.",
            value=_fmt(ordered[0].value),
            source=f"{getattr(ordered[0], 'sheet', '')}!{getattr(ordered[0], 'address', '')}",
            detail="شاخص‌های ردیفی با آدرس سلول؛ هیچ تجمیعی بین شاخص‌ها یا منابع انجام نشد.",
            verified=True,
        )
    ]


def _generic_answers(analysis: Any) -> list[RequestAnswer]:
    generic = getattr(analysis, "generic", None)
    if generic is None:
        return []
    answers: list[RequestAnswer] = []
    numeric = [
        column
        for column in generic.columns
        if column.is_numeric and not column.is_identifier and not column.is_temporal_key
    ]
    numeric.sort(key=lambda column: (len(str(column.header)), column.count), reverse=True)
    for column in numeric[:3]:
        if not column.additive:
            answers.append(
                RequestAnswer(
                    kind="descriptive",
                    title=f"آمار توصیفی | {column.header}",
                    text=(
                        f"ستون «{column.header}» رابطه والد/فرزند حل‌نشده دارد؛ "
                        "مجموع، میانگین و سهم آن به‌عنوان مقدار معتبر منتشر نشد و "
                        "همه ردیف‌های خام حفظ شده‌اند."
                    ),
                    value="منتشر نشد",
                    source=f"{generic.table_sheet}!{generic.table_address} ستون {column.letter}",
                    detail="مجموعه اجزای معتبر این ستون جمع‌پذیر نیست.",
                    verified=False,
                )
            )
            continue
        if column.maximum is None or column.minimum is None:
            continue
        text = (
            f"ستون «{column.header}» در {column.count} ردیف، مجموع {_fmt(column.total)}، "
            f"میانگین {_fmt(column.mean)}، کمینه {_fmt(column.minimum)} و بیشینه {_fmt(column.maximum)} دارد."
        )
        answers.append(
            RequestAnswer(
                kind="descriptive",
                title=f"آمار توصیفی | {column.header}",
                text=text,
                value=_fmt(column.mean),
                source=f"{generic.table_sheet}!{generic.table_address} ستون {column.letter}",
                verified=True,
            )
        )
    return answers


def _quality_answers(analysis: Any) -> list[RequestAnswer]:
    answers: list[RequestAnswer] = []
    generic = getattr(analysis, "generic", None)
    if generic is not None and generic.quality is not None:
        quality = generic.quality
        ratio = quality.measured_missing_ratio if quality.empty_columns else quality.missing_ratio
        empty_columns = (
            f" ({len(quality.empty_columns)} ستون بدون هیچ مقدار در دوره‌ای خالی است و جدا شمرده شد.)"
            if quality.empty_columns
            else ""
        )
        error_cells = getattr(getattr(analysis, "meta", None), "total_error_cells", 0)
        text = (
            f"درصد سلول خالی {ratio:.1%}{empty_columns}، ردیف کاملاً تکراری "
            f"{quality.duplicate_rows}، سلول نامعتبر {quality.invalid_cells} و سلول خطای فرمول "
            f"{error_cells} است. هیچ مقدار خالی به صفر تبدیل نشد و هیچ ردیفی حذف نشد."
        )
        answers.append(
            RequestAnswer(
                kind="quality",
                title="کیفیت داده جدول اصلی",
                text=text,
                value=f"خالی {ratio:.1%}",
                source=f"{generic.table_sheet}!{generic.table_address}",
                verified=True,
            )
        )
    checks = getattr(analysis, "validation", None) or []
    failed = [check for check in checks if getattr(check, "status", "") == "failed"]
    if failed:
        text = "؛ ".join(f"{check.label}: {check.detail}" for check in failed[:4])
        answers.append(
            RequestAnswer(
                kind="quality",
                title="بررسی‌های رد‌شده کیفیت",
                text=text,
                value=f"{len(failed)} بررسی",
                source="چک‌لیست اعتبارسنجی داده",
                verified=True,
            )
        )
    return answers


def _integrity_answers(analysis: Any, integration: PeriodIntegration | None) -> list[RequestAnswer]:
    answers: list[RequestAnswer] = []
    intelligence = getattr(analysis, "intelligence", None)
    if intelligence is not None:
        material = [
            audit
            for audit in intelligence.all_audits
            if getattr(audit, "status", None) is not None
            and getattr(audit.status, "value", "") == "mismatch"
            and audit.kind in {"total", "difference"}
        ]
        percent_rows = [
            audit
            for audit in intelligence.all_audits
            if getattr(audit.status, "value", "") == "mismatch" and audit.kind == "percentage"
        ]
        if material:
            sample = material[0]
            text = (
                f"{len(material)} جمع/مقایسه اعلامی با محاسبه مستقل Python یکسان نیست؛ "
                f"نمونه: برگه «{sample.sheet}» سلول {sample.address} برای «{sample.metric}» "
                f"مقدار {_fmt(sample.declared)} در برابر {_fmt(sample.computed)}. "
                "هیچ مقدار خودکار اصلاح نشد."
            )
            answers.append(
                RequestAnswer(
                    kind="integrity",
                    title="مغایرت جمع اعلامی با محاسبه",
                    text=text,
                    value=f"{len(material)} مورد",
                    source=f"{sample.sheet}!{sample.address}",
                    verified=True,
                )
            )
        if percent_rows:
            answers.append(
                RequestAnswer(
                    kind="integrity",
                    title="ردیف درصد فایل",
                    text=(
                        f"{len(percent_rows)} سلول ردیف «درصد» مقدار ثابت دارد و با نسبت محاسبه‌شده "
                        "هم‌خوان نیست؛ این ردیف نمایشی است و در نتیجه‌گیری استفاده نشد."
                    ),
                    value=f"{len(percent_rows)} سلول",
                    source="ردیف درصد برگه‌های ماهانه",
                    verified=True,
                )
            )
    if integration is not None and integration.mismatched_cells:
        answers.append(
            RequestAnswer(
                kind="integrity",
                title="کنترل دوباره جمع ماهانه",
                text=(
                    f"{integration.mismatched_cells} ستون از {integration.verified_cells} ستون "
                    "با بازمحاسبه مستقل اختلاف داشت؛ عدد بازمحاسبه‌شده مبنا قرار گرفت."
                ),
                value=f"{integration.mismatched_cells} ستون",
                source="بازمحاسبه سلول‌به‌سلول",
                verified=True,
            )
        )
    return answers


# --------------------------------------------------------------------------- #
# Formatting
# --------------------------------------------------------------------------- #
def _years_of(conflict: Any, key: str) -> list[str]:
    values = getattr(conflict, "values", None) or {}
    for name in (f"{key}_years", key, f"{key}Year"):
        if name in values:
            return list(values[name] or [])
    return []


def _years(values: Any) -> str:
    years = [str(item) for item in (values or []) if str(item).strip()]
    return "، ".join(years) if years else "بدون سال"


def _fmt(value: Decimal | None) -> str:
    if value is None:
        return "—"
    if value == value.to_integral_value():
        return f"{int(value):,}"
    return f"{value.normalize():,f}"

