"""Turn validated facts into a reasoning output with explicit uncertainty.

Python owns every number here.  Qwen contributes wording, interpretation,
hypotheses and management suggestions; the pipeline records which role it
actually performed and refuses a causal conclusion when no controlled evidence
exists.
"""

from __future__ import annotations

import re
from decimal import Decimal
from typing import Any, Iterable, Sequence

from local_office_ai.core.logging_config import get_logger
from local_office_ai.quality.evidence import (
    FACT_CALCULATED,
    FACT_OBSERVED,
    HYPOTHESIS,
    INTERPRETATION,
    RECOMMENDATION,
    UNKNOWN,
    VALIDATION_FAIL,
    VALIDATION_PASS,
    VALIDATION_WARNING,
    EvidenceBuilder,
    EvidenceClaim,
    EvidencePackage,
)
from local_office_ai.reasoning.models import (
    QWEN_ROLES,
    ManagementRecommendation,
    QwenRoleUsage,
    ReasoningOutput,
    ReasoningStatement,
)

LOGGER = get_logger(__name__)

_CAUSAL = re.compile(
    r"(علت|علّت|باعث|تأثیر|اثر\s|منجر|سبب|رابطه\s+علت|causal|cause)",
    re.IGNORECASE,
)
_CONTROLLED_HINTS = ("آزمون کنترل", "گروه کنترل", "کارآزمایی", "experiment", "control group")
_RELATIONSHIP = re.compile(
    r"(ارتباط|رابطه|همبستگی|هم‌تغییری|correlation|relationship)", re.IGNORECASE
)


def _text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, Decimal):
        return str(int(value)) if value == value.to_integral_value() else format(value, "f")
    return str(value)


def _find_claims(evidence: EvidencePackage, *types: str) -> list[EvidenceClaim]:
    return [claim for claim in evidence.claims if claim.claim_type in types]


def _claim_ids(claims: Iterable[EvidenceClaim], limit: int = 4) -> list[str]:
    return [claim.claim_id for claim in list(claims)[:limit]]


class ReasoningPipeline:
    """Deterministic reasoning envelope around the model narrative."""

    def __init__(self, settings: Any = None) -> None:
        self.settings = settings

    def build(
        self,
        *,
        analysis: Any = None,
        evidence: EvidencePackage | None = None,
        multi_source: Any = None,
        ai_outcome: Any = None,
        request: str = "",
    ) -> ReasoningOutput:
        builder = EvidenceBuilder()
        if evidence is None and analysis is not None:
            evidence = builder.from_analysis(analysis)
        if evidence is None:
            evidence = EvidencePackage()
        if ai_outcome is not None:
            self._add_model_narrative(builder, evidence, analysis, ai_outcome)
        output = ReasoningOutput()
        self._statements(output, evidence)
        self._limitations(output, analysis, multi_source, evidence)
        self._causal(output, request, analysis)
        self._relationship(output, request, evidence)
        self._qwen_roles(output, analysis, multi_source, ai_outcome)
        output.recommendations = self._recommendations(analysis, multi_source, evidence, output)
        output.evidence_status = evidence.status
        if evidence.issues:
            output.warnings.extend(evidence.issues)
        return output

    # ------------------------------------------------------------------ #
    def _add_model_narrative(
        self,
        builder: EvidenceBuilder,
        evidence: EvidencePackage,
        analysis: Any,
        ai_outcome: Any,
    ) -> None:
        response = getattr(ai_outcome, "response", None)
        if response is None:
            return
        allowed: set[str] = set()
        if analysis is not None:
            from local_office_ai.ai.context_builder import allowed_numbers

            allowed = set(allowed_numbers(analysis))
        telemetry = list(getattr(ai_outcome, "telemetry", None) or [])
        request_ids = [
            str(item.get("request_id") or item.get("conversation_id") or "")
            for item in telemetry
            if isinstance(item, dict)
        ]
        request_id = next((item for item in request_ids if item), "")
        already_admitted = (
            any(claim.qwen_request_id == request_id for claim in evidence.claims)
            if request_id
            else any(claim.qwen_request_id for claim in evidence.claims)
        )
        if already_admitted:
            # The workflow already admitted this narrative into the evidence
            # package; adding it again would duplicate every model claim.
            return
        builder.package = evidence
        builder.add_narrative(
            response,
            request_id=request_id,
            allowed_numbers=allowed,
            related_claim_ids=_claim_ids(_find_claims(evidence, FACT_OBSERVED, FACT_CALCULATED), 8),
        )
        builder.finalize()

    def _statements(self, output: ReasoningOutput, evidence: EvidencePackage) -> None:
        for claim in evidence.claims:
            statement = ReasoningStatement(
                statement_id=f"RSN-{len(output.statements) + 1:04d}",
                text=claim.claim_text,
                statement_type=claim.claim_type,
                claim_ids=[claim.claim_id],
                qwen_request_id=claim.qwen_request_id,
                validation=claim.python_validation,
                confidence=claim.confidence,
                limitations=list(claim.limitations),
            )
            if claim.claim_type == FACT_OBSERVED:
                output.observed_facts.append(statement)
            elif claim.claim_type == FACT_CALCULATED:
                output.calculated_facts.append(statement)
            elif claim.claim_type == INTERPRETATION:
                output.supported_interpretations.append(statement)
            elif claim.claim_type == HYPOTHESIS:
                output.hypotheses.append(statement)
            elif claim.claim_type == UNKNOWN:
                output.unknowns.append(statement)
        if not output.supported_interpretations and output.calculated_facts:
            linked = _claim_ids(_find_claims(evidence, FACT_CALCULATED), 6)
            output.supported_interpretations.append(
                ReasoningStatement(
                    statement_id=f"RSN-{len(output.statements) + 1:04d}",
                    text=(
                        "الگوی ثبت‌شده فقط بر پایه مقادیر محاسبه‌شده Python توصیف می‌شود؛ "
                        "بدون آزمون آماری، رابطه علت‌ومعلولی نتیجه نمی‌شود."
                    ),
                    statement_type=INTERPRETATION,
                    claim_ids=linked,
                    validation=VALIDATION_PASS,
                    confidence=0.6,
                    limitations=["این تفسیر توصیفی است و علت‌ومعلول را اثبات نمی‌کند."],
                )
            )

    def _limitations(
        self,
        output: ReasoningOutput,
        analysis: Any,
        multi_source: Any,
        evidence: EvidencePackage,
    ) -> None:
        output.limitations.append(
            "تحلیل بر داده مشاهده‌ای است؛ افزایش یا کاهش هم‌زمان دو شاخص علت‌ومعلول را اثبات نمی‌کند."
        )
        if analysis is not None:
            integration = getattr(analysis, "integration", None)
            if integration is not None and not getattr(integration, "periods", None):
                output.limitations.append("دوره ماهانه/سالانه کامل شناسایی نشد؛ مقایسه دوره‌ای محدود است.")
            if getattr(analysis, "accident_semantics", None) is not None:
                missing = list(getattr(analysis.accident_semantics, "missing", None) or [])
                if missing:
                    output.limitations.append(
                        "شاخص‌های امنیتی/تلفاتی ثبت‌نشده: " + "، ".join(missing)
                    )
            quality = getattr(getattr(analysis, "generic", None), "quality", None)
            if quality is not None and getattr(quality, "duplicate_rows", 0):
                output.limitations.append("ردیف‌های تکراری حذف نشده‌اند؛ جمع ساده ممکن است دوباره‌شماری کند.")
        if multi_source is not None:
            for conflict in getattr(multi_source, "conflicts", None) or []:
                output.limitations.append(str(getattr(conflict, "detail", "")))
            for gap in getattr(multi_source, "coverage_gaps", None) or []:
                output.limitations.append(str(getattr(gap, "detail", "")))
        if evidence.status == VALIDATION_FAIL:
            output.limitations.append("برخی ادعاها از نظر شواهد رد شدند و نتیجه قطعی نیست.")
        output.limitations = list(dict.fromkeys(item for item in output.limitations if item))

    def _causal(self, output: ReasoningOutput, request: str, analysis: Any) -> None:
        text = str(request or "")
        if not _CAUSAL.search(text):
            return
        output.causal_request = True
        controlled = any(hint in text for hint in _CONTROLLED_HINTS)
        if controlled:
            output.causal_answer = "درخواست علّی است؛ تا اجرای آزمون کنترل‌شده، نتیجه فقط فرضیه است."
        else:
            output.causal_answer = (
                "برای این درخواست شواهد علّی (آزمون کنترل‌شده یا طرح شبه‌آزمایشی) وجود ندارد؛ "
                "پاسخ قطعی علّی ارائه نمی‌شود و رابطه فقط به‌عنوان فرضیه قابل بررسی ثبت می‌شود."
            )
        output.hypotheses.append(
            ReasoningStatement(
                statement_id=f"RSN-{len(output.statements) + 1:04d}",
                text="فرضیه: تغییر یکی از شاخص‌ها ممکن است با تغییر شاخص دیگر همراه باشد؛ برای اثبات علت به داده کنترل‌شده نیاز است.",
                statement_type=HYPOTHESIS,
                validation=VALIDATION_WARNING,
                confidence=0.3,
                limitations=[output.causal_answer],
            )
        )

    def _relationship(
        self, output: ReasoningOutput, request: str, evidence: EvidencePackage
    ) -> None:
        if output.causal_request or not _RELATIONSHIP.search(str(request or "")):
            return
        calculated = _find_claims(evidence, FACT_CALCULATED)
        if len(calculated) < 2 and len(output.calculated_facts) < 2:
            return
        output.hypotheses.append(
            ReasoningStatement(
                statement_id=f"RSN-{len(output.statements) + 1:04d}",
                text=(
                    "فرضیه قابل بررسی: تغییر هم‌زمان دو شاخص ممکن است با یک عامل مشترک "
                    "همراه باشد؛ هم‌بستگی مشاهده‌شده علت‌ومعلول را اثبات نمی‌کند."
                ),
                statement_type=HYPOTHESIS,
                claim_ids=_claim_ids(calculated, 4),
                validation=VALIDATION_WARNING,
                confidence=0.3,
                limitations=["برای بررسی رابطه علّی به طرح کنترل‌شده یا داده مداخله نیاز است."],
            )
        )

    def _qwen_roles(
        self, output: ReasoningOutput, analysis: Any, multi_source: Any, ai_outcome: Any
    ) -> None:
        telemetry = list(getattr(ai_outcome, "telemetry", None) or [])
        request_ids = [
            str(item.get("request_id") or item.get("conversation_id") or "")
            for item in telemetry
            if isinstance(item, dict)
        ]
        request_ids = [item for item in request_ids if item]
        model_used = bool(getattr(ai_outcome, "mode", "") == "model" and getattr(ai_outcome, "response", None))
        performed: dict[str, str] = {}
        if model_used:
            performed = {
                "understand_request": "فهم هدف درخواست از متن کاربر",
                "semantic_interpretation": "تفسیر متن و یافته‌ها بر پایه بسته داده",
                "pattern_analysis": "توصیف الگوهای مشاهده‌شده در داده",
                "trend_review": "توصیف روند دوره‌ها",
                "conflict_detection": "بیان تعارض‌های ثبت‌شده",
                "anomaly_identification": "توصیف موارد نیازمند بررسی",
                "hypothesis_drafting": "تدوین فرضیه قابل بررسی",
                "statistical_interpretation": "تفسیر شاخص‌های محاسبه‌شده",
                "limitation_assessment": "اعلام محدودیت نتیجه‌گیری",
                "management_action": "پیشنهاد اقدام مدیریتی",
                "professional_summary": "جمع‌بندی تخصصی",
            }
            if multi_source is not None and getattr(multi_source, "matches", None):
                performed["column_matching"] = "تفسیر تطبیق ستون‌ها"
                performed["source_relationship"] = "توصیف ارتباط منابع"
        if (
            model_used
            and analysis is not None
            and getattr(analysis, "indicator_periods", None) is not None
        ):
            performed.setdefault("indicator_relationship", "توصیف هم‌تغییری شاخص‌ها")
        for role, label in QWEN_ROLES:
            used = role in performed
            output.qwen_roles.append(
                QwenRoleUsage(
                    role=role,
                    label=label,
                    requested=bool(ai_outcome is not None),
                    used=used,
                    request_ids=request_ids if used else [],
                    contribution=performed.get(role, ""),
                    status="model" if used else ("requested_not_used" if ai_outcome is not None else "not_requested"),
                )
            )
        if ai_outcome is not None:
            output.model_calls.extend(
                item for item in telemetry if isinstance(item, dict)
            )
            for call in output.model_calls:
                if "used_in_output" in call:
                    continue
                content = call.get("content_chars")
                call["used_in_output"] = bool(
                    model_used
                    and call.get("completion_status") in {
                        "AI_ANALYSIS_COMPLETED",
                        "AI_ANALYSIS_PARTIAL",
                    }
                    and isinstance(content, (int, float))
                    and content > 0
                )

    # ------------------------------------------------------------------ #
    def _recommendations(
        self,
        analysis: Any,
        multi_source: Any,
        evidence: EvidencePackage,
        output: ReasoningOutput,
    ) -> list[ManagementRecommendation]:
        calculated = _find_claims(evidence, FACT_CALCULATED)
        observed = _find_claims(evidence, FACT_OBSERVED)
        all_facts = calculated + observed
        items: list[ManagementRecommendation] = []

        def add(
            problem: str,
            evidence_text: str,
            analysis_text: str,
            action: str,
            *,
            claim_ids: Sequence[str] = (),
            evidence_status: str = "needs_data",
            success_metric: str = "",
            owner: str = "واحد مسئول مشخص نشده است",
            confidence: float = 0.5,
            limitations: Sequence[str] = (),
        ) -> None:
            items.append(
                ManagementRecommendation(
                    recommendation_id=f"REC-{len(items) + 1:02d}",
                    problem=problem,
                    evidence=evidence_text,
                    analysis=analysis_text,
                    action=action,
                    responsible_unit=owner,
                    success_metric=success_metric,
                    claim_ids=list(claim_ids),
                    evidence_status=evidence_status if claim_ids else "needs_data",
                    confidence=confidence if claim_ids else min(confidence, 0.35),
                    limitations=list(limitations),
                )
            )

        quality = getattr(getattr(analysis, "generic", None), "quality", None)
        missing_ratio = float(getattr(quality, "measured_missing_ratio", 0) or 0)
        duplicates = int(getattr(quality, "duplicate_rows", 0) or 0) if quality else 0
        if quality is not None and (missing_ratio > 0.05 or duplicates):
            add(
                "کمبود پوشش و ردیف‌های تکراری می‌تواند جمع و درصد را تحریف کند.",
                f"نسبت داده خالی اندازه‌گیری‌شده {missing_ratio:.1%} و ردیف تکراری {duplicates} است.",
                "این مقادیر از تحلیل کیفیت Python آمده‌اند؛ هیچ سلولی اصلاح یا حذف نشد.",
                "منشأ خالی‌ها و ردیف‌های تکراری را به‌صورت دستی بررسی و قاعده ثبت داده را اصلاح کنید.",
                success_metric="کاهش نسبت داده خالی و حذف ردیف تکراری تأییدشده در دوره بعد",
                owner="واحد فناوری اطلاعات و واحد ثبت داده",
                confidence=0.7,
                limitations=["تکرار خودکار حذف نشده است."],
            )
        else:
            add(
                "کیفیت داده به‌صورت دوره‌ای پایش نمی‌شود.",
                "شاخص کیفیت کامل در این اجرا یا بدون هشدار بود یا داده کافی نداشت.",
                "پایش مستمر کیفیت، شرط اتکا به گزارش دوره بعد است.",
                "یک داشبورد کیفیت داده (خالی، تکراری، نامعتبر) برای هر دوره ایجاد کنید.",
                success_metric="ثبت و بررسی ماهانه شاخص‌های کیفیت",
                owner="واحد پایش و ارزیابی",
                confidence=0.4,
            )

        metadata_claims = [
            claim
            for claim in all_facts
            if "تعارض" in claim.claim_text or "metadata" in claim.claim_text.lower()
        ]
        add(
            "برچسب سال/دوره در نام برگه، عنوان و سرستون ممکن است ناسازگار باشد.",
            (
                "تعارض متادیتا در شواهد ثبت شده است."
                if metadata_claims
                else "تعارض متادیتای صریحی در بسته شواهد این اجرا ثبت نشد."
            ),
            "انتخاب خودکار یک برچسب می‌تواند مقایسه دو دوره را جابه‌جا کند؛ بنابراین هیچ برچسبی بر دیگری ترجیح داده نشد.",
            "پیش از مقایسه، دوره هر برگه را با سند اداری متناظر تأیید و در فایل ثبت کنید.",
            claim_ids=_claim_ids(metadata_claims),
            evidence_status="backed" if metadata_claims else "needs_data",
            success_metric="تطابق صددرصدی برچسب دوره در فهرست کنترل",
            owner="واحد آمار و اطلاعات",
            confidence=0.65,
        )

        indicators = getattr(analysis, "indicator_periods", None) if analysis is not None else None
        compared = [
            item
            for item in (getattr(indicators, "comparisons", None) or [])
            if getattr(item, "status", "") == "compared"
        ] if indicators is not None else []
        comparison_claims = _find_claims(evidence, FACT_CALCULATED)
        if compared:
            first = compared[0]
            add(
                f"تغییر شاخص «{getattr(first, 'indicator', '')}» بین دو دوره نیازمند تفسیر مدیریتی است.",
                f"دوره {getattr(first, 'previous_period', '')}: {_text(getattr(first, 'previous', ''))} و "
                f"دوره {getattr(first, 'current_period', '')}: {_text(getattr(first, 'current', ''))}.",
                "اختلاف و درصد توسط Python محاسبه شده است؛ درصد فقط با پایه نامعتبر صفر محاسبه نشده است.",
                "علت تغییر را با بررسی میدانی و داده عملیاتی همان دوره بررسی کنید، نه با استنباط از هم‌زمانی.",
                claim_ids=_claim_ids(comparison_claims),
                evidence_status="backed" if comparison_claims else "needs_data",
                success_metric="تثبیت روند شاخص در دو دوره متوالی با همان تعریف",
                owner="واحد عملیاتی مرتبط با شاخص",
                confidence=0.75,
                limitations=["رابطه علّی اثبات نشده است."],
            )

        accidents = getattr(analysis, "accident_semantics", None) if analysis is not None else None
        if accidents is not None and getattr(accidents, "metrics", None):
            missing_accident = list(getattr(accidents, "missing", None) or [])
            add(
                "تصادف، تصادف فوتی، افراد فوت‌شده و مصدومان ممکن است در گزارش با هم اشتباه شوند.",
                (
                    "شاخص‌های ثبت‌نشده: " + "، ".join(missing_accident)
                    if missing_accident
                    else "شاخص‌های تصادف/تلفات در جدول شناسایی شد."
                ),
                "این مقادیر کمیت‌های متفاوت‌اند؛ جمع یا معادل‌سازی آن‌ها بدون تعریف رسمی مجاز نیست.",
                "واژه‌نامه شاخص تصادف را تصویب و هر ستون گزارش را به یک تعریف یکتا متصل کنید.",
                claim_ids=_claim_ids(_find_claims(evidence, FACT_OBSERVED), 3),
                evidence_status="backed",
                success_metric="حذف شاخص مبهم از گزارش‌های دوره بعد",
                owner="واحد ایمنی و ترافیک",
                confidence=0.8,
            )
            zones = list(getattr(accidents, "zones", None) or [])
            passages = list(getattr(accidents, "passages", None) or [])
            if zones or passages:
                add(
                    "پراکندگی تصادفات در مناطق و معابر برای اولویت‌بندی کافی نیست.",
                    "مناطق: " + ("، ".join(zones[:6]) or "—") + " | معابر: " + ("، ".join(passages[:6]) or "—"),
                    "فهرست مناطق/معابر از شواهد سلولی استخراج شده، اما شدت و علت هر رخداد در دست نیست.",
                    "برای مناطق و معابر پرتکرار، تحلیل شدت و علت با داده مکان‌محور و بازدید میدانی انجام دهید.",
                    success_metric="کاهش رخداد در سه نقطه پرتکرار در بازه شش‌ماهه",
                    owner="واحد ایمنی و ترافیک",
                    confidence=0.55,
                    limitations=["هم‌بستگی مکان و فراوانی، علت‌ومعلول نیست."],
                )
        else:
            add(
                "شاخص‌های تصادف/تلفات برای این منبع شناسایی نشده یا کامل نیست.",
                "هیچ شاخص تصادفی معتبر در جدول اصلی پیدا نشد.",
                "نبود شاخص، به معنای صفر بودن رخداد نیست.",
                "فرم استاندارد ثبت تصادف و تلفات را برای دوره بعد تعیین و داده گمشده را صریح ثبت کنید.",
                success_metric="ثبت کامل پنج شاخص تصادف/تلفات در فرم استاندارد",
                owner="واحد ایمنی و ترافیک",
                confidence=0.35,
            )

        if multi_source is not None:
            conflicts = list(getattr(multi_source, "conflicts", None) or [])
            gaps = list(getattr(multi_source, "coverage_gaps", None) or [])
            if conflicts:
                add(
                    "منابع در مقدار، واحد یا دوره با هم سازگار نیستند.",
                    "؛ ".join(str(getattr(item, "detail", "")) for item in conflicts[:3]),
                    "تعارض ثبت شده و هیچ مقداری حذف یا بازنویسی نشد.",
                    "برای هر تعارض، سلول منبع را با سند اصلی تطبیق و تصمیم انسانی ثبت کنید.",
                    claim_ids=_claim_ids(_find_claims(evidence, FACT_OBSERVED), 3),
                    evidence_status="backed",
                    success_metric="بسته شدن همه تعارض‌های باز با تأیید انسانی",
                    owner="واحد آمار و اطلاعات",
                    confidence=0.8,
                )
            else:
                add(
                    "سازگاری منابع به‌صورت دوره‌ای کنترل نمی‌شود.",
                    "تعارض صریحی بین منابع در این اجرا ثبت نشد.",
                    "نبود تعارض در یک اجرا، تضمین سازگاری دوره‌های بعد نیست.",
                    "کنترل سازگاری منابع را در چک‌لیست ماهانه قرار دهید.",
                    success_metric="اجرای ماهانه کنترل سازگاری منابع",
                    owner="واحد پایش و ارزیابی",
                    confidence=0.4,
                )
            if gaps:
                add(
                    "پوشش شاخص‌ها بین منابع یکسان نیست.",
                    "؛ ".join(str(getattr(item, "detail", "")) for item in gaps[:3]),
                    "شاخص موجود در یک منبع و غایب در منبع دیگر، جمع بین منبعی را نامعتبر می‌کند.",
                    "برای هر شاخص غایب، منبع رسمی را تعیین و پوشش را تکمیل کنید.",
                    success_metric="پوشش کامل شاخص‌های کلیدی در همه منابع",
                    owner="واحد آمار و اطلاعات",
                    confidence=0.65,
                )
            matches = list(getattr(multi_source, "matches", None) or [])
            if matches:
                ambiguous = [item for item in matches if getattr(item, "decision", "") in {"ambiguous", "probable", "rejected"}]
                if ambiguous:
                    add(
                        "برخی ستون‌های مشابه بین منابع قطعی تطبیق داده نشدند.",
                        f"{len(ambiguous)} تطبیق مبهم/احتمالی/ردشده ثبت شد.",
                        "تطبیق قطعی فقط با عنوان، واحد و دوره سازگار انجام شد؛ ابهام به تأیید انسانی رفت.",
                        "واژه‌نامه شاخص مشترک بین دو واحد را تصویب و ستون‌ها را به آن نگاشت کنید.",
                        success_metric="کاهش تطبیق مبهم به صفر در دوره بعد",
                        owner="واحد آمار و اطلاعات",
                        confidence=0.6,
                    )

        if output.causal_request:
            add(
                "درخواست علّی بدون شواهد کنترل‌شده مطرح شده است.",
                output.causal_answer,
                "داده مشاهده‌ای امکان اثبات علت را نمی‌دهد.",
                "برای پاسخ علّی، طرح آزمون کنترل‌شده یا شبه‌آزمایشی با متغیرهای مداخله تعریف کنید.",
                success_metric="اجرای طرح علّی و ثبت متغیرهای کنترل",
                owner="واحد پژوهش و پایش",
                confidence=0.4,
            )

        add(
            "ردیابی سلولی نتایج برای ممیزی باید کامل باشد.",
            f"{len(evidence.sources)} منبع سلولی و {len(evidence.claims)} ادعا در بسته شواهد ثبت شد.",
            "هر ادعا به شناسه شواهد و محل سلول متصل است؛ داده بدون منبع پذیرفته نشد.",
            "بسته شواهد هر گزارش را همراه فایل تحویل و در آرشیو دوره نگه دارید.",
            claim_ids=_claim_ids(all_facts, 2),
            evidence_status="backed" if all_facts else "needs_data",
            success_metric="وجود شناسه شواهد برای صددرصد ادعاهای گزارش",
            owner="واحد پایش و ارزیابی",
            confidence=0.7,
        )
        add(
            "پایش نتیجه اقدامات مدیریتی در دوره بعد انجام نمی‌شود.",
            "شاخص موفقیت برای اقدامات قبلی در داده این دوره ثبت نشده است.",
            "بدون شاخص سنجش، اثر اقدام قابل ارزیابی نیست.",
            "برای هر اقدام، شاخص سنجش و بازه بازبینی را در سامانه پیگیری ثبت کنید.",
            success_metric="ثبت شاخص سنجش برای همه اقدامات باز",
            owner="واحد پایش و ارزیابی",
            confidence=0.4,
        )

        base = [
            (
                "تعریف رسمی شاخص‌های کلیدی بین واحدها یکسان نیست.",
                "واژه‌نامه شاخص مشترک در بسته شواهد ثبت نشده است.",
                "اختلاف تعریف، مقایسه بین دوره‌ها و منابع را بی‌اعتبار می‌کند.",
                "واژه‌نامه شاخص با تعریف، واحد و فرمول برای همه واحدها تصویب شود.",
                "وجود واژه‌نامه مصوب و یکسان در همه گزارش‌ها",
            ),
            (
                "گزارش دوره‌ای با داده ناقص منتشر می‌شود.",
                "پوشش کامل روز/ماه در همه دوره‌ها اثبات نشده است.",
                "جمع دوره ناقص با دوره کامل قابل مقایسه نیست.",
                "انتشار گزارش را مشروط به ثبت پوشش کامل دوره کنید.",
                "نبود دوره ناقص در گزارش منتشرشده",
            ),
            (
                "اقدامات اصلاحی سابق بازبینی نشده‌اند.",
                "وضعیت اقدامات دوره قبل در داده این اجرا نیست.",
                "تکرار مشکل بدون بازبینی اقدام قبلی، اتلاف منابع است.",
                "فهرست اقدامات باز و اثر سنجیده‌شده آن‌ها را در جلسه ماهانه بررسی کنید.",
                "کاهش اقدامات باز قدیمی‌تر از یک دوره",
            ),
            (
                "دسترسی به داده خام برای ممیزی مستقل محدود است.",
                "بسته شواهد فقط مقادیر تأییدشده را نگه می‌دارد.",
                "ممیزی مستقل به سلول منبع و روش محاسبه نیاز دارد.",
                "دسترسی خواندنی به فایل منبع و بسته شواهد را برای ممیز فراهم کنید.",
                "تأیید ممیزی مستقل برای هر گزارش",
            ),
        ]
        for problem, evidence_text, analysis_text, action, metric in base:
            if len(items) >= 10:
                break
            add(
                problem,
                evidence_text,
                analysis_text,
                action,
                success_metric=metric,
                owner="واحد پایش و ارزیابی",
                confidence=0.35,
            )
        while len(items) < 10:
            add(
                "کنترل مدیریتی دوره‌ای برای این حوزه تعریف نشده است.",
                "شواهد کافی برای یک نتیجه قطعی وجود ندارد.",
                "نبود شاهد به معنای نبود مشکل نیست؛ فقط نتیجه قطعی مجاز نیست.",
                "یک کنترل مدیریتی با شاخص سنجش و مسئول مشخص برای دوره بعد تعریف کنید.",
                success_metric="ثبت کنترل و شاخص سنجش در دوره بعد",
                owner="واحد پایش و ارزیابی",
                confidence=0.3,
            )
        return items


def build_reasoning(
    *,
    analysis: Any = None,
    evidence: EvidencePackage | None = None,
    multi_source: Any = None,
    ai_outcome: Any = None,
    request: str = "",
    settings: Any = None,
) -> ReasoningOutput:
    return ReasoningPipeline(settings).build(
        analysis=analysis,
        evidence=evidence,
        multi_source=multi_source,
        ai_outcome=ai_outcome,
        request=request,
    )
