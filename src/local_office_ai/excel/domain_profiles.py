"""Evidence-based administrative domain detection.

A domain is a vocabulary and an analysis bias, never a hard-coded sheet name.
Detection reads the filename, worksheet names, titles, headers and the semantic
fields Python has already classified.  Every decision keeps the matched words
and their locations so a reader can see why a domain was selected.

The optional loan module is deliberately isolated: it is selected only when
loan-specific evidence exists (``وام``, ``قسط``, ``تسهیلات``, ``بهره``) and no
stronger accident/violation evidence is present.  A generic administrative or
accident workbook therefore never inherits loan wording.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any, Iterable, Mapping

from local_office_ai.excel.normalization import normalize_digits, normalize_text

DOMAIN_ACCIDENT = "accident"
DOMAIN_VIOLATION = "violation"
DOMAIN_FINANCE = "finance"
DOMAIN_LOAN = "loan"
DOMAIN_HUMAN_RESOURCES = "human_resources"
DOMAIN_PERFORMANCE = "organizational_performance"
DOMAIN_ADMINISTRATIVE = "administrative_documents"
DOMAIN_STATISTICAL = "statistical_reports"
DOMAIN_GENERAL = "general"

DOMAIN_FA = {
    DOMAIN_ACCIDENT: "تصادفات",
    DOMAIN_VIOLATION: "تخلفات",
    DOMAIN_FINANCE: "مالی و حسابداری",
    DOMAIN_LOAN: "وام و تعهدات (ماژول اختیاری)",
    DOMAIN_HUMAN_RESOURCES: "منابع انسانی",
    DOMAIN_PERFORMANCE: "عملکرد سازمانی",
    DOMAIN_ADMINISTRATIVE: "اسناد اداری",
    DOMAIN_STATISTICAL: "گزارش‌های آماری",
    DOMAIN_GENERAL: "عمومی",
}

# Location weights: a file name or sheet title is stronger evidence than a
# single cell, and a semantic header is stronger than loose body text.
SOURCE_WEIGHTS = {
    "filename": 1.6,
    "sheet_name": 1.35,
    "title": 1.15,
    "header": 1.0,
    "block_title": 0.9,
    "row_label": 0.7,
    "content": 0.55,
    "document_text": 0.6,
}


@dataclass
class DomainProfile:
    key: str
    label_fa: str
    description_fa: str
    keywords: tuple[str, ...]
    header_keywords: tuple[str, ...] = ()
    strong_keywords: tuple[str, ...] = ()
    negative_keywords: tuple[str, ...] = ()
    table_kinds: tuple[str, ...] = ()
    loan_specific: bool = False

    def to_dict(self) -> dict[str, Any]:
        return {
            "key": self.key,
            "label_fa": self.label_fa,
            "description_fa": self.description_fa,
            "keywords": list(self.keywords),
            "header_keywords": list(self.header_keywords),
            "strong_keywords": list(self.strong_keywords),
            "negative_keywords": list(self.negative_keywords),
            "table_kinds": list(self.table_kinds),
            "loan_specific": self.loan_specific,
        }


DOMAIN_PROFILES: dict[str, DomainProfile] = {
    DOMAIN_ACCIDENT: DomainProfile(
        key=DOMAIN_ACCIDENT,
        label_fa=DOMAIN_FA[DOMAIN_ACCIDENT],
        description_fa="تحلیل تصادفات، شدت، تلفات، مجروحان، معابر و مناطق",
        keywords=(
            "تصادف",
            "تصادفات",
            "حادثه",
            "حوادث",
            "فوتی",
            "جرحی",
            "خسارتی",
            "کشته",
            "مجروح",
            "معبر",
            "accident",
            "collision",
            "fatality",
        ),
        header_keywords=("تعداد تصادف", "تصادفات", "فوتی", "جرحی", "مجروح", "کشته", "معبر"),
        strong_keywords=("تصادفات", "حادثه رانندگی", "accident"),
        negative_keywords=("وام", "قسط", "تسهیلات"),
        table_kinds=("accident",),
    ),
    DOMAIN_VIOLATION: DomainProfile(
        key=DOMAIN_VIOLATION,
        label_fa=DOMAIN_FA[DOMAIN_VIOLATION],
        description_fa="تحلیل تخلفات، جریمه‌ها، نوع تخلف و پراکندگی آن",
        keywords=(
            "تخلف",
            "تخلفات",
            "جریمه",
            "جریمه‌ها",
            "قبض",
            "پلاک",
            "سرعت غیرمجاز",
            "سبقت",
            "پارک ممنوع",
            "عبور از چراغ",
            "violation",
            "fine",
            "penalty",
        ),
        header_keywords=("تخلف", "جریمه", "قبض", "نوع تخلف", "مبلغ جریمه"),
        strong_keywords=("تخلفات", "جریمه", "violation"),
        negative_keywords=("وام", "قسط", "تسهیلات"),
    ),
    DOMAIN_FINANCE: DomainProfile(
        key=DOMAIN_FINANCE,
        label_fa=DOMAIN_FA[DOMAIN_FINANCE],
        description_fa="تحلیل مالی، مبالغ، بودجه، هزینه و درآمد",
        keywords=(
            "مالی",
            "حسابداری",
            "بودجه",
            "هزینه",
            "درآمد",
            "مبلغ",
            "مانده",
            "بدهی",
            "اعتبار",
            "finance",
            "budget",
            "expense",
            "revenue",
        ),
        header_keywords=("مبلغ", "بودجه", "هزینه", "درآمد", "مانده", "بدهی"),
        strong_keywords=("صورت‌های مالی", "بودجه", "حسابداری"),
        negative_keywords=("تصادف", "تخلف"),
    ),
    DOMAIN_LOAN: DomainProfile(
        key=DOMAIN_LOAN,
        label_fa=DOMAIN_FA[DOMAIN_LOAN],
        description_fa="ماژول اختیاری وام، اقساط و تعهدات بانکی",
        keywords=(
            "وام",
            "وام‌ها",
            "اقساط",
            "قسط",
            "تسهیلات",
            "بهره",
            "بانک",
            "مؤسسه",
            "loan",
            "installment",
            "bank",
        ),
        header_keywords=("وام", "قسط", "تسهیلات", "بهره", "بانک", "مؤسسه"),
        strong_keywords=("وام", "اقساط", "تسهیلات", "installment"),
        negative_keywords=("تصادف", "تخلف"),
        loan_specific=True,
    ),
    DOMAIN_HUMAN_RESOURCES: DomainProfile(
        key=DOMAIN_HUMAN_RESOURCES,
        label_fa=DOMAIN_FA[DOMAIN_HUMAN_RESOURCES],
        description_fa="تحلیل نیروی انسانی، پرسنل، حضور و غیاب و آموزش",
        keywords=(
            "پرسنل",
            "کارکنان",
            "منابع انسانی",
            "حضور",
            "غیاب",
            "مرخصی",
            "استخدام",
            "حقوق",
            "مدرک",
            "آموزش",
            "personnel",
            "employee",
            "hr",
        ),
        header_keywords=("پرسنل", "کارکنان", "حضور", "غیاب", "مرخصی", "حقوق", "کد پرسنلی"),
        strong_keywords=("منابع انسانی", "پرسنل", "حضور و غیاب"),
    ),
    DOMAIN_PERFORMANCE: DomainProfile(
        key=DOMAIN_PERFORMANCE,
        label_fa=DOMAIN_FA[DOMAIN_PERFORMANCE],
        description_fa="تحلیل عملکرد، شاخص‌ها، اهداف و بهره‌وری سازمانی",
        keywords=(
            "عملکرد",
            "شاخص",
            "اهداف",
            "بهره‌وری",
            "ارزیابی",
            "کارایی",
            "kpi",
            "performance",
            "indicator",
        ),
        header_keywords=("شاخص", "عملکرد", "هدف", "بهره‌وری", "ارزیابی"),
        strong_keywords=("عملکرد سازمانی", "شاخص‌های عملکرد", "kpi"),
    ),
    DOMAIN_ADMINISTRATIVE: DomainProfile(
        key=DOMAIN_ADMINISTRATIVE,
        label_fa=DOMAIN_FA[DOMAIN_ADMINISTRATIVE],
        description_fa="اسناد و مکاتبات اداری، پرونده و گزارش‌های عمومی",
        keywords=(
            "اداری",
            "مکاتبه",
            "نامه",
            "پرونده",
            "بایگانی",
            "دستور",
            "ابلاغ",
            "گزارش",
            "administrative",
            "correspondence",
        ),
        header_keywords=("شماره پرونده", "شماره نامه", "تاریخ", "موضوع", "گیرنده", "فرستنده"),
        strong_keywords=("اسناد اداری", "مکاتبات", "پرونده"),
    ),
    DOMAIN_STATISTICAL: DomainProfile(
        key=DOMAIN_STATISTICAL,
        label_fa=DOMAIN_FA[DOMAIN_STATISTICAL],
        description_fa="گزارش آماری عمومی با شاخص، دوره و جدول فراوانی",
        keywords=(
            "آمار",
            "آماری",
            "گزارش آماری",
            "فراوانی",
            "درصد",
            "شاخص",
            "statistics",
            "statistical",
        ),
        header_keywords=("شاخص", "تعداد", "درصد", "فراوانی", "سال", "ماه"),
        strong_keywords=("گزارش آماری", "آمار"),
    ),
}


@dataclass
class DomainEvidence:
    domain: str
    matched: str
    source: str
    location: str
    weight: float
    excerpt: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "domain": self.domain,
            "matched": self.matched,
            "source": self.source,
            "location": self.location,
            "weight": round(self.weight, 3),
            "excerpt": self.excerpt,
        }


@dataclass
class DomainScore:
    domain: str
    score: float = 0.0
    evidence: list[DomainEvidence] = field(default_factory=list)

    @property
    def label_fa(self) -> str:
        return DOMAIN_FA.get(self.domain, self.domain)

    def to_dict(self) -> dict[str, Any]:
        return {
            "domain": self.domain,
            "label_fa": self.label_fa,
            "score": round(self.score, 3),
            "evidence": [item.to_dict() for item in self.evidence],
        }


@dataclass
class DomainDetection:
    primary: str = DOMAIN_GENERAL
    confidence: float = 0.0
    status: str = "unknown"
    scores: list[DomainScore] = field(default_factory=list)
    evidence: list[DomainEvidence] = field(default_factory=list)
    loan_allowed: bool = False
    notes: list[str] = field(default_factory=list)

    @property
    def label_fa(self) -> str:
        return DOMAIN_FA.get(self.primary, self.primary)

    @property
    def profile(self) -> DomainProfile | None:
        return DOMAIN_PROFILES.get(self.primary)

    @property
    def is_accident(self) -> bool:
        return self.primary == DOMAIN_ACCIDENT

    @property
    def is_violation(self) -> bool:
        return self.primary == DOMAIN_VIOLATION

    @property
    def is_loan(self) -> bool:
        return self.primary == DOMAIN_LOAN

    def score_for(self, domain: str) -> float:
        for item in self.scores:
            if item.domain == domain:
                return item.score
        return 0.0

    def prompt_hint(self) -> str:
        profile = self.profile
        if profile is None or profile.key in {DOMAIN_GENERAL, DOMAIN_STATISTICAL}:
            return "دامنه تخصصی غالب شناسایی نشد؛ تحلیل عمومی و بدون واژگان وام انجام شود."
        hint = f"دامنه غالب: {profile.label_fa}؛ {profile.description_fa}."
        if profile.loan_specific:
            hint += " فقط شواهد وامِ همین فایل تفسیر شود."
        else:
            hint += " واژگان وام و مؤسسه به این دامنه تحمیل نشود."
        return hint

    def to_dict(self) -> dict[str, Any]:
        return {
            "primary": self.primary,
            "label_fa": self.label_fa,
            "confidence": round(self.confidence, 3),
            "status": self.status,
            "scores": [item.to_dict() for item in self.scores],
            "evidence": [item.to_dict() for item in self.evidence],
            "loan_allowed": self.loan_allowed,
            "notes": list(self.notes),
        }


def _normalized(text: Any) -> str:
    return normalize_text(normalize_digits(str(text or ""))).lower()


def _keyword_match(text: str, keyword: str) -> bool:
    word = _normalized(keyword)
    if not word:
        return False
    if " " in word or "-" in word:
        return word in text
    # A Persian word may carry a suffix/plural; a bare substring is too loose
    # only for very short words, so short words require an exact token.
    if len(word) <= 3:
        return bool(re.search(rf"(^|[^\wآ-ی]){re.escape(word)}([^\wآ-ی]|$)", text))
    return word in text


def _add_evidence(
    scores: dict[str, DomainScore],
    all_evidence: list[DomainEvidence],
    *,
    text: Any,
    source: str,
    location: str,
    prefer_headers: bool = False,
) -> None:
    normalized = _normalized(text)
    if not normalized:
        return
    for key, profile in DOMAIN_PROFILES.items():
        if profile.key == DOMAIN_LOAN and any(
            _keyword_match(normalized, word) for word in profile.negative_keywords
        ):
            continue
        keywords = profile.header_keywords if prefer_headers else profile.keywords
        if not keywords:
            keywords = profile.keywords
        for keyword in keywords:
            if not _keyword_match(normalized, keyword):
                continue
            weight = SOURCE_WEIGHTS.get(source, 0.5)
            if keyword in profile.strong_keywords:
                weight *= 1.25
            if prefer_headers and keyword in profile.header_keywords:
                weight *= 1.1
            item = DomainEvidence(
                domain=key,
                matched=keyword,
                source=source,
                location=location,
                weight=weight,
                excerpt=normalized[:120],
            )
            scores.setdefault(key, DomainScore(domain=key)).score += weight
            scores[key].evidence.append(item)
            all_evidence.append(item)


def _collect_texts(analysis: Any) -> list[tuple[Any, str, str, bool]]:
    """Return ``(text, source, location, prefer_headers)`` from the analysis."""

    items: list[tuple[Any, str, str, bool]] = []
    meta = getattr(analysis, "meta", None)
    source_path = getattr(meta, "path", "") or ""
    name = str(source_path).replace("\\", "/").rsplit("/", 1)[-1]
    if name:
        items.append((name, "filename", name, False))
    for sheet in getattr(meta, "sheets", []) or []:
        title = getattr(sheet, "title", "") or ""
        if title:
            items.append((title, "sheet_name", title, False))
    intelligence = getattr(analysis, "intelligence", None)
    for sheet in getattr(intelligence, "sheets", []) or []:
        title = getattr(sheet, "title", "") or ""
        if title:
            items.append((title, "title", getattr(sheet, "sheet", ""), False))
        for column in getattr(sheet, "columns", []) or []:
            header = getattr(column, "header", "") or ""
            if header:
                items.append((header, "header", getattr(sheet, "sheet", ""), True))
    semantics = getattr(analysis, "semantics", None)
    for block in getattr(semantics, "blocks", []) or []:
        for field_item in getattr(block, "fields", []) or []:
            label = getattr(field_item, "label", "") or getattr(field_item, "header", "")
            if label:
                items.append((label, "header", getattr(block, "sheet", ""), True))
    for table in getattr(analysis, "tables", []) or []:
        title = getattr(table, "title", "") or ""
        if title:
            items.append((title, "block_title", getattr(table, "sheet", ""), False))
    return items


def detect_domain(analysis: Any) -> DomainDetection:
    """Detect the dominant domain from the analysis' own evidence."""

    return detect_domain_from_texts(_collect_texts(analysis))


def detect_domain_from_texts(
    items: Iterable[tuple[Any, str, str, bool]] | Iterable[tuple[Any, str, str]],
    *,
    document_texts: Iterable[Any] = (),
) -> DomainDetection:
    scores: dict[str, DomainScore] = {}
    evidence: list[DomainEvidence] = []
    normalized_items: list[tuple[Any, str, str, bool]] = []
    for item in items:
        if len(item) == 3:
            text, source, location = item
            normalized_items.append((text, source, location, False))
        else:
            normalized_items.append(item)  # type: ignore[arg-type]
    for text, source, location, prefer_headers in normalized_items:
        _add_evidence(
            scores,
            evidence,
            text=text,
            source=source,
            location=location,
            prefer_headers=prefer_headers,
        )
    for index, text in enumerate(document_texts):
        _add_evidence(
            scores,
            evidence,
            text=text,
            source="document_text",
            location=f"document:{index}",
            prefer_headers=False,
        )

    ordered = sorted(scores.values(), key=lambda item: (-item.score, item.domain))
    detection = DomainDetection(scores=ordered, evidence=evidence)
    accident_score = scores.get(DOMAIN_ACCIDENT, DomainScore(DOMAIN_ACCIDENT)).score
    violation_score = scores.get(DOMAIN_VIOLATION, DomainScore(DOMAIN_VIOLATION)).score
    loan_score = scores.get(DOMAIN_LOAN, DomainScore(DOMAIN_LOAN)).score
    finance_score = scores.get(DOMAIN_FINANCE, DomainScore(DOMAIN_FINANCE)).score

    if ordered and ordered[0].score > 0:
        best = ordered[0]
        detection.primary = best.domain
        second = ordered[1].score if len(ordered) > 1 else 0.0
        detection.confidence = round(
            min(1.0, best.score / 6.0)
            * (1.0 if second == 0 else max(0.5, 1.0 - second / best.score)),
            3,
        )
        if len(ordered) > 1 and second and second / best.score >= 0.9:
            detection.status = "ambiguous"
            detection.notes.append(
                "دو دامنه با شواهد نزدیک شناسایی شد؛ دامنه غالب قطعی نیست و تحلیل هر دو جنبه ثبت می‌شود."
            )
        else:
            detection.status = "detected"
    else:
        detection.primary = DOMAIN_GENERAL
        detection.status = "not_detected"
        detection.notes.append("شواهد کافی برای یک دامنه تخصصی پیدا نشد؛ تحلیل عمومی اجرا می‌شود.")

    # Loan is a specialization of finance, selected only on its own evidence and
    # never over a stronger accident/violation domain.
    loan_evidence_ok = loan_score > 0 and loan_score >= max(1.0, finance_score * 0.8)
    strong_other = max(accident_score, violation_score) > loan_score
    detection.loan_allowed = bool(loan_evidence_ok and not strong_other)
    if detection.loan_allowed and detection.primary in {DOMAIN_GENERAL, DOMAIN_FINANCE}:
        detection.primary = DOMAIN_LOAN
    if detection.primary in {DOMAIN_ACCIDENT, DOMAIN_VIOLATION} and loan_score:
        detection.notes.append(
            "واژگان وام در سند دیده شد اما دامنه تصادف/تخلف غالب است؛ ماژول وام فعال نشد."
        )
    if detection.primary == DOMAIN_GENERAL and not detection.loan_allowed:
        detection.notes.append("دامنه وام فقط با شواهد اختصاصی فعال می‌شود و در این سند فعال نیست.")
    return detection


def domain_for_key(key: str) -> DomainProfile | None:
    return DOMAIN_PROFILES.get(key)
