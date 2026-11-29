"""Structural rewrite of a historical Word template.

Replacing numbers in an old report is not enough: an old occasion paragraph, a
previous-period conclusion or a stale year still reads as current.  This module
finds those paragraphs and removes them before the generated, sourced body is
added.  Signature blocks and names are never invented; they are preserved and
reported as unverified template text.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any, Iterable

from local_office_ai.excel.normalization import normalize_digits

_YEAR = re.compile(r"(?<!\d)(1[34]\d{2}|20\d{2})(?!\d)")
_DATE = re.compile(r"(?<!\d)(1[34]\d{2}|20\d{2})[/-]\d{1,2}(?:[/-]\d{1,2})?(?!\d)")

_OCCASION_CUES = (
    "مناسبت",
    "سالگرد",
    "هفته",
    "روز پلیس",
    "روز نیروی",
    "دهه فجر",
    "نوروز",
    "هفته دفاع مقدس",
    "هفته نیروی انتظامی",
    "مناسبتی",
    "جشن",
    "مراسم",
)
_HISTORICAL_CUES = (
    "سال گذشته",
    "سال قبل",
    "دوره گذشته",
    "دوره قبل",
    "گزارش قبلی",
    "گزارش گذشته",
    "همانند سال",
    "مانند سال",
    "مشابه سال",
    "در سال گذشته",
    "در دوره گذشته",
    "در دوره قبل",
    "مقایسه با سال",
    "بر اساس گزارش سال",
)
_IDENTITY_CUES = (
    "امضا",
    "نام و نام خانوادگی",
    "سمت",
    "مدیرکل",
    "رئیس",
    "معاون",
    "تهیه‌کننده",
    "تهیه کننده",
    "تنظیم‌کننده",
    "تنظیم کننده",
    "مسئول",
    "کارشناس",
)
_IDENTITY_SHORT_LIMIT = 120


@dataclass
class TemplateRewriteFinding:
    paragraph_index: int
    text: str
    category: str
    action: str
    reason: str
    stale_years: tuple[str, ...] = ()

    def to_dict(self) -> dict[str, Any]:
        return {
            "paragraph_index": self.paragraph_index,
            "text": self.text,
            "category": self.category,
            "action": self.action,
            "reason": self.reason,
            "stale_years": list(self.stale_years),
        }


@dataclass
class TemplateRewritePlan:
    current_years: tuple[str, ...] = ()
    stale_years: tuple[str, ...] = ()
    findings: list[TemplateRewriteFinding] = field(default_factory=list)
    remove_indices: tuple[int, ...] = ()
    preserved_identity_lines: tuple[str, ...] = ()
    warnings: list[str] = field(default_factory=list)
    removed_occasions: bool = False
    removed_historical_sections: int = 0

    def to_dict(self) -> dict[str, Any]:
        return {
            "current_years": list(self.current_years),
            "stale_years": list(self.stale_years),
            "findings": [item.to_dict() for item in self.findings],
            "remove_indices": list(self.remove_indices),
            "preserved_identity_lines": list(self.preserved_identity_lines),
            "warnings": list(self.warnings),
            "removed_occasions": self.removed_occasions,
            "removed_historical_sections": self.removed_historical_sections,
        }


def _years(text: str) -> set[str]:
    return {match.group(1) for match in _YEAR.finditer(normalize_digits(text or ""))}


def _has_date(text: str) -> bool:
    return bool(_DATE.search(normalize_digits(text or "")))


def _contains_any(text: str, cues: Iterable[str]) -> str:
    for cue in cues:
        if cue in text:
            return cue
    return ""


def _content_years(content: Any) -> set[str]:
    years: set[str] = set()
    values = getattr(content, "values", {}) or {}
    for key in ("data.periods", "data.months", "report.generated_at", "report.title"):
        item = values.get(key)
        if item is not None:
            years |= _years(getattr(item, "value", ""))
    years |= _years(getattr(content, "generated_at", ""))
    years |= _years(getattr(content, "title", ""))
    for source in getattr(content, "sources", []) or []:
        years |= _years(getattr(source, "period", ""))
    return {
        year
        for year in years
        if 1300 <= int(year) <= 1500 or 1900 <= int(year) <= 2100
    }


def _is_identity(text: str) -> bool:
    if _contains_any(text, _IDENTITY_CUES):
        return True
    stripped = text.strip()
    return 0 < len(stripped) <= _IDENTITY_SHORT_LIMIT and bool(re.search(r"[:：]\s*$", stripped))


def _section_end(paragraphs: list[Any], start: int, level: int) -> int:
    for offset in range(start + 1, len(paragraphs)):
        candidate = paragraphs[offset]
        candidate_level = int(getattr(candidate, "heading_level", 0) or 0)
        if candidate_level and candidate_level <= level:
            return offset
        # A signature/name line or the content anchor is never part of the
        # historical occasion section; stopping here keeps both.
        if _is_identity(str(getattr(candidate, "text", "") or "")):
            return offset
        if getattr(candidate, "placeholder_keys", ()):
            return offset
    return len(paragraphs)


def analyze_template_history(template: Any, content: Any) -> TemplateRewritePlan:
    """Find stale years, occasion sections and previous-period narrative."""

    paragraphs = list(getattr(template, "paragraphs", []) or [])
    current = _content_years(content)
    plan = TemplateRewritePlan(current_years=tuple(sorted(current)))
    remove: set[int] = set()
    stale: set[str] = set()
    has_occasions = bool(getattr(content, "occasions", None))
    identity_preserved: list[str] = []

    for paragraph in paragraphs:
        text = str(getattr(paragraph, "text", "") or "").strip()
        if not text:
            continue
        index = int(getattr(paragraph, "index", 0) or 0)
        placeholders = tuple(getattr(paragraph, "placeholder_keys", ()) or ())
        paragraph_years = _years(text)
        paragraph_stale = {year for year in paragraph_years if year not in current}
        stale |= paragraph_stale
        level = int(getattr(paragraph, "heading_level", 0) or 0)

        if not level and _is_identity(text):
            identity_preserved.append(text)
            plan.findings.append(
                TemplateRewriteFinding(
                    index,
                    text,
                    "identity_line",
                    "preserve_unverified",
                    "نام، سمت یا امضای قالب منبع جدید ندارد؛ حدس زده نشد و فقط به‌عنوان متن قالب نگه داشته شد.",
                    tuple(sorted(paragraph_stale)),
                )
            )
            continue

        if placeholders:
            if paragraph_stale:
                plan.warnings.append(
                    f"پاراگراف {index} هم جایگاه دارد و هم سال قدیمی ({'، '.join(sorted(paragraph_stale))})؛ "
                    "حذف نشد تا جایگاه از دست نرود و باید بازبینی شود."
                )
            continue

        historical_cue = _contains_any(text, _HISTORICAL_CUES)
        occasion_cue = _contains_any(text, _OCCASION_CUES)
        if historical_cue:
            remove.add(index)
            plan.findings.append(
                TemplateRewriteFinding(
                    index,
                    text,
                    "historical_narrative",
                    "remove",
                    f"عبارت تاریخی «{historical_cue}» دوره جاری را توصیف نمی‌کند.",
                    tuple(sorted(paragraph_stale)),
                )
            )
            continue
        if level and occasion_cue and not has_occasions:
            end = _section_end(paragraphs, index - 1, level)
            for candidate in paragraphs[index - 1 : end]:
                remove.add(int(getattr(candidate, "index", 0) or 0))
            plan.removed_occasions = True
            plan.removed_historical_sections += 1
            plan.findings.append(
                TemplateRewriteFinding(
                    index,
                    text,
                    "occasion_section",
                    "remove_section",
                    "بخش مناسبت‌ها منبع جاری ندارد؛ کل بخش حذف شد.",
                )
            )
            continue
        if occasion_cue and (paragraph_stale or _has_date(text) or not has_occasions or not level):
            remove.add(index)
            plan.removed_occasions = True
            plan.findings.append(
                TemplateRewriteFinding(
                    index,
                    text,
                    "historical_occasion",
                    "remove",
                    f"بند مناسبت «{occasion_cue}» به سند جاری متصل نیست و بازنویسی حدسی مجاز نیست.",
                    tuple(sorted(paragraph_stale)),
                )
            )
            continue
        if paragraph_stale:
            remove.add(index)
            plan.findings.append(
                TemplateRewriteFinding(
                    index,
                    text,
                    "stale_period",
                    "remove",
                    "سال «" + "، ".join(sorted(paragraph_stale)) + "» با دوره جاری گزارش هم‌خوان نیست.",
                    tuple(sorted(paragraph_stale)),
                )
            )

    plan.stale_years = tuple(sorted(stale))
    plan.remove_indices = tuple(sorted(index for index in remove if index > 0))
    plan.preserved_identity_lines = tuple(dict.fromkeys(identity_preserved))
    if identity_preserved:
        plan.warnings.append(
            "نام‌ها، سمت‌ها یا امضاهای قالب به‌عنوان اطلاعات بدون منبع جدید حدس زده نشدند و دست‌نخورده ماندند: "
            + "، ".join(identity_preserved[:5])
        )
    return plan


def apply_template_rewrite(document: Any, plan: TemplateRewritePlan) -> list[str]:
    """Remove the planned body paragraphs; return the removed texts."""

    removed: list[str] = []
    paragraphs = list(document.paragraphs)
    for index in sorted(plan.remove_indices, reverse=True):
        if index < 1 or index > len(paragraphs):
            continue
        paragraph = paragraphs[index - 1]
        text = paragraph.text
        if not text.strip():
            continue
        paragraph._p.getparent().remove(paragraph._p)
        removed.append(text)
    return removed
