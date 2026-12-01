"""Build one validated Word report from a multi-file folder analysis.

The single-workbook builder in :mod:`reporting.specification` cannot describe a
folder: several files, cross-source matching, duplicate decisions, per-file
quality findings and a comparison that is only allowed when the evidence
supports it.  This module assembles that content from values Python already
calculated.  It never reads a workbook again and never lets a template become a
data source.

Every table cell is display-ready, so the DOCX validator can confirm that each
number in the document is one of the approved report values.
"""

from __future__ import annotations

from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any

from local_office_ai.excel.indicator_periods import STATUS_COMPARED
from local_office_ai.excel.normalization import format_jalali
from local_office_ai.excel.period_alignment import TEMPORAL_FA
from local_office_ai.reporting.specification import (
    ReportContent,
    ReportDataset,
    ReportEvidence,
    ReportFinding,
    ReportRow,
    ReportSection,
    ReportSource,
    ReportTable,
)


def _text(value: Any) -> str:
    if value is None:
        return "—"
    if isinstance(value, Decimal):
        return format(value, "f")
    text = str(value).strip()
    return text or "—"


def _number(value: Any) -> str:
    return "" if value is None else _text(value)


def _status(value: Any) -> str:
    if value is None:
        return "—"
    label = getattr(value, "label_fa", None)
    if label:
        return str(label)
    return str(getattr(value, "value", value))


def _percent(value: Any) -> str:
    if value is None:
        return "—"
    return f"{_text(value)}٪"


def _name(item: Any) -> str:
    return str(getattr(item, "name", "") or getattr(item, "path", "") or "—")


def _cell(item: Any, side: str) -> str:
    sheet = str(getattr(item, f"sheet_{side}", "") or "")
    address = str(getattr(item, f"address_{side}", "") or "")
    if sheet and address:
        return f"{sheet}!{address}"
    return address or "—"


CONFLICT_KIND_FA = {
    "value_conflict": "تعارض مقدار",
    "unit_conflict": "تعارض واحد",
    "metadata_conflict": "تعارض فراداده",
    "period_coverage_difference": "اختلاف پوشش دوره",
    "non_comparable": "غیرقابل مقایسه",
}


def _ai_status(result: Any) -> str:
    ai = getattr(result, "ai", {}) or {}
    label = ai.get("status_label") or ai.get("status")
    if label:
        return str(label)
    gate = getattr(result, "quality_gate", None)
    for stage in getattr(gate, "stages", []) or []:
        if getattr(getattr(stage, "stage", None), "value", "") == "ai_participation":
            evidence = getattr(stage, "evidence", {}) or {}
            resolved = str(evidence.get("ai_status") or "")
            if resolved in {"AI_NOT_REQUESTED", "AI_OFFLINE_ONLY"}:
                return "درخواست نشد — خروجی قاعده‌محور و آفلاین"
            return str(
                evidence.get("ai_status_label")
                or evidence.get("ai_status")
                or getattr(stage, "summary", "—")
            )
    if not getattr(result, "ai_requested", False):
        return "درخواست نشد — خروجی قاعده‌محور و آفلاین"
    return "در دسترس نبود"


def _ai_mode(result: Any) -> str:
    ai = getattr(result, "ai", {}) or {}
    mode = str(ai.get("mode") or "")
    if mode == "model":
        return "مدل محلی Qwen"
    if getattr(result, "ai_requested", False):
        return "آفلاین / قاعده‌محور (مدل پاسخ نداد)"
    return "قاعده‌محور Python (مدل درخواست نشد)"


def _sheet_names(analysis: Any) -> list[str]:
    meta = getattr(analysis, "meta", None)
    sheets = list(getattr(meta, "sheets", []) or []) if meta is not None else []
    return [str(getattr(sheet, "title", "") or "") for sheet in sheets if getattr(sheet, "title", "")]


def _blocks(analysis: Any) -> list[Any]:
    extraction = getattr(analysis, "extraction", None)
    blocks: list[Any] = []
    for sheet in getattr(extraction, "sheets", []) or []:
        blocks.extend(list(getattr(sheet, "blocks", []) or []))
    return blocks


def _report_sources(result: Any, files: list[Any]) -> list[ReportSource]:
    multi = getattr(result, "multi_source", None)
    roles: dict[str, Any] = {}
    if multi is not None:
        roles = {
            str(getattr(role, "source", "")): role
            for role in (getattr(multi, "roles", []) or [])
        }
    sources: list[ReportSource] = []
    for index, profile in enumerate(getattr(multi, "sources", []) or [], start=1):
        role = roles.get(str(getattr(profile, "name", "")))
        sources.append(
            ReportSource(
                source_id=f"SRC-{index:02d}",
                name=str(getattr(profile, "name", "") or "—"),
                path=str(getattr(profile, "path", "") or ""),
                file_type=str(getattr(profile, "file_type", "xlsx") or "xlsx"),
                role=str(getattr(role, "role", "unknown") or "unknown"),
                role_label=str(getattr(role, "label_fa", "") or ""),
                period="، ".join(list(getattr(profile, "periods", []) or [])),
                status=str(getattr(profile, "status", "") or ""),
                rows=int(getattr(profile, "rows", 0) or 0),
                metrics=tuple(list(getattr(profile, "metrics", []) or [])[:8]),
                notes=tuple(list(getattr(profile, "notes", []) or [])[:4]),
            )
        )
    if sources:
        return sources
    for index, item in enumerate(files, start=1):
        path = str(getattr(item, "path", "") or "")
        is_analysis = getattr(item, "analysis", None) is not None
        sources.append(
            ReportSource(
                source_id=f"SRC-{index:02d}",
                name=_name(item),
                path=path,
                file_type=Path(path).suffix.lstrip(".").lower() or "xlsx",
                role="primary" if is_analysis and index == 1 else (
                    "supporting" if is_analysis else "pattern"
                ),
                role_label="منبع اصلی" if is_analysis and index == 1 else (
                    "منبع پشتیبان" if is_analysis else "سند الگو"
                ),
                period=str(getattr(item, "periods", "") or ""),
                status=str(getattr(item, "status", "") or ""),
                rows=int(getattr(item, "rows", 0) or 0),
                metrics=tuple(str(metric) for metric in list(getattr(item, "metrics", []) or [])[:8]),
            )
        )
    return sources


def _ranking_table(ranking: Any) -> ReportTable | None:
    """One row per ranked cross-source value, with its source cell address."""

    results = [item for item in getattr(ranking, "results", []) or [] if item.ok]
    if not results:
        return None
    rows: list[list[str]] = []
    for item in results[:5]:
        for entry in item.entries[:25]:
            rows.append(
                [
                    str(entry.rank),
                    _text(entry.label),
                    _number(entry.value),
                    _text(entry.period or item.period) or "—",
                    _text(entry.unit or item.unit) or "—",
                    _text(entry.source) or "—",
                    _text(item.dimension_label),
                    "رتبه برابر با مقدار مساوی" if entry.tied else "—",
                ]
            )
    if not rows:
        return None
    return ReportTable(
        "رتبه‌بندی درخواستی",
        ["رتبه", "برچسب", "مقدار", "دوره", "واحد", "منبع", "بُعد رتبه‌بندی", "توضیح"],
        rows,
        caption="جدول رتبه‌بندی محاسبه‌شده با Python",
        source_note=(
            "هر ردیف مقدار یک سلول مشخص است؛ رتبه‌های مساوی حفظ شده و ترتیب ردیف "
            "مبنای شکستن برابرها نبوده است."
        ),
        statistical_note="رتبه‌بندی فقط روی مقادیر هم‌واحد، هم‌دوره و هم‌محدوده انجام شد.",
        table_id="TBL-RANKING",
    )


def _source_table(sources: list[ReportSource]) -> ReportTable:
    return ReportTable(
        "ثبت منابع",
        ["شناسه", "نام منبع", "مسیر", "نوع", "نقش", "دوره", "وضعیت", "تعداد ردیف", "شاخص‌ها"],
        [
            [
                source.source_id,
                source.name,
                source.path or "—",
                source.file_type or "—",
                source.role_label or source.role or "—",
                source.period or "—",
                source.status or "—",
                str(source.rows),
                "، ".join(source.metrics) or "—",
            ]
            for source in sources
        ],
        caption="جدول ثبت منابع گزارش چندمنبعی",
        source_note="هر منبع با نقش و وضعیت خود ثبت شده است؛ سند الگو منبع داده نیست.",
        table_id="TBL-SOURCES",
        evidence_id="E-SOURCES",
        excel_sheet="ثبت منابع",
    )


def _renamed_table(table: ReportTable, title: str) -> ReportTable:
    return ReportTable(
        title,
        list(table.headers),
        [list(row) for row in table.rows],
        caption=table.caption,
        source_note=table.source_note,
        statistical_note=table.statistical_note,
        excel_sheet=table.excel_sheet,
        source_sheet=table.source_sheet,
        source_range=table.source_range,
    )


def _dataset_for_file(dataset: ReportDataset, source_name: str, index: int) -> ReportDataset:
    return ReportDataset(
        dataset_id=f"{dataset.dataset_id}-{index}",
        title=f"{source_name} — {dataset.title}",
        kind=dataset.kind,
        headers=list(dataset.headers),
        rows=[list(row) for row in dataset.rows],
        source_sheet=dataset.source_sheet,
        source_address=dataset.source_address,
        note=f"{dataset.note} منبع: {source_name}.",
        truncated=dataset.truncated,
        excel_sheet=dataset.excel_sheet,
    )


def _report_evidence(package: Any) -> list[ReportEvidence]:
    records: list[ReportEvidence] = []
    seen: set[str] = set()
    for claim in list(getattr(package, "claims", []) or []):
        evidence_id = str(getattr(claim, "claim_id", "") or "")
        if not evidence_id or evidence_id in seen:
            continue
        seen.add(evidence_id)
        values = {
            **dict(getattr(claim, "raw_values", {}) or {}),
            **dict(getattr(claim, "calculated_values", {}) or {}),
        }
        records.append(
            ReportEvidence(
                evidence_id=evidence_id,
                claim_type=str(getattr(claim, "claim_type", "") or "unknown"),
                statement=str(getattr(claim, "claim_text", "") or ""),
                source=str(getattr(claim, "source_file", "") or ""),
                source_address="!".join(
                    item
                    for item in (
                        str(getattr(claim, "sheet", "") or ""),
                        str(getattr(claim, "location", "") or ""),
                    )
                    if item
                ),
                value="؛ ".join(f"{key}={_text(value)}" for key, value in values.items()),
                method=str(getattr(claim, "method", "") or ""),
                validation=str(getattr(claim, "python_validation", "") or ""),
                confidence=float(getattr(claim, "confidence", 1.0) or 1.0),
                limitations=tuple(str(item) for item in getattr(claim, "limitations", []) or []),
            )
        )
    return records


def _gate_summary(gate: Any) -> dict[str, int]:
    if gate is None:
        return {}
    counts: dict[str, int] = {}
    for stage in getattr(gate, "stages", []) or []:
        status = _status(getattr(stage, "status", "")).upper()
        counts[status] = counts.get(status, 0) + 1
    return counts


def build_folder_content(
    result: Any,
    *,
    title: str | None = None,
    request: str = "",
    generated_at: date | datetime | None = None,
) -> ReportContent:
    """Assemble validated content for a multi-source Word report."""

    stamp = generated_at or datetime.now()
    stamp_text = format_jalali(stamp)
    if isinstance(stamp, datetime):
        stamp_text = f"{stamp_text} {stamp.strftime('%H:%M')}"
    files = list(getattr(result, "files", []) or [])
    analyses = [item for item in files if getattr(item, "analysis", None) is not None]
    documents = [item for item in files if getattr(item, "document", None) is not None]
    sources = _report_sources(result, files)
    matching = getattr(result, "matching", None)
    duplicate = getattr(result, "duplicate_control", None)
    component_set = getattr(result, "component_set", None)
    indicators = getattr(result, "indicator_periods", None)
    accidents = getattr(result, "accident_semantics", None)
    gate = getattr(result, "quality_gate", None)
    validity = getattr(gate, "validity", None) if gate is not None else None
    non_analytical = validity is not None and not validity.usable_dataset

    if title:
        report_title = title
    elif non_analytical:
        report_title = "گزارش تشخیصی غیرتحلیلی چندمنبعی"
    else:
        report_title = "گزارش تحلیلی چندمنبعی"
    analyses_count = len(analyses)
    failed = [item for item in files if getattr(item, "status", "") not in {"تحلیل شد", "خوانده شد"}]
    all_blocks = [block for item in analyses for block in _blocks(item.analysis)]
    periods = sorted({period for item in analyses for period in getattr(item.analysis.integration, "periods", []) or []})
    if not periods and indicators is not None:
        periods = list(getattr(indicators, "periods", []) or [])
    matching_counts = matching.counts() if matching is not None and hasattr(matching, "counts") else {}
    duplicate_counts = duplicate.counts() if duplicate is not None and hasattr(duplicate, "counts") else {}
    component_counts = (
        component_set.counts()
        if component_set is not None and hasattr(component_set, "counts")
        else {}
    )
    unresolved_components = (
        list(component_set.non_additive_decisions)
        if component_set is not None
        else []
    )
    provenance = getattr(gate, "provenance", None) if gate is not None else None
    provenance_counts = provenance.counts() if provenance is not None and hasattr(provenance, "counts") else {}

    values: dict[str, Any] = {
        "report.title": (report_title, "عنوان گزارش", "report", ""),
        "report.generated_at": (stamp_text, "تاریخ گزارش", "report", ""),
        "report.source_file": (
            "، ".join(_name(item) for item in files) or "—",
            "فایل‌های منبع",
            "folder",
            "",
        ),
        "report.request": (request or getattr(result, "request", "") or "—", "درخواست کاربر", "request", ""),
        "files.total": (str(len(files)), "تعداد فایل منبع", "folder", ""),
        "files.analyzed": (str(analyses_count), "فایل‌های تحلیل‌شده", "folder", ""),
        "files.documents": (
            str(len(documents)),
            "اسناد پشتیبان/الگو (بدون جمع عددی)",
            "folder",
            "",
        ),
        "files.failed": (str(len(failed)), "فایل‌های ناموفق", "folder", ""),
        "blocks.detected": (str(len(all_blocks)), "بلوک‌های استخراج‌شده", "extraction", ""),
        "periods.count": (str(len(periods)), "دوره‌های شناسایی‌شده", "periods", "، ".join(periods)),
        "matching.matched": (str(matching_counts.get("matched", 0)), "تطبیق قطعی شاخص", "matching", ""),
        "matching.probable": (str(matching_counts.get("probable", 0)), "تطبیق احتمالی شاخص", "matching", ""),
        "matching.ambiguous": (str(matching_counts.get("ambiguous", 0)), "تطبیق مبهم شاخص", "matching", ""),
        "matching.rejected": (str(matching_counts.get("rejected", 0)), "تطبیق رد‌شده", "matching", ""),
        "duplicates.groups": (str(duplicate_counts.get("duplicate_groups", 0)), "گروه تکرار", "duplicate_control", ""),
        "duplicates.blocked": (str(duplicate_counts.get("blocked", 0)), "تصمیم تجمیع مسدود", "duplicate_control", ""),
        "components.non_additive": (
            str(component_counts.get("non_additive", 0) + component_counts.get("unresolved", 0)),
            "ستون غیرجمع‌پذیر",
            "component_set",
            "",
        ),
        "components.additive": (
            str(component_counts.get("additive", 0)),
            "ستون جمع‌پذیر",
            "component_set",
            "",
        ),
        "provenance.coverage": (
            f"{provenance.coverage() * 100:.1f}٪" if provenance is not None else "—",
            "پوشش ردیابی منبع",
            "provenance",
            "",
        ),
        "provenance.records": (
            str(provenance_counts.get("important", 0)),
            "رکوردهای مهم ردیابی",
            "provenance",
            "",
        ),
        "gate.status": (_status(getattr(gate, "status", None)), "وضعیت دروازه کیفیت", "quality_gate", ""),
        "ai.status": (_ai_status(result), "وضعیت تحلیل هوش مصنوعی", "ai", ""),
        "ai.mode": (_ai_mode(result), "حالت اجرای مدل", "ai", ""),
        "ai.model": (str((getattr(result, "ai", {}) or {}).get("model") or "—"), "مدل تحلیل", "ai", ""),
    }

    sections: list[ReportSection] = []
    identity_rows = [
        ReportRow("فایل‌های منبع", "، ".join(_name(item) for item in files) or "—"),
        ReportRow("فایل‌های تحلیل‌شده", _text(analyses_count)),
        ReportRow("اسناد پشتیبان/الگو (بدون جمع عددی)", _text(len(documents))),
        ReportRow("فایل‌های ناموفق", _text(len(failed))),
        ReportRow("دوره‌های شناسایی‌شده", "، ".join(periods) or "در دسترس نبود"),
        ReportRow("درخواست کاربر", request or getattr(result, "request", "") or "—"),
        ReportRow("وضعیت تحلیل هوش مصنوعی", _ai_status(result)),
        ReportRow("حالت اجرای مدل", _ai_mode(result)),
        ReportRow("تاریخ گزارش", stamp_text),
    ]
    sections.append(ReportSection("شناسنامه گزارش", identity_rows))

    tables: list[ReportTable] = [_source_table(sources)]
    ranking_table = _ranking_table(getattr(result, "ranking", None))
    if ranking_table is not None:
        tables.append(ranking_table)
    if unresolved_components:
        rows = []
        for decision in unresolved_components[:40]:
            rows.append(
                [
                    _text(getattr(decision, "source", "")),
                    _text(getattr(decision, "sheet", "")),
                    _text(getattr(decision, "block", "")),
                    _text(getattr(decision, "measure_header", "")),
                    _text(getattr(getattr(decision, "status", ""), "value", "")),
                    "، ".join(
                        _text(item.label)
                        for item in getattr(decision, "ambiguous_rows", []) or []
                    )
                    or "—",
                ]
            )
        tables.append(
            ReportTable(
                "مجموعه اجزای معتبر و تجمیع غیرمعتبر",
                ["فایل", "برگه", "بلوک", "ستون", "وضعیت", "والد احتمالی"],
                rows,
                caption=(
                    "این ستون‌ها رابطه والد/فرزند حل‌نشده دارند؛ جمع، میانگین یا سهم "
                    "آن‌ها به‌عنوان مقدار معتبر منتشر نشد."
                ),
                source_note=(
                    "همین تصمیم در آمار توصیفی، پرت‌ها، تطبیق آماری و مقایسه چندمنبعی "
                    "استفاده شده است؛ ردیف‌ها حذف نشدند."
                ),
            )
        )

    comparisons = list(getattr(indicators, "comparisons", []) or [])
    compared = [item for item in comparisons if item.status == STATUS_COMPARED]
    if comparisons:
        rows = []
        for item in comparisons[:60]:
            rows.append(
                [
                    _text(item.indicator),
                    "جمع ثبت‌شده" if getattr(item, "role", "data") == "total" else "داده",
                    _number(item.previous),
                    _number(item.current),
                    _number(item.difference),
                    _percent(item.percent),
                    _text(getattr(item, "status_label", "")),
                    f"{item.sheet}!{item.previous_address} ← {item.current_address}",
                ]
            )
        tables.append(
            ReportTable(
                "مقایسه شاخص‌ها بین دوره‌ها",
                ["شاخص", "نقش", "دوره قبل", "دوره جاری", "اختلاف", "درصد تغییر", "وضعیت", "منبع (سلول)"],
                rows,
                caption="جدول مقایسه شاخص‌های ردیفی در دو دوره گزارش‌دهی",
                source_note=(
                    "هر مقدار یک سلول مشخص است؛ شاخص‌ها با هم جمع نشده‌اند. ردیف جمع/کل فقط "
                    "به‌عنوان مقدار ثبت‌شده با دوره دیگر مقایسه می‌شود و به اجزا اضافه نمی‌شود؛ "
                    "ردیف‌های درصد و توضیح وارد مقایسه نشده‌اند."
                ),
                statistical_note=(
                    "درصد تغییر فقط وقتی محاسبه می‌شود که مقدار دوره قبل موجود و غیرصفر باشد."
                ),
            )
        )

    if matching is not None:
        rows = []
        for bucket in ("matches", "probable", "ambiguities"):
            for decision in list(getattr(matching, bucket, []) or [])[:20]:
                members = "؛ ".join(
                    _text(getattr(member, "display_label", ""))
                    for member in getattr(decision, "members", []) or []
                )
                rows.append(
                    [
                        _text(getattr(decision, "status_label", "")),
                        _text(getattr(decision, "kind_label", "")),
                        _text(getattr(decision, "normalized_label", "")),
                        members or "—",
                        "بله" if getattr(decision, "comparable", False) else "خیر",
                        _text(getattr(decision, "reason", "")),
                    ]
                )
        for rejection in list(getattr(matching, "rejections", []) or [])[:20]:
            rows.append(
                [
                    "رد‌شده",
                    "—",
                    _text(getattr(getattr(rejection, "left", None), "normalized_label", "")),
                    _text(getattr(getattr(rejection, "left", None), "display_label", "")),
                    "خیر",
                    _text(getattr(rejection, "reason", "")),
                ]
            )
        if rows and len(analyses) > 1:
            tables.append(
                ReportTable(
                    "تطبیق شاخص‌ها بین منابع",
                    ["وضعیت", "نوع", "برچسب نرمال‌شده", "اعضا", "قابل مقایسه", "دلیل"],
                    rows,
                    caption="جدول تصمیم تطبیق معنایی شاخص‌ها بین فایل‌ها",
                    source_note="این جدول فقط تصمیم تطبیق را ثبت می‌کند و هیچ مقداری را جمع نمی‌کند.",
                )
            )

    if duplicate is not None:
        decisions = list(getattr(duplicate, "decisions", []) or [])
        blocked_or_review = [
            item for item in decisions if _status(getattr(item, "status", "")).upper() != "مجاز"
        ]
        rows = [
            [
                _text(getattr(item, "kind", "")),
                _text(getattr(item, "status_label", "")),
                "، ".join(sorted(getattr(item, "headers", set()) or [])),
                "، ".join(sorted(getattr(item, "sources", set()) or [])),
                _text(getattr(item, "reason", "")),
            ]
            for item in blocked_or_review[:40]
        ]
        if rows:
            tables.append(
                ReportTable(
                    "کنترل تکرار و تجمیع",
                    ["نوع", "وضعیت", "ستون‌ها", "منابع", "دلیل"],
                    rows,
                    caption="جدول تصمیم‌های تجمیع بین منابع",
                    source_note="جمع بین فایل‌ها فقط با تصمیم «مجاز» گزارش می‌شود؛ هیچ مقدار حذف یا اصلاح نشد.",
                )
            )
        exclusions = list(getattr(duplicate, "exclusions", []) or [])
        if exclusions:
            rows = [
                [
                    _text(getattr(item, "kind", "")),
                    _text(getattr(item, "source", "")),
                    _text(getattr(item, "sheet", "")),
                    _text(getattr(item, "label", "")),
                    _text(getattr(item, "reason", "")),
                ]
                for item in exclusions[:40]
            ]
            tables.append(
                ReportTable(
                    "موارد خارج‌شده از تجمیع",
                    ["نوع", "منبع", "برگه", "برچسب", "دلیل"],
                    rows,
                    caption="جدول موارد خارج‌شده از تجمیع",
                    source_note="این موارد از جمع کنار گذاشته شده‌اند و در گزارش به‌عنوان داده حذف نشده‌اند.",
                )
            )

    reconciliation_rows: list[list[str]] = []
    quality_rows: list[list[str]] = []
    for item in analyses:
        analysis = item.analysis
        statistical = getattr(analysis, "statistical_reconciliation", None)
        for record in getattr(statistical, "reconciliations", []) or []:
            status = _status(getattr(record, "status", ""))
            if status.upper() == "PASS":
                continue
            reconciliation_rows.append(
                [
                    _name(item),
                    _text(getattr(record, "label", "") or getattr(record, "measure", "")),
                    _number(getattr(record, "expected", None)),
                    _number(getattr(record, "calculated", None)),
                    _number(getattr(record, "difference", None)),
                    status,
                ]
            )
        quality = getattr(analysis, "quality", None)
        for finding in getattr(quality, "findings", []) or []:
            status = _status(getattr(finding, "status", ""))
            if status.upper() == "PASS":
                continue
            quality_rows.append(
                [
                    _name(item),
                    _text(getattr(finding, "code", "") or getattr(finding, "title", "")),
                    status,
                    str(getattr(finding, "count", 0)),
                    _text(getattr(finding, "message", "")),
                ]
            )
    if reconciliation_rows:
        tables.append(
            ReportTable(
                "تطبیق آماری و صحت محاسبات",
                ["فایل", "شاخص", "مقدار انتظار", "مقدار محاسبه", "اختلاف", "وضعیت"],
                reconciliation_rows[:40],
                caption="جدول تطبیق‌های آماری غیرقبول",
                source_note="مقدار انتظار از ردیف جمع ثبت‌شده و مقدار محاسبه از جمع اجزای مستقل می‌آید.",
            )
        )
    if quality_rows:
        tables.append(
            ReportTable(
                "کیفیت داده",
                ["فایل", "بررسی", "وضعیت", "تعداد", "توضیح"],
                quality_rows[:40],
                caption="جدول یافته‌های کیفیت داده غیرقبول",
                source_note="هیچ مقدار مشکوکی اصلاح یا حذف نشده است؛ فقط ثبت شده است.",
            )
        )

    if accidents is not None and getattr(accidents, "tables", 0):
        metric_rows = [
            [
                item.label,
                item.kind_label,
                "" if getattr(item, "value", None) is None else format(item.value, "f"),
                getattr(item, "period", "") or "—",
                getattr(item, "scope", "") or "—",
                (
                    "بدون ابهام"
                    if getattr(item, "ambiguity", "none") == "none"
                    else "نیازمند تأیید (برچسب مبهم)"
                ),
                f"{item.sheet}!{item.address}",
            ]
            for item in list(getattr(accidents, "metrics", []) or [])[:40]
        ]
        tables.append(
            ReportTable(
                "تفکیک آمار تصادف و تلفات",
                ["برچسب منبع", "نوع شاخص", "مقدار", "دوره", "محدوده", "وضعیت ابهام", "منبع (سلول)"],
                metric_rows or [["—", "—", "—", "—", "—", "—", "—"]],
                caption="جدول تفکیک شاخص‌های تصادف و تلفات",
                source_note=(
                    "«تعداد تصادف فوتی/جرحی» با «تعداد افراد فوت‌شده/مجروح» یکسان نیست و "
                    "این دو با هم جمع نمی‌شوند."
                ),
            )
        )
        findings = [
            [
                _text(item.status),
                _text(item.code),
                _text(item.message),
            ]
            for item in list(getattr(accidents, "findings", []) or [])
        ]
        if findings:
            tables.append(
                ReportTable(
                    "یافته‌های معنایی تصادف",
                    ["وضعیت", "کد بررسی", "توضیح"],
                    findings[:40],
                    caption="جدول یافته‌های تفکیک تصادف و تلفات",
                )
            )

    if gate is not None:
        stage_rows = [
            [stage.stage.label_fa, _status(stage.status), _text(stage.summary)]
            for stage in getattr(gate, "stages", []) or []
        ]
        tables.append(
            ReportTable(
                "دروازه کیفیت",
                ["مرحله", "وضعیت", "خلاصه"],
                stage_rows,
                caption="جدول مراحل دروازه کیفیت",
                source_note=(
                    "مراحل قالب خروجی و سلامت سند نهایی پس از تولید فایل ارزیابی می‌شوند؛ "
                    "نتیجه نهایی در گزارش حسابرسی ماشین‌خوان ثبت است."
                ),
            )
        )
    if provenance is not None:
        counts = provenance_counts
        tables.append(
            ReportTable(
                "ردیابی منبع",
                ["موضوع", "مقدار"],
                [
                    ["رکوردهای مهم", str(counts.get("important", 0))],
                    ["رکوردهای دارای منبع", str(counts.get("with_sources", 0))],
                    ["رکوردهای کامل", str(counts.get("complete", 0))],
                    ["رکوردهای ناقص", str(counts.get("incomplete", 0))],
                    ["پوشش ردیابی", f"{provenance.coverage() * 100:.1f}٪"],
                ],
                caption="جدول پوشش ردیابی منبع",
                source_note="هر رقم محاسبه‌شده باید به سلول منبع یا محدوده مشخص متصل باشد.",
            )
        )

    charts = []
    datasets: list[ReportDataset] = []
    seen_charts: set[str] = set()
    for index, item in enumerate(analyses, start=1):
        part = ReportContent.from_analysis(item.analysis, generated_at=generated_at)
        for table in part.tables:
            if table.title in {
                "آمار توصیفی",
                "شاخص‌های محاسبه‌شده",
                "تحلیل دوره‌ای",
                "تحلیل روند",
            }:
                tables.append(_renamed_table(table, f"{item.name} — {table.title}"))
        for dataset in part.datasets:
            datasets.append(_dataset_for_file(dataset, item.name, index))
        for chart in part.charts:
            if chart.chart_id in seen_charts or chart.title in seen_charts:
                continue
            seen_charts.add(chart.chart_id)
            seen_charts.add(chart.title)
            charts.append(chart)
            if len(charts) >= 8:
                break
        if len(charts) >= 8:
            break
    evidence_records = _report_evidence(getattr(result, "evidence", None))

    sheet_map = {
        "مقایسه شاخص‌ها بین دوره‌ها": "تحلیل دوره",
        "تطبیق شاخص‌ها بین منابع": "مقایسه چندمنبعی",
        "مقایسه شاخص‌های مشترک بین منابع": "مقایسه چندمنبعی",
        "تعارض‌های بین منابع": "مقایسه چندمنبعی",
        "شکاف پوشش شاخص‌ها": "مقایسه چندمنبعی",
        "منابع، دامنه و دوره": "ثبت منابع",
        "کنترل تکرار و تجمیع": "اعتبارسنجی و هشدارها",
        "موارد خارج‌شده از تجمیع": "اعتبارسنجی و هشدارها",
        "تطبیق آماری و صحت محاسبات": "اعتبارسنجی و هشدارها",
        "کیفیت داده": "اعتبارسنجی و هشدارها",
        "تفکیک آمار تصادف و تلفات": "شاخص‌های آماری",
        "یافته‌های معنایی تصادف": "اعتبارسنجی و هشدارها",
        "دروازه کیفیت": "اعتبارسنجی و هشدارها",
        "ردیابی منبع": "ثبت شواهد",
        "تکرار و روابط تجمیع": "اعتبارسنجی و هشدارها",
        "پیشنهادهای مدیریتی": "خلاصه مدیریتی",
    }
    for table in tables:
        mapped = sheet_map.get(table.title)
        if mapped:
            table.excel_sheet = mapped

    warnings: list[str] = list(getattr(result, "warnings", []) or [])
    for source in (matching, duplicate, indicators, accidents):
        if source is matching and len(analyses) < 2:
            continue
        for warning in list(getattr(source, "warnings", []) or []) if source is not None else []:
            if warning not in warnings:
                warnings.append(str(warning))
    if non_analytical:
        note = (
            "مجموعه داده قابل تحلیلی وجود ندارد؛ این سند فقط تشخیصی است و "
            "گزارش آماری معتبر یا قابل انتشار نیست."
        )
        if note not in warnings:
            warnings.insert(0, note)
    if failed:
        warnings.append(
            "گزارش جزئی است: "
            + "، ".join(_name(item) for item in failed)
            + " تحلیل نشد و داده آن در هیچ جمع یا مقایسه‌ای وارد نشده است."
        )
    cross_comparisons = list(
        getattr(getattr(result, "multi_source", None), "comparisons", None) or []
    )
    if not comparisons and not cross_comparisons:
        warnings.append(
            "برای هیچ شاخص ردیفی دو دوره قابل مقایسه پیدا نشد؛ مقایسه دوره‌ها در این گزارش وجود ندارد."
        )
    if gate is not None:
        prior_stages = [
            stage
            for stage in getattr(gate, "stages", []) or []
            if getattr(getattr(stage, "stage", ""), "name", "")
            not in {"OUTPUT_FORMAT", "DOCUMENT_INTEGRITY"}
        ]
        if any(
            str(getattr(getattr(stage, "status", None), "value", "PASS")).upper() != "PASS"
            for stage in prior_stages
        ):
            warnings.append(
                "دروازه کیفیت پیش از تولید سند وضعیت قبول ندارد؛ این سند موفقیت کامل گزارش نمی‌شود."
            )

    multi = getattr(result, "multi_source", None)
    evidence = getattr(result, "evidence", None)
    reasoning = getattr(result, "reasoning", None)
    if multi is not None:
        roles = {
            _text(getattr(item, "source", "")): _text(getattr(item, "label_fa", ""))
            for item in (getattr(multi, "roles", []) or [])
        }
        rows = []
        for source in list(getattr(multi, "sources", []) or [])[:20]:
            source_name = _text(getattr(source, "name", ""))
            rows.append(
                [
                    source_name,
                    _text(getattr(source, "domain_label", "")),
                    _text(len(getattr(source, "metrics", []) or [])),
                    "، ".join(list(getattr(source, "periods", []) or [])[:5]) or "—",
                    roles.get(source_name, "—"),
                ]
            )
        sections.append(
            ReportSection(
                "شناسنامه منابع چندگانه",
                [
                    ReportRow("وضعیت", _text(getattr(multi, "status", ""))),
                    ReportRow("تعداد منبع", _text(len(getattr(multi, "sources", []) or []))),
                    ReportRow("تعارض منابع", _text(len(getattr(multi, "conflicts", []) or []))),
                    ReportRow("شکاف پوشش", _text(len(getattr(multi, "coverage_gaps", []) or []))),
                ],
            )
        )
        if rows:
            tables.append(
                ReportTable(
                    "منابع، دامنه و دوره",
                    ["منبع", "دامنه موضوعی", "تعداد شاخص", "دوره‌ها", "نقش"],
                    rows,
                    caption="نقش هر منبع از شواهد محتوایی تعیین شده است؛ فایل الگو منبع آمار نیست.",
                )
            )
        if getattr(multi, "conflicts", None):
            tables.append(
                ReportTable(
                    "تعارض‌های بین منابع",
                    ["نوع", "منابع", "توضیح", "آدرس سلول"],
                    [
                        [
                            CONFLICT_KIND_FA.get(
                                str(getattr(item, "kind", "")),
                                _text(getattr(item, "kind", "")),
                            ),
                            "، ".join(getattr(item, "sources", []) or []),
                            _text(getattr(item, "detail", "")),
                            "، ".join(getattr(item, "addresses", []) or []) or "—",
                        ]
                        for item in list(getattr(multi, "conflicts", []))[:30]
                    ],
                    caption="هیچ مقدار متناقض حذف یا اصلاح نشد.",
                )
            )
        if getattr(multi, "coverage_gaps", None):
            tables.append(
                ReportTable(
                    "شکاف پوشش شاخص‌ها",
                    ["منبع فاقد شاخص", "شاخص غایب", "منابع دارای شاخص"],
                    [
                        [
                            _text(getattr(item, "source", "")),
                            _text(getattr(item, "indicator", "")),
                            "، ".join(getattr(item, "other_sources", []) or []) or "—",
                        ]
                        for item in list(getattr(multi, "coverage_gaps", []))[:30]
                    ],
                    caption="شاخص غایب صفر فرض نشد و در محدودیت نتیجه‌گیری ثبت شد.",
                )
            )
        shared = [
            item
            for item in list(getattr(multi, "comparisons", []) or [])
            if getattr(item, "kind", "") == "shared_indicator"
        ]
        if shared:
            tables.append(
                ReportTable(
                    "مقایسه شاخص‌های مشترک بین منابع",
                    [
                        "شاخص",
                        "دوره",
                        "منبع اول",
                        "مقدار اول",
                        "منبع دوم",
                        "مقدار دوم",
                        "اختلاف",
                        "وضعیت",
                        "سلول اول",
                        "سلول دوم",
                        "دلیل",
                    ],
                    [
                        [
                            _text(getattr(item, "indicator", "")),
                            _text(getattr(item, "period_a", "")),
                            _text(getattr(item, "source_a", "")),
                            _number(getattr(item, "value_a", None)),
                            _text(getattr(item, "source_b", "")),
                            _number(getattr(item, "value_b", None)),
                            _number(getattr(item, "difference", None)),
                            _text(getattr(item, "status", "")),
                            _cell(item, "a"),
                            _cell(item, "b"),
                            "؛ ".join(getattr(item, "reasons", []) or [])
                            or _text(getattr(item, "note", "")),
                        ]
                        for item in shared[:40]
                    ],
                    caption="همین شاخص و همین دوره در دو منبع جداگانه مقایسه شد؛ هیچ جمع بین منبعی ساخته نشد.",
                    source_note="آدرس سلول هر دو سوی مقایسه در جدول ثبت شده است.",
                )
            )
        temporal = [
            item
            for item in list(getattr(multi, "comparisons", []) or [])
            if getattr(item, "kind", "") in {"consecutive_period", "temporal_comparison"}
        ]
        if temporal:
            tables.append(
                ReportTable(
                    "مقایسه زمانی بین منابع",
                    [
                        "شاخص",
                        "دوره الف",
                        "منبع الف",
                        "مقدار الف",
                        "دوره ب",
                        "منبع ب",
                        "مقدار ب",
                        "اختلاف",
                        "درصد تغییر",
                        "رابطه دوره",
                        "وضعیت",
                        "دلیل مقایسه",
                        "سلول الف",
                        "سلول ب",
                    ],
                    [
                        [
                            _text(getattr(item, "indicator", "")),
                            _text(getattr(item, "period_a", "")),
                            _text(getattr(item, "source_a", "")),
                            _number(getattr(item, "value_a", None)),
                            _text(getattr(item, "period_b", "")),
                            _text(getattr(item, "source_b", "")),
                            _number(getattr(item, "value_b", None)),
                            _number(getattr(item, "difference", None)),
                            _percent(getattr(item, "percent", None)),
                            TEMPORAL_FA.get(
                                str(getattr(item, "period_relation", "")),
                                _text(getattr(item, "period_relation", "")),
                            ),
                            _text(getattr(item, "status", "")),
                            "؛ ".join(getattr(item, "reasons", []) or [])
                            or _text(getattr(item, "note", "")),
                            _cell(item, "a"),
                            _cell(item, "b"),
                        ]
                        for item in temporal[:40]
                    ],
                    caption=(
                        "دو دوره گزارش‌دهی متفاوت از دو فایل مستقل مقایسه شد؛ "
                        "هر مقدار از سلول خودش خوانده شده و هیچ جمع بین‌فایلی ساخته نشد."
                    ),
                    source_note=(
                        "مقایسه فقط وقتی انجام شد که تقویم، سطح دوره، واحد و محدوده "
                        "دو منبع یکسان و دوره‌ها ناهم‌پوشان باشند."
                    ),
                )
            )
        if getattr(multi, "duplicates", None):
            tables.append(
                ReportTable(
                    "تکرار و روابط تجمیع",
                    ["نوع", "منابع", "توضیح", "تجمیع مجاز"],
                    [
                        [
                            _text(getattr(item, "kind", "")),
                            "، ".join(getattr(item, "sources", []) or []) or "—",
                            _text(getattr(item, "detail", "")),
                            "بله" if getattr(item, "safe_to_aggregate", False) else "خیر",
                        ]
                        for item in list(getattr(multi, "duplicates", []))[:30]
                    ],
                    caption="تکرار، جمع کل و زیرمجموعه بدون حذف داده ثبت می‌شوند؛ هیچ ردیفی با تصمیم مدل حذف نشد.",
                )
            )
    if reasoning is not None:
        sections.append(
            ReportSection(
                "تفکیک واقعیت و استنباط",
                [
                    ReportRow("واقعیت مشاهده‌شده", _text(len(getattr(reasoning, "observed_facts", []) or []))),
                    ReportRow("واقعیت محاسبه‌شده", _text(len(getattr(reasoning, "calculated_facts", []) or []))),
                    ReportRow(
                        "تفسیر پشتیبانی‌شده",
                        _text(len(getattr(reasoning, "supported_interpretations", []) or [])),
                    ),
                    ReportRow("فرضیه قابل بررسی", _text(len(getattr(reasoning, "hypotheses", []) or []))),
                    ReportRow("نامشخص", _text(len(getattr(reasoning, "unknowns", []) or []))),
                    ReportRow("پیشنهاد مدیریتی", _text(len(getattr(reasoning, "recommendations", []) or []))),
                ],
            )
        )
        rec_rows = []
        for item in list(getattr(reasoning, "recommendations", []) or [])[:30]:
            rec_rows.append(
                [
                    _text(getattr(item, "recommendation_id", "")),
                    _text(getattr(item, "problem", "")),
                    _text(getattr(item, "evidence", "")),
                    _text(getattr(item, "analysis", "")),
                    _text(getattr(item, "action", "")),
                    _text(getattr(item, "responsible_unit", "")),
                    _text(getattr(item, "success_metric", "")),
                    "دارد" if getattr(item, "backed_by_data", False) else "نیازمند داده",
                ]
            )
        if rec_rows:
            tables.append(
                ReportTable(
                    "پیشنهادهای مدیریتی",
                    ["شناسه", "مسئله", "شواهد", "نتیجه تحلیل", "اقدام", "واحد مسئول", "شاخص سنجش", "پشتوانه"],
                    rec_rows,
                    caption="پیشنهاد بدون پشتوانه آماری به‌عنوان نتیجه قطعی ارائه نمی‌شود.",
                    source_note="هر پیشنهاد به شناسه‌های شواهد در بسته شواهد متصل است.",
                )
            )
        if getattr(reasoning, "limitations", None):
            sections.append(
                ReportSection(
                    "محدودیت‌های نتیجه‌گیری",
                    [ReportRow("محدودیت", item) for item in list(reasoning.limitations)[:20]],
                )
            )
        if getattr(reasoning, "causal_request", False):
            sections.append(
                ReportSection(
                    "پاسخ به درخواست علّی",
                    [ReportRow("وضعیت", reasoning.causal_answer or "شواهد علّی کافی نیست.")],
                )
            )
    if evidence is not None:
        sections.append(
            ReportSection(
                "بسته شواهد",
                [
                    ReportRow("وضعیت اعتبار شواهد", _text(getattr(evidence, "status", ""))),
                    ReportRow("تعداد ادعا", _text(len(getattr(evidence, "claims", []) or []))),
                    ReportRow("تعداد منبع سلولی", _text(len(getattr(evidence, "sources", []) or []))),
                ],
            )
        )

    executive_summary = [
        f"{len(files)} فایل منبع شناسایی شد و {analyses_count} فایل تحلیل شد.",
        f"{len(all_blocks)} بلوک داده استخراج شد و {len(periods)} دوره شناسایی شد.",
        f"{len(compared)} شاخص در دو دوره با مقدار هر دو دوره مقایسه شد.",
        f"{matching_counts.get('ambiguous', 0)} تطبیق مبهم و {duplicate_counts.get('blocked', 0)} تصمیم تجمیع مسدود ثبت شد.",
        f"وضعیت تحلیل هوش مصنوعی: {_ai_status(result)}؛ حالت اجرای مدل: {_ai_mode(result)}.",
    ]
    if not periods:
        executive_summary.append("دوره گزارش‌دهی به‌طور کامل شناسایی نشد؛ نتیجه مقایسه دوره‌ای معتبر نیست.")

    conclusions: list[str] = []
    decreases = [item for item in compared if item.difference is not None and item.difference < 0]
    increases = [item for item in compared if item.difference is not None and item.difference > 0]
    if decreases:
        item = min(decreases, key=lambda entry: entry.percent if entry.percent is not None else Decimal("0"))
        conclusions.append(
            f"بیشترین کاهش مربوط به «{item.indicator}» با {_percent(item.percent)} است."
        )
    if increases:
        item = max(increases, key=lambda entry: entry.percent if entry.percent is not None else Decimal("0"))
        conclusions.append(
            f"بیشترین افزایش مربوط به «{item.indicator}» با {_percent(item.percent)} است."
        )
    if accidents is not None and getattr(accidents, "missing", None):
        conclusions.append(
            "شاخص‌های تصادف که در منابع نبودند به‌صراحت به‌عنوان محدودیت اعلام شده‌اند و حدس زده نشدند."
        )
    if not conclusions:
        conclusions.append(
            "در این گزارش هیچ مقایسه دوره‌ای با دو مقدار معتبر پیدا نشد؛ "
            "بنابراین نتیجه‌گیری روندی ارائه نمی‌شود و تصمیم مدیریتی باید به جدول شواهد و محدودیت‌های ثبت‌شده تکیه کند."
        )

    recommendations = [
        "پیش از استفاده اداری، هر رقم کلیدی را با سلول منبع درج‌شده در جدول مقایسه مطابقت دهید.",
        "تفکیک «تعداد تصادف» از «تعداد افراد فوتی و مجروح» در همه گزارش‌های بعدی حفظ شود.",
        "برای شاخص‌هایی که تطبیق مبهم دارند، تعریف واحدی از شاخص در دو منبع تأیید شود.",
        "جمع بین فایل‌ها فقط پس از تصمیم «مجاز» کنترل تکرار گزارش شود.",
    ]

    source_notes = [
        "هر جدول، نشانی برگه و سلول مقدار خود را دارد؛ فایل مرجع Word فقط قالب است و داده آن وارد گزارش نشد.",
        "فایل‌های منبع در این اجرا تغییر نکردند.",
    ]
    statistical_notes = [
        "همه محاسبات با Decimal در Python انجام شده است و درصد تغییر فقط با مبنای غیرصفر محاسبه می‌شود.",
        "مقدار ناموجود «در دسترس نبود» است و هرگز صفر فرض نشده است.",
        "شاخص‌های ردیفی با هم جمع نشده‌اند؛ فقط هر شاخص در دو دوره مقایسه شده است.",
    ]

    findings: list[ReportFinding] = []
    comparison_table = next(
        (table for table in tables if table.title == "مقایسه شاخص‌ها بین دوره‌ها"), None
    )
    comparison_evidence = (comparison_table.evidence_id,) if comparison_table is not None else ()
    if compared:
        highest = max(
            compared,
            key=lambda item: abs(item.difference) if item.difference is not None else Decimal(0),
        )
        findings.append(
            ReportFinding(
                "F-001",
                (
                    f"بیشترین تغییر مطلق مربوط به «{highest.indicator}» است: "
                    f"از {_number(highest.previous)} در دوره قبل به "
                    f"{_number(highest.current)} در دوره جاری "
                    f"(اختلاف {_number(highest.difference)}، درصد {_percent(highest.percent)})."
                ),
                comparison_evidence,
                "comparison",
            )
        )
    if failed:
        findings.append(
            ReportFinding(
                "F-002",
                f"{len(failed)} فایل تحلیل نشد و داده آن در هیچ مقایسه‌ای وارد نشد.",
                (),
                "coverage",
            )
        )
    if not findings:
        findings.append(
            ReportFinding(
                "F-001",
                (
                    f"{len(all_blocks)} بلوک داده از {analyses_count} فایل تحلیل‌شده استخراج شد "
                    f"و {len(periods)} دوره گزارش‌دهی شناسایی شد؛ "
                    "برای شاخص‌های بدون دوره مشترک، مقایسه‌ای ساخته نشد."
                ),
                (),
                "coverage",
            )
        )

    purpose = [
        "هدف این گزارش، ارائه تحلیل مستند و قابل ارائه از مجموعه منابع اداری و تبدیل آن به جمع‌بندی مدیریتی است.",
        "همه اعداد با محاسبات قطعی Python تولید شده‌اند؛ سند الگو یا متن تاریخی منبع داده نیست.",
    ]
    if request:
        purpose.append(f"درخواست کاربر: {request}")

    scope = [
        f"دامنه تحلیل: {len(files)} فایل منبع که {analyses_count} فایل آن داده قابل تحلیل داشت.",
        f"دوره‌های شناسایی‌شده: {'، '.join(periods) if periods else 'در دسترس نبود'}.",
        "مقایسه‌ها فقط بین مقادیر دارای دوره و منبع مشخص انجام شده‌اند؛ شاخص غایب صفر فرض نشده است.",
        "فایل‌های منبع تغییر نمی‌کنند و خروجی در مسیر جداگانه ساخته می‌شود.",
    ]

    limitations: list[str] = list(warnings)
    if reasoning is not None:
        limitations.extend(str(item) for item in getattr(reasoning, "limitations", []) or [])
    limitations.extend(
        [
            "مقدار «در دسترس نبود» به معنای نبود داده معتبر است و هرگز صفر تلقی نمی‌شود.",
            "همبستگی یا همراهی مشاهده‌شده به‌تنهایی رابطه علّی را اثبات نمی‌کند.",
            "سند Word قدیمی فقط الگوی ساختاری و ادبی است؛ آمار و مناسبت‌های تاریخی آن وارد گزارش نشد.",
        ]
    )
    limitations = list(dict.fromkeys(item for item in limitations if str(item).strip()))

    references: list[str] = []
    for source in sources:
        location = f" ({source.path})" if source.path else ""
        references.append(
            f"{source.name}{location} — نقش: {source.role_label or source.role}"
            + (f" — دوره: {source.period}" if source.period else "")
        )
    references.append("هیچ عددی از قالب Word یا سند تاریخی به‌عنوان منبع داده استفاده نشده است.")

    content_values = {}
    for key, (value, label, source, address) in values.items():
        content_values[key] = _report_value(key, label, value, source, address)

    has_accident = accidents is not None and bool(getattr(accidents, "tables", 0))
    return ReportContent(
        title=report_title,
        subtitle=(
            "این سند مجموعه داده قابل تحلیلی ندارد و گزارش آماری معتبر یا "
            "قابل انتشار نیست."
            if non_analytical
            else (
                "گزارش چندمنبعی تصادفات و تخلفات"
                if has_accident
                else "گزارش چندمنبعی"
            )
        ),
        sections=sections,
        values=content_values,
        warnings=warnings,
        source_kind="python_analysis",
        validated=True,
        generated_at=stamp_text,
        tables=tables,
        executive_summary=executive_summary,
        conclusions=conclusions,
        recommendations=recommendations,
        source_notes=source_notes,
        statistical_notes=statistical_notes,
        quality_gate=gate.to_dict() if gate is not None and hasattr(gate, "to_dict") else None,
        provenance_summary=(
            provenance.to_dict() if provenance is not None and hasattr(provenance, "to_dict") else None
        ),
        purpose=purpose,
        scope=scope,
        findings=findings,
        limitations=limitations,
        references=references,
        sources=sources,
        charts=charts,
        evidence=evidence_records,
        datasets=datasets,
    )


def _report_value(key: str, label: str, value: Any, source: str, address: str):
    from local_office_ai.reporting.specification import ReportValue

    text = _text(value)
    return ReportValue(
        key=key,
        label=label,
        value=text,
        available=text not in {"", "—"},
        source=source,
        source_address=address,
        validated=True,
    )
