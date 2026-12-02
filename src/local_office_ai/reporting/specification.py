"""Report specification and validated report content.

``ReportSpecification`` is the single decision record for delivery: format,
path, profile and optional DOCX template.  ``ReportContent`` is built from a
validated :class:`~local_office_ai.core.models.AnalysisResult`; a template is
never allowed to supply numerical content.
"""

from __future__ import annotations

import hashlib
import re
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Iterable

from local_office_ai.core.exceptions import ReportFormatError, ReportTemplateError
from local_office_ai.excel.comparison_answers import (
    format_number,
    format_percent,
    format_signed,
)
from local_office_ai.excel.normalization import (
    canonical_number,
    extract_numeric_claims,
    format_jalali,
    normalize_digits,
    parse_number,
)
from local_office_ai.reporting.charts import ReportChart, build_report_charts
from local_office_ai.reporting.formats import OutputFormat, ensure_extension_matches

SUPPORTED_PROFILES = {"clean", "audit", "analytical"}

_EXCEL_SHEET_BY_KEYWORD = (
    ("چندمنبع", "مقایسه چندمنبعی"),
    ("منبع", "ثبت منابع"),
    ("شواهد", "ثبت شواهد"),
    ("ردیابی", "ثبت شواهد"),
    ("روند", "تحلیل روند"),
    ("دوره", "تحلیل دوره"),
    ("کیفیت", "اعتبارسنجی و هشدارها"),
    ("تطبیق", "اعتبارسنجی و هشدارها"),
    ("هشدار", "اعتبارسنجی و هشدارها"),
    ("پاسخ", "خلاصه مدیریتی"),
    ("شناسنامه", "خلاصه مدیریتی"),
)


def excel_sheet_for_title(title: str) -> str:
    for keyword, sheet in _EXCEL_SHEET_BY_KEYWORD:
        if keyword in (title or ""):
            return sheet
    return "شاخص‌های آماری"


def _decimal_text(value: Any) -> str:
    if value is None:
        return "در دسترس نبود"
    if isinstance(value, (Decimal, int, float)) and not isinstance(value, bool):
        number = value if isinstance(value, Decimal) else Decimal(str(value))
        text = f"{number:,f}"
        if "." in text:
            text = text.rstrip("0").rstrip(".")
        return text or "0"
    return str(value)


def _safe_key(value: str) -> str:
    return "".join(char if char.isalnum() or char in "._-" else "_" for char in value).strip("_")


def _cell_address(sheet: Any, address: Any) -> str:
    sheet_text = str(sheet or "").strip()
    address_text = str(address or "").strip()
    if sheet_text and address_text:
        return f"{sheet_text}!{address_text}"
    return address_text


def _status_value(value: Any) -> str:
    return str(getattr(value, "value", value) or "").strip()


def _status_fa(value: Any) -> str:
    raw = _status_value(value)
    return {
        "PASS": "قبول",
        "WARNING": "هشدار",
        "FAIL": "رد",
        "pass": "قبول",
        "warning": "هشدار",
        "fail": "رد",
        "ALLOWED": "مجاز",
        "BLOCKED": "مسدود",
        "REVIEW": "نیازمند بررسی",
    }.get(raw, raw or "—")


_DATE_CLAIM = re.compile(r"(?<!\d)(\d{4})[/-](\d{1,2})(?:[/-](\d{1,4}))?(?!\d)")


def _canonical_numbers_in(text: str) -> set[str]:
    """Canonical forms of every numeric claim in a text.

    A numeric date is also kept as one claim, so ``1403/04`` cannot pass merely
    because ``1403`` and ``4`` are approved separately.
    """

    found: set[str] = set()
    for token in extract_numeric_claims(text or ""):
        parsed = parse_number(token, numeric_context=True)
        if isinstance(parsed.value, Decimal):
            try:
                found.add(canonical_number(parsed.value))
            except (InvalidOperation, ValueError):
                continue
    for match in _DATE_CLAIM.finditer(normalize_digits(text or "")):
        parts = [part for part in match.groups() if part]
        found.add("/".join(str(int(part)) for part in parts))
    return found


def _text_is_grounded(text: str, allowed: set[str]) -> bool:
    """A narrative is safe only when every number it quotes is approved."""

    if not text.strip():
        return False
    return _canonical_numbers_in(text) <= allowed


def _source_register(analysis: Any, source_file: str, periods: list[str], primary: Any) -> list[ReportSource]:
    multi = getattr(analysis, "multi_source", None)
    sources: list[ReportSource] = []
    if multi is not None and getattr(multi, "sources", None):
        roles = {getattr(item, "source", ""): item for item in getattr(multi, "roles", []) or []}
        for index, item in enumerate(getattr(multi, "sources", []) or [], start=1):
            role = roles.get(getattr(item, "name", ""))
            sources.append(
                ReportSource(
                    source_id=f"SRC-{index:02d}",
                    name=str(getattr(item, "name", "") or source_file),
                    path=str(getattr(item, "path", "") or ""),
                    file_type=str(getattr(item, "file_type", "xlsx") or "xlsx"),
                    role=str(getattr(role, "role", "unknown") or "unknown"),
                    role_label=str(getattr(role, "label_fa", "") or ""),
                    period="، ".join(list(getattr(item, "periods", []) or [])),
                    status=str(getattr(item, "status", "") or ""),
                    rows=int(getattr(item, "rows", 0) or 0),
                    metrics=tuple(list(getattr(item, "metrics", []) or [])[:8]),
                    notes=tuple(list(getattr(item, "notes", []) or [])[:4]),
                )
            )
    if not sources:
        generic = getattr(analysis, "generic", None)
        metrics = [
            str(getattr(column, "header", "") or "")
            for column in (list(getattr(generic, "columns", []) or []) if generic is not None else [])
            if getattr(column, "header", "")
        ]
        sources.append(
            ReportSource(
                source_id="SRC-01",
                name=source_file,
                path=str(getattr(getattr(analysis, "meta", None), "path", "") or ""),
                file_type="xlsx",
                role="primary",
                role_label="منبع اصلی",
                period="، ".join(periods),
                status="خوانده شد",
                rows=int(getattr(primary, "row_count", 0) or 0) if primary is not None else 0,
                metrics=tuple(metrics[:8]),
            )
        )
    return sources


def _raw_dataset(analysis: Any, *, max_rows: int = 800) -> ReportDataset | None:
    extraction = getattr(analysis, "extraction", None)
    if extraction is None or not getattr(extraction, "sheets", None):
        return None
    primary = getattr(analysis, "primary_table", None)
    block = None
    for sheet in getattr(extraction, "sheets", []) or []:
        for candidate in getattr(sheet, "blocks", []) or []:
            boundaries = getattr(candidate, "boundaries", {}) or {}
            if primary is not None and (
                getattr(candidate, "sheet", "") == getattr(primary, "sheet", "")
                and (
                    boundaries.get("address") == getattr(primary, "address", "")
                    or boundaries.get("block_address") == getattr(primary, "block_address", "")
                )
            ):
                block = candidate
                break
        if block is not None:
            break
    if block is None:
        for sheet in getattr(extraction, "sheets", []) or []:
            for candidate in getattr(sheet, "blocks", []) or []:
                if getattr(candidate, "columns", None):
                    block = candidate
                    break
            if block is not None:
                break
    if block is None or not getattr(block, "columns", None):
        return None
    boundaries = getattr(block, "boundaries", {}) or {}
    first_row = int(
        boundaries.get("first_data_row")
        or (min(getattr(block, "header_rows", [0]) or [0]) + 1)
    )
    last_row = int(
        boundaries.get("block_end_row")
        or boundaries.get("last_data_row")
        or first_row
    )
    headers = ["ردیف", "نشانی سطر"]
    headers.extend(str(getattr(column, "header", "") or getattr(column, "letter", "")) for column in block.columns)
    headers.append("فرمول")
    by_row: dict[int, dict[int, Any]] = {}
    for cell in getattr(block, "cells", []) or []:
        by_row.setdefault(int(getattr(cell, "row", 0) or 0), {})[
            int(getattr(cell, "column", 0) or 0)
        ] = cell
    rows: list[list[Any]] = []
    truncated = False
    first_col = boundaries.get("first_col", "")
    last_col = boundaries.get("last_col", "")
    for row_index in range(first_row, last_row + 1):
        row_cells = by_row.get(row_index, {})
        values: list[Any] = []
        formulas: list[str] = []
        for column in block.columns:
            cell = row_cells.get(int(getattr(column, "index", 0) or 0))
            values.append(getattr(cell, "value", "") if cell is not None else "")
            formula = getattr(cell, "formula", None) if cell is not None else None
            if formula:
                formulas.append(f"{getattr(cell, 'address', '')}={formula}")
        if not any(str(value).strip() for value in values):
            continue
        address = f"{getattr(block, 'sheet', '')}!{first_col}{row_index}:{last_col}{row_index}"
        rows.append([row_index, address, *values, "؛ ".join(formulas)])
        if len(rows) >= max_rows and row_index < last_row:
            truncated = True
            break
    note = "مقدار اصلی هر سلول حفظ شده است؛ فرمول‌ها در ستون آخر ثبت شده‌اند."
    if truncated:
        note += f" نمایش خام به {max_rows} ردیف محدود شده و ردیف‌های بیشتر در فایل منبع باقی مانده‌اند."
    return ReportDataset(
        dataset_id="DATASET-RAW",
        title="داده خام استخراج‌شده",
        kind="raw",
        headers=headers,
        rows=rows,
        source_sheet=str(getattr(block, "sheet", "") or ""),
        source_address=str(boundaries.get("block_address") or boundaries.get("address") or ""),
        note=note,
        truncated=truncated,
        excel_sheet="داده خام استخراج‌شده",
    )


def _normalized_dataset(analysis: Any, *, max_rows: int = 1200) -> ReportDataset | None:
    normalized = list(getattr(analysis, "normalized_rows", []) or [])
    if not normalized:
        return None
    headers: list[str] = []
    for row in normalized:
        if isinstance(row, dict):
            for key in row:
                if str(key) not in headers:
                    headers.append(str(key))
    if not headers:
        return None
    rows: list[list[Any]] = []
    for row in normalized[:max_rows]:
        if not isinstance(row, dict):
            continue
        rows.append([row.get(header, "") for header in headers])
    primary = getattr(analysis, "primary_table", None)
    return ReportDataset(
        dataset_id="DATASET-NORMALIZED",
        title="داده نرمال‌شده",
        kind="normalized",
        headers=headers,
        rows=rows,
        source_sheet=str(getattr(primary, "sheet", "") or ""),
        source_address=str(getattr(primary, "address", "") or ""),
        note="هر مقدار نرمال‌شده به مقدار خام همان سلول قابل ردیابی است.",
        truncated=len(normalized) > max_rows,
        excel_sheet="داده نرمال‌شده",
    )


def _evidence_register(analysis: Any, source_file: str, *, max_items: int = 120) -> list[ReportEvidence]:
    package = getattr(analysis, "evidence", None)
    records: list[ReportEvidence] = []
    if package is not None and getattr(package, "claims", None):
        for claim in list(getattr(package, "claims", []) or [])[:max_items]:
            records.append(
                ReportEvidence(
                    evidence_id=str(getattr(claim, "claim_id", "") or f"E-{len(records)+1:03d}"),
                    claim_type=str(getattr(claim, "claim_type", "") or "unknown"),
                    statement=str(getattr(claim, "claim_text", "") or ""),
                    source=str(getattr(claim, "source_file", "") or source_file),
                    source_address=_cell_address(
                        getattr(claim, "sheet", ""), getattr(claim, "location", "")
                    ),
                    value="، ".join(
                        f"{key}={value}"
                        for key, value in {
                            **dict(getattr(claim, "raw_values", {}) or {}),
                            **dict(getattr(claim, "calculated_values", {}) or {}),
                        }.items()
                    ),
                    method=str(getattr(claim, "method", "") or ""),
                    validation=str(getattr(claim, "python_validation", "") or ""),
                    confidence=float(getattr(claim, "confidence", 1.0) or 1.0),
                    limitations=tuple(getattr(claim, "limitations", []) or []),
                )
            )
        return records
    provenance = getattr(analysis, "provenance", None)
    if provenance is not None and getattr(provenance, "records", None):
        for index, record in enumerate(
            [item for item in getattr(provenance, "records", []) or [] if getattr(item, "important", True)][:max_items],
            start=1,
        ):
            records.append(
                ReportEvidence(
                    evidence_id=f"E-PROV-{index:03d}",
                    claim_type="calculated_fact" if getattr(record, "derived", False) else "observed_fact",
                    statement=str(getattr(record, "original_label", "") or getattr(record, "normalized_label", "") or getattr(record, "key", "")),
                    source=str(getattr(record, "filename", "") or source_file),
                    source_address=_cell_address(
                        getattr(record, "sheet", ""), getattr(record, "cell", "")
                    ),
                    value=str(getattr(record, "normalized_value", "") or ""),
                    method=str(getattr(record, "operation", "") or getattr(record, "formula", "") or ""),
                    validation=str(getattr(record, "validation_status", "") or ""),
                    confidence=1.0,
                    limitations=tuple(getattr(record, "notes", []) or []),
                )
            )
    return records


def _period_table(integration: Any) -> ReportTable | None:
    if integration is None or not getattr(integration, "is_usable", False):
        return None
    rows: list[list[str]] = []
    for metric in list(getattr(integration, "metrics", []) or []):
        for period in metric.periods():
            total = metric.total(period)
            if total is None:
                continue
            rows.append(
                [
                    str(getattr(metric, "metric", "") or ""),
                    period,
                    _decimal_text(total),
                    str(metric.observations(period)),
                    "، ".join(metric.months_used(period)) or "—",
                    "، ".join(metric.excluded_incomplete(period)) or "—",
                    "کامل" if not metric.excluded_incomplete(period) else "دارای ماه ناقص",
                ]
            )
    if not rows:
        return None
    return ReportTable(
        "تحلیل دوره‌ای",
        ["شاخص", "دوره", "جمع", "تعداد مشاهده", "ماه‌های استفاده‌شده", "ماه‌های ناقص", "وضعیت"],
        rows[:200],
        caption="جدول جمع شاخص‌ها به تفکیک دوره",
        source_note="جمع‌ها فقط از ماه‌های کامل ساخته شده‌اند؛ ماه ناقص حذف و نام آن ثبت شده است.",
        excel_sheet="تحلیل دوره",
    )


def _ranking_table(analysis: Any) -> ReportTable | None:
    """One row per ranked value, with its rank, unit and source address."""

    ranking = getattr(analysis, "ranking", None)
    results = [item for item in getattr(ranking, "results", []) or [] if item.ok]
    if not results:
        return None
    rows: list[list[str]] = []
    for result in results[:5]:
        for entry in result.entries[:25]:
            rows.append(
                [
                    str(entry.rank),
                    entry.label,
                    format_number(entry.value),
                    entry.period or result.period or "—",
                    entry.unit or result.unit or "—",
                    entry.source or "—",
                    result.dimension_label,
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


def _comparison_table(request_answers: Iterable[Any]) -> ReportTable | None:
    """One row per verified comparison, with both source addresses."""

    comparisons = [
        getattr(answer, "comparison", None) for answer in request_answers or []
    ]
    comparisons = [
        item
        for item in comparisons
        if item is not None and getattr(item, "available", False)
    ]
    if not comparisons:
        return None
    rows: list[list[str]] = []
    for item in comparisons:
        rows.append(
            [
                str(item.metric),
                str(item.base_period),
                format_number(item.base_value),
                str(item.compare_period),
                format_number(item.compare_value),
                format_signed(item.difference),
                format_percent(item.percent),
                str(item.direction),
                item.base_source or "—",
                item.compare_source or "—",
            ]
        )
    return ReportTable(
        "مقایسه دوره‌ای شاخص‌ها",
        [
            "شاخص",
            "دوره پایه",
            "مقدار پایه",
            "دوره مقایسه",
            "مقدار مقایسه",
            "اختلاف",
            "درصد تغییر",
            "جهت",
            "منبع پایه",
            "منبع مقایسه",
        ],
        rows,
        caption="جدول مقایسه شاخص‌ها در دو دوره با نشانی هر دو مقدار",
        source_note=(
            "هر مقدار یک سلول مشخص در فایل منبع است؛ اختلاف و درصد تغییر با Decimal "
            "محاسبه شده و هیچ شاخصی به شاخص دیگر اضافه نشده است."
        ),
        statistical_note=(
            "درصد تغییر فقط وقتی محاسبه می‌شود که مقدار دوره پایه موجود و غیرصفر باشد؛ "
            "در غیر این صورت «در دسترس نیست» ثبت می‌شود."
        ),
        table_id="TBL-COMPARISON",
        evidence_id="E-COMPARISON",
        excel_sheet="تحلیل دوره",
    )


def _trend_table(generic: Any) -> ReportTable | None:
    if generic is None:
        return None
    rows: list[list[str]] = []
    for trend in list(getattr(generic, "trends", []) or []):
        for point in list(getattr(trend, "points", []) or []):
            rows.append(
                [
                    str(getattr(trend, "measure_header", "") or ""),
                    str(getattr(point, "period_label", "") or getattr(point, "period", "")),
                    _decimal_text(getattr(point, "total", None)),
                    _decimal_text(getattr(point, "mean", None)),
                    str(getattr(point, "count", "") or ""),
                ]
            )
    if not rows:
        return None
    return ReportTable(
        "تحلیل روند",
        ["شاخص", "دوره", "جمع", "میانگین", "تعداد"],
        rows[:200],
        caption="جدول روند شاخص‌ها در دوره‌های زمانی",
        statistical_note="روند توصیفی است و رابطه علّی را اثبات نمی‌کند.",
        excel_sheet="تحلیل روند",
    )


def _multi_source_table(multi: Any) -> ReportTable | None:
    if multi is None:
        return None
    from local_office_ai.excel.period_alignment import TEMPORAL_FA

    def cell(item: Any, side: str) -> str:
        sheet = str(getattr(item, f"sheet_{side}", "") or "")
        address = str(getattr(item, f"address_{side}", "") or "")
        if sheet and address:
            return f"{sheet}!{address}"
        return address or "—"

    rows: list[list[str]] = []
    kind_labels = {
        "period_change": "مقایسه دوره‌ای",
        "shared_indicator": "شاخص مشترک",
        "consecutive_period": "دوره‌های متوالی بین فایل‌ها",
        "temporal_comparison": "مقایسه زمانی بین فایل‌ها",
    }
    for item in list(getattr(multi, "comparisons", []) or []):
        rows.append(
            [
                kind_labels.get(str(getattr(item, "kind", "") or ""), str(getattr(item, "kind", "") or "")),
                str(getattr(item, "indicator", "") or ""),
                str(getattr(item, "source_a", "") or ""),
                str(getattr(item, "period_a", "") or ""),
                _decimal_text(getattr(item, "value_a", None)),
                str(getattr(item, "source_b", "") or ""),
                str(getattr(item, "period_b", "") or ""),
                _decimal_text(getattr(item, "value_b", None)),
                _decimal_text(getattr(item, "difference", None)),
                _decimal_text(getattr(item, "percent", None)),
                _status_fa(getattr(item, "status", "")),
                TEMPORAL_FA.get(
                    str(getattr(item, "period_relation", "")),
                    str(getattr(item, "period_relation", "") or "—"),
                ),
                "بله" if getattr(item, "comparable", False) else "خیر",
                "؛ ".join(getattr(item, "reasons", []) or [])
                or str(getattr(item, "note", "") or "—"),
                cell(item, "a"),
                cell(item, "b"),
            ]
        )
    if not rows:
        return None
    return ReportTable(
        "مقایسه چندمنبعی",
        [
            "نوع",
            "شاخص",
            "منبع الف",
            "دوره الف",
            "مقدار الف",
            "منبع ب",
            "دوره ب",
            "مقدار ب",
            "اختلاف",
            "درصد",
            "وضعیت",
            "رابطه دوره",
            "قابل مقایسه",
            "دلیل مقایسه",
            "نشانی الف",
            "نشانی ب",
        ],
        rows[:200],
        caption="جدول مقایسه شاخص‌ها بین منابع",
        source_note="هیچ جمعی بین منابع انجام نشده است؛ هر مقدار به سلول منبع خود اشاره دارد.",
        excel_sheet="مقایسه چندمنبعی",
    )


def _component_set_table(analysis: Any) -> ReportTable | None:
    report = getattr(analysis, "component_set", None)
    if report is None:
        return None
    from local_office_ai.excel.component_set import COMPONENT_STATUS_FA

    rows: list[list[str]] = []
    for block in list(getattr(report, "blocks", []) or []):
        for decision in list(getattr(block, "decisions", []) or [])[:20]:
            rows.append(
                [
                    _cell_address(
                        getattr(decision, "sheet", ""), getattr(decision, "block", "")
                    )
                    or "—",
                    str(getattr(decision, "measure_header", "") or "—"),
                    COMPONENT_STATUS_FA.get(
                        getattr(decision, "status", ""),
                        str(getattr(decision, "status", "") or "—"),
                    ),
                    "، ".join(
                        str(getattr(item, "label", ""))
                        for item in getattr(decision, "excluded_rows", []) or []
                    )
                    or "—",
                    "، ".join(
                        str(getattr(item, "label", ""))
                        for item in getattr(decision, "ambiguous_rows", []) or []
                    )
                    or "—",
                ]
            )
    if not rows:
        return None
    return ReportTable(
        "مجموعه اجزای معتبر",
        ["بلوک", "ستون", "وضعیت", "والد تأییدشده", "والد احتمالی"],
        rows[:60],
        caption="یک تصمیم واحد برای همه محاسبات؛ ردیف والد تأییدشده از جمع کنار می‌رود.",
        source_note=(
            "اگر رابطه والد/فرزند حل‌نشده باشد، جمع/میانگین/سهم آن ستون منتشر نمی‌شود "
            "و ردیف‌ها دست‌نخورده باقی می‌مانند."
        ),
    )


def _duplicate_control_table(analysis: Any) -> ReportTable | None:
    report = getattr(analysis, "duplicate_control", None)
    if report is None:
        return None
    rows: list[list[str]] = []
    role_labels = {
        "primary": "داده اولیه",
        "summary": "خلاصه",
        "derived": "مشتق",
        "duplicate": "تکراری",
        "unknown": "نامشخص",
    }
    role_counts = report.role_counts() if hasattr(report, "role_counts") else {}
    for role, count in role_counts.items():
        rows.append(
            ["نقش برگه", role_labels.get(str(role), str(role)), str(count), "برگه‌های ثبت‌شده"]
        )
    for group in list(getattr(report, "duplicate_groups", []) or [])[:20]:
        labels = "، ".join(
            str(getattr(member, "label", "")) for member in getattr(group, "members", []) or []
        )
        rows.append(
            [
                "گروه محتوای تکراری",
                str(getattr(group, "group_id", "") or "—"),
                "تکراری" if getattr(group, "identical", False) else "شبیه",
                labels or str(getattr(group, "reason", "") or "—"),
            ]
        )
    for duplicate in list(getattr(report, "record_duplicates", []) or [])[:20]:
        rows.append(
            [
                "ردیف تکراری",
                str(getattr(duplicate, "label", "") or "—"),
                str(getattr(duplicate, "kind", "") or "—"),
                "، ".join(getattr(duplicate, "key_values", []) or []) or "—",
            ]
        )
    for decision in list(getattr(report, "decisions", []) or [])[:30]:
        rows.append(
            [
                "تصمیم تجمیع",
                str(getattr(decision, "metric", "") or "—"),
                str(getattr(decision, "status_label", getattr(decision, "status", "")) or "—"),
                "؛ ".join(getattr(decision, "reasons", []) or []) or "—",
            ]
        )
    for exclusion in list(getattr(report, "exclusions", []) or [])[:20]:
        rows.append(
            [
                "استثنای تجمیع",
                _cell_address(
                    getattr(exclusion, "sheet", ""), getattr(exclusion, "address", "")
                )
                or "—",
                str(getattr(exclusion, "kind", "") or "—"),
                str(getattr(exclusion, "reason", "") or "—"),
            ]
        )
    if not rows:
        return None
    return ReportTable(
        "کنترل تکرار و تجمیع",
        ["نوع", "مورد", "وضعیت/تعداد", "توضیح"],
        rows[:120],
        caption="جدول کنترل تکرار، برگه‌های مشتق و ایمنی تجمیع",
        source_note="هیچ ردیف یا برگه‌ای حذف نشده است؛ تصمیم‌های تجمیع فقط ثبت و گزارش شده‌اند.",
        statistical_note="جمع بین منابع فقط با تصمیم «مجاز» و شش بررسی کامل انجام می‌شود.",
        excel_sheet="اعتبارسنجی و هشدارها",
    )


def _accident_table(analysis: Any) -> ReportTable | None:
    report = getattr(analysis, "accident_semantics", None)
    if report is None or not getattr(report, "metrics", None):
        return None
    rows: list[list[str]] = []
    for metric in getattr(report, "metrics", []) or []:
        rows.append(
            [
                str(getattr(metric, "label", "") or ""),
                str(getattr(metric, "kind_label", "") or ""),
                _cell_address(getattr(metric, "sheet", ""), getattr(metric, "address", "")),
            ]
        )
    return ReportTable(
        "تفکیک شاخص‌های تصادف",
        ["شاخص", "نوع", "نشانی منبع"],
        rows[:120],
        caption="جدول تفکیک تصادف، تلفات و جراحات",
        statistical_note="تصادف فوتی، تعداد فوتی و تصادف جرحی کمیت‌های متفاوت‌اند و با هم جمع نشده‌اند.",
        excel_sheet="شاخص‌های آماری",
    )


@dataclass
class ReportSpecification:
    """What to generate, where, and with which presentation profile."""

    output_format: OutputFormat
    output_path: Path
    profile: str = "clean"
    template_path: Path | None = None
    preserve_template_figures: bool = False
    request: str = ""
    evidence: tuple[str, ...] = ()
    generated_at: date | datetime | None = None

    def __post_init__(self) -> None:
        if not isinstance(self.output_format, OutputFormat):
            self.output_format = OutputFormat.from_token(str(self.output_format)) or OutputFormat.XLSX
        self.output_path = Path(self.output_path).expanduser()
        if self.template_path is None or str(self.template_path).strip() == "":
            self.template_path = None
        else:
            self.template_path = Path(self.template_path).expanduser()
        if not self.output_path.suffix:
            self.output_path = self.output_path.with_suffix(self.output_format.extension)

    def validate(self) -> None:
        """Reject an unsupported format, a mismatched suffix or a bad template."""

        if not self.output_format.supports_generation:
            raise ReportFormatError(
                f"تولید {self.output_format.label_fa} در این مرحله پشتیبانی نمی‌شود. "
                "خروجی Excel یا گزارش Word (.docx) انتخاب کنید."
            )
        ensure_extension_matches(self.output_path, self.output_format)
        if self.profile not in SUPPORTED_PROFILES:
            raise ReportFormatError(
                f"نمایه گزارش «{self.profile}» پشتیبانی نمی‌شود؛ نمایه‌های مجاز: clean، audit، analytical."
            )
        if self.output_format is OutputFormat.DOCX:
            if self.template_path is not None:
                self._validate_template_file()
                if self.output_path.resolve() == self.template_path.resolve():
                    raise ReportFormatError(
                        "مسیر خروجی با مسیر قالب Word یکسان است؛ قالب باید دست‌نخورده بماند."
                    )
        elif self.template_path is not None:
            raise ReportFormatError(
                f"قالب Word فقط با خروجی {OutputFormat.DOCX.label_fa} قابل استفاده است، "
                f"نه با {self.output_format.label_fa}."
            )

    def _validate_template_file(self) -> None:
        path = self.template_path
        assert path is not None
        if not path.exists():
            raise ReportTemplateError(f"قالب Word پیدا نشد: {path}")
        if not path.is_file():
            raise ReportTemplateError(f"مسیر قالب Word یک فایل نیست: {path}")
        if path.suffix.lower() != ".docx":
            raise ReportTemplateError(
                f"قالب پشتیبانی نمی‌شود: {path.suffix or 'بدون پسوند'}؛ قالب باید .docx باشد."
            )
        if path.stat().st_size <= 0:
            raise ReportTemplateError(f"قالب Word خالی است: {path}")
        if not zipfile.is_zipfile(path):
            raise ReportTemplateError(f"قالب Word معتبر نیست (فایل ZIP نیست): {path}")
        try:
            with zipfile.ZipFile(path) as archive:
                names = set(archive.namelist())
        except (OSError, zipfile.BadZipFile) as exc:
            raise ReportTemplateError(f"قالب Word قابل خواندن نیست: {path}") from exc
        if "word/document.xml" not in names:
            raise ReportTemplateError(
                f"قالب Word معتبر نیست (word/document.xml ندارد): {path}"
            )

    def to_dict(self) -> dict[str, Any]:
        return {
            "output_format": self.output_format.value,
            "output_path": str(self.output_path),
            "profile": self.profile,
            "template_path": str(self.template_path) if self.template_path else None,
            "preserve_template_figures": self.preserve_template_figures,
            "request": self.request,
            "evidence": list(self.evidence),
            "generated_at": self.generated_at.isoformat() if self.generated_at else None,
        }


@dataclass(frozen=True)
class ReportValue:
    """One validated figure or text value with its provenance."""

    key: str
    label: str
    value: str
    unit: str = ""
    available: bool = True
    source: str = ""
    source_address: str = ""
    validated: bool = True

    def to_dict(self) -> dict[str, Any]:
        return {
            "key": self.key,
            "label": self.label,
            "value": self.value,
            "unit": self.unit,
            "available": self.available,
            "source": self.source,
            "source_address": self.source_address,
            "validated": self.validated,
        }


@dataclass(frozen=True)
class ReportRow:
    label: str
    value: str
    unit: str = ""
    source_address: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "label": self.label,
            "value": self.value,
            "unit": self.unit,
            "source_address": self.source_address,
        }


@dataclass(frozen=True)
class ReportSource:
    source_id: str
    name: str
    path: str = ""
    file_type: str = "xlsx"
    role: str = "primary"
    role_label: str = ""
    period: str = ""
    status: str = ""
    rows: int = 0
    metrics: tuple[str, ...] = ()
    notes: tuple[str, ...] = ()

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_id": self.source_id,
            "name": self.name,
            "path": self.path,
            "file_type": self.file_type,
            "role": self.role,
            "role_label": self.role_label,
            "period": self.period,
            "status": self.status,
            "rows": self.rows,
            "metrics": list(self.metrics),
            "notes": list(self.notes),
        }


@dataclass(frozen=True)
class ReportEvidence:
    evidence_id: str
    claim_type: str
    statement: str
    source: str = ""
    source_address: str = ""
    value: str = ""
    method: str = ""
    validation: str = ""
    confidence: float = 1.0
    limitations: tuple[str, ...] = ()

    def to_dict(self) -> dict[str, Any]:
        return {
            "evidence_id": self.evidence_id,
            "claim_type": self.claim_type,
            "statement": self.statement,
            "source": self.source,
            "source_address": self.source_address,
            "value": self.value,
            "method": self.method,
            "validation": self.validation,
            "confidence": round(self.confidence, 3),
            "limitations": list(self.limitations),
        }


@dataclass(frozen=True)
class ReportFinding:
    finding_id: str
    text: str
    evidence_ids: tuple[str, ...] = ()
    kind: str = "finding"

    def to_dict(self) -> dict[str, Any]:
        return {
            "finding_id": self.finding_id,
            "text": self.text,
            "evidence_ids": list(self.evidence_ids),
            "kind": self.kind,
        }


@dataclass(frozen=True)
class ReportOccasion:
    occasion_id: str
    title: str
    date_text: str
    source: str
    source_address: str = ""
    note: str = ""

    def validate(self) -> list[str]:
        errors: list[str] = []
        if not self.title.strip():
            errors.append("عنوان مناسبت خالی است.")
        if not self.source.strip():
            errors.append(f"مناسبت «{self.title}» منبع معتبر ندارد و درج نمی‌شود.")
        if not self.date_text.strip():
            errors.append(f"مناسبت «{self.title}» تاریخ ندارد.")
        return errors

    def to_dict(self) -> dict[str, Any]:
        return {
            "occasion_id": self.occasion_id,
            "title": self.title,
            "date_text": self.date_text,
            "source": self.source,
            "source_address": self.source_address,
            "note": self.note,
        }


@dataclass
class ReportDataset:
    dataset_id: str
    title: str
    kind: str
    headers: list[str]
    rows: list[list[Any]] = field(default_factory=list)
    source_sheet: str = ""
    source_address: str = ""
    note: str = ""
    truncated: bool = False
    excel_sheet: str = ""

    def to_dict(self, *, max_rows: int = 200) -> dict[str, Any]:
        return {
            "dataset_id": self.dataset_id,
            "title": self.title,
            "kind": self.kind,
            "headers": list(self.headers),
            "rows": [list(row) for row in self.rows[:max_rows]],
            "row_count": len(self.rows),
            "source_sheet": self.source_sheet,
            "source_address": self.source_address,
            "note": self.note,
            "truncated": self.truncated,
            "excel_sheet": self.excel_sheet,
        }


@dataclass
class ReportSection:
    title: str
    rows: list[ReportRow] = field(default_factory=list)
    level: int = 1

    def to_dict(self) -> dict[str, Any]:
        return {
            "title": self.title,
            "level": self.level,
            "rows": [row.to_dict() for row in self.rows],
        }


@dataclass
class ReportTable:
    """A table whose cells already contain validated, display-ready values."""

    title: str
    headers: list[str]
    rows: list[list[str]] = field(default_factory=list)
    caption: str = ""
    source_note: str = ""
    statistical_note: str = ""
    table_id: str = ""
    evidence_id: str = ""
    excel_sheet: str = ""
    source_sheet: str = ""
    source_range: str = ""

    def __post_init__(self) -> None:
        if not self.table_id:
            digest = hashlib.sha1(
                ("|".join([self.title, *self.headers])).encode("utf-8")
            ).hexdigest()[:8]
            self.table_id = f"TBL-{digest}"
        if not self.evidence_id:
            self.evidence_id = f"E-{self.table_id}"
        if not self.excel_sheet:
            self.excel_sheet = excel_sheet_for_title(self.title)

    def to_dict(self) -> dict[str, Any]:
        return {
            "table_id": self.table_id,
            "title": self.title,
            "headers": list(self.headers),
            "rows": [list(row) for row in self.rows],
            "caption": self.caption,
            "source_note": self.source_note,
            "statistical_note": self.statistical_note,
            "evidence_id": self.evidence_id,
            "excel_sheet": self.excel_sheet,
            "source_sheet": self.source_sheet,
            "source_range": self.source_range,
        }


@dataclass
class ReportContent:
    """Validated content for a report; never sourced from a template."""

    title: str
    subtitle: str = ""
    sections: list[ReportSection] = field(default_factory=list)
    values: dict[str, ReportValue] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    source_kind: str = "python_analysis"
    validated: bool = True
    generated_at: str = ""
    tables: list[ReportTable] = field(default_factory=list)
    executive_summary: list[str] = field(default_factory=list)
    conclusions: list[str] = field(default_factory=list)
    recommendations: list[str] = field(default_factory=list)
    source_notes: list[str] = field(default_factory=list)
    statistical_notes: list[str] = field(default_factory=list)
    quality_gate: dict[str, Any] | None = None
    provenance_summary: dict[str, Any] | None = None
    purpose: list[str] = field(default_factory=list)
    scope: list[str] = field(default_factory=list)
    findings: list[ReportFinding] = field(default_factory=list)
    limitations: list[str] = field(default_factory=list)
    references: list[str] = field(default_factory=list)
    sources: list[ReportSource] = field(default_factory=list)
    charts: list[ReportChart] = field(default_factory=list)
    evidence: list[ReportEvidence] = field(default_factory=list)
    datasets: list[ReportDataset] = field(default_factory=list)
    occasions: list[ReportOccasion] = field(default_factory=list)
    unverified_narrative: list[str] = field(default_factory=list)
    template_rewrite: dict[str, Any] | None = None

    @classmethod
    def from_analysis(
        cls,
        analysis: Any,
        *,
        title: str | None = None,
        subtitle: str = "",
        request: str = "",
        generated_at: date | datetime | None = None,
        occasions: Iterable[ReportOccasion] | None = None,
    ) -> "ReportContent":
        """Build content only from the analysed workbook, never from a template."""

        if analysis is None:
            raise ReportFormatError("برای ساخت محتوای گزارش، نتیجه تحلیل لازم است.")

        meta = getattr(analysis, "meta", None)
        source_file = Path(getattr(meta, "path", "") or "کارپوشه").name
        primary = getattr(analysis, "primary_table", None)
        integration = getattr(analysis, "integration", None)
        periods = list(getattr(integration, "periods", []) or []) if integration is not None else []
        months = list(getattr(integration, "months", []) or []) if integration is not None else []
        request_answers = list(getattr(analysis, "request_answers", []) or [])
        gate = getattr(analysis, "quality_gate", None)
        validity = getattr(gate, "validity", None) if gate is not None else None
        non_analytical = validity is not None and not validity.usable_dataset
        if title:
            report_title = title
        elif non_analytical:
            report_title = f"گزارش تشخیصی غیرتحلیلی {source_file}"
        else:
            report_title = f"گزارش تحلیل {source_file}"
        if non_analytical and not subtitle:
            subtitle = (
                "این سند مجموعه داده قابل تحلیلی ندارد و گزارش آماری معتبر یا "
                "قابل انتشار نیست."
            )
        stamp = format_jalali(generated_at or date.today())
        if isinstance(generated_at, datetime):
            stamp = f"{stamp} {generated_at.strftime('%H:%M')}"

        sources = _source_register(analysis, source_file, periods, primary)
        datasets = [
            item
            for item in (_raw_dataset(analysis), _normalized_dataset(analysis))
            if item is not None and item.rows
        ]
        evidence_register = _evidence_register(analysis, source_file)
        charts = build_report_charts(analysis)
        accepted_occasions: list[ReportOccasion] = []
        for item in occasions or []:
            errors = item.validate()
            if errors:
                # An unsourced occasion is omitted; it is never guessed.
                continue
            accepted_occasions.append(item)

        values: dict[str, ReportValue] = {}

        def add(
            key: str,
            label: str,
            value: Any,
            *,
            unit: str = "",
            source: str = "analysis",
            source_address: str = "",
            available: bool | None = None,
        ) -> None:
            text = _decimal_text(value)
            values[key] = ReportValue(
                key=key,
                label=label,
                value=text,
                unit=unit,
                available=(value is not None) if available is None else available,
                source=source,
                source_address=source_address,
                validated=True,
            )

        add("report.title", "عنوان گزارش", report_title, source="report")
        add("report.subtitle", "زیرعنوان گزارش", subtitle, source="report")
        add("report.generated_at", "تاریخ گزارش", stamp, source="report")
        add("report.source_file", "فایل منبع", source_file, source="workbook")
        add("report.request", "درخواست کاربر", request or "—", source="request")
        add("report.source_count", "تعداد منابع", len(sources), source="sources")
        add("report.chart_count", "تعداد نمودار", len(charts), source="charts")
        add("report.evidence_count", "تعداد شواهد", len(evidence_register), source="evidence")
        if primary is not None:
            add("data.sheet", "برگه جدول اصلی", primary.sheet, source="table")
            add("data.table_address", "نشانی جدول اصلی", primary.address, source="table")
            add("data.rows", "تعداد ردیف", getattr(primary, "row_count", None), source="table")
            add("data.columns", "تعداد ستون", getattr(primary, "column_count", None), source="table")
        add(
            "data.periods",
            "دوره‌های شناسایی‌شده",
            "، ".join(periods) if periods else "در دسترس نبود",
            source="periods",
            available=bool(periods),
        )
        add(
            "data.months",
            "ماه‌های شناسایی‌شده",
            "، ".join(months) if months else "در دسترس نبود",
            source="periods",
            available=bool(months),
        )

        for calculation in list(getattr(analysis, "calculations", []) or []):
            name = _safe_key(str(getattr(calculation, "name", "")))
            if not name:
                continue
            address = ""
            calculation_sources = list(getattr(calculation, "sources", []) or [])
            if calculation_sources:
                first = calculation_sources[0]
                address = _cell_address(
                    getattr(first, "sheet", ""),
                    getattr(first, "address", ""),
                )
            add(
                f"metric.{name}",
                str(getattr(calculation, "label", "") or name),
                getattr(calculation, "value", None),
                unit=str(getattr(calculation, "unit", "") or ""),
                source="calculation",
                source_address=address,
            )

        generic = getattr(analysis, "generic", None)
        for column in list(getattr(generic, "columns", []) or []) if generic is not None else []:
            if not getattr(column, "is_numeric", False):
                continue
            if getattr(column, "is_identifier", False) or getattr(column, "is_temporal_key", False):
                continue
            if not getattr(column, "additive", True):
                continue
            letter = _safe_key(str(getattr(column, "letter", "") or ""))
            if not letter:
                continue
            header = str(getattr(column, "header", "") or letter)
            for field_name, label in (
                ("total", "جمع"),
                ("mean", "میانگین"),
                ("median", "میانه"),
                ("minimum", "کمینه"),
                ("maximum", "بیشینه"),
            ):
                value = getattr(column, field_name, None)
                if value is None:
                    continue
                add(
                    f"stat.{letter}.{field_name}",
                    f"{header} - {label}",
                    value,
                    source="statistics",
                    source_address=_cell_address(
                        getattr(generic, "table_sheet", ""),
                        letter,
                    ),
                )

        for index, answer in enumerate(list(getattr(analysis, "request_answers", []) or []), start=1):
            add(f"answer.{index}.title", "عنوان پاسخ", getattr(answer, "title", ""), source="request_answer")
            answer_value = getattr(answer, "value", None)
            add(
                f"answer.{index}.value",
                "مقدار پاسخ",
                answer_value,
                source="request_answer",
                available=answer_value is not None and str(answer_value) != "",
            )
            add(f"answer.{index}.text", "متن پاسخ", getattr(answer, "text", ""), source="request_answer")

        warnings = list(getattr(analysis, "warnings", []) or [])
        if non_analytical:
            note = (
                "مجموعه داده قابل تحلیلی وجود ندارد؛ این سند فقط تشخیصی است و "
                "گزارش آماری معتبر یا قابل انتشار نیست."
            )
            if note not in warnings:
                warnings.insert(0, note)
        for index, warning in enumerate(warnings, start=1):
            add(f"warning.{index}", "هشدار", str(warning), source="warning")
        anomalies = list(getattr(analysis, "anomalies", []) or [])
        for index, anomaly in enumerate(anomalies, start=1):
            message = getattr(anomaly, "message", "")
            severity_raw = getattr(anomaly, "severity", "")
            severity = getattr(severity_raw, "value", severity_raw) or ""
            add(f"issue.{index}", f"مورد نیازمند بررسی ({severity})", message, source="anomaly")

        identity_rows = [
            ReportRow("فایل منبع", source_file),
            ReportRow("تاریخ گزارش", stamp),
            ReportRow("درخواست کاربر", request or "—"),
            ReportRow("تعداد منابع", _decimal_text(len(sources))),
            ReportRow("تعداد شواهد", _decimal_text(len(evidence_register))),
            ReportRow("تعداد نمودار", _decimal_text(len(charts))),
        ]
        sections: list[ReportSection] = [ReportSection("شناسنامه گزارش", identity_rows)]
        metric_rows = [
            ReportRow(item.label, item.value, item.unit, item.source_address)
            for key, item in values.items()
            if key.startswith("metric.")
        ]
        if metric_rows:
            sections.append(ReportSection("شاخص‌های محاسبه‌شده", metric_rows))
        stat_rows = [
            ReportRow(item.label, item.value, item.unit, item.source_address)
            for key, item in values.items()
            if key.startswith("stat.")
        ]
        if stat_rows:
            sections.append(ReportSection("آمار توصیفی", stat_rows))
        answer_rows = [
            ReportRow(item.label, item.value, "", "")
            for key, item in values.items()
            if key.startswith("answer.") and key.endswith(".text")
        ]
        if answer_rows:
            sections.append(ReportSection("پاسخ درخواست", answer_rows))
        if warnings:
            sections.append(ReportSection("هشدارها", [ReportRow("هشدار", str(item)) for item in warnings]))

        tables: list[ReportTable] = [
            ReportTable(
                "شناسنامه گزارش",
                ["شرح", "مقدار"],
                [[row.label, row.value] for row in identity_rows],
                caption="جدول شناسنامه گزارش",
                table_id="TBL-IDENTITY",
                evidence_id="E-IDENTITY",
                excel_sheet="خلاصه مدیریتی",
                source_sheet=getattr(primary, "sheet", "") or "",
                source_range=getattr(primary, "address", "") or "",
            ),
            ReportTable(
                "ثبت منابع",
                ["شناسه", "نام منبع", "نقش", "دوره", "وضعیت", "تعداد ردیف", "شاخص‌ها"],
                [
                    [
                        source.source_id,
                        source.name,
                        source.role_label or source.role,
                        source.period or "—",
                        source.status or "—",
                        str(source.rows),
                        "، ".join(source.metrics) or "—",
                    ]
                    for source in sources
                ],
                caption="جدول ثبت منابع گزارش",
                source_note="هر منبع با نقش و وضعیت خود ثبت شده است؛ منبع الگو (قالب Word) منبع داده نیست.",
                table_id="TBL-SOURCES",
                evidence_id="E-SOURCES",
                excel_sheet="ثبت منابع",
            ),
        ]
        if metric_rows:
            tables.append(
                ReportTable(
                    "شاخص‌های محاسبه‌شده",
                    ["شاخص", "مقدار", "واحد", "منبع"],
                    [
                        [row.label, row.value, row.unit or "—", row.source_address or "—"]
                        for row in metric_rows
                    ],
                    caption="جدول شاخص‌های محاسبه‌شده",
                    source_note="هر مقدار از محاسبه قطعی Python و نشانی منبع همان سطر گرفته شده است.",
                    source_sheet=getattr(primary, "sheet", "") or "",
                    source_range=getattr(primary, "address", "") or "",
                )
            )
        if stat_rows:
            tables.append(
                ReportTable(
                    "آمار توصیفی",
                    ["شاخص", "مقدار", "واحد", "منبع"],
                    [
                        [row.label, row.value, row.unit or "—", row.source_address or "—"]
                        for row in stat_rows
                    ],
                    caption="جدول آمار توصیفی",
                    statistical_note=(
                        "آمار توصیفی فقط روی ستون‌های عددی غیرشناسه و غیرتاریخی محاسبه شده است."
                    ),
                    source_sheet=getattr(primary, "sheet", "") or "",
                    source_range=getattr(primary, "address", "") or "",
                )
            )
        if request_answers:
            answer_table_rows: list[list[str]] = []
            for answer in request_answers:
                answer_table_rows.append(
                    [
                        str(getattr(answer, "title", "") or "—"),
                        _decimal_text(getattr(answer, "value", None)),
                        str(getattr(answer, "text", "") or "—"),
                    ]
                )
            tables.append(
                ReportTable(
                    "پاسخ درخواست",
                    ["عنوان", "مقدار", "متن پاسخ"],
                    answer_table_rows[:60],
                    caption="جدول پاسخ درخواست کاربر",
                    source_note="پاسخ‌ها از تحلیل داده و ماتریس دوره‌ها ساخته شده‌اند؛ مدل فقط متن را بیان می‌کند.",
                )
            )
        comparison_table = _comparison_table(request_answers)
        if comparison_table is not None:
            tables.append(comparison_table)
        for optional_table in (
            _ranking_table(analysis),
            _period_table(integration),
            _trend_table(getattr(analysis, "generic", None)),
            _multi_source_table(getattr(analysis, "multi_source", None)),
            _component_set_table(analysis),
            _duplicate_control_table(analysis),
            _accident_table(analysis),
        ):
            if optional_table is not None:
                tables.append(optional_table)
        if accepted_occasions:
            tables.append(
                ReportTable(
                    "مناسبت‌ها",
                    ["شناسه", "مناسبت", "تاریخ", "منبع", "نشانی منبع"],
                    [
                        [
                            item.occasion_id,
                            item.title,
                            item.date_text,
                            item.source,
                            item.source_address or "—",
                        ]
                        for item in accepted_occasions
                    ],
                    caption="جدول مناسبت‌های دارای منبع معتبر",
                    source_note="فقط مناسبت‌هایی درج شده‌اند که منبع معتبر دارند؛ مناسبت بدون منبع حذف می‌شود.",
                    table_id="TBL-OCCASIONS",
                    evidence_id="E-OCCASIONS",
                    excel_sheet="تحلیل دوره",
                )
            )

        quality = getattr(analysis, "quality", None)
        if quality is not None and getattr(quality, "findings", None):
            counts = quality.counts() if hasattr(quality, "counts") else {}
            quality_rows = [
                [status_label, str(counts.get(status_key, 0))]
                for status_key, status_label in (
                    ("PASS", "قبول"),
                    ("WARNING", "هشدار"),
                    ("FAIL", "رد"),
                )
            ]
            tables.append(
                ReportTable(
                    "کیفیت داده",
                    ["وضعیت", "تعداد بررسی"],
                    quality_rows,
                    caption=f"جدول خلاصه کیفیت داده (وضعیت کلی: {quality.status_label})",
                )
            )
            findings = [
                item
                for item in getattr(quality, "findings", [])
                if _status_value(getattr(item, "status", "")) != "PASS"
            ]
            if findings:
                tables.append(
                    ReportTable(
                        "یافته‌های کیفیت داده",
                        ["بررسی", "وضعیت", "تعداد", "توضیح", "محل"],
                        [
                            [
                                str(getattr(item, "title", "") or getattr(item, "code", "")),
                                _status_fa(getattr(item, "status", "")),
                                str(getattr(item, "count", 0)),
                                str(getattr(item, "message", "") or "—"),
                                _cell_address(
                                    getattr(item, "sheet", ""),
                                    getattr(item, "address", ""),
                                )
                                or "—",
                            ]
                            for item in findings[:40]
                        ],
                        caption="جدول یافته‌های کیفیت داده",
                        source_note="هیچ مقدار مشکوکی حذف یا اصلاح نشده است؛ فقط ثبت و گزارش شده است.",
                    )
                )

        statistical = getattr(analysis, "statistical_reconciliation", None)
        if statistical is not None:
            reconciliation_rows: list[list[str]] = []
            for item in getattr(statistical, "reconciliations", []) or []:
                if _status_value(getattr(item, "status", "")) == "PASS":
                    continue
                reconciliation_rows.append(
                    [
                        "تطبیق جمع",
                        str(getattr(item, "label", "") or getattr(item, "measure", "") or "—"),
                        (
                            f"انتظار {_decimal_text(getattr(item, 'expected', None))} / "
                            f"محاسبه {_decimal_text(getattr(item, 'calculated', None))} / "
                            f"اختلاف {_decimal_text(getattr(item, 'difference', None))}"
                        ),
                        _status_fa(getattr(item, "status", "")),
                        str(getattr(item, "explanation", "") or "—"),
                    ]
                )
            for item in getattr(statistical, "comparisons", []) or []:
                if _status_value(getattr(item, "status", "")) == "PASS":
                    continue
                change = getattr(item, "change", None)
                reconciliation_rows.append(
                    [
                        "مقایسه دوره",
                        str(getattr(item, "metric", "") or "—"),
                        (
                            f"{_decimal_text(getattr(change, 'previous', None))} به "
                            f"{_decimal_text(getattr(change, 'current', None))} / "
                            f"تغییر {_decimal_text(getattr(change, 'absolute', None))} / "
                            f"درصد {_decimal_text(getattr(change, 'percent', None))}"
                        ),
                        _status_fa(getattr(item, "status", "")),
                        str(getattr(item, "explanation", "") or "—"),
                    ]
                )
            for item in getattr(statistical, "averages", []) or []:
                if _status_value(getattr(item, "status", "")) == "PASS":
                    continue
                reconciliation_rows.append(
                    [
                        "میانگین",
                        str(getattr(item, "label", "") or "—"),
                        f"مقدار {_decimal_text(getattr(item, 'value', None))}",
                        _status_fa(getattr(item, "status", "")),
                        str(getattr(item, "explanation", "") or "—"),
                    ]
                )
            if reconciliation_rows:
                tables.append(
                    ReportTable(
                        "تطبیق آماری و صحت محاسبات",
                        ["نوع", "شاخص", "نتیجه", "وضعیت", "توضیح"],
                        reconciliation_rows[:60],
                        caption="جدول موارد تطبیق آماری نیازمند بررسی",
                        statistical_note=(
                            "هر نتیجه شامل مقدار انتظاری، مقدار محاسبه‌شده و اختلاف است؛ "
                            "مقدار غایب هرگز صفر تلقی نشده است."
                        ),
                    )
                )

        # ---------------------------------------------------------------- #
        # Narrative: Python facts first, then model text only when grounded.
        # ---------------------------------------------------------------- #
        allowed_numbers: set[str] = set()
        for item in values.values():
            allowed_numbers |= _canonical_numbers_in(item.value)
        for table in tables:
            for text in (
                table.title,
                table.caption,
                table.source_note,
                table.statistical_note,
                table.table_id,
                table.evidence_id,
                table.source_sheet,
                table.source_range,
            ):
                allowed_numbers |= _canonical_numbers_in(text)
            for row in table.rows:
                for cell in row:
                    allowed_numbers |= _canonical_numbers_in(cell)
        for chart in charts:
            for text in (
                chart.title,
                chart.caption,
                chart.source_note,
                chart.statistical_note,
                chart.source_sheet,
                chart.source_address,
                chart.unit,
            ):
                allowed_numbers |= _canonical_numbers_in(text)
            for category in chart.categories:
                allowed_numbers |= _canonical_numbers_in(category)
            for text in chart.value_texts():
                allowed_numbers |= _canonical_numbers_in(text)
        for source in sources:
            for text in (source.name, source.period, source.status, "، ".join(source.metrics)):
                allowed_numbers |= _canonical_numbers_in(text)
        for record in evidence_register:
            for text in (record.statement, record.value, record.source_address):
                allowed_numbers |= _canonical_numbers_in(text)

        ai_summary = ""
        ai_findings: list[str] = []
        ai_recommendations: list[str] = []
        ai_grounded = True
        ai_payload = getattr(analysis, "ai", None)
        if isinstance(ai_payload, dict):
            response = ai_payload.get("response")
            if isinstance(response, dict):
                # A model answer rejected by the trust/number checks is never
                # printed as the report's executive summary, even when it quotes
                # only approved numbers: it may deny a gap Python recorded.
                ai_grounded = bool(response.get("is_grounded", True))
                ai_summary = str(response.get("summary") or "").strip()
                ai_findings = [str(item) for item in response.get("findings") or [] if str(item).strip()]
                ai_recommendations = [
                    str(item) for item in response.get("recommendations") or [] if str(item).strip()
                ]

        executive_summary: list[str] = [
            f"این گزارش بر پایه تحلیل قطعی کارپوشه «{source_file}» تهیه شده است."
        ]
        if primary is not None:
            executive_summary.append(
                f"جدول اصلی در برگه «{primary.sheet}» با "
                f"{getattr(primary, 'row_count', 0)} ردیف و "
                f"{getattr(primary, 'column_count', 0)} ستون شناسایی شد."
            )
        if periods:
            executive_summary.append("دوره‌های شناسایی‌شده: " + "، ".join(periods) + ".")
        if months:
            executive_summary.append("ماه‌های شناسایی‌شده: " + "، ".join(months) + ".")
        executive_summary.append(
            f"{len(metric_rows)} شاخص محاسبه‌شده و {len(stat_rows)} آماره توصیفی "
            "از داده‌های معتبر استخراج شد."
        )
        if quality is not None:
            executive_summary.append(
                f"وضعیت کلی کیفیت داده «{getattr(quality, 'status_label', '—')}» است."
            )
        if statistical is not None:
            executive_summary.append(
                f"وضعیت تطبیق آماری «{getattr(statistical, 'status_label', '—')}» است."
            )
        dropped_model_text = False
        unverified_narrative: list[str] = []
        if ai_summary:
            if ai_grounded and _text_is_grounded(ai_summary, allowed_numbers):
                executive_summary.append(ai_summary)
            else:
                dropped_model_text = True
                unverified_narrative.append(ai_summary)
        for finding in ai_findings:
            if ai_grounded and _text_is_grounded(finding, allowed_numbers):
                executive_summary.append(finding)
            else:
                dropped_model_text = True
                unverified_narrative.append(finding)

        purpose = [
            "هدف این گزارش، ارائه تحلیل مستند از داده‌های اداری منبع و تبدیل آن به جمع‌بندی قابل ارائه است.",
            "همه اعداد با محاسبات قطعی Python تولید شده‌اند و مدل زبانی فقط در بیان و تفسیر یافته‌ها نقش دارد.",
        ]
        if request:
            purpose.append(f"درخواست کاربر: {request}")
        scope = [
            f"دامنه تحلیل: کارپوشه «{source_file}»"
            + (f" و {len(sources) - 1} منبع دیگر" if len(sources) > 1 else "")
            + ".",
            "دوره تحلیل فقط از شواهد داده استخراج شده است و در صورت نبود شاهد، دوره‌ای اختراع نمی‌شود.",
        ]
        if primary is not None:
            scope.append(
                f"جدول اصلی: برگه «{primary.sheet}» با "
                f"{getattr(primary, 'row_count', 0)} ردیف و {getattr(primary, 'column_count', 0)} ستون."
            )
        scope.append("فایل‌های منبع تغییر نمی‌کنند؛ خروجی گزارش در مسیر جداگانه ساخته می‌شود.")

        findings: list[ReportFinding] = []
        reasoning = getattr(analysis, "reasoning", None)
        if reasoning is not None:
            for index, statement in enumerate(list(getattr(reasoning, "statements", []) or [])[:40], start=1):
                text = str(getattr(statement, "text", "") or "").strip()
                if not text:
                    continue
                if not _text_is_grounded(text, allowed_numbers):
                    unverified_narrative.append(text)
                    continue
                findings.append(
                    ReportFinding(
                        finding_id=f"F-{index:03d}",
                        text=text,
                        evidence_ids=tuple(str(item) for item in getattr(statement, "claim_ids", []) or []),
                        kind=str(getattr(statement, "statement_type", "") or "finding"),
                    )
                )
        if not findings:
            for index, anomaly in enumerate(anomalies[:12], start=1):
                message = str(getattr(anomaly, "message", "") or "").strip()
                if message and _text_is_grounded(message, allowed_numbers):
                    findings.append(
                        ReportFinding(f"F-{index:03d}", message, (), "anomaly")
                    )

        limitations: list[str] = []
        if reasoning is not None:
            limitations.extend(str(item) for item in getattr(reasoning, "limitations", []) or [])
        multi = getattr(analysis, "multi_source", None)
        if multi is not None:
            limitations.extend(str(item) for item in getattr(multi, "warnings", []) or [])
        if quality is not None:
            limitations.extend(str(item) for item in getattr(quality, "warnings", []) or [])
        limitations.extend(
            [
                "مقدار «در دسترس نبود» به معنای نبود داده معتبر است و هرگز صفر تلقی نمی‌شود.",
                "همبستگی یا همراهی مشاهده‌شده به‌تنهایی رابطه علّی را اثبات نمی‌کند.",
                "اعداد قالب Word تاریخی‌اند و به‌عنوان داده گزارش پذیرفته نمی‌شوند.",
            ]
        )
        limitations = list(dict.fromkeys(item for item in limitations if item.strip()))

        references: list[str] = []
        for source in sources:
            location = f" ({source.path})" if source.path else ""
            references.append(f"{source.name}{location} — نقش: {source.role_label or source.role}")
        if primary is not None:
            references.append(
                "جدول اصلی: "
                + _cell_address(getattr(primary, "sheet", ""), getattr(primary, "address", ""))
            )
        references.append("هیچ عددی از قالب Word یا سند تاریخی به‌عنوان منبع داده استفاده نشده است.")

        def _table_evidence(title: str) -> str:
            table = next((item for item in tables if item.title == title), None)
            return f" (شواهد: {table.evidence_id})" if table is not None else ""

        conclusions: list[str] = []
        if quality is not None:
            quality_status = _status_value(getattr(quality, "status", ""))
            evidence = _table_evidence("کیفیت داده")
            if quality_status == "FAIL":
                conclusions.append(
                    "کیفیت داده در وضعیت «رد» است؛ پیش از استناد به نتایج، "
                    "یافته‌های کیفیت داده باید بررسی و اصلاح شوند." + evidence
                )
            elif quality_status == "WARNING":
                conclusions.append(
                    "کیفیت داده هشدار دارد؛ نتایج قابل استفاده است اما محدودیت‌های ثبت‌شده باید در تفسیر لحاظ شود."
                    + evidence
                )
            else:
                conclusions.append("بررسی‌های کیفیت داده بدون هشدار مؤثر به پایان رسید." + evidence)
        if statistical is not None:
            statistical_status = _status_value(getattr(statistical, "status", ""))
            evidence = _table_evidence("تطبیق آماری و صحت محاسبات")
            if statistical_status == "FAIL":
                conclusions.append(
                    "دست‌کم یک تطبیق آماری رد شده است؛ جمع‌های اعلام‌شده با محاسبه مستقل Python هم‌خوان نیستند."
                    + evidence
                )
            elif statistical_status == "WARNING":
                conclusions.append(
                    "تطبیق آماری هشدار دارد؛ برخی جمع‌ها یا مقایسه‌ها به دلیل داده ناقص یا رابطه نامشخص نیازمند بازبینی‌اند."
                    + evidence
                )
            else:
                conclusions.append(
                    "تطبیق‌های آماری انجام‌شده با محاسبات مستقل Python هم‌خوان بودند." + evidence
                )
        if anomalies:
            conclusions.append(
                f"{len(anomalies)} مورد نیازمند بررسی ثبت شده است که باید پیش از تصمیم‌گیری نهایی دیده شود."
            )
        if not conclusions:
            conclusions.append(
                "هیچ ناسازگاری قطعی در محاسبات ثبت نشد؛ با این حال نتایج باید در بستر محدودیت‌های داده تفسیر شوند."
            )

        recommendations: list[str] = []
        if quality is not None and _status_value(getattr(quality, "status", "")) in {"WARNING", "FAIL"}:
            recommendations.append(
                "یافته‌های کیفیت داده و نشانی سلول‌های آن‌ها را بررسی کنید و مقدارهای مشکوک را در فایل منبع اصلاح کنید."
            )
        if statistical is not None and _status_value(getattr(statistical, "status", "")) in {"WARNING", "FAIL"}:
            recommendations.append(
                "جمع‌ها و مقایسه‌های علامت‌خورده را با ستون‌های جزء و دوره‌های کامل دوباره بررسی کنید."
            )
        if warnings:
            recommendations.append(
                "هشدارهای فهرست‌شده را پیش از انتشار گزارش بازبینی کنید؛ هیچ هشداری به‌صورت خودکار حذف نشده است."
            )
        recommendations.append(
            "برای تصمیم‌گیری، هر عدد نهایی را با نشانی منبع همان سطر در فایل منبع تطبیق دهید."
        )
        recommendations.append(
            "مقادیر «در دسترس نبود» را صفر تلقی نکنید؛ نبود داده باید جداگانه تأمین یا اعلام شود."
        )
        for item in ai_recommendations:
            if _text_is_grounded(item, allowed_numbers):
                recommendations.append(item)
            else:
                dropped_model_text = True
                unverified_narrative.append(item)
        if reasoning is not None:
            for item in list(getattr(reasoning, "recommendations", []) or [])[:12]:
                text = " — ".join(
                    part
                    for part in (
                        str(getattr(item, "problem", "") or ""),
                        f"اقدام: {getattr(item, 'action', '')}" if getattr(item, "action", "") else "",
                    )
                    if part
                )
                if not text:
                    continue
                if _text_is_grounded(text, allowed_numbers):
                    recommendations.append(text)
                else:
                    unverified_narrative.append(text)
        if dropped_model_text:
            warnings.append(
                "بخشی از روایت مدل یا استدلال به دلیل عدد بدون منبع یا ادعای تأییدنشده درج نشد "
                "و در فهرست Unverified ثبت شد؛ ارقام تأییدشده Python معتبرند."
            )

        source_notes: list[str] = [
            "همه اعداد این گزارش با محاسبات قطعی Python تولید شده‌اند.",
            f"فایل منبع: {source_file}",
            "مقادیر «در دسترس نبود» نشانه نبود داده معتبر است و صفر تلقی نمی‌شود.",
        ]
        if primary is not None:
            source_notes.append(
                f"جدول اصلی: {_cell_address(getattr(primary, 'sheet', ''), getattr(primary, 'address', ''))}"
            )
        statistical_notes: list[str] = [
            "آمار توصیفی فقط روی ستون‌های عددی غیرشناسه و غیرتاریخی محاسبه شده است.",
            "شناسه‌ها و کلیدهای زمانی در میانگین، واریانس و همبستگی وارد نمی‌شوند.",
            "مقادیر Excel نتیجه قطعی Python هستند؛ فرمول‌های سلول منبع در ستون «فرمول» داده خام و روش محاسبه در «ثبت شواهد» قابل بررسی است.",
        ]
        methodology = list(getattr(generic, "methodology", []) or []) if generic is not None else []
        statistical_notes.extend(str(item) for item in methodology[:12])
        if generic is not None and getattr(generic, "correlations", None):
            statistical_notes.append("همبستگی رابطه علّی نیست و فقط شدت همراهی را نشان می‌دهد.")

        gate = getattr(analysis, "quality_gate", None)
        provenance = getattr(analysis, "provenance", None)
        quality_gate_payload = (
            gate.to_dict() if hasattr(gate, "to_dict") else gate
        )
        provenance_payload = (
            provenance.to_dict() if hasattr(provenance, "to_dict") else provenance
        )
        if gate is not None and getattr(gate, "finalized", False):
            gate_status = _status_value(getattr(gate, "status", ""))
            if gate_status == "FAIL":
                warnings.append(
                    "دروازه کیفیت شکست ثبت کرده است؛ این گزارش سند معتبر نهایی تلقی نمی‌شود."
                )
            elif gate_status == "WARNING":
                warnings.append(
                    "دروازه کیفیت هشدار دارد؛ گزارش موفقیت کامل نیست و باید با قید بازبینی استفاده شود."
                )

        return cls(
            title=report_title,
            subtitle=subtitle,
            sections=sections,
            values=values,
            warnings=warnings,
            source_kind="python_analysis",
            validated=True,
            generated_at=stamp,
            tables=tables,
            executive_summary=executive_summary,
            conclusions=conclusions,
            recommendations=recommendations,
            source_notes=source_notes,
            statistical_notes=statistical_notes,
            quality_gate=quality_gate_payload,
            provenance_summary=provenance_payload,
            purpose=purpose,
            scope=scope,
            findings=findings,
            limitations=limitations,
            references=references,
            sources=sources,
            charts=charts,
            evidence=evidence_register,
            datasets=datasets,
            occasions=accepted_occasions,
            unverified_narrative=unverified_narrative,
        )

    # ------------------------------------------------------------------ #
    def evidence_table(self) -> "ReportTable | None":
        """Return the shared provenance table for both renderers.

        The Excel renderer already writes this table on its «ثبت شواهد»
        worksheet; the Word renderer uses the same method as an appendix so
        the same evidence IDs and source addresses are delivered in both
        formats.
        """

        if not self.evidence:
            return None
        return ReportTable(
            "ثبت شواهد",
            [
                "شناسه شاهد",
                "نوع ادعا",
                "شرح",
                "منبع",
                "نشانی منبع",
                "مقدار",
                "روش",
                "اعتبارسنجی Python",
                "اطمینان",
                "محدودیت‌ها",
            ],
            [
                [
                    record.evidence_id,
                    record.claim_type,
                    record.statement,
                    record.source,
                    record.source_address or "—",
                    record.value or "—",
                    record.method or "—",
                    record.validation or "—",
                    f"{record.confidence:.2f}",
                    "؛ ".join(record.limitations) or "—",
                ]
                for record in self.evidence
            ],
            caption="هر نتیجه تحلیلی به شناسه شاهد و نشانی منبع آن متصل است.",
            table_id="TBL-EVIDENCE",
            evidence_id="E-EVIDENCE",
            excel_sheet="ثبت شواهد",
        )

    def placeholder_values(self) -> dict[str, str]:
        """Return only validated values that a template may display."""

        result: dict[str, str] = {"report.title": self.title, "report.subtitle": self.subtitle}
        for key, item in self.values.items():
            result[key] = item.value
            result[f"{key}.label"] = item.label
            if item.unit:
                result[f"{key}.unit"] = item.unit
        return result

    def approved_numbers(self) -> set[str]:
        """Every number this validated content is allowed to display."""

        numbers: set[str] = set()
        for text in (self.title, self.subtitle, self.generated_at):
            numbers |= _canonical_numbers_in(text)
        for item in self.values.values():
            numbers |= _canonical_numbers_in(item.value)
        for section in self.sections:
            for row in section.rows:
                numbers |= _canonical_numbers_in(row.label)
                numbers |= _canonical_numbers_in(row.value)
        for table in self.tables:
            for text in (
                table.title,
                table.caption,
                table.source_note,
                table.statistical_note,
                table.table_id,
                table.evidence_id,
                table.source_sheet,
                table.source_range,
            ):
                numbers |= _canonical_numbers_in(text)
            for header in table.headers:
                numbers |= _canonical_numbers_in(header)
            for row in table.rows:
                for cell in row:
                    numbers |= _canonical_numbers_in(cell)
        for group in (
            self.executive_summary,
            self.conclusions,
            self.recommendations,
            self.source_notes,
            self.statistical_notes,
            self.purpose,
            self.scope,
            self.limitations,
            self.references,
            [str(item) for item in self.warnings],
        ):
            for text in group:
                numbers |= _canonical_numbers_in(text)
        for finding in self.findings:
            numbers |= _canonical_numbers_in(finding.text)
            for evidence_id in finding.evidence_ids:
                numbers |= _canonical_numbers_in(evidence_id)
        for source in self.sources:
            for text in (source.name, source.period, source.status, "، ".join(source.metrics)):
                numbers |= _canonical_numbers_in(text)
        for chart in self.charts:
            for text in (
                chart.title,
                chart.caption,
                chart.source_note,
                chart.statistical_note,
                chart.source_sheet,
                chart.source_address,
                chart.unit,
            ):
                numbers |= _canonical_numbers_in(text)
            for category in chart.categories:
                numbers |= _canonical_numbers_in(category)
            for text in chart.value_texts():
                numbers |= _canonical_numbers_in(text)
        for record in self.evidence:
            for text in (
                record.evidence_id,
                record.claim_type,
                record.statement,
                record.value,
                record.source,
                record.source_address,
                record.method,
                record.validation,
                f"{record.confidence:.2f}",
                "؛ ".join(record.limitations),
            ):
                numbers |= _canonical_numbers_in(text)
        for dataset in self.datasets:
            numbers |= _canonical_numbers_in(dataset.title)
            for row in dataset.rows:
                for cell in row:
                    numbers |= _canonical_numbers_in(str(cell))
        for occasion in self.occasions:
            numbers |= _canonical_numbers_in(occasion.title)
            numbers |= _canonical_numbers_in(occasion.date_text)
        return numbers

    def validate(self) -> list[str]:
        errors: list[str] = []
        if not self.title.strip():
            errors.append("عنوان گزارش خالی است.")
        if self.source_kind != "python_analysis":
            errors.append("محتوای گزارش باید از تحلیل معتبر Python ساخته شود.")
        if not self.validated:
            errors.append("محتوای گزارش به‌عنوان معتبر علامت‌گذاری نشده است.")
        for key, item in self.values.items():
            if not item.validated:
                errors.append(f"مقدار «{key}» از منبع معتبر ساخته نشده است.")
            if item.value is None:
                errors.append(f"مقدار «{key}» تهی است؛ باید «در دسترس نبود» ثبت شود.")
        for table in self.tables:
            if not table.title.strip():
                errors.append("عنوان جدول خالی است.")
            if not table.headers:
                errors.append(f"جدول «{table.title}» ستون ندارد.")
            for row in table.rows:
                if len(row) != len(table.headers):
                    errors.append(
                        f"ردیف جدول «{table.title}» با تعداد ستون‌ها هم‌خوان نیست."
                    )
                    break
                if any(cell is None for cell in row):
                    errors.append(f"جدول «{table.title}» سلول تهی دارد.")
                    break
        seen_tables: set[str] = set()
        for table in self.tables:
            if table.table_id in seen_tables:
                errors.append(f"شناسه جدول تکراری است: {table.table_id}")
            seen_tables.add(table.table_id)
        for chart in self.charts:
            errors.extend(chart.validate())
        seen_charts: set[str] = set()
        for chart in self.charts:
            if chart.chart_id in seen_charts:
                errors.append(f"شناسه نمودار تکراری است: {chart.chart_id}")
            seen_charts.add(chart.chart_id)
        for source in self.sources:
            if not source.name.strip():
                errors.append(f"منبع «{source.source_id}» نام ندارد.")
        seen_evidence: set[str] = set()
        for record in self.evidence:
            if record.evidence_id in seen_evidence:
                errors.append(f"شناسه شاهد تکراری است: {record.evidence_id}")
            seen_evidence.add(record.evidence_id)
        for finding in self.findings:
            if not finding.text.strip():
                errors.append(f"یافته «{finding.finding_id}» متن ندارد.")
        for dataset in self.datasets:
            for row in dataset.rows:
                if len(row) != len(dataset.headers):
                    errors.append(f"ردیف داده «{dataset.title}» با ستون‌ها هم‌خوان نیست.")
                    break
        for occasion in self.occasions:
            errors.extend(occasion.validate())
        return errors

    def ensure_valid(self) -> None:
        errors = self.validate()
        if errors:
            raise ReportFormatError("محتوای گزارش معتبر نیست: " + "؛ ".join(errors))

    def to_dict(self) -> dict[str, Any]:
        return {
            "title": self.title,
            "subtitle": self.subtitle,
            "source_kind": self.source_kind,
            "validated": self.validated,
            "generated_at": self.generated_at,
            "sections": [section.to_dict() for section in self.sections],
            "tables": [table.to_dict() for table in self.tables],
            "executive_summary": list(self.executive_summary),
            "conclusions": list(self.conclusions),
            "recommendations": list(self.recommendations),
            "source_notes": list(self.source_notes),
            "statistical_notes": list(self.statistical_notes),
            "values": {key: item.to_dict() for key, item in self.values.items()},
            "warnings": list(self.warnings),
            "quality_gate": dict(self.quality_gate) if self.quality_gate else None,
            "provenance_summary": (
                dict(self.provenance_summary) if self.provenance_summary else None
            ),
            "purpose": list(self.purpose),
            "scope": list(self.scope),
            "findings": [item.to_dict() for item in self.findings],
            "limitations": list(self.limitations),
            "references": list(self.references),
            "sources": [item.to_dict() for item in self.sources],
            "charts": [item.to_dict() for item in self.charts],
            "evidence": [item.to_dict() for item in self.evidence],
            "datasets": [item.to_dict() for item in self.datasets],
            "occasions": [item.to_dict() for item in self.occasions],
            "unverified_narrative": list(self.unverified_narrative),
            "template_rewrite": dict(self.template_rewrite) if self.template_rewrite else None,
        }


@dataclass
class ReportGenerationResult:
    """Outcome of the format decision plus the selected writer."""

    output_path: Path
    output_format: OutputFormat
    writer: str
    template: Any = None
    placeholders_resolved: tuple[str, ...] = ()
    unresolved_placeholders: tuple[str, ...] = ()
    warnings: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    content_validated: bool = True
    evidence: tuple[str, ...] = ()
    mode: str = ""
    sections_written: tuple[str, ...] = ()
    tables_written: int = 0
    charts_written: int = 0
    font: dict[str, Any] = field(default_factory=dict)
    template_rewrite: dict[str, Any] | None = None
    validation: Any = None
    published: bool = True
    marked_incomplete: bool = False
    publication_note: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "output_path": str(self.output_path),
            "output_format": self.output_format.value,
            "writer": self.writer,
            "template": (
                self.template.to_dict()
                if hasattr(self.template, "to_dict")
                else self.template
            ),
            "placeholders_resolved": list(self.placeholders_resolved),
            "unresolved_placeholders": list(self.unresolved_placeholders),
            "warnings": list(self.warnings),
            "notes": list(self.notes),
            "content_validated": self.content_validated,
            "evidence": list(self.evidence),
            "mode": self.mode,
            "sections_written": list(self.sections_written),
            "tables_written": self.tables_written,
            "charts_written": self.charts_written,
            "font": dict(self.font),
            "template_rewrite": self.template_rewrite,
            "validation": (
                self.validation.to_dict()
                if hasattr(self.validation, "to_dict")
                else self.validation
            ),
            "published": self.published,
            "marked_incomplete": self.marked_incomplete,
            "publication_note": self.publication_note,
        }
