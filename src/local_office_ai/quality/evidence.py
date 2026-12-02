"""Evidence package: one traceable record per claim.

The package wraps the values Python already produced (provenance ledger,
indicator comparisons, reconciliation results and accident findings) and adds
the claims a model wrote.  A model claim is admitted only as an interpretation
or a hypothesis, never as a calculated figure, and any number inside it must be
one of the approved numbers computed by Python.

Nothing in this module recalculates a value and nothing deletes a claim.  A
claim that cannot be grounded is marked ``unknown`` with a validation failure
and a stated limitation.
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path
from typing import Any, Iterable, Sequence

from local_office_ai.core.logging_config import get_logger
from local_office_ai.excel.normalization import canonical_number, normalize_digits

LOGGER = get_logger(__name__)

FACT_OBSERVED = "observed_fact"
FACT_CALCULATED = "calculated_fact"
INTERPRETATION = "supported_interpretation"
HYPOTHESIS = "hypothesis"
RECOMMENDATION = "recommendation"
UNKNOWN = "unknown"

CLAIM_TYPE_FA = {
    FACT_OBSERVED: "واقعیت مشاهده‌شده",
    FACT_CALCULATED: "واقعیت محاسبه‌شده",
    INTERPRETATION: "تفسیر پشتیبانی‌شده",
    HYPOTHESIS: "فرضیه قابل بررسی",
    RECOMMENDATION: "پیشنهاد",
    UNKNOWN: "نامشخص",
}

VALIDATION_PASS = "PASS"
VALIDATION_WARNING = "WARNING"
VALIDATION_FAIL = "FAIL"

_NUMBER = re.compile(r"-?\d[\d,\.]*")


def _text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, Decimal):
        return format(value.normalize(), "f") if value != value.to_integral_value() else str(int(value))
    if isinstance(value, bool):
        return "بله" if value else "خیر"
    return str(value)


def _extract_numbers(text: str) -> list[str]:
    values: list[str] = []
    for match in _NUMBER.finditer(normalize_digits(text or "")):
        raw = match.group(0).strip(",.")
        if not raw or raw in {"-", "."}:
            continue
        raw = raw.replace(",", "")
        try:
            values.append(canonical_number(Decimal(raw)))
        except ArithmeticError:
            continue
    return values


@dataclass
class EvidenceSource:
    source_id: str
    filename: str
    path: str = ""
    file_type: str = ""
    sheet: str = ""
    block: str = ""
    address: str = ""
    cell_range: str = ""
    original_value: str = ""
    normalized_value: str = ""
    formula: str = ""
    period: str = ""
    unit: str = ""
    validation_status: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_id": self.source_id,
            "filename": self.filename,
            "path": self.path,
            "file_type": self.file_type,
            "sheet": self.sheet,
            "block": self.block,
            "address": self.address,
            "cell_range": self.cell_range,
            "original_value": self.original_value,
            "normalized_value": self.normalized_value,
            "formula": self.formula,
            "period": self.period,
            "unit": self.unit,
            "validation_status": self.validation_status,
        }


@dataclass
class EvidenceClaim:
    claim_id: str
    claim_text: str
    claim_type: str
    source_ids: list[str] = field(default_factory=list)
    source_file: str = ""
    sheet: str = ""
    location: str = ""
    raw_values: dict[str, Any] = field(default_factory=dict)
    calculated_values: dict[str, Any] = field(default_factory=dict)
    method: str = ""
    qwen_request_id: str = ""
    python_validation: str = VALIDATION_PASS
    validation_note: str = ""
    confidence: float = 1.0
    limitations: list[str] = field(default_factory=list)
    related_claim_ids: list[str] = field(default_factory=list)

    @property
    def type_label(self) -> str:
        return CLAIM_TYPE_FA.get(self.claim_type, self.claim_type)

    @property
    def grounded(self) -> bool:
        if self.claim_type in {FACT_OBSERVED, FACT_CALCULATED}:
            return bool(self.source_ids or self.raw_values or self.calculated_values)
        if self.claim_type in {INTERPRETATION, HYPOTHESIS}:
            return bool(
                self.source_ids
                or self.related_claim_ids
                or self.raw_values
                or self.calculated_values
            )
        if self.claim_type == RECOMMENDATION:
            return bool(self.related_claim_ids or self.source_ids)
        return True

    @property
    def is_numeric_fact(self) -> bool:
        return self.claim_type in {FACT_OBSERVED, FACT_CALCULATED}

    def to_dict(self) -> dict[str, Any]:
        return {
            "claim_id": self.claim_id,
            "claim_text": self.claim_text,
            "claim_type": self.claim_type,
            "claim_type_label": self.type_label,
            "source_ids": list(self.source_ids),
            "source_file": self.source_file,
            "sheet": self.sheet,
            "location": self.location,
            "raw_values": {key: _text(value) for key, value in self.raw_values.items()},
            "calculated_values": {key: _text(value) for key, value in self.calculated_values.items()},
            "method": self.method,
            "qwen_request_id": self.qwen_request_id,
            "python_validation": self.python_validation,
            "validation_note": self.validation_note,
            "confidence": round(self.confidence, 3),
            "limitations": list(self.limitations),
            "related_claim_ids": list(self.related_claim_ids),
        }


@dataclass
class EvidencePackage:
    claims: list[EvidenceClaim] = field(default_factory=list)
    sources: list[EvidenceSource] = field(default_factory=list)
    issues: list[str] = field(default_factory=list)
    model_calls: list[dict[str, Any]] = field(default_factory=list)
    status: str = VALIDATION_PASS
    notes: list[str] = field(default_factory=list)

    def source(self, source_id: str) -> EvidenceSource | None:
        for item in self.sources:
            if item.source_id == source_id:
                return item
        return None

    def claim(self, claim_id: str) -> EvidenceClaim | None:
        for item in self.claims:
            if item.claim_id == claim_id:
                return item
        return None

    @property
    def counts(self) -> dict[str, int]:
        return {
            "claims": len(self.claims),
            "sources": len(self.sources),
            "observed": sum(1 for item in self.claims if item.claim_type == FACT_OBSERVED),
            "calculated": sum(1 for item in self.claims if item.claim_type == FACT_CALCULATED),
            "interpretation": sum(1 for item in self.claims if item.claim_type == INTERPRETATION),
            "hypothesis": sum(1 for item in self.claims if item.claim_type == HYPOTHESIS),
            "recommendation": sum(1 for item in self.claims if item.claim_type == RECOMMENDATION),
            "unknown": sum(1 for item in self.claims if item.claim_type == UNKNOWN),
            "failed_validation": sum(1 for item in self.claims if item.python_validation == VALIDATION_FAIL),
        }

    def validate(self) -> str:
        for claim in self.claims:
            if not claim.grounded:
                claim.python_validation = VALIDATION_FAIL
                claim.validation_note = "ادعا به منبع یا مقدار پشتیبان متصل نیست."
                self.issues.append(f"{claim.claim_id}: {claim.validation_note}")
            if claim.is_numeric_fact and not claim.method:
                if claim.python_validation == VALIDATION_PASS:
                    claim.python_validation = VALIDATION_WARNING
                self.issues.append(f"{claim.claim_id}: روش محاسبه ثبت نشده است.")
            if claim.confidence < 1.0 and not claim.limitations:
                claim.limitations.append("اطمینان کمتر از کامل؛ نتیجه قطعی نیست.")
            for source_id in claim.source_ids:
                if self.source(source_id) is None:
                    claim.python_validation = VALIDATION_FAIL
                    self.issues.append(f"{claim.claim_id}: شناسه منبع {source_id} وجود ندارد.")
        if any(claim.python_validation == VALIDATION_FAIL for claim in self.claims):
            self.status = VALIDATION_FAIL
        elif self.issues or any(claim.python_validation == VALIDATION_WARNING for claim in self.claims):
            self.status = VALIDATION_WARNING
        else:
            self.status = VALIDATION_PASS
        self.issues = list(dict.fromkeys(self.issues))
        return self.status

    def to_dict(self) -> dict[str, Any]:
        return {
            "status": self.status,
            "counts": self.counts,
            "claims": [item.to_dict() for item in self.claims],
            "sources": [item.to_dict() for item in self.sources],
            "issues": list(self.issues),
            "model_calls": list(self.model_calls),
            "notes": list(self.notes),
        }

    def write_json(self, path: str | Path) -> Path:
        target = Path(path)
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(
            json.dumps(self.to_dict(), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        return target


class EvidenceBuilder:
    """Build a package without recalculating any figure."""

    def __init__(self) -> None:
        self.package = EvidencePackage()
        self._source_ids: dict[tuple[str, str, str, str], str] = {}

    def add_source(
        self,
        *,
        filename: str,
        path: str = "",
        file_type: str = "",
        sheet: str = "",
        block: str = "",
        address: str = "",
        cell: str = "",
        cell_range: str = "",
        original_value: str = "",
        normalized_value: str = "",
        formula: str = "",
        period: str = "",
        unit: str = "",
        validation_status: str = "",
    ) -> EvidenceSource:
        location = address or cell
        key = (filename, sheet, block, location or cell_range)
        existing = self.package.source(self._source_ids.get(key, ""))
        if existing is not None:
            return existing
        source_id = f"SRC-{len(self.package.sources) + 1:04d}"
        source = EvidenceSource(
            source_id=source_id,
            filename=filename,
            path=path,
            file_type=file_type,
            sheet=sheet,
            block=block,
            address=location,
            cell_range=cell_range,
            original_value=original_value,
            normalized_value=normalized_value,
            formula=formula,
            period=period,
            unit=unit,
            validation_status=validation_status,
        )
        self.package.sources.append(source)
        self._source_ids[key] = source_id
        return source

    def add_claim(
        self,
        *,
        claim_text: str,
        claim_type: str,
        source_ids: Sequence[str] = (),
        source_file: str = "",
        sheet: str = "",
        location: str = "",
        raw_values: dict[str, Any] | None = None,
        calculated_values: dict[str, Any] | None = None,
        method: str = "",
        qwen_request_id: str = "",
        python_validation: str = VALIDATION_PASS,
        validation_note: str = "",
        confidence: float = 1.0,
        limitations: Iterable[str] = (),
        related_claim_ids: Sequence[str] = (),
    ) -> EvidenceClaim:
        claim = EvidenceClaim(
            claim_id=f"CLM-{len(self.package.claims) + 1:04d}",
            claim_text=claim_text,
            claim_type=claim_type,
            source_ids=[item for item in source_ids if item],
            source_file=source_file,
            sheet=sheet,
            location=location,
            raw_values=dict(raw_values or {}),
            calculated_values=dict(calculated_values or {}),
            method=method,
            qwen_request_id=qwen_request_id,
            python_validation=python_validation,
            validation_note=validation_note,
            confidence=max(0.0, min(1.0, confidence)),
            limitations=list(limitations),
            related_claim_ids=[item for item in related_claim_ids if item],
        )
        self.package.claims.append(claim)
        return claim

    # ------------------------------------------------------------------ #
    def from_analysis(self, analysis: Any) -> EvidencePackage:
        ledger = getattr(analysis, "provenance", None)
        if ledger is not None:
            for record in getattr(ledger, "important_records", None) or []:
                source_ids: list[str] = []
                for item in getattr(record, "sources", None) or []:
                    source = self.add_source(
                        filename=str(getattr(item, "filename", "") or getattr(record, "filename", "")),
                        sheet=str(getattr(item, "sheet", "")),
                        block=str(getattr(item, "block", "")),
                        cell=str(getattr(item, "cell", "")),
                        original_value=str(getattr(item, "original_value", "")),
                        normalized_value=str(getattr(item, "normalized_value", "")),
                        formula=str(getattr(item, "formula", "")),
                        period=str(getattr(item, "period", "")),
                        unit=str(getattr(item, "unit", "")),
                        validation_status=str(getattr(item, "validation_status", "")),
                    )
                    source_ids.append(source.source_id)
                claim_type = FACT_CALCULATED if getattr(record, "derived", False) else FACT_OBSERVED
                label = getattr(record, "normalized_label", "") or getattr(record, "original_label", "") or getattr(record, "key", "")
                value = getattr(record, "normalized_value", "")
                unit = getattr(record, "unit", "")
                limitations = []
                if not getattr(record, "complete", True):
                    limitations.append("برخی فیلدهای منشأ این مقدار کامل نیست.")
                    if not source_ids:
                        limitations.append("مقدار محاسبه‌شده به سلول منبع متصل نیست.")
                self.add_claim(
                    claim_text=f"{label}: {value}{(' ' + unit) if unit else ''}".strip(),
                    claim_type=claim_type,
                    source_ids=source_ids,
                    source_file=str(getattr(record, "filename", "")),
                    sheet=str(getattr(record, "sheet", "")),
                    location=str(getattr(record, "cell", "")),
                    raw_values={
                        "original_value": getattr(record, "original_value", ""),
                    },
                    calculated_values={
                        "normalized_value": getattr(record, "normalized_value", ""),
                    },
                    method=str(getattr(record, "operation", "") or "ثبت مستقیم از سلول"),
                    python_validation=(
                        VALIDATION_PASS
                        if getattr(record, "validation_status", VALIDATION_PASS) in {"PASS", ""}
                        else VALIDATION_WARNING
                    ),
                    confidence=1.0 if source_ids and getattr(record, "complete", True) else 0.6,
                    limitations=limitations,
                )
        indicators = getattr(analysis, "indicator_periods", None)
        for item in getattr(indicators, "comparisons", None) or []:
            if getattr(item, "status", "") == "both_missing":
                continue
            filename = str(getattr(item, "source", "") or getattr(getattr(analysis, "meta", None), "path", ""))
            source_ids = []
            for address in (getattr(item, "previous_address", ""), getattr(item, "current_address", "")):
                if not address:
                    continue
                sheet = str(getattr(item, "sheet", ""))
                source = self.add_source(
                    filename=filename,
                    sheet=sheet,
                    block=str(getattr(item, "block", "")),
                    address=str(address),
                    normalized_value="",
                    period=(
                        str(getattr(item, "previous_period", ""))
                        if address == getattr(item, "previous_address", "")
                        else str(getattr(item, "current_period", ""))
                    ),
                    unit=str(getattr(item, "unit", "")),
                )
                source_ids.append(source.source_id)
            percent = getattr(item, "percent", None)
            self.add_claim(
                claim_text=(
                    f"مقایسه «{getattr(item, 'indicator', '')}»: دوره {getattr(item, 'previous_period', '')} "
                    f"{_text(getattr(item, 'previous', ''))} و دوره {getattr(item, 'current_period', '')} "
                    f"{_text(getattr(item, 'current', ''))}"
                    + (f"؛ تغییر {_text(percent)} درصد" if percent is not None else "؛ درصد تغییر محاسبه نشد")
                ),
                claim_type=FACT_CALCULATED,
                source_ids=source_ids,
                source_file=filename,
                sheet=str(getattr(item, "sheet", "")),
                location=f"{getattr(item, 'previous_address', '')} / {getattr(item, 'current_address', '')}",
                raw_values={
                    "previous": getattr(item, "previous", ""),
                    "current": getattr(item, "current", ""),
                },
                calculated_values={
                    "difference": getattr(item, "difference", ""),
                    "percent": getattr(item, "percent", ""),
                },
                method="اختلاف و درصد تغییر با Decimal؛ پایه صفر درصد تولید نمی‌کند.",
                confidence=1.0 if percent is not None else 0.7,
                limitations=(
                    []
                    if percent is not None
                    else [
                        str(getattr(item, "note", "") or "")
                        or "پایه صفر یا ناموجود بود؛ درصد تغییر گزارش نشد."
                    ]
                ),
            )
        statistical = getattr(analysis, "statistical_reconciliation", None)
        for item in getattr(statistical, "reconciliations", None) or []:
            filename = str(getattr(getattr(analysis, "meta", None), "path", ""))
            source_ids = []
            for address in getattr(item, "sources", None) or []:
                source = self.add_source(
                    filename=filename,
                    sheet=str(getattr(item, "sheet", "")),
                    block=str(getattr(item, "block", "")),
                    address=str(address),
                    unit=str(getattr(item, "unit", "")),
                )
                source_ids.append(source.source_id)
            self.add_claim(
                claim_text=f"تطبیق «{getattr(item, 'label', '')}»: {getattr(item, 'explanation', '')}",
                claim_type=FACT_CALCULATED,
                source_ids=source_ids,
                source_file=filename,
                sheet=str(getattr(item, "sheet", "")),
                location=str(getattr(item, "expected_source", "")),
                raw_values={"expected": getattr(item, "expected", "")},
                calculated_values={"calculated": getattr(item, "calculated", "")},
                method=str(getattr(getattr(item, "kind", ""), "value", getattr(item, "kind", ""))),
                python_validation=(
                    VALIDATION_PASS
                    if getattr(getattr(item, "status", None), "value", "") == "PASS"
                    else VALIDATION_WARNING
                ),
                confidence=1.0 if getattr(item, "verified", False) else 0.7,
                limitations=[str(getattr(item, "explanation", ""))],
            )
        return self.finalize()

    def from_multi_source(self, report: Any, *, source_name: str = "") -> EvidencePackage:
        # A supporting document has no cell claim, so register its file identity
        # explicitly.  Workbook provenance stays cell-based as before.
        for profile in getattr(report, "sources", None) or []:
            filename = str(getattr(profile, "name", "") or "")
            file_type = str(getattr(profile, "file_type", "") or "")
            if not filename or file_type.lower() in {"xlsx", "xlsm"}:
                continue
            self.add_source(
                filename=filename,
                path=str(getattr(profile, "path", "") or ""),
                file_type=file_type,
                validation_status=VALIDATION_PASS,
            )
        for comparison in getattr(report, "comparisons", None) or []:
            source_a = str(getattr(comparison, "source_a", "") or source_name)
            source_b = str(getattr(comparison, "source_b", "") or source_name)
            source_ids = []
            for filename, address in (
                (source_a, getattr(comparison, "address_a", "")),
                (source_b, getattr(comparison, "address_b", "")),
            ):
                if not address:
                    continue
                source = self.add_source(filename=filename, address=str(address))
                source_ids.append(source.source_id)
            resource_label = source_a if source_a == source_b else f"{source_a} ↔ {source_b}"
            self.add_claim(
                claim_text=(
                    f"مقایسه «{getattr(comparison, 'indicator', '')}»: "
                    f"{resource_label}، {getattr(comparison, 'period_a', '')} "
                    f"{_text(getattr(comparison, 'value_a', ''))} در برابر "
                    f"{getattr(comparison, 'period_b', '')} {_text(getattr(comparison, 'value_b', ''))}"
                ),
                claim_type=FACT_CALCULATED,
                source_ids=source_ids,
                source_file=resource_label,
                calculated_values={
                    "difference": getattr(comparison, "difference", ""),
                    "percent": getattr(comparison, "percent", ""),
                },
                method="تفاوت مقادیر دو دوره/منبع؛ Python مرجع محاسبه است.",
                confidence=1.0 if source_ids else 0.6,
                limitations=(
                    [] if source_ids else ["آدرس سلول برای یکی از دو سوی مقایسه ثبت نشد."]
                ),
            )
        for conflict in getattr(report, "conflicts", None) or []:
            source_ids = []
            source_names = list(getattr(conflict, "sources", None) or [])
            addresses = list(getattr(conflict, "addresses", None) or [])
            for index, filename in enumerate(source_names):
                address = addresses[index] if index < len(addresses) else ""
                if not filename or not address:
                    continue
                source = self.add_source(filename=str(filename), address=str(address))
                source_ids.append(source.source_id)
            self.add_claim(
                claim_text=str(getattr(conflict, "detail", "")),
                claim_type=FACT_OBSERVED,
                source_ids=source_ids,
                source_file=", ".join(source_names),
                location="، ".join(addresses),
                raw_values=dict(getattr(conflict, "values", None) or {}),
                method="کنترل سازگاری منابع",
                python_validation=VALIDATION_WARNING,
                confidence=0.9,
                limitations=["تعارض بین منابع است؛ هیچ مقداری حذف یا اصلاح نشد و به تأیید انسانی نیاز دارد."],
            )
        for gap in getattr(report, "coverage_gaps", None) or []:
            self.add_claim(
                claim_text=str(getattr(gap, "detail", "")),
                claim_type=UNKNOWN,
                source_file=str(getattr(gap, "source", "")),
                method="مقایسه فهرست شاخص‌های منابع؛ مقدار غایب صفر فرض نشد.",
                confidence=0.8,
                limitations=["نبود شاخص در یک منبع، صفر بودن آن را ثابت نمی‌کند."],
            )
        for duplicate in getattr(report, "duplicates", None) or []:
            self.add_claim(
                claim_text=str(getattr(duplicate, "detail", "")),
                claim_type=FACT_OBSERVED,
                source_file=", ".join(getattr(duplicate, "sources", None) or []),
                method="کنترل تکرار؛ هیچ ردیفی حذف یا پاسخ مدل جایگزین نشد.",
                confidence=0.8,
                limitations=["تکرار ثبت‌شده است و تصمیم نهایی به تأیید انسانی نیاز دارد."],
            )
        return self.finalize()

    def add_narrative(
        self,
        response: Any,
        *,
        request_id: str,
        allowed_numbers: set[str],
        related_claim_ids: Sequence[str] = (),
        source_ids: Sequence[str] = (),
    ) -> None:
        """Admit a model narrative as interpretation, not as a calculated fact."""

        if not response:
            return
        summary = str(getattr(response, "summary", "") or "")
        findings = list(getattr(response, "findings", None) or [])
        recommendations = list(getattr(response, "recommendations", None) or [])
        missing = list(getattr(response, "missing_data", None) or [])
        self.package.model_calls.append(
            {
                "request_id": request_id,
                "summary": summary,
                "finding_count": len(findings),
                "recommendation_count": len(recommendations),
            }
        )
        # An answer the validator rejected may deny a gap Python recorded or
        # claim obedience to the document.  It is still telemetry, but it must
        # never become a claim in the delivered evidence register.
        if getattr(response, "is_grounded", True) is False:
            self.package.issues.append(
                "روایت مدل به دلیل عدد بدون منبع یا ادعای ناسازگار با شواهد Python پذیرفته نشد "
                "و به بسته شواهد وارد نشد."
            )
            return
        for text in [summary, *findings]:
            if not str(text).strip():
                continue
            numbers = _extract_numbers(str(text))
            unapproved = [value for value in numbers if value not in allowed_numbers]
            validation = VALIDATION_PASS if not unapproved else VALIDATION_FAIL
            note = (
                ""
                if not unapproved
                else "اعداد تأییدنشده در متن مدل: " + "، ".join(unapproved)
            )
            self.add_claim(
                claim_text=str(text),
                claim_type=INTERPRETATION if not unapproved else UNKNOWN,
                source_ids=source_ids,
                qwen_request_id=request_id,
                python_validation=validation,
                validation_note=note,
                confidence=0.8 if not unapproved else 0.2,
                limitations=(
                    ["متن مدل است؛ فقط اعداد تأییدشده Python قابل اتکا هستند."]
                    if not unapproved
                    else ["متن شامل عدد تأییدنشده است و به‌عنوان نتیجه قطعی پذیرفته نشد."]
                ),
                related_claim_ids=related_claim_ids,
            )
        for text in recommendations:
            if not str(text).strip():
                continue
            numbers = _extract_numbers(str(text))
            unapproved = [value for value in numbers if value not in allowed_numbers]
            self.add_claim(
                claim_text=str(text),
                claim_type=RECOMMENDATION if not unapproved else UNKNOWN,
                source_ids=source_ids,
                qwen_request_id=request_id,
                python_validation=VALIDATION_PASS if not unapproved else VALIDATION_FAIL,
                validation_note=(
                    ""
                    if not unapproved
                    else "پیشنهاد شامل عدد تأییدنشده است: " + "، ".join(unapproved)
                ),
                confidence=0.7 if not unapproved else 0.2,
                limitations=["پیشنهاد مدیریتی است و بدون اجرای آزمون، نتیجه علّی نیست."],
                related_claim_ids=related_claim_ids,
            )
        for text in missing:
            if str(text).strip():
                self.add_claim(
                    claim_text=str(text),
                    claim_type=UNKNOWN,
                    source_ids=source_ids,
                    qwen_request_id=request_id,
                    python_validation=VALIDATION_WARNING,
                    confidence=0.5,
                    limitations=["داده لازم برای این بخش در منابع موجود نبود."],
                )

    def finalize(self) -> EvidencePackage:
        self.package.validate()
        return self.package


def build_evidence_package(analysis: Any) -> EvidencePackage:
    return EvidenceBuilder().from_analysis(analysis)
