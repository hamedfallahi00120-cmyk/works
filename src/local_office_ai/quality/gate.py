"""Central quality gate over every processing stage.

The gate evaluates evidence that already exists.  It never repairs, deletes or
recomputes a value.  A stage may report ``PASS``, ``WARNING`` or ``FAIL``; a
failure in a critical stage blocks the claim that a valid final report was
produced, while a warning prevents the run from being described as a complete
success.
"""

from __future__ import annotations

import hashlib
from dataclasses import replace
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from typing import Any

from local_office_ai.core.logging_config import get_logger
from local_office_ai.quality.models import (
    STAGE_ORDER,
    AnalysisValidity,
    GateFinding,
    GateStage,
    GateStageResult,
    GateStatus,
    ProvenanceLedger,
    QualityGateReport,
    status_of,
    worst_status,
)
from local_office_ai.quality.provenance import build_provenance_ledger
from local_office_ai.quality.status import (
    AI_COMPLETED,
    AI_FAILED,
    AI_NOT_REQUESTED,
    AI_OFFLINE_ONLY,
    AI_PARTIAL,
    AI_STATUS_EN,
    AI_STATUS_FA,
    resolve_ai_status,
)

LOGGER = get_logger(__name__)


def _text(value: Any) -> str:
    return "" if value is None else str(value)


def _meta(analysis: Any) -> Any:
    return getattr(analysis, "meta", None)


def _source_path(analysis: Any, source_path: str | Path | None) -> Path | None:
    if source_path:
        return Path(source_path)
    meta = _meta(analysis)
    raw = _text(getattr(meta, "path", ""))
    return Path(raw) if raw else None


def _count(items: Any) -> int:
    try:
        return len(items or [])
    except TypeError:
        return 0


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _format_code(value: Any) -> str:
    return str(getattr(value, "value", value) or "").strip().lower()


def _format_extension(value: Any) -> str:
    extension = _text(getattr(value, "extension", ""))
    if extension:
        return extension
    code = _format_code(value)
    return f".{code}" if code in {"xlsx", "docx", "pdf"} else ""


# A format may have more than one legitimate writer (the classic and the
# analytical XLSX writers both deliver an .xlsx report).  The gate must reject a
# writer for a different format, not a valid alternative for the same format.
_WRITERS_BY_FORMAT = {
    "xlsx": {"ExcelReportWriter", "XlsxReportWriter"},
    "docx": {"DocxReportWriter", "DocxTemplateRenderer"},
}


def _accepted_writers(output_format: Any) -> set[str]:
    accepted = set(_WRITERS_BY_FORMAT.get(_format_code(output_format), set()))
    expected = _text(getattr(output_format, "writer_name", ""))
    if expected:
        accepted.add(expected)
    return accepted


def _stage(
    stage: GateStage,
    status: GateStatus,
    summary: str,
    *,
    checks: list[GateFinding] | None = None,
    evidence: dict[str, Any] | None = None,
) -> GateStageResult:
    return GateStageResult(
        stage=stage,
        status=status,
        summary=summary,
        checks=list(checks or []),
        evidence=dict(evidence or {}),
    )


def _finding(
    code: str,
    status: GateStatus,
    message: str,
    *,
    location: str = "",
    affected: int = 0,
    blocking: bool = False,
    evidence: dict[str, Any] | None = None,
) -> GateFinding:
    return GateFinding(
        code=code,
        status=status,
        message=message,
        location=location,
        affected=affected,
        blocking=blocking,
        evidence=dict(evidence or {}),
    )


# Rows that carry a real record.  Everything else (title, header, subtotal,
# total, percentage, note, footer, blank, difference, group heading) is
# structure, not data.
_RECORD_ROW_ROLES = frozenset({"data", "data_missing", "category"})


def _role_value(record: Any) -> str:
    if isinstance(record, dict):
        return str(record.get("role", "") or "")
    return str(getattr(getattr(record, "role", ""), "value", getattr(record, "role", "")) or "")


def _block_usable_records(block: Any) -> int:
    """Count data-bearing rows in one extracted block.

    The extraction model keeps the complete row-role list even when cells are
    truncated, so this count does not depend on the cell cap.  A block with no
    populated column is never a dataset.
    """

    columns = list(getattr(block, "columns", []) or [])
    if columns and not any(int(getattr(column, "value_count", 0) or 0) > 0 for column in columns):
        return 0
    roles = list(getattr(block, "row_roles", []) or [])
    if roles:
        return sum(1 for record in roles if _role_value(record) in _RECORD_ROW_ROLES)
    standard = list(getattr(block, "standard_row_roles", []) or [])
    if standard:
        return sum(
            1 for record in standard if _role_value(record) in {"data", "identifier"}
        )
    bounds = getattr(block, "boundaries", {}) or {}
    first = bounds.get("first_data_row")
    last = bounds.get("last_data_row")
    if isinstance(first, int) and isinstance(last, int) and last >= first:
        return last - first + 1
    return 0


def _numerical_analysis_completed(analysis: Any) -> bool:
    """True only when Python produced a real computed figure.

    A scope answer such as «دوره ماهانه شناسایی نشد» is a request answer, not a
    numerical result.  Only calculated values, profiled statistical columns or
    recorded reconciliation/comparison items count.
    """

    for calculation in getattr(analysis, "calculations", []) or []:
        if getattr(calculation, "value", None) is not None:
            return True
    generic = getattr(analysis, "generic", None)
    if generic is not None:
        if getattr(generic, "columns", None):
            return True
        if any(
            getattr(generic, name, None)
            for name in ("frequencies", "groups", "crosstabs", "trends", "outliers")
        ):
            return True
    reconciliation = getattr(analysis, "statistical_reconciliation", None)
    if reconciliation is not None and any(
        getattr(reconciliation, name, None)
        for name in ("reconciliations", "changes", "averages", "comparisons")
    ):
        return True
    for name in ("indicator_periods", "multi_source"):
        payload = getattr(analysis, name, None)
        if payload is not None and getattr(payload, "comparisons", None):
            return True
    for answer in getattr(analysis, "request_answers", []) or []:
        value = getattr(answer, "value", None)
        if isinstance(value, bool):
            continue
        if isinstance(value, (int, float, Decimal)):
            return True
    return False


def _build_validity(
    analyses: list[Any],
    *,
    generation: Any = None,
    request_stage: GateStageResult | None = None,
    output_path: str | Path | None = None,
) -> AnalysisValidity | None:
    """Assemble the delivery-validity evidence from what the engine produced.

    Returns ``None`` when the run contains no Excel analysis at all (for
    example a Word/PDF document set).  In that case Excel table validity is not
    applicable, and the older document-extraction contract is left unchanged.
    """

    present = [item for item in analyses if item is not None]
    if not present:
        return None

    usable_blocks = 0
    usable_records = 0
    data_extracted = False
    file_opened = False
    numerical = False
    for analysis in present:
        if getattr(analysis, "meta", None) is not None:
            file_opened = True
        extraction = getattr(analysis, "extraction", None)
        sheets = list(getattr(extraction, "sheets", []) or []) if extraction is not None else []
        blocks = [
            block
            for sheet in sheets
            for block in (getattr(sheet, "blocks", []) or [])
        ]
        if blocks:
            data_extracted = True
        for block in blocks:
            count = _block_usable_records(block)
            if count > 0:
                usable_blocks += 1
                usable_records += count
        if _numerical_analysis_completed(analysis):
            numerical = True

    usable_dataset = usable_blocks > 0 and usable_records > 0
    request_fulfilled = True
    if request_stage is not None:
        request_fulfilled = request_stage.status is not GateStatus.FAIL

    generated = False
    if generation is not None:
        candidate = Path(str(getattr(generation, "output_path", "") or ""))
        generated = candidate.is_file()
    elif output_path:
        generated = Path(str(output_path)).is_file()

    reason = ""
    if not file_opened:
        reason = "فایل ورودی باز نشد."
    elif not data_extracted:
        reason = "هیچ بلوک داده‌ای از فایل استخراج نشد."
    elif not usable_dataset:
        reason = "بلوک‌های استخراج‌شده ردیف داده قابل تحلیلی ندارند."

    return AnalysisValidity(
        file_opened=file_opened,
        data_extracted=data_extracted,
        usable_dataset=usable_dataset,
        numerical_analysis=numerical,
        request_fulfilled=request_fulfilled,
        output_generated=generated,
        usable_blocks=usable_blocks,
        usable_records=usable_records,
        reason=reason,
    )


def _delivered_rankings(generation: Any, report_content: Any) -> list[Any]:
    """Ranking rows that really reached the report content or artifact."""

    from local_office_ai.reporting.delivery import (
        delivered_rankings_from_content,
        extract_delivered_rankings,
    )

    delivered: list[Any] = []
    if generation is not None:
        path = str(getattr(generation, "output_path", "") or "")
        if path:
            delivered.extend(extract_delivered_rankings(path))
    elif report_content is not None:
        delivered.extend(delivered_rankings_from_content(report_content))
    return delivered


def _ranking_evidence(analyses: list[Any]) -> dict[str, Any]:
    """What the ranking engine recorded, including its failure reasons."""

    payloads = [
        getattr(analysis, "ranking", None)
        for analysis in analyses or []
        if getattr(analysis, "ranking", None) is not None
    ]
    results = [
        result
        for payload in payloads
        for result in (getattr(payload, "results", []) or [])
    ]
    return {
        "requested": any(bool(getattr(item, "requested", False)) for item in payloads),
        "statuses": sorted({str(getattr(item, "status", "")) for item in results}),
        "ranked": sum(1 for item in results if getattr(item, "ok", False)),
        "metrics": sorted(
            {
                str(getattr(item, "metric", ""))
                for item in results
                if getattr(item, "metric", "")
            }
        ),
        "available_metrics": sorted(
            {
                str(name)
                for payload in payloads
                for name in (getattr(payload, "available_metrics", []) or [])
            }
        )[:12],
        "reasons": [
            warning
            for result in results
            if not getattr(result, "ok", False)
            for warning in (getattr(result, "warnings", []) or [])
        ][:5],
    }


def _delivered_comparisons(generation: Any, report_content: Any) -> list[Any]:
    """Comparison rows that really reached the report content or artifact."""

    from local_office_ai.reporting.delivery import (
        delivered_comparisons_from_content,
        extract_delivered_comparisons,
    )

    delivered: list[Any] = []
    if generation is not None:
        # A generated artifact is the only proof of delivery once the writer ran.
        path = str(getattr(generation, "output_path", "") or "")
        if path:
            delivered.extend(extract_delivered_comparisons(path))
    elif report_content is not None:
        # Before generation the content can only mark the delivery as pending.
        delivered.extend(delivered_comparisons_from_content(report_content))
    return delivered


def _expected_comparisons(analyses: list[Any]) -> list[Any]:
    from local_office_ai.excel.comparison_answers import build_comparison_answers

    expected: list[Any] = []
    for analysis in analyses:
        expected.extend(build_comparison_answers(analysis))
    return [item for item in expected if getattr(item, "available", False)]


class QualityGate:
    """Evaluate every stage against evidence the engine already produced."""

    def evaluate(
        self,
        analysis: Any,
        *,
        source_path: str | Path | None = None,
        specification: Any = None,
        generation: Any = None,
        provenance: Any = None,
        ai: Any = None,
        ai_status: str | None = None,
        ai_mode: str | None = None,
        ai_requested: bool | None = None,
        ai_required: bool = False,
        request: str | None = None,
        pre_production: Any = None,
        source_integrity: bool | None = None,
        report_content: Any = None,
    ) -> QualityGateReport:
        ledger = provenance or build_provenance_ledger(analysis, source_path=source_path)
        source = _source_path(analysis, source_path)
        stages = [
            self._source_availability(analysis, source),
            self._source_integrity(analysis, source, source_integrity),
            self._file_readability(analysis),
            self._extraction_completeness(analysis),
            self._block_detection(analysis),
            self._period_identification(analysis),
            self._semantic_classification(analysis),
            self._data_quality(analysis),
            self._statistical_validity(analysis),
            self._duplicate_detection(analysis),
            self._cross_source_reconciliation(analysis),
            self._provenance_completeness(analysis, ledger),
        ]
        # The run-level stages are only meaningful after the AI has run and the
        # request has been answered.  They are never evaluated before that.
        if ai is not None or ai_status is not None or ai_requested is not None:
            stages.append(
                self._ai_participation(
                    ai,
                    ai_status=ai_status,
                    ai_mode=ai_mode,
                    requested=ai_requested,
                    required=ai_required,
                )
            )
        delivered = _delivered_comparisons(generation, report_content)
        stages.append(
            self._request_fulfillment(
                [analysis] if analysis is not None else [],
                request=request,
                comparison_count=self._comparison_count(analysis),
                delivered=delivered,
                delivered_rankings=_delivered_rankings(generation, report_content),
                finalized=generation is not None,
            )
        )
        if specification is not None or generation is not None:
            stages.append(self._output_format(specification, generation))
            stages.append(self._document_integrity(generation))
            stages.append(self._report_completeness(specification, generation))
        request_stage = next(
            (item for item in stages if item.stage is GateStage.REQUEST_FULFILLMENT),
            None,
        )
        validity = _build_validity(
            [analysis] if analysis is not None else [],
            generation=generation,
            request_stage=request_stage,
        )
        report = QualityGateReport(
            stages=stages,
            provenance=ledger,
            source=str(source) if source else "",
            output_path=(
                str(getattr(generation, "output_path", "") or "")
                if generation is not None
                else str(getattr(specification, "output_path", "") or "")
            ),
            generated_at=datetime.now().isoformat(timespec="seconds"),
            finalized=generation is not None,
            validity=validity,
        )
        if pre_production is not None:
            report.pre_production = (
                pre_production.to_dict()
                if hasattr(pre_production, "to_dict")
                else dict(pre_production)
            )
        return report

    def evaluate_folder(
        self,
        result: Any,
        *,
        specification: Any = None,
        generation: Any = None,
        ai: Any = None,
        ai_status: str | None = None,
        ai_mode: str | None = None,
        ai_requested: bool | None = None,
        ai_required: bool = False,
        request: str | None = None,
        pre_production: Any = None,
        source_integrity: bool | None = None,
        report_content: Any = None,
    ) -> QualityGateReport:
        """Evaluate a multi-file folder run with the same stage vocabulary."""

        outcomes = [
            item
            for item in getattr(result, "files", []) or []
            if getattr(item, "analysis", None) is not None
        ]
        named_reports = [
            (
                str(getattr(item, "name", "") or getattr(item, "path", "")),
                self.evaluate(
                    item.analysis,
                    source_path=getattr(item, "path", None),
                    provenance=getattr(item.analysis, "provenance", None),
                ),
            )
            for item in outcomes
        ]

        merged = ProvenanceLedger(
            filename=Path(str(getattr(result, "folder", ""))).name,
            source_path=str(getattr(result, "folder", "") or ""),
        )
        for index, (_, sub_report) in enumerate(named_reports, start=1):
            if sub_report.provenance is None:
                continue
            key_map = {
                record.key: f"{index}.{record.key}"
                for record in sub_report.provenance.records
            }
            for record in sub_report.provenance.records:
                merged.records.append(
                    replace(
                        record,
                        key=key_map[record.key],
                        related_records=[
                            key_map.get(item, item) for item in record.related_records
                        ],
                    )
                )

        from local_office_ai.quality.provenance import (
            add_indicator_provenance,
            add_ranking_provenance,
        )

        add_indicator_provenance(merged, getattr(result, "indicator_periods", None))
        add_ranking_provenance(merged, getattr(result, "ranking", None))

        analyses = [item.analysis for item in outcomes]
        stages: list[GateStageResult] = []
        for stage in STAGE_ORDER[:-3]:
            if stage is GateStage.CROSS_SOURCE_RECONCILIATION:
                stages.append(
                    self._cross_source_stage(getattr(result, "duplicate_control", None))
                )
            elif stage is GateStage.PROVENANCE_COMPLETENESS:
                stages.append(
                    self._provenance_stage(
                        merged,
                        has_primary=any(
                            getattr(item.analysis, "primary_table", None) is not None
                            for item in outcomes
                        ),
                    )
                )
            elif stage is GateStage.AI_PARTICIPATION:
                stages.append(
                    self._ai_participation(
                        ai if ai is not None else getattr(result, "ai", None),
                        ai_status=ai_status or getattr(result, "ai_status", None),
                        ai_mode=ai_mode or getattr(result, "ai_mode", None),
                        requested=ai_requested,
                        required=ai_required,
                    )
                )
            elif stage is GateStage.SOURCE_INTEGRITY:
                stages.append(self._source_integrity(None, None, source_integrity))
            elif stage is GateStage.REQUEST_FULFILLMENT:
                stages.append(
                    self._request_fulfillment(
                        analyses,
                        request=request if request is not None else getattr(result, "request", ""),
                        comparison_count=self._comparison_count(result),
                        delivered=_delivered_comparisons(generation, report_content),
                        delivered_rankings=_delivered_rankings(generation, report_content),
                        ranking_available=len(
                            getattr(getattr(result, "ranking", None), "ranked", []) or []
                        ),
                        finalized=generation is not None,
                    )
                )
            else:
                stages.append(self._merge_stage(stage, named_reports))

        failed_files = [
            item
            for item in getattr(result, "files", []) or []
            if getattr(item, "status", "") not in {"تحلیل شد", "خوانده شد"}
        ]
        if failed_files:
            source_stage = stages[0]
            findings = list(source_stage.checks)
            findings.extend(
                _finding(
                    "folder-file-failed",
                    GateStatus.WARNING,
                    f"{getattr(item, 'name', '')}: {getattr(item, 'error', 'تحلیل نشد')}",
                    location=str(getattr(item, "path", "") or ""),
                )
                for item in failed_files
            )
            stages[0] = replace(
                source_stage,
                status=worst_status([source_stage.status, GateStatus.WARNING]),
                summary=f"{len(outcomes)} فایل تحلیل شد و {len(failed_files)} فایل ناموفق بود.",
                checks=findings,
            )

        output_path = str(
            getattr(generation, "output_path", "") or getattr(result, "output_path", "") or ""
        )
        finalized = generation is not None or bool(output_path)
        if specification is None and generation is None and output_path:
            from local_office_ai.reporting import (
                OutputFormat,
                ReportGenerationResult,
                ReportSpecification,
            )

            specification = ReportSpecification(OutputFormat.XLSX, Path(output_path))
            generation = ReportGenerationResult(
                output_path=Path(output_path),
                output_format=OutputFormat.XLSX,
                writer=OutputFormat.XLSX.writer_name,
                content_validated=True,
            )
        if finalized:
            stages.append(self._output_format(specification, generation))
            stages.append(self._document_integrity(generation))
            stages.append(self._report_completeness(specification, generation))

        request_stage = next(
            (item for item in stages if item.stage is GateStage.REQUEST_FULFILLMENT),
            None,
        )
        validity = _build_validity(
            analyses,
            generation=generation,
            request_stage=request_stage,
            output_path=output_path,
        )
        report = QualityGateReport(
            stages=stages,
            provenance=merged,
            source=str(getattr(result, "folder", "") or ""),
            output_path=output_path,
            generated_at=datetime.now().isoformat(timespec="seconds"),
            finalized=finalized,
            validity=validity,
        )
        if pre_production is not None:
            report.pre_production = (
                pre_production.to_dict()
                if hasattr(pre_production, "to_dict")
                else dict(pre_production)
            )
        result.quality_gate = report
        return report

    @staticmethod
    def _comparison_count(result: Any) -> int:
        total = 0
        for name in ("indicator_periods", "multi_source"):
            payload = getattr(result, name, None)
            if payload is None:
                continue
            try:
                total += len(getattr(payload, "comparisons", []) or [])
            except TypeError:
                continue
        return total

    def _merge_stage(
        self,
        stage: GateStage,
        named_reports: list[tuple[str, QualityGateReport]],
    ) -> GateStageResult:
        if not named_reports:
            return _stage(
                stage,
                GateStatus.WARNING,
                "هیچ فایل قابل ارزیابی برای این مرحله وجود ندارد.",
            )
        results = [
            (name, report.stage(stage))
            for name, report in named_reports
            if report.stage(stage) is not None
        ]
        status = worst_status(item.status for _, item in results)
        checks: list[GateFinding] = []
        for name, item in results:
            if item.status is GateStatus.PASS:
                continue
            for check in item.checks:
                checks.append(
                    _finding(
                        check.code,
                        check.status,
                        f"{name}: {check.message}",
                        location=check.location,
                        affected=check.affected,
                        blocking=check.blocking,
                        evidence=check.evidence,
                    )
                )
        return _stage(
            stage,
            status,
            f"{len(results)} فایل در این مرحله ارزیابی شد.",
            checks=checks,
            evidence={
                "files": len(results),
                "statuses": {
                    status_value.value: sum(
                        1 for _, item in results if item.status is status_value
                    )
                    for status_value in GateStatus
                },
            },
        )

    # ------------------------------------------------------------------ #
    # 1. Source availability
    # ------------------------------------------------------------------ #
    def _source_availability(self, analysis: Any, source: Path | None) -> GateStageResult:
        meta = _meta(analysis)
        if source is None:
            return _stage(
                GateStage.SOURCE_AVAILABILITY,
                GateStatus.FAIL,
                "مسیر فایل منبع ثبت نشده است.",
                checks=[
                    _finding(
                        "source-path",
                        GateStatus.FAIL,
                        "مسیر فایل منبع در مدل تحلیل وجود ندارد.",
                        blocking=True,
                    )
                ],
                evidence={"path": ""},
            )
        if not source.exists():
            return _stage(
                GateStage.SOURCE_AVAILABILITY,
                GateStatus.FAIL,
                f"فایل منبع پیدا نشد: {source}",
                checks=[
                    _finding(
                        "source-missing",
                        GateStatus.FAIL,
                        "فایل منبع در زمان ارزیابی وجود ندارد.",
                        location=str(source),
                        blocking=True,
                    )
                ],
                evidence={"path": str(source)},
            )
        if not source.is_file():
            return _stage(
                GateStage.SOURCE_AVAILABILITY,
                GateStatus.FAIL,
                "مسیر منبع یک فایل نیست.",
                checks=[
                    _finding(
                        "source-not-file",
                        GateStatus.FAIL,
                        "مسیر منبع به یک فایل معمولی اشاره نمی‌کند.",
                        location=str(source),
                        blocking=True,
                    )
                ],
                evidence={"path": str(source)},
            )
        size = int(getattr(meta, "size_bytes", 0) or 0)
        sha = _text(getattr(meta, "sha256", ""))
        if size <= 0:
            return _stage(
                GateStage.SOURCE_AVAILABILITY,
                GateStatus.FAIL,
                "فایل منبع خالی است.",
                checks=[
                    _finding(
                        "source-empty",
                        GateStatus.FAIL,
                        "حجم فایل منبع صفر است.",
                        location=str(source),
                        blocking=True,
                    )
                ],
                evidence={"path": str(source), "size_bytes": size},
            )
        checks: list[GateFinding] = []
        status = GateStatus.PASS
        if not sha:
            status = GateStatus.WARNING
            checks.append(
                _finding(
                    "source-hash",
                    GateStatus.WARNING,
                    "اثر انگشت SHA-256 فایل منبع ثبت نشده است.",
                    location=str(source),
                )
            )
        return _stage(
            GateStage.SOURCE_AVAILABILITY,
            status,
            "فایل منبع موجود و قابل دسترسی است.",
            checks=checks,
            evidence={"path": str(source), "size_bytes": size, "sha256": sha},
        )

    # ------------------------------------------------------------------ #
    # 2. File readability
    # ------------------------------------------------------------------ #
    def _source_integrity(
        self,
        analysis: Any,
        source: Path | None,
        source_integrity: bool | None,
    ) -> GateStageResult:
        expected = _text(getattr(_meta(analysis), "sha256", ""))
        actual = ""
        if source_integrity is None and expected and source is not None and source.is_file():
            actual = _sha256(source)
            source_integrity = actual == expected
        evidence = {
            "path": str(source) if source is not None else "",
            "expected_sha256": expected,
            "actual_sha256": actual,
            "input_unchanged": source_integrity,
        }
        if source_integrity is None:
            return _stage(
                GateStage.SOURCE_INTEGRITY,
                GateStatus.WARNING,
                "هش فایل منبع برای بررسی تغییرناپذیری در دسترس نبود.",
                checks=[
                    _finding(
                        "source-hash-unavailable",
                        GateStatus.WARNING,
                        "مقدار SHA-256 منبع ثبت نشده است؛ تغییرناپذیری قابل اثبات نیست.",
                        location=str(source) if source is not None else "",
                    )
                ],
                evidence=evidence,
            )
        if source_integrity:
            return _stage(
                GateStage.SOURCE_INTEGRITY,
                GateStatus.PASS,
                "فایل منبع پس از پردازش تغییر نکرده است.",
                evidence={**evidence, "source_integrity": "PASS"},
            )
        return _stage(
            GateStage.SOURCE_INTEGRITY,
            GateStatus.FAIL,
            "فایل منبع پس از پردازش تغییر کرده است؛ گزارش معتبر نیست.",
            checks=[
                _finding(
                    "source-changed",
                    GateStatus.FAIL,
                    "مقدار SHA-256 فعلی با مقدار ثبت‌شده هنگام خواندن فایل یکسان نیست.",
                    location=str(source) if source is not None else "",
                )
            ],
            evidence={**evidence, "source_integrity": "FAIL"},
        )

    def _file_readability(self, analysis: Any) -> GateStageResult:
        meta = _meta(analysis)
        sheets = list(getattr(meta, "sheets", []) or []) if meta is not None else []
        if meta is None:
            return _stage(
                GateStage.FILE_READABILITY,
                GateStatus.FAIL,
                "فراداده فایل خوانده نشد.",
                checks=[
                    _finding(
                        "metadata",
                        GateStatus.FAIL,
                        "مدل فایل (فراداده) وجود ندارد.",
                        blocking=True,
                    )
                ],
            )
        if not sheets:
            return _stage(
                GateStage.FILE_READABILITY,
                GateStatus.FAIL,
                "هیچ برگه‌ای خوانده نشد.",
                checks=[
                    _finding(
                        "sheets",
                        GateStatus.FAIL,
                        "فایل باز شد اما هیچ برگه قابل خواندن ندارد.",
                        blocking=True,
                    )
                ],
            )
        error_cells = int(getattr(meta, "total_error_cells", 0) or 0)
        warnings = list(getattr(analysis, "warnings", []) or [])
        read_warnings = [
            item
            for item in warnings
            if any(
                marker in item
                for marker in ("قفل موقت", "ماکرو", "پیوند خارجی", "خوانده می‌شوند")
            )
        ]
        checks: list[GateFinding] = []
        status = GateStatus.PASS
        if error_cells:
            status = GateStatus.WARNING
            checks.append(
                _finding(
                    "error-cells",
                    GateStatus.WARNING,
                    f"{error_cells} سلول خطای فرمول در فایل خوانده شد.",
                    affected=error_cells,
                )
            )
        if read_warnings:
            status = worst_status([status, GateStatus.WARNING])
            checks.append(
                _finding(
                    "read-warning",
                    GateStatus.WARNING,
                    "هنگام خواندن برگه‌ها هشدار ثبت شد.",
                    affected=len(read_warnings),
                    evidence={"warnings": read_warnings[:20]},
                )
            )
        return _stage(
            GateStage.FILE_READABILITY,
            status,
            f"{len(sheets)} برگه خوانده شد.",
            checks=checks,
            evidence={
                "sheets": len(sheets),
                "error_cells": error_cells,
                "read_warnings": read_warnings[:20],
            },
        )

    # ------------------------------------------------------------------ #
    # 3. Extraction completeness
    # ------------------------------------------------------------------ #
    def _extraction_completeness(self, analysis: Any) -> GateStageResult:
        extraction = getattr(analysis, "extraction", None)
        if extraction is None:
            return _stage(
                GateStage.EXTRACTION_COMPLETENESS,
                GateStatus.FAIL,
                "مدل استخراج ساخته نشد.",
                checks=[
                    _finding(
                        "extraction-missing",
                        GateStatus.FAIL,
                        "هیچ مدل استخراجی برای جدول‌ها وجود ندارد.",
                        blocking=True,
                    )
                ],
            )
        sheets = list(getattr(extraction, "sheets", []) or [])
        meta_sheets = list(getattr(_meta(analysis), "sheets", []) or [])
        if meta_sheets and not sheets:
            return _stage(
                GateStage.EXTRACTION_COMPLETENESS,
                GateStatus.FAIL,
                "مدل استخراج هیچ برگه‌ای ندارد.",
                checks=[
                    _finding(
                        "extraction-sheets",
                        GateStatus.FAIL,
                        "برگه‌های خوانده‌شده در مدل استخراج حاضر نیستند.",
                        blocking=True,
                    )
                ],
                evidence={"workbook_sheets": len(meta_sheets), "extracted_sheets": 0},
            )

        blocks = [block for sheet in sheets for block in getattr(sheet, "blocks", [])]
        truncated = [block for block in blocks if getattr(block, "cells_truncated", False)]
        checks: list[GateFinding] = []
        status = GateStatus.PASS
        if not blocks:
            status = GateStatus.WARNING
            checks.append(
                _finding(
                    "no-block",
                    GateStatus.WARNING,
                    "هیچ بلوک داده‌ای استخراج نشد؛ گزارش فقط ساختار فایل را نشان می‌دهد.",
                )
            )
        if truncated:
            status = worst_status([status, GateStatus.WARNING])
            checks.append(
                _finding(
                    "cells-truncated",
                    GateStatus.WARNING,
                    f"{len(truncated)} بلوک به سقف ذخیره سلول رسیده است.",
                    affected=len(truncated),
                    evidence={"blocks": [getattr(item, "block_id", "") for item in truncated]},
                )
            )
        missing_sheets = sorted(
            {getattr(item, "title", "") for item in meta_sheets}
            - {getattr(item, "name", "") for item in sheets}
        )
        if missing_sheets:
            status = worst_status([status, GateStatus.WARNING])
            checks.append(
                _finding(
                    "missing-sheet",
                    GateStatus.WARNING,
                    f"{len(missing_sheets)} برگه در مدل استخراج غایب است.",
                    affected=len(missing_sheets),
                    evidence={"sheets": missing_sheets},
                )
            )
        return _stage(
            GateStage.EXTRACTION_COMPLETENESS,
            status,
            f"{len(sheets)} برگه و {len(blocks)} بلوک استخراج شد.",
            checks=checks,
            evidence={
                "sheets": len(sheets),
                "blocks": len(blocks),
                "truncated_blocks": len(truncated),
                "missing_sheets": missing_sheets,
            },
        )

    # ------------------------------------------------------------------ #
    # 4. Block detection
    # ------------------------------------------------------------------ #
    def _block_detection(self, analysis: Any) -> GateStageResult:
        extraction = getattr(analysis, "extraction", None)
        if extraction is None:
            return _stage(
                GateStage.BLOCK_DETECTION,
                GateStatus.FAIL,
                "برای تشخیص بلوک، مدل استخراج لازم است.",
                checks=[
                    _finding(
                        "detection-unavailable",
                        GateStatus.FAIL,
                        "مدل استخراج موجود نیست.",
                        blocking=True,
                    )
                ],
            )
        intelligence = getattr(analysis, "intelligence", None)
        if intelligence is None:
            return _stage(
                GateStage.BLOCK_DETECTION,
                GateStatus.FAIL,
                "هوش ساختاری فایل ساخته نشد.",
                checks=[
                    _finding(
                        "intelligence-missing",
                        GateStatus.FAIL,
                        "خروجی تحلیل ساختار برگه‌ها وجود ندارد.",
                        blocking=True,
                    )
                ],
            )
        blocks = [
            block
            for sheet in getattr(extraction, "sheets", []) or []
            for block in getattr(sheet, "blocks", []) or []
        ]
        checks: list[GateFinding] = []
        status = GateStatus.PASS
        if not blocks:
            status = GateStatus.WARNING
            checks.append(
                _finding(
                    "blocks-none",
                    GateStatus.WARNING,
                    "بلوک داده‌ای تشخیص داده نشد.",
                )
            )
        incomplete = [
            block
            for block in blocks
            if not getattr(block, "boundaries", None)
            or not getattr(block, "header_rows", None)
            or not getattr(block, "columns", None)
        ]
        if incomplete:
            status = worst_status([status, GateStatus.WARNING])
            checks.append(
                _finding(
                    "blocks-incomplete",
                    GateStatus.WARNING,
                    f"{len(incomplete)} بلوک مرز، سرستون یا ستون کامل ندارد.",
                    affected=len(incomplete),
                )
            )
        primary = getattr(analysis, "primary_table", None)
        return _stage(
            GateStage.BLOCK_DETECTION,
            status,
            f"{len(blocks)} بلوک با مرز مشخص تشخیص داده شد.",
            checks=checks,
            evidence={
                "blocks": len(blocks),
                "incomplete": len(incomplete),
                "primary": _text(getattr(primary, "address", "")) if primary else "",
            },
        )

    # ------------------------------------------------------------------ #
    # 5. Period identification
    # ------------------------------------------------------------------ #
    def _period_identification(self, analysis: Any) -> GateStageResult:
        extraction = getattr(analysis, "extraction", None)
        if extraction is None:
            return _stage(
                GateStage.PERIOD_IDENTIFICATION,
                GateStatus.WARNING,
                "شواهد دوره بدون مدل استخراج قابل ارزیابی نیست.",
            )
        statuses: list[tuple[str, str]] = [
            ("workbook", _text(getattr(extraction, "period_status", "")))
        ]
        for sheet in getattr(extraction, "sheets", []) or []:
            statuses.append((_text(getattr(sheet, "name", "")), _text(getattr(sheet, "period_status", ""))))
            for block in getattr(sheet, "blocks", []) or []:
                statuses.append(
                    (
                        _text(getattr(block, "block_id", "")),
                        _text(getattr(block, "period_status", "")),
                    )
                )
        conflicts = [(name, value) for name, value in statuses if value == "conflicting"]
        detected = [name for name, value in statuses if value == "detected"]
        integration = getattr(analysis, "integration", None)
        if conflicts:
            return _stage(
                GateStage.PERIOD_IDENTIFICATION,
                GateStatus.FAIL,
                f"{len(conflicts)} منبع دوره متناقض دارد.",
                checks=[
                    _finding(
                        "period-conflict",
                        GateStatus.FAIL,
                        "شواهد دوره با یکدیگر هم‌خوان نیستند و هیچ منبعی بر دیگری ترجیح داده نشد.",
                        affected=len(conflicts),
                        evidence={"sources": [name for name, _ in conflicts][:20]},
                    )
                ],
                evidence={"conflicts": [name for name, _ in conflicts], "detected": detected},
            )
        if detected:
            checks: list[GateFinding] = []
            status = GateStatus.PASS
            if integration is not None and int(getattr(integration, "mismatched_cells", 0) or 0) > 0:
                status = GateStatus.WARNING
                checks.append(
                    _finding(
                        "period-verification",
                        GateStatus.WARNING,
                        f"{int(getattr(integration, 'mismatched_cells', 0) or 0)} سلول دوره با جمع اعلامی هم‌خوان نیست.",
                        affected=int(getattr(integration, "mismatched_cells", 0) or 0),
                    )
                )
            return _stage(
                GateStage.PERIOD_IDENTIFICATION,
                status,
                f"{len(detected)} منبع دوره شناسایی شد.",
                checks=checks,
                evidence={"periods": list(getattr(extraction, "periods", []) or []), "detected": detected},
            )
        required = integration is not None and bool(getattr(integration, "series", None))
        if required:
            return _stage(
                GateStage.PERIOD_IDENTIFICATION,
                GateStatus.WARNING,
                "دوره ماهانه لازم است اما شواهد کافی برای شناسایی آن پیدا نشد.",
                checks=[
                    _finding(
                        "period-missing",
                        GateStatus.WARNING,
                        "ماتریس دوره وجود دارد ولی برچسب دوره معتبر شناسایی نشد.",
                    )
                ],
                evidence={"integration_periods": list(getattr(integration, "periods", []) or [])},
            )
        return _stage(
            GateStage.PERIOD_IDENTIFICATION,
            GateStatus.PASS,
            "این فایل به دوره گزارش نیاز ندارد؛ دوره‌ای جعل نشد.",
            evidence={"periods": [], "required": False},
        )

    # ------------------------------------------------------------------ #
    # 6. Semantic classification
    # ------------------------------------------------------------------ #
    def _semantic_classification(self, analysis: Any) -> GateStageResult:
        semantics = getattr(analysis, "semantics", None)
        if semantics is None:
            return _stage(
                GateStage.SEMANTIC_CLASSIFICATION,
                GateStatus.FAIL,
                "طبقه‌بندی معنایی انجام نشد.",
                checks=[
                    _finding(
                        "semantics-missing",
                        GateStatus.FAIL,
                        "هیچ نقش معنایی برای فیلدها ثبت نشده است.",
                        blocking=True,
                    )
                ],
            )
        blocks = list(getattr(semantics, "blocks", []) or [])
        fields = [field for block in blocks for field in getattr(block, "columns", []) or []]
        unknown = [field for field in fields if _text(getattr(getattr(field, "role", ""), "value", getattr(field, "role", ""))) == "unknown"]
        checks: list[GateFinding] = []
        status = GateStatus.PASS
        if not blocks:
            status = GateStatus.WARNING
            checks.append(
                _finding(
                    "semantics-empty",
                    GateStatus.WARNING,
                    "بلوکی برای طبقه‌بندی معنایی وجود نداشت.",
                )
            )
        elif fields and len(unknown) == len(fields):
            status = GateStatus.WARNING
            checks.append(
                _finding(
                    "semantics-all-unknown",
                    GateStatus.WARNING,
                    "همه فیلدها نقش «نامشخص» گرفتند.",
                    affected=len(unknown),
                )
            )
        return _stage(
            GateStage.SEMANTIC_CLASSIFICATION,
            status,
            f"{len(fields)} فیلد طبقه‌بندی شد.",
            checks=checks,
            evidence={
                "blocks": len(blocks),
                "fields": len(fields),
                "unknown": len(unknown),
                "roles": semantics.role_counts() if hasattr(semantics, "role_counts") else {},
            },
        )

    # ------------------------------------------------------------------ #
    # 7. Data quality
    # ------------------------------------------------------------------ #
    def _data_quality(self, analysis: Any) -> GateStageResult:
        quality = getattr(analysis, "quality", None)
        if quality is None:
            return _stage(
                GateStage.DATA_QUALITY,
                GateStatus.FAIL,
                "بررسی کیفیت داده اجرا نشد.",
                checks=[
                    _finding(
                        "quality-missing",
                        GateStatus.FAIL,
                        "هیچ یافته کیفیت داده‌ای ثبت نشده است.",
                    )
                ],
            )
        status = status_of(getattr(quality, "status", None)) or GateStatus.WARNING
        findings = list(getattr(quality, "findings", []) or [])
        checks = [
            _finding(
                item.code,
                status_of(getattr(item, "status", None)) or GateStatus.WARNING,
                item.message,
                location="|".join(
                    part
                    for part in (
                        _text(getattr(item, "sheet", "")),
                        _text(getattr(item, "block", "")),
                        _text(getattr(item, "address", "")),
                    )
                    if part
                ),
                affected=int(getattr(item, "count", 0) or 0),
            )
            for item in findings
            if status_of(getattr(item, "status", None)) is not GateStatus.PASS
        ]
        if not findings:
            status = worst_status([status, GateStatus.WARNING])
            checks.append(
                _finding(
                    "quality-empty",
                    GateStatus.WARNING,
                    "هیچ بررسی کیفیت داده‌ای ثبت نشد.",
                )
            )
        legacy = list(getattr(analysis, "validation", []) or [])
        legacy_failures = [
            item
            for item in legacy
            if status_of(getattr(item, "status", None)) is GateStatus.FAIL
        ]
        # The legacy checklist is evidence for this stage. Its structural checks
        # duplicate the dedicated extraction/block stages and keep their own
        # thresholds, so they do not override this stage's semantic quality status.
        return _stage(
            GateStage.DATA_QUALITY,
            status,
            f"کیفیت داده: {getattr(getattr(quality, 'status', ''), 'value', getattr(quality, 'status', ''))}",
            checks=checks,
            evidence={
                "counts": quality.counts() if hasattr(quality, "counts") else {},
                "findings": len(findings),
                "legacy_checks": len(legacy),
                "legacy_failures": [
                    str(getattr(item, "code", "") or "") for item in legacy_failures
                ],
            },
        )

    # ------------------------------------------------------------------ #
    # 8. Statistical validity
    # ------------------------------------------------------------------ #
    def _statistical_validity(self, analysis: Any) -> GateStageResult:
        report = getattr(analysis, "statistical_reconciliation", None)
        if report is None:
            return _stage(
                GateStage.STATISTICAL_VALIDITY,
                GateStatus.WARNING,
                "تطبیق آماری اجرا نشد.",
                checks=[
                    _finding(
                        "statistics-missing",
                        GateStatus.WARNING,
                        "هیچ شواهد تطبیق آماری وجود ندارد.",
                    )
                ],
            )
        reconciliations = list(getattr(report, "reconciliations", []) or [])
        relevant = [
            item
            for item in reconciliations
            if getattr(item, "expected", None) is not None
        ]
        items = (
            relevant
            + list(getattr(report, "comparisons", []) or [])
            + list(getattr(report, "averages", []) or [])
        )
        statuses = [status_of(getattr(item, "status", None)) for item in items]
        warnings = list(getattr(report, "warnings", []) or [])
        component_set = getattr(analysis, "component_set", None)
        unresolved_components = list(
            getattr(component_set, "non_additive_decisions", []) or []
        )
        audits = [
            item
            for item in getattr(analysis, "audits", []) or []
            if status_of(getattr(item, "status", None)) is GateStatus.FAIL
        ]
        checks: list[GateFinding] = []
        for item in items:
            item_status = status_of(getattr(item, "status", None)) or GateStatus.WARNING
            if item_status is GateStatus.PASS:
                continue
            checks.append(
                _finding(
                    _text(getattr(item, "kind", "reconciliation")),
                    item_status,
                    _text(getattr(item, "explanation", "تطبیق آماری نیازمند بررسی است."))
                    or "تطبیق آماری نیازمند بررسی است.",
                    location=_text(getattr(item, "sheet", "")),
                )
            )
        for decision in unresolved_components:
            checks.append(
                _finding(
                    "component_set_unresolved",
                    GateStatus.WARNING,
                    (
                        f"مجموعه اجزای معتبر ستون «{_text(getattr(decision, 'measure_header', ''))}» "
                        "حل‌نشده است؛ جمع/میانگین/سهم آن به‌عنوان مقدار معتبر منتشر نشد."
                    ),
                    location=(
                        f"{_text(getattr(decision, 'sheet', ''))}!"
                        f"{_text(getattr(decision, 'block', ''))}"
                    ),
                )
            )
        for audit in audits:
            checks.append(
                _finding(
                    "declared-total-audit",
                    GateStatus.FAIL,
                    f"جمع اعلامی «{_text(getattr(audit, 'label', ''))}» با مقدار محاسبه‌شده برابر نیست.",
                    location=_text(getattr(getattr(audit, "declared_source", None), "address", "")),
                )
            )
        # "No justifiable total relation was found" only says the workbook does
        # not declare a total to validate.  It is not a defect of the data.
        informational = "رابطه جمع قابل توجیهی"
        substantive_warnings = [
            warning for warning in warnings if informational not in _text(warning)
        ]
        for warning in substantive_warnings:
            checks.append(
                _finding(
                    "reconciliation-warning",
                    GateStatus.WARNING,
                    _text(warning),
                )
            )
        if (
            not items
            and not substantive_warnings
            and not audits
            and not unresolved_components
        ):
            return _stage(
                GateStage.STATISTICAL_VALIDITY,
                GateStatus.PASS,
                "رابطه آماری قابل تأییدی در فایل اعلام نشده است؛ مقداری ساخته نشد.",
                evidence={"records": 0, "advisory": len(warnings)},
            )
        status = worst_status(
            statuses
            + ([GateStatus.WARNING] if substantive_warnings else [])
            + ([GateStatus.WARNING] if unresolved_components else [])
            + ([GateStatus.FAIL] if audits else [])
        )
        summary = (
            f"{len(items)} رابطه آماری بررسی شد."
            if items
            else "تطبیق آماری هشدار ثبت کرد."
        )
        return _stage(
            GateStage.STATISTICAL_VALIDITY,
            status,
            summary,
            checks=checks,
            evidence={
                "records": len(items),
                "reconciliations": len(reconciliations),
                "verified_reconciliations": len(relevant),
                "warnings": warnings[:20],
                "unresolved_component_sets": len(unresolved_components),
                "audit_mismatches": len(audits),
                "counts": report.counts() if hasattr(report, "counts") else {},
            },
        )

    # ------------------------------------------------------------------ #
    # 9. Duplicate and overlap detection
    # ------------------------------------------------------------------ #
    def _duplicate_detection(self, analysis: Any) -> GateStageResult:
        report = getattr(analysis, "duplicate_control", None)
        if report is None:
            return _stage(
                GateStage.DUPLICATE_DETECTION,
                GateStatus.FAIL,
                "کنترل تکرار و هم‌پوشانی اجرا نشد.",
                checks=[
                    _finding(
                        "duplicate-control-missing",
                        GateStatus.FAIL,
                        "هیچ گزارش کنترل تکرار وجود ندارد.",
                    )
                ],
            )
        groups = list(getattr(report, "duplicate_groups", []) or [])
        relations = list(getattr(report, "category_relations", []) or [])
        blocked = list(getattr(report, "blocked_decisions", []) or [])
        checks: list[GateFinding] = []
        status = GateStatus.PASS
        if groups:
            status = GateStatus.WARNING
            checks.append(
                _finding(
                    "duplicate-groups",
                    GateStatus.WARNING,
                    f"{len(groups)} گروه محتوای تکراری/خلاصه کپی‌شده شناسایی شد.",
                    affected=len(groups),
                )
            )
        if blocked:
            status = worst_status([status, GateStatus.WARNING])
            checks.append(
                _finding(
                    "blocked-aggregation",
                    GateStatus.WARNING,
                    f"{len(blocked)} تصمیم تجمیع مسدود شده است.",
                    affected=len(blocked),
                )
            )
        return _stage(
            GateStage.DUPLICATE_DETECTION,
            status,
            f"{len(groups)} گروه تکراری و {len(relations)} رابطه دسته ثبت شد.",
            checks=checks,
            evidence=report.counts() if hasattr(report, "counts") else {},
        )

    # ------------------------------------------------------------------ #
    # 10. Cross-source reconciliation
    # ------------------------------------------------------------------ #
    def _cross_source_reconciliation(self, analysis: Any) -> GateStageResult:
        return self._cross_source_stage(
            getattr(analysis, "duplicate_control", None)
        )

    def _cross_source_stage(self, duplicate_report: Any) -> GateStageResult:
        decisions = list(getattr(duplicate_report, "decisions", []) or []) if duplicate_report is not None else []
        cross = [item for item in decisions if getattr(item, "cross_source", False)]
        if not cross:
            return _stage(
                GateStage.CROSS_SOURCE_RECONCILIATION,
                GateStatus.PASS,
                "این تحلیل تک‌منبعی است؛ تجمیع بین‌فایلی انجام نشد.",
                evidence={"cross_source_decisions": 0},
            )
        statuses = [status_of(getattr(item, "status", None)) for item in cross]
        checks: list[GateFinding] = []
        for item in cross:
            item_status = status_of(getattr(item, "status", None)) or GateStatus.WARNING
            if item_status is GateStatus.PASS:
                continue
            checks.append(
                _finding(
                    "cross-source-decision",
                    item_status,
                    _text(getattr(item, "explanation", "تصمیم تجمیع بین منابع نیازمند بررسی است.")),
                    location="، ".join(sorted(str(source) for source in getattr(item, "sources", set()))),
                )
            )
        status = worst_status(statuses)
        if status is GateStatus.FAIL:
            # A blocked cross-file total is refused rather than silently summed.
            checks.append(
                _finding(
                    "cross-source-blocked",
                    GateStatus.FAIL,
                    "تجمیع بین منابع مسدود شده است؛ گزارش جمع بین‌فایلی را ادعا نمی‌کند.",
                    affected=len(cross),
                )
            )
        return _stage(
            GateStage.CROSS_SOURCE_RECONCILIATION,
            status,
            f"{len(cross)} تصمیم تجمیع بین منابع بررسی شد.",
            checks=checks,
            evidence={
                "cross_source_decisions": len(cross),
                "counts": {
                    status_value.value: sum(
                        1
                        for item in cross
                        if status_of(getattr(item, "status", None)) is status_value
                    )
                    for status_value in GateStatus
                },
            },
        )

    # ------------------------------------------------------------------ #
    # 11. Provenance completeness
    # ------------------------------------------------------------------ #
    def _provenance_completeness(self, analysis: Any, ledger: Any) -> GateStageResult:
        return self._provenance_stage(
            ledger,
            has_primary=getattr(analysis, "primary_table", None) is not None,
        )

    def _provenance_stage(self, ledger: Any, *, has_primary: bool) -> GateStageResult:
        important = list(getattr(ledger, "important_records", []) or [])
        if not important:
            if has_primary:
                return _stage(
                    GateStage.PROVENANCE_COMPLETENESS,
                    GateStatus.WARNING,
                    "جدول داده وجود دارد اما هیچ رکورد ردیابی برای مقدار مهم ساخته نشد.",
                    checks=[
                        _finding(
                            "provenance-empty",
                            GateStatus.WARNING,
                            "هیچ مقدار مهمی برای ردیابی ثبت نشد.",
                        )
                    ],
                    evidence=ledger.to_dict() if hasattr(ledger, "to_dict") else {},
                )
            return _stage(
                GateStage.PROVENANCE_COMPLETENESS,
                GateStatus.PASS,
                "مقدار عددی مهمی برای ردیابی وجود ندارد.",
                evidence=ledger.to_dict() if hasattr(ledger, "to_dict") else {},
            )
        status = ledger.status
        missing = ledger.missing_fields() if hasattr(ledger, "missing_fields") else {}
        checks: list[GateFinding] = []
        if status is GateStatus.FAIL:
            for field_name, keys in missing.items():
                checks.append(
                    _finding(
                        f"provenance-missing-{field_name}",
                        GateStatus.FAIL,
                        f"{len(keys)} مقدار مهم فیلد «{field_name}» را ندارد.",
                        affected=len(keys),
                        blocking=True,
                        evidence={"records": keys[:20]},
                    )
                )
            if getattr(ledger, "derived_without_sources", None):
                checks.append(
                    _finding(
                        "provenance-derived-sources",
                        GateStatus.FAIL,
                        "مقدار مشتق بدون منبع سلولی ثبت شده است.",
                        affected=len(ledger.derived_without_sources),
                        blocking=True,
                        evidence={"records": [item.key for item in ledger.derived_without_sources][:20]},
                    )
                )
        return _stage(
            GateStage.PROVENANCE_COMPLETENESS,
            status,
            f"{len(important)} مقدار مهم با شواهد منبع ثبت شد.",
            checks=checks,
            evidence=ledger.counts() if hasattr(ledger, "counts") else {},
        )

    # ------------------------------------------------------------------ #
    # 12. AI participation
    # ------------------------------------------------------------------ #
    def _ai_participation(
        self,
        ai: Any,
        *,
        ai_status: str | None = None,
        ai_mode: str | None = None,
        requested: bool | None = None,
        required: bool = False,
    ) -> GateStageResult:
        """Record whether the model really took part and how it ended.

        A model that was never requested is a clean PASS (offline/rule-based is
        a supported product mode).  A requested model that failed, produced only
        a partial answer, or stayed offline is a real failure of the intelligent
        analysis.  When the request explicitly required the model this stage
        fails as well, which makes the delivery ``PARTIALLY_COMPLETED`` instead
        of a successful intelligent analysis; it does not block the report.
        """

        status_value = ai_status if ai_status is not None else getattr(ai, "status", None)
        mode = ai_mode if ai_mode is not None else getattr(ai, "mode", "")
        model = _text(getattr(ai, "model", ""))
        error = _text(getattr(ai, "error", ""))
        telemetry = list(getattr(ai, "telemetry", []) or [])
        if requested is None:
            requested = bool(ai is not None or status_value)
        resolved = resolve_ai_status(status_value, requested=requested, mode=mode)
        evidence = {
            "ai_status": resolved,
            "ai_status_label": AI_STATUS_FA.get(resolved, resolved),
            "ai_status_en": AI_STATUS_EN.get(resolved, resolved),
            "requested": bool(requested),
            "required": bool(required),
            "mode": _text(mode),
            "model": model,
            "telemetry_calls": len(telemetry),
            "error": error,
        }
        checks: list[GateFinding] = []
        if resolved == AI_NOT_REQUESTED:
            if required:
                checks.append(
                    _finding(
                        "ai-required-not-run",
                        GateStatus.FAIL,
                        "تحلیل هوش مصنوعی الزامی بود اما اجرا نشد.",
                        evidence={"required": True},
                    )
                )
                return _stage(
                    GateStage.AI_PARTICIPATION,
                    GateStatus.FAIL,
                    "تحلیل هوش مصنوعی الزامی اجرا نشد؛ خروجی فقط قاعده‌محور است.",
                    checks=checks,
                    evidence=evidence,
                )
            return _stage(
                GateStage.AI_PARTICIPATION,
                GateStatus.PASS,
                "تحلیل مدل درخواست نشد؛ خروجی قاعده‌محور و آفلاین است.",
                evidence=evidence,
            )
        if resolved == AI_COMPLETED:
            checks.append(
                _finding(
                    "ai-completed",
                    GateStatus.PASS,
                    "مدل واقعاً اجرا شد و پاسخ کامل برگرداند.",
                    evidence={"model": model, "calls": len(telemetry)},
                )
            )
            return _stage(
                GateStage.AI_PARTICIPATION,
                GateStatus.PASS,
                "تحلیل هوش مصنوعی تکمیل شد.",
                checks=checks,
                evidence=evidence,
            )
        if resolved == AI_PARTIAL:
            checks.append(
                _finding(
                    "ai-partial",
                    GateStatus.FAIL if required else GateStatus.WARNING,
                    "بخشی از درخواست‌های مدل ناموفق یا ناقص بود.",
                    evidence={"model": model, "calls": len(telemetry), "required": bool(required)},
                )
            )
            return _stage(
                GateStage.AI_PARTICIPATION,
                GateStatus.FAIL if required else GateStatus.WARNING,
                (
                    "تحلیل هوش مصنوعی الزامی فقط جزئی انجام شد؛ گزارش تحلیل هوشمند کامل نیست."
                    if required
                    else "تحلیل هوش مصنوعی جزئی بود؛ گزارش تحلیل هوشمند کامل نیست."
                ),
                checks=checks,
                evidence=evidence,
            )
        if resolved == AI_OFFLINE_ONLY:
            checks.append(
                _finding(
                    "ai-offline",
                    GateStatus.FAIL if required else GateStatus.WARNING,
                    "مدل درخواست شد اما فقط خروجی قاعده‌محور/آفلاین تولید شد.",
                    evidence={"required": bool(required)},
                )
            )
            return _stage(
                GateStage.AI_PARTICIPATION,
                GateStatus.FAIL if required else GateStatus.WARNING,
                (
                    "تحلیل هوش مصنوعی الزامی به خروجی آفلاین محدود شد."
                    if required
                    else "خروجی فقط قاعده‌محور/آفلاین است."
                ),
                checks=checks,
                evidence=evidence,
            )
        # AI_FAILED
        # AI_PARTICIPATION is not a critical data stage.  A required-AI failure
        # is reported as a partial delivery (never as a successful intelligent
        # analysis) instead of blocking the whole report.
        checks.append(
            _finding(
                "ai-failed",
                GateStatus.FAIL,
                "تحلیل هوش مصنوعی ناموفق بود" + (f": {error}" if error else "."),
                blocking=False,
                evidence={"model": model, "required": bool(required)},
            )
        )
        return _stage(
            GateStage.AI_PARTICIPATION,
            GateStatus.FAIL,
            (
                "تحلیل هوش مصنوعی الزامی ناموفق بود؛ گزارش تحلیل هوشمند موفق نیست."
                if required
                else "تحلیل هوش مصنوعی ناموفق بود؛ خروجی قاعده‌محور جایگزین شد."
            ),
            checks=checks,
            evidence=evidence,
        )

    # ------------------------------------------------------------------ #
    # 13. Request fulfillment
    # ------------------------------------------------------------------ #
    def _request_fulfillment(
        self,
        analyses: list[Any],
        *,
        request: str | None = None,
        comparison_count: int = 0,
        delivered: list[Any] | None = None,
        delivered_rankings: list[Any] | None = None,
        ranking_available: int = 0,
        finalized: bool = False,
    ) -> GateStageResult:
        """Check that the user's actual request produced a delivered answer.

        A successful extraction is not a fulfilled comparison request, and an
        internal calculation is not delivery either.  When the request names a
        comparison, the comparison must appear in the report content or the
        final artifact; otherwise this stage fails so the delivery cannot be
        reported as ``COMPLETED``.  A ranking request behaves the same way: a
        descriptive statistic is not a ranking, so a missing ranking is a
        failure, not a warning.
        """

        from local_office_ai.ai.request_analyzer import (
            SCOPE_COMPARISON,
            SCOPE_RANKING,
            SCOPE_TREND,
            RequestAnalyzer,
        )
        from local_office_ai.reporting.delivery import covers_expected

        delivered = list(delivered or [])
        delivered_rankings = list(delivered_rankings or [])
        analyses = [item for item in analyses or [] if item is not None]
        intent = None
        for analysis in analyses:
            candidate = getattr(analysis, "request_intent", None)
            if candidate is not None and _text(getattr(candidate, "text", "")).strip():
                intent = candidate
                break
        text = _text(request).strip() or _text(getattr(intent, "text", "")).strip()
        answers = [
            answer
            for analysis in analyses
            for answer in (getattr(analysis, "request_answers", []) or [])
        ]
        kinds = {_text(getattr(answer, "kind", "")) for answer in answers}
        if intent is None and text:
            intent = RequestAnalyzer().parse(text)
        scopes = list(getattr(intent, "scopes", []) or [])
        years = list(getattr(intent, "years", []) or [])
        requested_metrics = list(getattr(intent, "requested_metrics", []) or [])
        matched_metrics = list(getattr(intent, "matched_metrics", []) or [])
        indicator_comparisons = 0
        for analysis in analyses:
            payload = getattr(analysis, "indicator_periods", None)
            if payload is not None:
                indicator_comparisons += _count(getattr(payload, "comparisons", None))
        expected_comparisons = _expected_comparisons(analyses)

        evidence = {
            "request": text,
            "scopes": scopes,
            "years": years,
            "answer_kinds": sorted(kind for kind in kinds if kind),
            "answers": len(answers),
            "comparison_count": int(comparison_count),
            "indicator_comparisons": indicator_comparisons,
            "expected_comparisons": len(expected_comparisons),
            "delivered_comparisons": len(delivered),
            "finalized": bool(finalized),
            "requested_metrics": requested_metrics,
            "matched_metrics": matched_metrics,
        }
        if not text:
            return _stage(
                GateStage.REQUEST_FULFILLMENT,
                GateStatus.PASS,
                "درخواست مشخصی ثبت نشد؛ تحلیل استاندارد انجام شد.",
                evidence=evidence,
            )
        if not analyses:
            return _stage(
                GateStage.REQUEST_FULFILLMENT,
                GateStatus.WARNING,
                "درخواست ثبت شد اما هیچ تحلیل داده‌ای برای پاسخ به آن وجود ندارد.",
                checks=[
                    _finding(
                        "request-no-data",
                        GateStatus.WARNING,
                        "هیچ فایل داده‌ای برای پاسخ به درخواست تحلیل نشد.",
                    )
                ],
                evidence=evidence,
            )

        checks: list[GateFinding] = []
        status = GateStatus.PASS
        wants_comparison = SCOPE_COMPARISON in scopes or len(years) >= 2
        computed_comparisons = int(comparison_count) + indicator_comparisons
        if wants_comparison:
            multi_source = len(analyses) > 1
            if multi_source:
                covered = bool(delivered)
                missing: list[str] = []
            elif expected_comparisons:
                covered, missing = covers_expected(expected_comparisons, delivered)
            elif intent is not None and years:
                # The request named periods but no comparison could be built.
                # A different table in the artifact must not satisfy it.
                covered = False
                missing = []
            else:
                covered = bool(delivered)
                missing = []
            if covered and finalized:
                checks.append(
                    _finding(
                        "request-comparison",
                        GateStatus.PASS,
                        "مقایسه درخواستی در محتوای گزارش نهایی تحویل شد.",
                        evidence={
                            "delivered": len(delivered),
                            "expected": len(expected_comparisons),
                        },
                    )
                )
            elif covered and not finalized:
                status = worst_status([status, GateStatus.WARNING])
                checks.append(
                    _finding(
                        "request-comparison-pending",
                        GateStatus.WARNING,
                        "مقایسه در محتوای گزارش وجود دارد اما فایل نهایی هنوز تولید نشده است.",
                        evidence={"delivered": len(delivered)},
                    )
                )
            elif computed_comparisons and not finalized:
                status = worst_status([status, GateStatus.WARNING])
                checks.append(
                    _finding(
                        "request-comparison-pending",
                        GateStatus.WARNING,
                        "مقایسه محاسبه شد اما گزارش نهایی هنوز تولید نشده است؛ "
                        "تحویل آن پس از ساخت خروجی بررسی می‌شود.",
                        evidence={"computed": computed_comparisons},
                    )
                )
            elif computed_comparisons and finalized:
                status = GateStatus.FAIL
                checks.append(
                    _finding(
                        "request-comparison-not-delivered",
                        GateStatus.FAIL,
                        "مقایسه محاسبه شد اما در محتوای گزارش نهایی وجود ندارد.",
                        affected=len(missing),
                        evidence={"missing": missing[:20], "years": years},
                    )
                )
            else:
                status = GateStatus.FAIL
                checks.append(
                    _finding(
                        "request-comparison",
                        GateStatus.FAIL,
                        "درخواست مقایسه دوره‌ای داده شد اما هیچ مقایسه‌ای تولید نشد.",
                        evidence={"years": years},
                    )
                )
        ranking_answers = [
            answer
            for answer in answers
            if _text(getattr(answer, "kind", "")) == "ranking"
            and getattr(answer, "verified", None) is not False
        ]
        if SCOPE_RANKING in scopes:
            ranking_evidence = _ranking_evidence(analyses)
            ranking_evidence["answers"] = len(ranking_answers)
            ranking_evidence["available_rankings"] = int(ranking_available)
            ranking_evidence["delivered"] = len(delivered_rankings)
            source_ranking = (
                _text(getattr(intent, "ranking_dimension", "")) == "source"
            )
            if source_ranking:
                # A cross-file ranking can only be answered by the folder-level
                # ranking; a per-file ranking is a different question.
                produced = int(ranking_available)
                ranking_evidence["source_ranking"] = True
            else:
                produced = len(ranking_answers) or int(ranking_available)
            if not produced:
                status = GateStatus.FAIL
                reasons = "؛ ".join(ranking_evidence.get("reasons", [])[:2])
                checks.append(
                    _finding(
                        "request-ranking",
                        GateStatus.FAIL,
                        "درخواست رتبه‌بندی/بیشترین-کمترین داده شد اما هیچ رتبه‌بندی معتبری "
                        "تولید نشد؛ آمار توصیفی جای رتبه‌بندی را نمی‌گیرد."
                        + (f" دلیل: {reasons}" if reasons else ""),
                        evidence=ranking_evidence,
                    )
                )
            elif finalized and delivered_rankings:
                checks.append(
                    _finding(
                        "request-ranking",
                        GateStatus.PASS,
                        "رتبه‌بندی درخواستی با نشانی منبع در گزارش نهایی تحویل شد.",
                        evidence=ranking_evidence,
                    )
                )
            elif finalized and not delivered_rankings:
                status = GateStatus.FAIL
                checks.append(
                    _finding(
                        "request-ranking-not-delivered",
                        GateStatus.FAIL,
                        "رتبه‌بندی محاسبه شد اما در محتوای گزارش نهایی وجود ندارد.",
                        evidence=ranking_evidence,
                    )
                )
            else:
                status = worst_status([status, GateStatus.WARNING])
                checks.append(
                    _finding(
                        "request-ranking-pending",
                        GateStatus.WARNING,
                        "رتبه‌بندی محاسبه شد اما گزارش نهایی هنوز تولید نشده است؛ "
                        "تحویل آن پس از ساخت خروجی بررسی می‌شود.",
                        evidence=ranking_evidence,
                    )
                )

        if SCOPE_TREND in scopes and "trend" not in kinds:
            status = worst_status([status, GateStatus.WARNING])
            checks.append(
                _finding(
                    "request-trend",
                    GateStatus.WARNING,
                    "درخواست روند داده شد اما پاسخ روند ثبت نشد.",
                )
            )
        if not answers:
            status = worst_status([status, GateStatus.WARNING])
            checks.append(
                _finding(
                    "request-answers",
                    GateStatus.WARNING,
                    "درخواست ثبت شد اما هیچ پاسخ عددی مبتنی بر داده برای آن ساخته نشد.",
                )
            )
        if status is GateStatus.FAIL:
            summary = "درخواست کاربر کامل انجام نشد؛ استخراج موفق به‌تنهایی کافی نیست."
        elif status is GateStatus.WARNING:
            summary = "درخواست کاربر پاسخ گرفت، اما بخشی از آن قابل تأیید نبود."
        else:
            summary = "درخواست کاربر با اعداد محاسبه‌شده پاسخ داده شد."
        return _stage(
            GateStage.REQUEST_FULFILLMENT,
            status,
            summary,
            checks=checks,
            evidence=evidence,
        )

    # ------------------------------------------------------------------ #
    # 14. Output-format correctness
    # ------------------------------------------------------------------ #
    def _output_format(self, specification: Any, generation: Any) -> GateStageResult:
        checks: list[GateFinding] = []
        status = GateStatus.PASS
        if specification is None and generation is None:
            return _stage(
                GateStage.OUTPUT_FORMAT,
                GateStatus.WARNING,
                "قرارداد قالب خروجی برای ارزیابی موجود نیست.",
            )
        output_format = getattr(specification, "output_format", None) or getattr(
            generation, "output_format", None
        )
        path = Path(
            str(
                getattr(generation, "output_path", "")
                or getattr(specification, "output_path", "")
            )
        )
        if output_format is None:
            return _stage(
                GateStage.OUTPUT_FORMAT,
                GateStatus.FAIL,
                "قالب خروجی تعیین نشد.",
                checks=[
                    _finding(
                        "format-missing",
                        GateStatus.FAIL,
                        "هیچ قالب خروجی معتبری انتخاب نشده است.",
                        blocking=True,
                    )
                ],
            )
        extension = _format_extension(output_format)
        if not getattr(output_format, "supports_generation", True):
            status = GateStatus.FAIL
            checks.append(
                _finding(
                    "format-unsupported",
                    GateStatus.FAIL,
                    f"تولید خروجی {_text(getattr(output_format, 'label_fa', ''))} پشتیبانی نمی‌شود.",
                    blocking=True,
                )
            )
        if extension and path.suffix.lower() != extension.lower():
            status = GateStatus.FAIL
            checks.append(
                _finding(
                    "format-suffix",
                    GateStatus.FAIL,
                    f"پسوند خروجی ({path.suffix}) با قالب انتخاب‌شده ({extension}) هم‌خوان نیست.",
                    location=str(path),
                    blocking=True,
                )
            )
        if generation is not None:
            writer = _text(getattr(generation, "writer", ""))
            expected_writer = _text(getattr(output_format, "writer_name", ""))
            if writer and expected_writer and writer not in _accepted_writers(output_format):
                status = GateStatus.FAIL
                checks.append(
                    _finding(
                        "format-writer",
                        GateStatus.FAIL,
                        f"نویسنده اجراشده ({writer}) با نویسنده قالب ({expected_writer}) یکی نیست.",
                        blocking=True,
                    )
                )
            if getattr(generation, "content_validated", True) is False:
                status = GateStatus.FAIL
                checks.append(
                    _finding(
                        "format-content",
                        GateStatus.FAIL,
                        "محتوای گزارش پیش از نوشتن اعتبارسنجی نشد.",
                        blocking=True,
                    )
                )
        if specification is not None:
            template_path = getattr(specification, "template_path", None)
            if template_path is not None and not Path(template_path).is_file():
                status = GateStatus.FAIL
                checks.append(
                    _finding(
                        "format-template",
                        GateStatus.FAIL,
                        "قالب Word انتخاب‌شده یک فایل خواندنی نیست.",
                        location=str(template_path),
                        blocking=True,
                    )
                )
        return _stage(
            GateStage.OUTPUT_FORMAT,
            status,
            f"قالب خروجی {_text(getattr(output_format, 'label_fa', getattr(output_format, 'value', '')))} معتبر است.",
            checks=checks,
            evidence={
                "output_format": _text(getattr(output_format, "value", output_format)),
                "path": str(path),
                "writer": _text(getattr(generation, "writer", "")) if generation else "",
            },
        )

    # ------------------------------------------------------------------ #
    # 13. Final document integrity
    # ------------------------------------------------------------------ #
    def _document_integrity(self, generation: Any) -> GateStageResult:
        if generation is None:
            return _stage(
                GateStage.DOCUMENT_INTEGRITY,
                GateStatus.WARNING,
                "سند نهایی هنوز تولید نشده است.",
            )
        path = Path(str(getattr(generation, "output_path", "") or ""))
        checks: list[GateFinding] = []
        status = GateStatus.PASS
        if not path.exists() or not path.is_file() or path.stat().st_size <= 0:
            return _stage(
                GateStage.DOCUMENT_INTEGRITY,
                GateStatus.FAIL,
                "فایل خروجی ساخته نشد یا خالی است.",
                checks=[
                    _finding(
                        "output-missing",
                        GateStatus.FAIL,
                        "فایل خروجی نهایی موجود نیست.",
                        location=str(path),
                        blocking=True,
                    )
                ],
                evidence={"path": str(path)},
            )
        output_format = _format_code(getattr(generation, "output_format", None))
        details: dict[str, Any] = {
            "path": str(path),
            "size_bytes": path.stat().st_size,
            "output_format": output_format,
        }
        if output_format == "xlsx":
            try:
                from openpyxl import load_workbook

                workbook = load_workbook(path, read_only=True)
                sheet_names = list(workbook.sheetnames)
                workbook.close()
            except Exception as exc:  # noqa: BLE001 - an invalid package is a finding; boundary: data-processing
                return _stage(
                    GateStage.DOCUMENT_INTEGRITY,
                    GateStatus.FAIL,
                    "فایل Excel قابل بازخوانی نیست.",
                    checks=[
                        _finding(
                            "output-unreadable",
                            GateStatus.FAIL,
                            f"بازخوانی فایل Excel ناموفق بود: {exc}",
                            location=str(path),
                            blocking=True,
                        )
                    ],
                    evidence=details,
                )
            details["sheets"] = sheet_names
            if not sheet_names:
                status = GateStatus.FAIL
                checks.append(
                    _finding(
                        "output-empty-workbook",
                        GateStatus.FAIL,
                        "کارپوشه خروجی هیچ برگه‌ای ندارد.",
                        location=str(path),
                        blocking=True,
                    )
                )
        elif output_format == "docx":
            validation = getattr(generation, "validation", None)
            if validation is None:
                from local_office_ai.reporting.docx_validation import validate_docx_output

                validation = validate_docx_output(path)
                try:
                    generation.validation = validation
                except (AttributeError, TypeError) as exc:  # noqa: BLE001 - a read-only result is still valid evidence; boundary: defensive
                    LOGGER.debug("cannot attach validation to generation: %s", type(exc).__name__)
            details["validation"] = validation.to_dict() if hasattr(validation, "to_dict") else validation
            if not getattr(validation, "valid", False):
                status = GateStatus.FAIL
                checks.append(
                    _finding(
                        "output-invalid-docx",
                        GateStatus.FAIL,
                        "اعتبارسنجی بسته Word ناموفق بود.",
                        location=str(path),
                        blocking=True,
                        evidence={"errors": list(getattr(validation, "errors", []) or [])[:20]},
                    )
                )
            elif list(getattr(validation, "warnings", []) or []):
                status = worst_status([status, GateStatus.WARNING])
                checks.append(
                    _finding(
                        "output-docx-warning",
                        GateStatus.WARNING,
                        "اعتبارسنجی Word هشدار ثبت کرد.",
                        location=str(path),
                        evidence={"warnings": list(getattr(validation, "warnings", []) or [])[:20]},
                    )
                )
        else:
            status = GateStatus.FAIL
            checks.append(
                _finding(
                    "output-format-unknown",
                    GateStatus.FAIL,
                    "قالب فایل خروجی برای بازخوانی پشتیبانی نمی‌شود.",
                    location=str(path),
                    blocking=True,
                )
            )
        generation_warnings = list(getattr(generation, "warnings", []) or [])
        unresolved = list(getattr(generation, "unresolved_placeholders", []) or [])
        if generation_warnings:
            status = worst_status([status, GateStatus.WARNING])
            checks.append(
                _finding(
                    "output-warnings",
                    GateStatus.WARNING,
                    f"{len(generation_warnings)} هشدار در ساخت خروجی ثبت شد.",
                    affected=len(generation_warnings),
                    evidence={"warnings": generation_warnings[:20]},
                )
            )
        if unresolved:
            status = worst_status([status, GateStatus.WARNING])
            checks.append(
                _finding(
                    "output-placeholders",
                    GateStatus.WARNING,
                    f"{len(unresolved)} جای‌نگهدار در قالب حل نشد.",
                    affected=len(unresolved),
                    evidence={"placeholders": unresolved[:20]},
                )
            )
        return _stage(
            GateStage.DOCUMENT_INTEGRITY,
            status,
            "سند نهایی بازخوانی و اعتبارسنجی شد.",
            checks=checks,
            evidence=details,
        )

    def _report_completeness(
        self, specification: Any, generation: Any
    ) -> GateStageResult:
        if generation is None:
            return _stage(
                GateStage.REPORT_COMPLETENESS,
                GateStatus.WARNING,
                "گزارش نهایی هنوز تولید نشده است؛ کامل بودن آن قابل ارزیابی نیست.",
            )
        path = Path(str(getattr(generation, "output_path", "") or ""))
        output_format = _format_code(getattr(generation, "output_format", None))
        content_validated = bool(getattr(generation, "content_validated", True))
        sections = list(getattr(generation, "sections_written", []) or [])
        tables = int(getattr(generation, "tables_written", 0) or 0)
        charts = int(getattr(generation, "charts_written", 0) or 0)
        evidence: dict[str, Any] = {
            "path": str(path),
            "output_format": output_format,
            "content_validated": content_validated,
            "sections_written": len(sections),
            "tables_written": tables,
            "charts_written": charts,
        }
        checks: list[GateFinding] = []
        status = GateStatus.PASS
        if not content_validated:
            status = GateStatus.FAIL
            checks.append(
                _finding(
                    "report-content-unvalidated",
                    GateStatus.FAIL,
                    "محتوای گزارش پیش از نوشتن، اعتبارسنجی نشده است.",
                    location=str(path),
                    blocking=True,
                )
            )
        if not path.exists() or not path.is_file() or path.stat().st_size <= 0:
            return _stage(
                GateStage.REPORT_COMPLETENESS,
                GateStatus.FAIL,
                "گزارش نهایی موجود نیست؛ کامل بودن گزارش قابل اثبات نیست.",
                checks=[
                    *checks,
                    _finding(
                        "report-missing",
                        GateStatus.FAIL,
                        "فایل گزارش برای بررسی کامل بودن پیدا نشد.",
                        location=str(path),
                        blocking=True,
                    ),
                ],
                evidence=evidence,
            )
        if output_format == "xlsx":
            try:
                from openpyxl import load_workbook

                workbook = load_workbook(path, read_only=True)
                sheet_names = list(workbook.sheetnames)
                workbook.close()
            except Exception as exc:  # noqa: BLE001 - invalid package is a finding; boundary: data-processing
                status = GateStatus.FAIL
                checks.append(
                    _finding(
                        "report-unreadable",
                        GateStatus.FAIL,
                        f"بازخوانی گزارش Excel برای بررسی کامل بودن ناموفق بود: {exc}",
                        location=str(path),
                        blocking=True,
                    )
                )
            else:
                evidence["sheets"] = sheet_names
                if not sheet_names:
                    status = GateStatus.FAIL
                    checks.append(
                        _finding(
                            "report-no-sheets",
                            GateStatus.FAIL,
                            "گزارش Excel هیچ برگه‌ای ندارد.",
                            location=str(path),
                            blocking=True,
                        )
                    )
        elif output_format == "docx":
            validation = getattr(generation, "validation", None)
            if validation is None:
                from local_office_ai.reporting.docx_validation import validate_docx_output

                validation = validate_docx_output(path)
            valid = bool(getattr(validation, "valid", False))
            evidence["docx_valid"] = valid
            if not valid:
                status = GateStatus.FAIL
                checks.append(
                    _finding(
                        "report-invalid-docx",
                        GateStatus.FAIL,
                        "گزارش Word اعتبارسنجی کامل بودن را نگذراند.",
                        location=str(path),
                        blocking=True,
                    )
                )
            if not sections and not tables and not charts:
                status = worst_status([status, GateStatus.WARNING])
                checks.append(
                    _finding(
                        "report-empty-body",
                        GateStatus.WARNING,
                        "گزارش Word هیچ بخش، جدول یا نمودار ثبت‌شده‌ای ندارد.",
                        location=str(path),
                    )
                )
        if not checks:
            checks.append(
                _finding(
                    "report-complete",
                    GateStatus.PASS,
                    "گزارش نهایی شامل محتوای اعتبارسنجی‌شده و ساختار قابل بازخوانی است.",
                    location=str(path),
                )
            )
        return _stage(
            GateStage.REPORT_COMPLETENESS,
            status,
            "کامل بودن گزارش نهایی بررسی شد.",
            checks=checks,
            evidence=evidence,
        )
