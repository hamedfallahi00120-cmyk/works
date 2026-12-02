"""Real Ollama/Qwen runtime validation (P3-02).

The module answers one question with executable evidence: does the configured
local model actually contribute to the analytical interpretation, and are all
numbers still produced by Python?

It records, per scenario, the model identity, request id, measured token
counts, durations, thinking configuration, completion state, validation result,
the Python facts supplied and the model's contribution.  Nothing is invented:
a missing token count stays ``Unavailable`` and an unreachable Ollama service
produces ``unverified`` instead of a success claim.

The module never changes an authoritative figure.  Every model answer is
validated against ``allowed_numbers`` before it is reported as grounded, and a
snapshot of the calculated values is compared before and after the call.
"""

from __future__ import annotations

import hashlib
import json
import platform
import shutil
import sys
import tempfile
import time
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path
from typing import Any, Iterable

from openpyxl import Workbook

from local_office_ai.ai.analyzer import AIAnalyzer
from local_office_ai.ai.context_builder import allowed_numbers, build_facts
from local_office_ai.ai.ollama_client import OllamaClient
from local_office_ai.ai.policies import AIOperation
from local_office_ai.ai.prompt_manager import offline_summary
from local_office_ai.ai.telemetry import UNAVAILABLE
from local_office_ai.core.exceptions import AIServiceError
from local_office_ai.core.logging_config import get_logger
from local_office_ai.core.settings import Settings
from local_office_ai.excel.normalization import normalize_digits

LOGGER = get_logger(__name__)

SCHEMA_VERSION = 1

STATUS_VERIFIED = "verified"
STATUS_PARTIAL = "partial"
STATUS_FAILED = "failed"
STATUS_UNVERIFIED = "unverified"

PROBE_AVAILABLE = "available"
PROBE_UNAVAILABLE = "unavailable"
PROBE_NO_QWEN = "no_qwen"
PROBE_MODEL_MISSING = "model_missing"
PROBE_NOT_QWEN = "not_qwen"


@dataclass
class RuntimeProbe:
    base_url: str
    status: str = PROBE_UNAVAILABLE
    version: str = UNAVAILABLE
    selected_model: str = ""
    models: list[dict[str, Any]] = field(default_factory=list)
    model_identity: dict[str, Any] = field(default_factory=dict)
    identity_verified: bool = False
    model_is_qwen: bool = False
    running_models: dict[str, Any] = field(default_factory=dict)
    loaded_model: dict[str, Any] = field(default_factory=dict)
    error: str = ""
    error_kind: str = ""
    identity_error: str = ""

    @property
    def available(self) -> bool:
        return self.status == PROBE_AVAILABLE

    def to_dict(self) -> dict[str, Any]:
        return {
            "base_url": self.base_url,
            "status": self.status,
            "version": self.version,
            "selected_model": self.selected_model,
            "models": list(self.models),
            "model_identity": dict(self.model_identity),
            "identity_verified": self.identity_verified,
            "model_is_qwen": self.model_is_qwen,
            "running_models": dict(self.running_models),
            "loaded_model": dict(self.loaded_model),
            "error": self.error or UNAVAILABLE,
            "error_kind": self.error_kind or UNAVAILABLE,
            "identity_error": self.identity_error or UNAVAILABLE,
        }


@dataclass
class ScenarioRecord:
    key: str
    title_fa: str
    operation: str
    status: str
    mode: str
    model: str
    request_id: str
    conversation_id: str
    thinking_mode: str
    completion_state: str
    tokens: dict[str, Any]
    duration: dict[str, Any]
    validation: dict[str, Any]
    python_facts: dict[str, Any]
    ai_contribution: dict[str, Any]
    python_authority: dict[str, Any]
    telemetry: list[dict[str, Any]]
    wall_seconds: float
    error: str = ""

    @property
    def grounded(self) -> bool:
        return bool(self.validation.get("is_grounded"))

    @property
    def measured_output_tokens(self) -> bool:
        return isinstance(self.tokens.get("output_tokens"), int) and self.tokens["output_tokens"] > 0

    @property
    def verified_contribution(self) -> bool:
        return (
            self.mode == "model"
            and self.status == "AI_ANALYSIS_COMPLETED"
            and self.grounded
            and bool(self.ai_contribution.get("narrative_admitted_to_report"))
            and (
                self.key != "multi_file_analysis"
                or self.ai_contribution.get("delivered_in_report") is True
            )
            and self.measured_output_tokens
            and bool(self.python_authority.get("intact"))
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "key": self.key,
            "title_fa": self.title_fa,
            "operation": self.operation,
            "status": self.status,
            "mode": self.mode,
            "model": self.model,
            "request_id": self.request_id,
            "conversation_id": self.conversation_id,
            "thinking_mode": self.thinking_mode,
            "completion_state": self.completion_state,
            "tokens": dict(self.tokens),
            "duration": dict(self.duration),
            "validation": dict(self.validation),
            "python_facts": dict(self.python_facts),
            "ai_contribution": dict(self.ai_contribution),
            "python_authority": dict(self.python_authority),
            "telemetry": list(self.telemetry),
            "reliability": {
                "retry_count": sum(
                    int(item.get("retry_count") or 0)
                    for item in self.telemetry
                    if isinstance(item, dict)
                ),
                "attempts": sum(
                    int(item.get("attempts") or 0)
                    for item in self.telemetry
                    if isinstance(item, dict)
                ),
                "done_reasons": sorted(
                    {
                        str(item.get("done_reason"))
                        for item in self.telemetry
                        if isinstance(item, dict) and item.get("done_reason")
                    }
                ),
            },
            "wall_seconds": round(self.wall_seconds, 3),
            "error": self.error or UNAVAILABLE,
            "grounded": self.grounded,
            "measured_output_tokens": self.measured_output_tokens,
            "verified_contribution": self.verified_contribution,
        }


@dataclass
class ValidationReport:
    status: str
    probe: RuntimeProbe
    scenarios: list[ScenarioRecord] = field(default_factory=list)
    claims: dict[str, Any] = field(default_factory=dict)
    limitations: list[str] = field(default_factory=list)
    reason: str = ""
    generated_at: str = field(default_factory=lambda: time.strftime("%Y-%m-%dT%H:%M:%S"))

    @property
    def verified(self) -> bool:
        return self.status == STATUS_VERIFIED

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema_version": SCHEMA_VERSION,
            "generated_at": self.generated_at,
            "status": self.status,
            "reason": self.reason or UNAVAILABLE,
            "environment": {
                "python": sys.version.split()[0],
                "platform": platform.platform(),
            },
            "ollama": self.probe.to_dict(),
            "scenarios": [scenario.to_dict() for scenario in self.scenarios],
            "claims": dict(self.claims),
            "limitations": list(self.limitations),
        }

    def to_json(self) -> str:
        return json.dumps(self.to_dict(), ensure_ascii=False, indent=2, default=str)

    def to_markdown(self) -> str:
        lines = [
            "# P3-02 Real Ollama/Qwen Runtime Validation",
            "",
            f"- Status: **{self.status}**",
            f"- Ollama: `{self.probe.base_url}` ({self.probe.version})",
            f"- Model: `{self.probe.selected_model or UNAVAILABLE}`",
            f"- Generated: {self.generated_at}",
            "",
        ]
        if self.reason:
            lines.extend([f"> {self.reason}", ""])
        lines.extend(
            [
                "| Scenario | Operation | Status | Mode | Grounded | Output tokens | Duration (s) |",
                "| --- | --- | --- | --- | --- | --- | --- |",
            ]
        )
        for scenario in self.scenarios:
            data = scenario.to_dict()
            lines.append(
                "| {title} | {operation} | {status} | {mode} | {grounded} | {tokens} | {duration} |".format(
                    title=data["title_fa"],
                    operation=data["operation"],
                    status=data["status"],
                    mode=data["mode"],
                    grounded=data["grounded"],
                    tokens=data["tokens"].get("output_tokens"),
                    duration=data["duration"].get("total_duration_seconds"),
                )
            )
        lines.extend(["", "## Claims", ""])
        for key, value in self.claims.items():
            lines.append(f"- `{key}`: {value}")
        lines.extend(["", "## Limitations", ""])
        for item in self.limitations:
            lines.append(f"- {item}")
        lines.append("")
        return "\n".join(lines)

    def write_json(self, path: Path) -> Path:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(self.to_json(), encoding="utf-8")
        return path

    def write_markdown(self, path: Path) -> Path:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(self.to_markdown(), encoding="utf-8")
        return path


def _digest(payload: Any) -> str:
    return hashlib.sha256(
        json.dumps(payload, sort_keys=True, ensure_ascii=False, default=str).encode("utf-8")
    ).hexdigest()


def _number(value: Any) -> Any:
    return str(value) if isinstance(value, Decimal) else value


def _identity_summary(payload: dict[str, Any]) -> dict[str, Any]:
    details = payload.get("details") or {}
    info = payload.get("model_info") or {}
    return {
        "family": details.get("family") or UNAVAILABLE,
        "families": details.get("families") or UNAVAILABLE,
        "parameter_size": details.get("parameter_size") or UNAVAILABLE,
        "quantization_level": details.get("quantization_level") or UNAVAILABLE,
        "format": details.get("format") or UNAVAILABLE,
        "capabilities": list(payload.get("capabilities") or []),
        "model_info_digest": _digest(info),
    }


def _loaded_summary(payload: dict[str, Any], model: str) -> dict[str, Any]:
    entries = payload.get("models") or []
    selected = None
    for entry in entries:
        if not isinstance(entry, dict):
            continue
        name = str(entry.get("name") or entry.get("model") or "")
        if name == model:
            selected = entry
            break
    if selected is None:
        return {"loaded": False, "entries": len(entries)}
    return {
        "loaded": True,
        "name": selected.get("name") or selected.get("model") or model,
        "size": selected.get("size"),
        "size_vram": selected.get("size_vram"),
        "context_length": selected.get("context_length"),
        "expires_at": selected.get("expires_at"),
    }


def probe_runtime(
    settings: Settings,
    *,
    client: OllamaClient | None = None,
    model: str = "",
) -> RuntimeProbe:
    """Read the real Ollama runtime and select the Qwen model to validate."""
    client = client or OllamaClient(settings)
    probe = RuntimeProbe(base_url=settings.ollama_base_url)
    try:
        probe.version = client.version() or UNAVAILABLE
        models = client.list_models()
    except AIServiceError as exc:
        probe.status = PROBE_UNAVAILABLE
        probe.error = str(exc)
        probe.error_kind = exc.kind
        return probe

    probe.models = [item.to_dict() for item in models]
    names = [item.name for item in models]
    explicit = (model or "").strip()
    if explicit:
        selected = explicit
    else:
        qwen = [name for name in names if "qwen" in name.lower()]
        selected = qwen[0] if qwen else ""
    probe.selected_model = selected

    if not selected:
        probe.status = PROBE_NO_QWEN
        probe.error = "هیچ مدل Qwen در Ollama نصب نیست."
        return probe
    if explicit and explicit not in names:
        probe.status = PROBE_MODEL_MISSING
        probe.error = f"مدل درخواستی «{explicit}» در Ollama نصب نیست."
        return probe

    try:
        identity = client.show_model(selected)
        probe.model_identity = _identity_summary(identity)
        probe.identity_verified = bool(identity.get("details") or identity.get("model_info"))
        family = str((identity.get("details") or {}).get("family") or "")
        probe.model_is_qwen = "qwen" in selected.lower() or "qwen" in family.lower()
    except AIServiceError as exc:
        probe.identity_error = str(exc)
        probe.model_is_qwen = "qwen" in selected.lower()

    if not probe.model_is_qwen:
        probe.status = PROBE_NOT_QWEN
        probe.error = f"مدل «{selected}» یک مدل Qwen نیست؛ اعتبارسنجی Qwen انجام نشد."
        return probe

    try:
        running = client.running_models()
        probe.running_models = _loaded_summary(running, selected)
        probe.loaded_model = dict(probe.running_models)
    except AIServiceError as exc:
        probe.running_models = {"loaded": UNAVAILABLE, "error": str(exc)}

    probe.status = PROBE_AVAILABLE
    return probe


# --------------------------------------------------------------------- #
# Synthetic fixtures (clearly labelled; no owner data)
# --------------------------------------------------------------------- #
def build_validation_workbook(path: Path, *, year: str = "1404", offset: int = 0) -> Path:
    """Write a small synthetic Persian indicator workbook for a real model run."""
    rows = [
        [f"گزارش شاخص‌های اداری {year}"],
        [],
        ["شاخص", "تعداد", "شرح"],
        ["ضرب و جرح", 300 + offset, "شاخص نمونه"],
        ["سرقت", 150 + offset, "شاخص نمونه"],
        ["تصادف", 90 + offset, "شاخص نمونه"],
        ["جمع", 540 + 3 * offset, "جمع سطرها"],
    ]
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = f"آمار {year}"
    for row_index, row in enumerate(rows, start=1):
        for column_index, value in enumerate(row, start=1):
            if value is not None:
                sheet.cell(row_index, column_index, value)
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path


def build_validation_folder(root: Path) -> list[Path]:
    """Two synthetic workbooks with shared indicators in adjacent years."""
    root.mkdir(parents=True, exist_ok=True)
    first = build_validation_workbook(root / "مرداد_1403.xlsx", year="1403")
    second = build_validation_workbook(root / "شهریور_1404.xlsx", year="1404", offset=50)
    return [first, second]


# --------------------------------------------------------------------- #
# Record builders
# --------------------------------------------------------------------- #
def _telemetry_tokens(telemetry: Iterable[dict[str, Any]]) -> dict[str, Any]:
    records = [item for item in telemetry if isinstance(item, dict)]
    prompt = [
        item["prompt_tokens"] for item in records if isinstance(item.get("prompt_tokens"), int)
    ]
    output = [
        item["output_tokens"] for item in records if isinstance(item.get("output_tokens"), int)
    ]
    prompt_complete = bool(records) and len(prompt) == len(records)
    output_complete = bool(records) and len(output) == len(records)
    complete = prompt_complete and output_complete
    return {
        "prompt_tokens": sum(prompt) if prompt_complete else UNAVAILABLE,
        "output_tokens": sum(output) if output_complete else UNAVAILABLE,
        "total_tokens": (sum(prompt) + sum(output)) if complete else UNAVAILABLE,
        "measured_fields": len(prompt) + len(output),
        "records": len(records),
        "measurement_complete": complete,
    }


def _telemetry_duration(
    telemetry: Iterable[dict[str, Any]], metadata: dict[str, Any]
) -> dict[str, Any]:
    records = [item for item in telemetry if isinstance(item, dict)]
    fields = (
        "load_duration_seconds",
        "prompt_evaluation_duration_seconds",
        "inference_duration_seconds",
        "total_duration_seconds",
    )
    duration: dict[str, Any] = {}
    for key in fields:
        values = [
            item[key]
            for item in records
            if isinstance(item.get(key), (int, float)) and not isinstance(item.get(key), bool)
        ]
        duration[key] = round(sum(values), 4) if values else UNAVAILABLE
    if isinstance(metadata.get("client_elapsed_seconds"), (int, float)):
        duration["client_elapsed_seconds"] = round(float(metadata["client_elapsed_seconds"]), 4)
    else:
        values = [
            item["client_elapsed_seconds"]
            for item in records
            if isinstance(item.get("client_elapsed_seconds"), (int, float))
        ]
        duration["client_elapsed_seconds"] = round(sum(values), 4) if values else UNAVAILABLE
    return duration


def _validation_summary(response: dict[str, Any] | None) -> dict[str, Any]:
    response = response or {}
    return {
        "is_grounded": bool(response.get("is_grounded")),
        "parsed_as_json": bool(response.get("parsed_as_json")),
        "unsupported_numbers": list(response.get("unsupported_numbers") or []),
        "contradictions": list(response.get("contradictions") or []),
        "warnings": list(response.get("warnings") or []),
        "risk_level": response.get("risk_level") or UNAVAILABLE,
        "findings_count": len(response.get("findings") or []),
        "recommendations_count": len(response.get("recommendations") or []),
        "missing_data_count": len(response.get("missing_data") or []),
        "policy": response.get("policy") or {},
    }


def _facts_summary(
    analysis: Any,
    settings: Settings,
    *,
    facts: dict[str, Any] | None = None,
    meta: dict[str, Any] | None = None,
    allowed: set[str] | None = None,
) -> dict[str, Any]:
    if facts is None or meta is None:
        facts, meta = build_facts(analysis, settings)
    if allowed is None:
        allowed = allowed_numbers(analysis)
    calculations = facts.get("verified_calculations_from_python") or {}
    sample = {
        label: _number(value.get("value") if isinstance(value, dict) else value)
        for label, value in list(calculations.items())[:10]
    }
    dataset = facts.get("dataset_profile") or {}
    return {
        "fact_keys": sorted(facts.keys()),
        "calculation_labels": sorted(calculations.keys()),
        "calculation_sample": sample,
        "dataset_columns": len(dataset.get("columns") or []),
        "dataset_rows": dataset.get("rows"),
        "allowed_numbers_count": len(allowed),
        "allowed_numbers_digest": _digest(sorted(allowed)),
        "facts_digest": _digest(facts),
        "context_chars": meta.get("chars"),
        "degraded": bool(meta.get("degraded")),
        "trim_reasons": list(meta.get("trim_reasons") or []),
    }


def _authority_snapshot(analysis: Any) -> dict[str, str]:
    snapshot: dict[str, str] = {}
    for calculation in getattr(analysis, "calculations", []) or []:
        snapshot[f"calculation:{calculation.name}"] = str(calculation.value)
    for audit in getattr(analysis, "audits", []) or []:
        snapshot[f"audit:{audit.label}"] = (
            f"{audit.declared}|{audit.computed}|{audit.status.value}"
        )
    statistical = getattr(analysis, "statistical_reconciliation", None)
    if statistical is not None:
        for index, item in enumerate(getattr(statistical, "reconciliations", []) or []):
            snapshot[f"reconciliation:{index}"] = (
                f"{item.expected}|{item.calculated}|{item.status.value}"
            )
    indicators = getattr(analysis, "indicator_periods", None)
    if indicators is not None:
        for index, item in enumerate(getattr(indicators, "comparisons", []) or []):
            snapshot[f"comparison:{index}"] = (
                f"{item.previous}|{item.current}|{item.difference}|{item.percent}"
            )
    return snapshot


def _authority_summary(
    before: dict[str, str],
    after: dict[str, str],
    validation: dict[str, Any],
    *,
    baseline_available: bool = True,
) -> dict[str, Any]:
    changed = sorted(
        key for key in set(before) | set(after) if before.get(key) != after.get(key)
    )
    intact = not changed and baseline_available
    return {
        "intact": intact,
        "baseline_available": baseline_available,
        "checked_values": len(before),
        "changed_values": changed,
        "model_numbers_outside_python": list(validation.get("unsupported_numbers") or []),
        "statement": (
            "همه ارقام گزارش از محاسبات Python آمده‌اند و مدل هیچ مقداری را تغییر نداد."
            if intact
            else "مقدار محاسبه‌شده پس از فراخوانی مدل تغییر کرد یا مبنای مقایسه نداشت؛ گزارش معتبر نیست."
        ),
    }


def _contribution(
    outcome: dict[str, Any],
    facts: dict[str, Any],
    allowed: set[str],
) -> dict[str, Any]:
    content = str(outcome.get("content") or "")
    response = outcome.get("response") or {}
    if not content:
        content = " ".join(
            [
                str(response.get("summary") or ""),
                *[str(item) for item in response.get("findings") or []],
                *[str(item) for item in response.get("recommendations") or []],
            ]
        ).strip()
    mode = str(outcome.get("mode") or "offline")
    grounded = bool(response.get("is_grounded"))
    normalized = normalize_digits(content)
    referenced = sorted(
        {number for number in allowed if number and number in normalized},
        key=lambda item: (-len(item), item),
    )[:20]
    offline = offline_summary(facts)
    offline_text = " ".join(
        [
            str(offline.get("summary") or ""),
            *[str(item) for item in offline.get("findings") or []],
        ]
    ).strip()
    admitted = mode == "model" and grounded and bool(content.strip())
    if mode != "model":
        verdict = "offline_rule_based"
    elif not content.strip():
        verdict = "no_content"
    elif not grounded:
        verdict = "ungrounded_model_narrative"
    else:
        verdict = "grounded_model_narrative"
    return {
        "mode": mode,
        "verdict": verdict,
        "content_chars": len(content),
        "content_digest": _digest(content),
        "model_text_excerpt": content[:1200],
        "findings_count": len(response.get("findings") or []),
        "recommendations_count": len(response.get("recommendations") or []),
        "grounded": grounded,
        "unsupported_numbers": list(response.get("unsupported_numbers") or []),
        "python_values_referenced": referenced,
        "python_values_referenced_count": len(referenced),
        "differs_from_offline_summary": bool(content.strip()) and content.strip() != offline_text,
        "offline_fallback_used": mode != "model",
        "narrative_admitted_to_report": admitted,
        "delivered_in_report": None,
    }


def _report_contains_model_text(path: Path, response: dict[str, Any]) -> bool:
    """Return True only when the model summary is present in the delivered workbook."""
    summary = str(response.get("summary") or "").strip()
    if not summary or not path.is_file():
        return False
    try:
        from openpyxl import load_workbook

        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            for worksheet in workbook.worksheets:
                for row in worksheet.iter_rows(values_only=True):
                    for value in row:
                        if isinstance(value, str) and summary in value:
                            return True
        finally:
            workbook.close()
    except Exception as exc:  # noqa: BLE001 - delivery evidence is optional; boundary: data-processing
        LOGGER.debug("P3-02 report scan failed: %s", type(exc).__name__)
    return False


def _record_from_outcome(
    *,
    key: str,
    title_fa: str,
    operation: str,
    outcome: dict[str, Any],
    analysis: Any,
    settings: Settings,
    before: dict[str, str],
    wall_seconds: float,
    baseline_available: bool = True,
) -> ScenarioRecord:
    metadata = dict(outcome.get("metadata") or {})
    telemetry = [item for item in (outcome.get("telemetry") or []) if isinstance(item, dict)]
    response = outcome.get("response") or {}
    validation = _validation_summary(response)
    facts, facts_meta = build_facts(analysis, settings)
    allowed = allowed_numbers(analysis)
    request_ids = sorted(
        {str(item.get("request_id")) for item in telemetry if item.get("request_id")}
    )
    conversation_ids = sorted(
        {str(item.get("conversation_id")) for item in telemetry if item.get("conversation_id")}
    )
    thinking_modes = sorted(
        {str(item.get("thinking_mode")) for item in telemetry if item.get("thinking_mode")}
    )
    model = str(metadata.get("model") or "")
    if not model and telemetry:
        model = str(telemetry[0].get("model_name") or "")
    after = _authority_snapshot(analysis)
    return ScenarioRecord(
        key=key,
        title_fa=title_fa,
        operation=operation,
        status=str(outcome.get("status") or UNAVAILABLE),
        mode=str(outcome.get("mode") or "offline"),
        model=model or UNAVAILABLE,
        request_id=request_ids[0] if request_ids else UNAVAILABLE,
        conversation_id=conversation_ids[0] if conversation_ids else UNAVAILABLE,
        thinking_mode=", ".join(thinking_modes)
        or str(metadata.get("thinking_mode") or UNAVAILABLE),
        completion_state=str(outcome.get("status") or UNAVAILABLE),
        tokens=_telemetry_tokens(telemetry),
        duration=_telemetry_duration(telemetry, metadata),
        validation=validation,
        python_facts=_facts_summary(
            analysis,
            settings,
            facts=facts,
            meta=facts_meta,
            allowed=allowed,
        ),
        ai_contribution=_contribution(outcome, facts, allowed),
        python_authority=_authority_summary(
            before, after, validation, baseline_available=baseline_available
        ),
        telemetry=telemetry,
        wall_seconds=wall_seconds,
        error=str(outcome.get("error") or ""),
    )


def _failed_record(
    *,
    key: str,
    title_fa: str,
    operation: str,
    model: str,
    error: str,
    analysis: Any | None = None,
    settings: Settings | None = None,
) -> ScenarioRecord:
    facts_summary = _facts_summary(analysis, settings) if analysis is not None and settings else {}
    return ScenarioRecord(
        key=key,
        title_fa=title_fa,
        operation=operation,
        status="AI_ANALYSIS_FAILED",
        mode="offline",
        model=model or UNAVAILABLE,
        request_id=UNAVAILABLE,
        conversation_id=UNAVAILABLE,
        thinking_mode=UNAVAILABLE,
        completion_state="AI_ANALYSIS_FAILED",
        tokens={
            "prompt_tokens": UNAVAILABLE,
            "output_tokens": UNAVAILABLE,
            "total_tokens": UNAVAILABLE,
        },
        duration={"total_duration_seconds": UNAVAILABLE},
        validation=_validation_summary(None),
        python_facts=facts_summary,
        ai_contribution={
            "mode": "offline",
            "verdict": "failed",
            "narrative_admitted_to_report": False,
            "offline_fallback_used": True,
        },
        python_authority={"intact": True, "changed_values": []},
        telemetry=[],
        wall_seconds=0.0,
        error=error,
    )


# --------------------------------------------------------------------- #
# Runner
# --------------------------------------------------------------------- #
def _run_analysis_scenario(
    *,
    key: str,
    title_fa: str,
    operation: AIOperation,
    question: str,
    file_path: Path,
    settings: Settings,
    analyzer: AIAnalyzer,
    model: str,
) -> ScenarioRecord:
    from local_office_ai.app.workflow import ExcelIntelligenceWorkflow

    analysis = ExcelIntelligenceWorkflow(settings).analyze_only(file_path)
    before = _authority_snapshot(analysis)
    started = time.perf_counter()
    try:
        outcome = analyzer.analyze(
            analysis,
            model=model,
            question=question,
            operation=operation,
            use_ai=True,
        )
        return _record_from_outcome(
            key=key,
            title_fa=title_fa,
            operation=operation.value,
            outcome=outcome.to_dict(),
            analysis=analysis,
            settings=settings,
            before=before,
            wall_seconds=time.perf_counter() - started,
        )
    except Exception as exc:  # noqa: BLE001 - validation must record, not crash; boundary: external-service
        LOGGER.warning("P3-02 %s scenario failed: %s", key, type(exc).__name__)
        return _failed_record(
            key=key,
            title_fa=title_fa,
            operation=operation.value,
            model=model,
            error=str(exc),
            analysis=analysis,
            settings=settings,
        )


def _run_folder_scenario(
    *,
    folder_path: Path,
    output_dir: Path,
    settings: Settings,
    model: str,
    baselines: dict[str, dict[str, str]],
) -> ScenarioRecord:
    from local_office_ai.app.folder_workflow import FolderWorkflow

    started = time.perf_counter()
    try:
        folder_result = FolderWorkflow(settings).run(
            folder_path,
            model=model,
            use_ai=True,
            output=output_dir / "folder_report.xlsx",
            profile="clean",
        )
        primary_outcome = next(
            (item for item in folder_result.files if item.analysis is not None), None
        )
        if not folder_result.ai or primary_outcome is None:
            return _failed_record(
                key="multi_file_analysis",
                title_fa="تحلیل چندفایلی",
                operation=AIOperation.FOLDER_ANALYSIS.value,
                model=model,
                error="تحلیل پوشه مدل یا جدول قابل تحلیل تولید نکرد.",
            )
        before = baselines.get(str(Path(primary_outcome.path).resolve()), {})
        record = _record_from_outcome(
            key="multi_file_analysis",
            title_fa="تحلیل چندفایلی",
            operation=AIOperation.FOLDER_ANALYSIS.value,
            outcome=dict(folder_result.ai),
            analysis=primary_outcome.analysis,
            settings=settings,
            before=before,
            wall_seconds=time.perf_counter() - started,
            baseline_available=bool(before),
        )
        response = dict(folder_result.ai.get("response") or {})
        record.ai_contribution["delivered_in_report"] = _report_contains_model_text(
            output_dir / "folder_report.xlsx", response
        )
        return record
    except Exception as exc:  # noqa: BLE001 - validation must record, not crash; boundary: external-service
        LOGGER.warning("P3-02 folder scenario failed: %s", type(exc).__name__)
        return _failed_record(
            key="multi_file_analysis",
            title_fa="تحلیل چندفایلی",
            operation=AIOperation.FOLDER_ANALYSIS.value,
            model=model,
            error=str(exc),
        )


def run_validation(
    settings: Settings,
    *,
    model: str = "",
    input_file: Path | str | None = None,
    folder: Path | str | None = None,
    client: OllamaClient | None = None,
) -> ValidationReport:
    """Execute the three real-model scenarios and return honest evidence."""
    from local_office_ai.app.workflow import ExcelIntelligenceWorkflow

    client = client or OllamaClient(settings)
    probe = probe_runtime(settings, client=client, model=model)
    limitations = [
        "A synthetic or sanitized workbook only exercises the pipeline; it is not acceptance of the owner's real files.",
        "Windows rendering, GPU placement and real Qwen quality remain owner-side checks.",
        "An `Unavailable` token count means Ollama did not return it; it is never replaced by an estimate.",
        "A model narrative is admitted only when every quoted number is in the Python allow-list.",
    ]
    if not probe.available:
        return ValidationReport(
            status=STATUS_UNVERIFIED,
            probe=probe,
            reason=probe.error or "سرویس Ollama یا مدل Qwen در دسترس نیست؛ اجرای واقعی انجام نشد.",
            claims=_claims(probe, [], []),
            limitations=limitations,
        )
    if not probe.identity_verified:
        limitations.append(
            "The model identity could not be read from /api/show; identity is therefore unverified."
        )

    temp_root = Path(tempfile.mkdtemp(prefix="p3_02_validation_"))
    try:
        file_path = (
            Path(input_file).expanduser().resolve()
            if input_file is not None
            else build_validation_workbook(temp_root / "single.xlsx")
        )
        if folder is not None:
            folder_path = Path(folder).expanduser().resolve()
        else:
            folder_path = temp_root / "folder"
            build_validation_folder(folder_path)

        analyzer = AIAnalyzer(settings, client)
        scenarios = [
            _run_analysis_scenario(
                key="short_admin_question",
                title_fa="پرسش کوتاه اداری",
                operation=AIOperation.QUICK_QUESTION,
                question="کدام شاخص بیش‌ترین تعداد را دارد؟",
                file_path=file_path,
                settings=settings,
                analyzer=analyzer,
                model=probe.selected_model,
            ),
            _run_analysis_scenario(
                key="complex_analytical_interpretation",
                title_fa="تفسیر تحلیلی پیچیده",
                operation=AIOperation.SPECIALIST_ANALYSIS,
                question=(
                    "وضعیت شاخص‌ها را تحلیل کن، ناهمهنگی‌ها و ریسک‌ها را بگو "
                    "و برای بهبود، پیشنهاد عملی بده."
                ),
                file_path=file_path,
                settings=settings,
                analyzer=analyzer,
                model=probe.selected_model,
            ),
        ]

        output_dir = temp_root / "out"
        output_dir.mkdir(parents=True, exist_ok=True)
        baselines: dict[str, dict[str, str]] = {}
        for candidate in sorted(folder_path.glob("*.xlsx")):
            try:
                baselines[str(candidate.resolve())] = _authority_snapshot(
                    ExcelIntelligenceWorkflow(settings).analyze_only(candidate)
                )
            except Exception as exc:  # noqa: BLE001 - baseline is optional evidence; boundary: data-processing
                LOGGER.debug("P3-02 baseline skipped for %s: %s", candidate.name, type(exc).__name__)
        scenarios.append(
            _run_folder_scenario(
                folder_path=folder_path,
                output_dir=output_dir,
                settings=settings,
                model=probe.selected_model,
                baselines=baselines,
            )
        )

        verified = [item for item in scenarios if item.verified_contribution]
        authority_ok = all(item.python_authority.get("intact") for item in scenarios)
        if not authority_ok:
            status = STATUS_FAILED
            reason = "یکی از سناریوها مقدار محاسبه‌شده را تغییر داد یا مبنای مقایسه نداشت."
        elif (
            len(verified) == len(scenarios) == 3
            and probe.identity_verified
            and probe.model_is_qwen
        ):
            status = STATUS_VERIFIED
            reason = "هر سه سناریو با مدل واقعی، پاسخ منطبق و ارقام Python اجرا شد."
        elif verified:
            status = STATUS_PARTIAL
            reason = (
                f"تنها {len(verified)} از {len(scenarios)} سناریو مشارکت منطبق مدل را نشان داد."
            )
        else:
            status = STATUS_FAILED
            reason = "مدل در دسترس بود اما هیچ سناریویی مشارکت منطبق و تاییدشده نشان نداد."
        return ValidationReport(
            status=status,
            probe=probe,
            scenarios=scenarios,
            claims=_claims(probe, scenarios, verified),
            limitations=limitations,
            reason=reason,
        )
    finally:
        shutil.rmtree(temp_root, ignore_errors=True)


def _claims(
    probe: RuntimeProbe,
    scenarios: list[ScenarioRecord],
    verified: list[ScenarioRecord],
) -> dict[str, Any]:
    return {
        "real_ollama_connected": probe.available,
        "model_identity_verified": probe.identity_verified,
        "model_is_qwen": probe.model_is_qwen,
        "model_identifier": probe.selected_model or UNAVAILABLE,
        "scenarios_executed": len(scenarios),
        "scenarios_with_verified_contribution": len(verified),
        "numerical_authority_python": (
            all(item.python_authority.get("intact") for item in scenarios)
            if scenarios
            else UNAVAILABLE
        ),
        "token_counts_measured": (
            any(item.measured_output_tokens for item in scenarios)
            if scenarios
            else UNAVAILABLE
        ),
        "model_text_delivered_in_report": (
            any(item.ai_contribution.get("delivered_in_report") is True for item in scenarios)
            if scenarios
            else UNAVAILABLE
        ),
        "offline_fallback_observed": (
            any(item.ai_contribution.get("offline_fallback_used") for item in scenarios)
            if scenarios
            else UNAVAILABLE
        ),
    }


def write_report(
    report: ValidationReport,
    *,
    json_path: Path | str | None = None,
    markdown_path: Path | str | None = None,
) -> list[Path]:
    written: list[Path] = []
    if json_path:
        written.append(report.write_json(Path(json_path)))
    if markdown_path:
        written.append(report.write_markdown(Path(markdown_path)))
    return written
