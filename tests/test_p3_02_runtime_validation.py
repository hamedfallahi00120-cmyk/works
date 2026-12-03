"""P3-02 runtime-validation contract tests.

These tests use a real in-process HTTP server (the shared ``fake_ollama``
fixture), so the transport, retry and grounding paths are exercised without a
real model.  They verify the *harness contract*; they are not evidence of real
Qwen participation.  The opt-in ``tests/test_p3_02_real_ollama.py`` produces
that evidence on the owner's machine.
"""

from __future__ import annotations

import json
import threading
from pathlib import Path

import pytest

from local_office_ai.ai.ollama_client import OllamaClient
from local_office_ai.ai.policies import AIOperation
from local_office_ai.ai.runtime_validation import (
    STATUS_FAILED,
    STATUS_PARTIAL,
    STATUS_UNVERIFIED,
    STATUS_VERIFIED,
    _telemetry_tokens,
    build_validation_workbook,
    probe_runtime,
    run_validation,
)
from local_office_ai.ai.service import AIChatService
from local_office_ai.core.exceptions import AIServiceError, ProcessingAborted


def _client(settings) -> OllamaClient:
    return OllamaClient(settings)


def _short_messages() -> list[dict[str, str]]:
    return [{"role": "user", "content": "سلام"}]


# --------------------------------------------------------------------------- #
# Runtime probe
# --------------------------------------------------------------------------- #
def test_probe_reads_version_model_identity_and_loaded_state(ollama_settings, fake_ollama):
    probe = probe_runtime(ollama_settings, client=_client(ollama_settings))
    assert probe.status == "available"
    assert probe.version == "0.12.3"
    assert probe.selected_model == "qwen3.5:9b"
    assert probe.identity_verified is True
    assert probe.model_identity["family"] == "qwen3"
    assert probe.model_identity["parameter_size"] == "9B"
    assert probe.model_identity["quantization_level"] == "Q4_K_M"
    assert probe.running_models["loaded"] is True
    assert probe.running_models["size_vram"] == 5_000_000_000
    assert ("GET", "/api/version") in fake_ollama.requests
    assert ("POST", "/api/show") in fake_ollama.requests
    assert ("GET", "/api/ps") in fake_ollama.requests


def test_probe_reports_missing_qwen_without_guessing(ollama_settings, fake_ollama):
    fake_ollama.models = [
        {"name": "llama3:8b", "size": 4_000_000_000, "details": {"family": "llama"}}
    ]
    probe = probe_runtime(ollama_settings, client=_client(ollama_settings))
    assert probe.status == "no_qwen"
    assert probe.selected_model == ""
    assert probe.identity_verified is False


def test_probe_reports_unreachable_service(settings):
    settings.ollama_base_url = "http://127.0.0.1:9"
    settings.ollama_connect_timeout_seconds = 0.5
    probe = probe_runtime(settings)
    assert probe.status == "unavailable"
    # A closed local port can be refused (connection) or silently dropped
    # (timeout) depending on the host firewall; both mean unreachable.
    assert probe.error_kind in {"connection", "timeout"}
    assert probe.version == "Unavailable"


@pytest.mark.parametrize("kind", ["connection", "timeout"])
def test_probe_preserves_the_service_error_kind(settings, kind):
    class _FailingClient:
        def version(self, **kwargs):
            raise AIServiceError("unreachable", kind=kind)

        def list_models(self, **kwargs):
            raise AssertionError("list_models must not run after version fails")

    probe = probe_runtime(settings, client=_FailingClient())
    assert probe.status == "unavailable"
    assert probe.error_kind == kind
    assert probe.version == "Unavailable"


def test_probe_honours_explicit_missing_model(ollama_settings, fake_ollama):
    probe = probe_runtime(ollama_settings, client=_client(ollama_settings), model="qwen9:99b")
    assert probe.status == "model_missing"
    assert probe.selected_model == "qwen9:99b"


def test_probe_refuses_an_explicit_non_qwen_model(ollama_settings, fake_ollama):
    probe = probe_runtime(ollama_settings, client=_client(ollama_settings), model="llama3:8b")
    assert probe.status == "not_qwen"
    assert probe.model_is_qwen is False
    report = run_validation(
        ollama_settings, client=_client(ollama_settings), model="llama3:8b"
    )
    assert report.status == STATUS_UNVERIFIED
    assert report.scenarios == []
    assert report.to_dict()["claims"]["model_is_qwen"] is False


# --------------------------------------------------------------------------- #
# Three-scenario evidence
# --------------------------------------------------------------------------- #
def test_harness_records_three_grounded_scenarios(ollama_settings, fake_ollama):
    report = run_validation(ollama_settings, client=_client(ollama_settings))
    assert report.status == STATUS_VERIFIED, report.to_dict()
    assert len(report.scenarios) == 3
    keys = [item.key for item in report.scenarios]
    assert keys == [
        "short_admin_question",
        "complex_analytical_interpretation",
        "multi_file_analysis",
    ]
    for scenario in report.scenarios:
        data = scenario.to_dict()
        assert data["model"] == "qwen3.5:9b"
        assert data["request_id"] != "Unavailable"
        assert data["conversation_id"] != "Unavailable"
        assert isinstance(data["tokens"]["output_tokens"], int)
        assert data["tokens"]["output_tokens"] > 0
        assert isinstance(data["duration"]["total_duration_seconds"], (int, float))
        assert data["thinking_mode"] in {"enabled", "disabled"}
        assert data["completion_state"] in {"AI_ANALYSIS_COMPLETED", "AI_ANALYSIS_PARTIAL"}
        assert data["validation"]["is_grounded"] is True
        assert data["python_facts"]["allowed_numbers_count"] > 0
        assert data["python_facts"]["facts_digest"]
        assert data["ai_contribution"]["verdict"] == "grounded_model_narrative"
        assert data["ai_contribution"]["narrative_admitted_to_report"] is True
        assert data["ai_contribution"]["model_text_excerpt"]
        assert len(data["ai_contribution"]["model_text_excerpt"]) <= 1200
        assert data["ai_contribution"]["content_digest"]
        assert data["reliability"]["attempts"] >= 1
        assert data["reliability"]["done_reasons"]
        if data["key"] == "multi_file_analysis":
            assert data["ai_contribution"]["delivered_in_report"] is True
        assert data["python_authority"]["intact"] is True
        assert data["verified_contribution"] is True
    claims = report.to_dict()["claims"]
    assert claims["real_ollama_connected"] is True
    assert claims["model_identity_verified"] is True
    assert claims["scenarios_with_verified_contribution"] == 3
    assert claims["numerical_authority_python"] is True
    assert claims["token_counts_measured"] is True
    assert claims["model_text_delivered_in_report"] is True


def test_harness_marks_a_fabricated_number_as_not_verified(ollama_settings, fake_ollama):
    fake_ollama.chat_content = json.dumps(
        {
            "summary": "جمع کل ۹۹۹۹۹۹ است.",
            "findings": ["مقدار ساختگی"],
            "missing_data": [],
            "recommendations": [],
            "risk_level": "low",
        },
        ensure_ascii=False,
    )
    report = run_validation(ollama_settings, client=_client(ollama_settings))
    assert report.status != STATUS_VERIFIED
    assert any(item.validation["unsupported_numbers"] for item in report.scenarios)
    assert all(item.ai_contribution["narrative_admitted_to_report"] is False for item in report.scenarios)
    assert report.to_dict()["claims"]["scenarios_with_verified_contribution"] == 0


def test_harness_does_not_verify_without_model_identity(ollama_settings, fake_ollama):
    fake_ollama.show_payload = {}
    report = run_validation(ollama_settings, client=_client(ollama_settings))
    assert report.probe.identity_verified is False
    assert report.status == STATUS_PARTIAL
    assert len(report.scenarios) == 3


# --------------------------------------------------------------------------- #
# Honest unverified / failed outcomes
# --------------------------------------------------------------------------- #
def test_unavailable_service_is_unverified_and_has_no_scenarios(settings):
    settings.ollama_base_url = "http://127.0.0.1:9"
    settings.ollama_connect_timeout_seconds = 0.5
    report = run_validation(settings)
    assert report.status == STATUS_UNVERIFIED
    assert report.scenarios == []
    data = report.to_dict()
    assert data["ollama"]["version"] == "Unavailable"
    assert data["claims"]["real_ollama_connected"] is False
    assert data["claims"]["numerical_authority_python"] == "Unavailable"
    assert data["claims"]["token_counts_measured"] == "Unavailable"
    assert "output_tokens" not in json.dumps(data, ensure_ascii=False)


def test_no_qwen_is_unverified_and_calls_no_model(ollama_settings, fake_ollama):
    fake_ollama.models = [
        {"name": "llama3:8b", "size": 4_000_000_000, "details": {"family": "llama"}}
    ]
    report = run_validation(ollama_settings, client=_client(ollama_settings))
    assert report.status == STATUS_UNVERIFIED
    assert report.probe.status == "no_qwen"
    assert [item for item in fake_ollama.requests if item == ("POST", "/api/chat")] == []


def test_timeout_falls_back_offline_and_never_claims_success(ollama_settings, fake_ollama):
    fake_ollama.chat_delay = 1.5
    for field in (
        "ollama_timeout_seconds",
        "ollama_timeout_short_seconds",
        "ollama_timeout_single_file_seconds",
        "ollama_timeout_multi_file_seconds",
        "ollama_timeout_specialist_seconds",
        "ollama_timeout_report_seconds",
    ):
        setattr(ollama_settings, field, 0.1)
    report = run_validation(ollama_settings, client=_client(ollama_settings))
    assert report.status == STATUS_FAILED
    assert len(report.scenarios) == 3
    for scenario in report.scenarios:
        assert scenario.mode == "offline"
        assert scenario.status == "AI_ANALYSIS_FAILED"
        assert scenario.ai_contribution["offline_fallback_used"] is True
        assert scenario.ai_contribution["narrative_admitted_to_report"] is False
        assert scenario.tokens["output_tokens"] == "Unavailable"


def test_empty_model_answer_falls_back_offline(ollama_settings, fake_ollama):
    fake_ollama.chat_content = ""
    report = run_validation(ollama_settings, client=_client(ollama_settings))
    assert report.status == STATUS_FAILED
    assert all(item.mode == "offline" for item in report.scenarios)
    assert any("خالی" in item.error for item in report.scenarios)


def test_telemetry_tokens_never_invent_a_count():
    summary = _telemetry_tokens(
        [
            {"prompt_tokens": "Unavailable", "output_tokens": "Unavailable"},
            {"prompt_tokens": "Unavailable", "output_tokens": "Unavailable"},
        ]
    )
    assert summary["prompt_tokens"] == "Unavailable"
    assert summary["output_tokens"] == "Unavailable"
    assert summary["total_tokens"] == "Unavailable"
    assert summary["measured_fields"] == 0
    assert summary["measurement_complete"] is False


def test_telemetry_tokens_refuse_a_partial_total():
    summary = _telemetry_tokens(
        [
            {"prompt_tokens": 100, "output_tokens": 20},
            {"prompt_tokens": 50, "output_tokens": "Unavailable"},
        ]
    )
    assert summary["prompt_tokens"] == 150
    assert summary["output_tokens"] == "Unavailable"
    assert summary["total_tokens"] == "Unavailable"
    assert summary["measurement_complete"] is False


# --------------------------------------------------------------------------- #
# Existing AI service contracts that P3-02 relies on
# --------------------------------------------------------------------------- #
def test_short_question_retry_policy_and_cancellation(ollama_settings, fake_ollama):
    fake_ollama.chat_status_sequence = [500, 200]
    outcome = AIChatService(ollama_settings).ask(
        operation=AIOperation.QUICK_QUESTION,
        messages=_short_messages(),
        model="qwen3.5:9b",
        think=False,
    )
    assert outcome.attempts == 2
    assert outcome.retry_count == 1
    assert outcome.content

    fake_ollama.chat_status = 400
    fake_ollama.chat_status_sequence = []
    with pytest.raises(AIServiceError) as info:
        AIChatService(ollama_settings).ask(
            operation=AIOperation.QUICK_QUESTION,
            messages=_short_messages(),
            model="qwen3.5:9b",
            think=False,
        )
    assert info.value.kind == "http_400"
    assert info.value.status_code == 400


def test_cancellation_stops_before_the_model_is_called(ollama_settings, fake_ollama):
    event = threading.Event()
    event.set()
    with pytest.raises(ProcessingAborted):
        AIChatService(ollama_settings).ask(
            operation=AIOperation.QUICK_QUESTION,
            messages=_short_messages(),
            model="qwen3.5:9b",
            think=False,
            cancel_event=event,
        )
    assert [item for item in fake_ollama.requests if item == ("POST", "/api/chat")] == []


def test_synthetic_fixture_is_a_real_workbook(tmp_path: Path):
    path = build_validation_workbook(tmp_path / "sample.xlsx")
    from openpyxl import load_workbook

    workbook = load_workbook(path)
    sheet = workbook[workbook.sheetnames[0]]
    assert sheet["A1"].value.startswith("گزارش")
    assert sheet["A3"].value == "شاخص"
    assert sheet["B4"].value == 300


def test_allowed_numbers_include_structure_confidence(tmp_path: Path, settings):
    from decimal import Decimal

    from local_office_ai.ai.context_builder import allowed_numbers
    from local_office_ai.app.workflow import ExcelIntelligenceWorkflow
    from local_office_ai.excel.normalization import canonical_number

    path = build_validation_workbook(tmp_path / "sample.xlsx")
    analysis = ExcelIntelligenceWorkflow(settings).analyze_only(path)
    allowed = allowed_numbers(analysis)
    confidence = Decimal(str(analysis.structure_confidence))
    assert canonical_number(confidence) in allowed
    assert canonical_number(confidence * 100) in allowed
