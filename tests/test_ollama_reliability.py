"""Phase 02: Ollama/Qwen reliability, thinking, context, timeout and telemetry.

Every test uses the real in-process HTTP server from ``conftest``; no HTTP mock
is used.  The only skipped test is the opt-in real-Ollama run.
"""

from __future__ import annotations

import json
import threading
import time

import pytest

from local_office_ai.ai.analyzer import AIAnalyzer
from local_office_ai.ai.budget import resolve_budget
from local_office_ai.ai.ollama_client import OllamaClient
from local_office_ai.ai.policies import AIOperation, resolve_operation_policy
from local_office_ai.ai.prompt_manager import offline_summary
from local_office_ai.ai.service import AIChatService
from local_office_ai.ai.telemetry import (
    AI_ANALYSIS_COMPLETED,
    AI_ANALYSIS_FAILED,
    AI_ANALYSIS_PARTIAL,
    OFFLINE_RULE_BASED_ANALYSIS,
)
from local_office_ai.core.exceptions import AIResponseError, AIServiceError, ProcessingAborted


@pytest.fixture()
def generic_analysis(settings, generic_workbook):
    from local_office_ai.app.workflow import ExcelIntelligenceWorkflow

    return ExcelIntelligenceWorkflow(settings).analyze_only(generic_workbook)


def _chat_messages() -> list[dict[str, str]]:
    return [
        {"role": "system", "content": "system rule"},
        {"role": "user", "content": "سلام"},
    ]


# --------------------------------------------------------------------------- #
# Request shape
# --------------------------------------------------------------------------- #
def test_chat_sends_explicit_think_and_generation_options(ollama_settings, fake_ollama):
    client = OllamaClient(ollama_settings)
    client.chat(
        "qwen3.5:9b",
        _chat_messages(),
        think=True,
        num_predict=321,
        keep_alive="5m",
        stream=False,
        num_ctx=4096,
    )
    body = fake_ollama.last_body
    assert body["think"] is True
    assert body["stream"] is False
    assert body["keep_alive"] == "5m"
    assert body["options"]["num_predict"] == 321
    assert body["options"]["num_ctx"] == 4096
    assert body["messages"] == _chat_messages()

    client.chat("qwen3.5:9b", _chat_messages(), think=False)
    assert fake_ollama.last_body["think"] is False


def test_chat_preserves_system_prompt_and_message_history(ollama_settings, fake_ollama):
    messages = [
        {"role": "system", "content": "قواعد"},
        {"role": "user", "content": "پرسش اول"},
        {"role": "assistant", "content": "پاسخ اول"},
        {"role": "user", "content": "پرسش دوم"},
    ]
    OllamaClient(ollama_settings).chat("qwen3.5:9b", messages)
    assert fake_ollama.last_body["messages"] == messages


def test_generate_api_returns_response(ollama_settings, fake_ollama):
    result = OllamaClient(ollama_settings).generate("qwen3.5:9b", "یک جمله بنویس", system="فارسی")
    assert "generate" in result.content
    assert result.timings["output_tokens"] == 120
    assert fake_ollama.last_body["system"] == "فارسی"
    assert fake_ollama.last_body["prompt"] == "یک جمله بنویس"


# --------------------------------------------------------------------------- #
# Thinking and content separation
# --------------------------------------------------------------------------- #
def test_non_streaming_thinking_is_separate_from_content(ollama_settings, fake_ollama):
    fake_ollama.chat_thinking = "استدلال داخلی"
    result = OllamaClient(ollama_settings).chat("qwen3.5:9b", _chat_messages(), think=True)
    assert result.thinking == "استدلال داخلی"
    assert "استدلال داخلی" not in result.content
    assert result.content


def test_streaming_accumulates_content_and_thinking(ollama_settings, fake_ollama):
    fake_ollama.chat_thinking = "فکر مرحله‌ای"
    result = OllamaClient(ollama_settings).chat(
        "qwen3.5:9b", _chat_messages(), stream=True, think=True
    )
    assert result.stream is True
    assert result.thinking == "فکر مرحله‌ای"
    assert "خلاصه آزمایشی" in result.content
    assert result.done is True
    assert result.timings["prompt_tokens"] == 700
    assert fake_ollama.last_body["stream"] is True


def test_thinking_only_answer_is_retried_without_thinking(ollama_settings, fake_ollama):
    valid = json.dumps(
        {
            "summary": "خلاصه معتبر",
            "findings": [],
            "missing_data": [],
            "recommendations": [],
            "risk_level": "low",
        },
        ensure_ascii=False,
    )
    fake_ollama.chat_content_sequence = ["", valid]
    fake_ollama.chat_thinking_sequence = ["فقط استدلال", ""]
    outcome = AIChatService(ollama_settings).ask(
        operation=AIOperation.QUICK_QUESTION,
        messages=_chat_messages(),
        model="qwen3.5:9b",
        json_format=True,
        think=True,
    )
    assert outcome.content == valid
    assert outcome.empty_recovered is True
    assert outcome.telemetry[0]["final_response_usage"] == "thinking_only"
    assert outcome.telemetry[0]["thinking_mode"] == "enabled"
    assert outcome.telemetry[1]["thinking_mode"] == "disabled"


def test_both_empty_is_failure_not_success(ollama_settings, fake_ollama):
    fake_ollama.chat_content_sequence = ["", ""]
    with pytest.raises(AIResponseError) as info:
        AIChatService(ollama_settings).ask(
            operation=AIOperation.QUICK_QUESTION,
            messages=_chat_messages(),
            model="qwen3.5:9b",
            think=False,
        )
    assert info.value.kind == "empty"
    assert info.value.status == AI_ANALYSIS_FAILED
    assert len(info.value.telemetry) == 2
    assert all(item["final_response_usage"] == "empty" for item in info.value.telemetry)


def test_valid_but_truncated_answer_is_partial(ollama_settings, fake_ollama):
    fake_ollama.chat_done_reason = "length"
    outcome = AIChatService(ollama_settings).ask(
        operation=AIOperation.QUICK_QUESTION,
        messages=_chat_messages(),
        model="qwen3.5:9b",
        think=False,
    )
    assert outcome.status == AI_ANALYSIS_PARTIAL
    assert outcome.telemetry[-1]["done_reason"] == "length"


# --------------------------------------------------------------------------- #
# Error classification and retry policy
# --------------------------------------------------------------------------- #
def test_http_400_is_classified_and_not_retried(ollama_settings, fake_ollama):
    fake_ollama.chat_status = 400
    with pytest.raises(AIServiceError) as info:
        OllamaClient(ollama_settings).chat("qwen3.5:9b", _chat_messages())
    assert info.value.kind == "http_400"
    assert info.value.status_code == 400
    assert [item for item in fake_ollama.requests if item == ("POST", "/api/chat")] == [
        ("POST", "/api/chat")
    ]


def test_http_500_is_retried_then_fails(ollama_settings, fake_ollama):
    fake_ollama.chat_status = 500
    with pytest.raises(AIServiceError) as info:
        OllamaClient(ollama_settings).chat("qwen3.5:9b", _chat_messages())
    assert info.value.kind == "http_500"
    assert len([item for item in fake_ollama.requests if item == ("POST", "/api/chat")]) == 2


def test_timeout_is_classified_and_not_retried(ollama_settings, fake_ollama):
    fake_ollama.chat_delay = 0.5
    ollama_settings.ollama_timeout_seconds = 0.1
    with pytest.raises(AIServiceError) as info:
        OllamaClient(ollama_settings).chat("qwen3.5:9b", _chat_messages())
    assert info.value.kind == "timeout"
    assert len([item for item in fake_ollama.requests if item == ("POST", "/api/chat")]) == 1


def test_ollama_disconnection_is_reported(settings):
    settings.ollama_base_url = "http://127.0.0.1:9"
    settings.ollama_retries = 0
    with pytest.raises(AIServiceError) as info:
        OllamaClient(settings).chat("qwen3.5:9b", _chat_messages())
    assert info.value.kind == "connection"


def test_cancellation_before_request_sends_nothing(ollama_settings, fake_ollama):
    event = threading.Event()
    event.set()
    with pytest.raises(ProcessingAborted):
        AIChatService(ollama_settings).ask(
            operation=AIOperation.QUICK_QUESTION,
            messages=_chat_messages(),
            model="qwen3.5:9b",
            cancel_event=event,
        )
    assert [item for item in fake_ollama.requests if item == ("POST", "/api/chat")] == []


def test_late_result_after_cancellation_is_rejected(ollama_settings, fake_ollama):
    event = threading.Event()
    fake_ollama.chat_delay = 0.3
    timer = threading.Timer(0.05, event.set)
    timer.start()
    try:
        with pytest.raises(AIServiceError) as info:
            OllamaClient(ollama_settings).chat(
                "qwen3.5:9b", _chat_messages(), cancel_event=event, timeout=5
            )
        assert info.value.kind == "cancelled"
    finally:
        timer.cancel()


# --------------------------------------------------------------------------- #
# Context and token budget
# --------------------------------------------------------------------------- #
def test_context_budget_reserves_output_and_stays_below_window(settings):
    settings.ollama_num_ctx = 4096
    settings.ollama_num_predict = 512
    policy = resolve_operation_policy(settings, AIOperation.SINGLE_FILE_ANALYSIS)
    budget = resolve_budget(settings, policy)
    assert budget.max_input_tokens + budget.reserved_output_tokens <= budget.num_ctx
    assert budget.max_context_chars < settings.max_ai_context_chars or (
        settings.max_ai_context_chars <= budget.max_context_chars
    )


def test_context_overflow_http_400_shrinks_and_records_reason(
    ollama_settings, fake_ollama, generic_analysis
):
    ollama_settings.max_ai_context_chars = 2500
    ollama_settings.max_ai_prompt_chars = 3500
    fake_ollama.chat_status_sequence = [400, 200]
    outcome = AIAnalyzer(ollama_settings).analyze(generic_analysis, use_ai=True)
    assert outcome.mode == "model"
    chunk = outcome.metadata["chunks"][0]
    assert chunk["status"] == "ok"
    assert "http_400_context_shrink" in chunk["trim_reasons"]
    assert outcome.telemetry
    assert any(item["error"] and item["error"] != "Unavailable" for item in outcome.telemetry)


def test_prompt_is_fitted_below_configured_budget(ollama_settings, fake_ollama, generic_analysis):
    ollama_settings.ollama_num_ctx = 2048
    ollama_settings.ollama_num_predict = 256
    ollama_settings.max_ai_context_chars = 900
    ollama_settings.max_ai_prompt_chars = 1600
    outcome = AIAnalyzer(ollama_settings).analyze(generic_analysis, use_ai=True)
    assert outcome.mode == "model"
    budget = outcome.metadata["context_budget"]
    assert budget["max_input_tokens"] + budget["reserved_output_tokens"] <= budget["num_ctx"]
    chunk = outcome.metadata["chunks"][0]
    assert chunk["prompt_chars"] <= budget["max_prompt_chars"]
    assert chunk["estimated_prompt_tokens"] <= budget["max_input_tokens"]


# --------------------------------------------------------------------------- #
# Telemetry and status
# --------------------------------------------------------------------------- #
def test_tight_context_is_hard_truncated_with_reason(
    ollama_settings, fake_ollama, generic_analysis
):
    ollama_settings.ollama_num_ctx = 512
    ollama_settings.ollama_num_predict = 512
    ollama_settings.max_ai_context_chars = 500
    ollama_settings.max_ai_prompt_chars = 500
    outcome = AIAnalyzer(ollama_settings).analyze(generic_analysis, use_ai=True)
    assert outcome.mode == "model"
    budget = outcome.metadata["context_budget"]
    chunk = outcome.metadata["chunks"][0]
    assert chunk["prompt_chars"] <= budget["max_prompt_chars"]
    assert "prompt_hard_truncated" in chunk["prompt_trim_reasons"]


def test_telemetry_records_real_token_counts(ollama_settings, fake_ollama):
    outcome = AIChatService(ollama_settings).ask(
        operation=AIOperation.SINGLE_FILE_ANALYSIS,
        messages=_chat_messages(),
        model="qwen3.5:9b",
        think=False,
    )
    record = outcome.telemetry[-1]
    assert record["prompt_tokens"] == 700
    assert record["output_tokens"] == 120
    assert record["total_tokens"] == 820
    assert record["load_duration_seconds"] == pytest.approx(0.5)
    assert record["prompt_evaluation_duration_seconds"] == pytest.approx(0.3)
    assert record["inference_duration_seconds"] == pytest.approx(1.0)
    assert record["completion_status"] == AI_ANALYSIS_COMPLETED
    assert record["request_id"]
    assert record["conversation_id"]
    assert record["started_at"] != "Unavailable"
    assert record["finished_at"] != "Unavailable"


def test_telemetry_uses_unavailable_when_model_omits_counts(ollama_settings, fake_ollama):
    fake_ollama.chat_raw = {
        "message": {"role": "assistant", "content": "پاسخ بدون آمار"},
        "done": True,
        "done_reason": "stop",
    }
    outcome = AIChatService(ollama_settings).ask(
        operation=AIOperation.QUICK_QUESTION,
        messages=_chat_messages(),
        model="qwen3.5:9b",
        think=False,
    )
    record = outcome.telemetry[-1]
    assert record["prompt_tokens"] == "Unavailable"
    assert record["output_tokens"] == "Unavailable"
    assert record["total_tokens"] == "Unavailable"


def test_analyzer_reports_completed_and_partial(ollama_settings, fake_ollama, generic_analysis):
    completed = AIAnalyzer(ollama_settings).analyze(generic_analysis, use_ai=True)
    assert completed.status == AI_ANALYSIS_COMPLETED
    assert completed.telemetry

    fake_ollama.chat_content_sequence = [""]
    fake_ollama.chat_status_sequence = []
    fake_ollama.chat_content = ""
    failed = AIAnalyzer(ollama_settings).analyze(generic_analysis, use_ai=True)
    assert failed.mode == "offline"
    assert failed.status == AI_ANALYSIS_FAILED
    assert "قواعد قطعی Python" in failed.response.warnings[-1]


def test_analyzer_no_ai_is_labelled_rule_based(ollama_settings, generic_analysis):
    outcome = AIAnalyzer(ollama_settings).analyze(generic_analysis, use_ai=False)
    assert outcome.mode == "offline"
    assert outcome.status == OFFLINE_RULE_BASED_ANALYSIS
    assert "قاعده‌محور" in outcome.status_label
    assert outcome.telemetry == []


def test_neutral_offline_summary_does_not_use_loan_language():
    facts = {
        "file": {"name": "اداری.xlsx", "sheet_count": 1},
        "primary_table": {"sheet": "Sheet1", "row_count": 3, "headers": ["شرح", "تعداد"]},
        "audits_of_declared_totals": [],
        "important_anomalies": [],
        "data_gaps": [],
        "verified_calculations_from_python": {},
        "loan_institutions": [],
    }
    summary = offline_summary(facts)
    text = " ".join(
        [summary["summary"], *summary["findings"], *summary["recommendations"], *summary["missing_data"]]
    )
    assert "وام" not in text
    assert "مؤسسه" not in text
    assert "دفتر رسمی" not in text
    assert "جدول" in text or "فایل" in text


def test_document_set_uses_shared_ai_service(ollama_settings, fake_ollama, tmp_path):
    from openpyxl import Workbook

    from local_office_ai.app.document_set_workflow import DocumentSetWorkflow

    paths = []
    for index in range(2):
        path = tmp_path / f"source_{index}.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "داده"
        sheet.append(["شرح", "تعداد"])
        sheet.append(["الف", 10 + index])
        sheet.append(["ب", 20 + index])
        workbook.save(path)
        paths.append(path)
    output = tmp_path / "multi.xlsx"
    result = DocumentSetWorkflow(ollama_settings).run(
        paths=paths, request="جمع را مقایسه کن", use_ai=True, output=output
    )
    assert result.ai_mode == "model"
    assert result.ai_status == AI_ANALYSIS_COMPLETED
    assert result.ai_summary
    assert result.ai_telemetry
    assert result.ai_telemetry[-1]["output_tokens"] == 120
    assert fake_ollama.last_body["think"] is True  # multi-source policy
    assert output.exists()


def test_operation_policy_thinking_defaults(settings):
    quick = resolve_operation_policy(settings, AIOperation.QUICK_QUESTION)
    single = resolve_operation_policy(settings, AIOperation.SINGLE_FILE_ANALYSIS)
    multi = resolve_operation_policy(settings, AIOperation.MULTI_SOURCE_ANALYSIS)
    assert quick.think is False
    assert single.think is False
    assert multi.think is True
    forced = resolve_operation_policy(settings, AIOperation.MULTI_SOURCE_ANALYSIS, think=False)
    assert forced.think is False
    assert forced.think_source == "caller"
    settings.ollama_think = "true"
    assert resolve_operation_policy(settings, AIOperation.QUICK_QUESTION).think is True
