"""Opt-in real Qwen execution evidence for Phase 02.

The public CI runner has no Ollama model, so this test skips unless a local
Ollama service exposes a Qwen model.  The owner must run it on the Windows
target to produce real-model evidence; a skip is never reported as success.
"""

from __future__ import annotations

import os

import pytest

from local_office_ai.ai.ollama_client import OllamaClient
from local_office_ai.ai.policies import AIOperation
from local_office_ai.ai.service import AIChatService
from local_office_ai.core.settings import load_settings

pytestmark = pytest.mark.requires_ollama


def _real_settings():
    settings = load_settings()
    settings.ollama_base_url = os.environ.get("OLLAMA_BASE_URL", settings.ollama_base_url)
    return settings


def _available_qwen(settings) -> str | None:
    try:
        models = OllamaClient(settings).preferred_models()
    except Exception:  # noqa: BLE001 - absence means skip
        return None
    for model in models:
        if "qwen" in model.name.lower():
            return model.name
    return None


def test_real_qwen_chat_has_content_and_measured_tokens():
    settings = _real_settings()
    model = _available_qwen(settings)
    if not model:
        pytest.skip("Ollama/Qwen is not available in this environment; owner must run on Windows.")
    outcome = AIChatService(settings).ask(
        operation=AIOperation.QUICK_QUESTION,
        messages=[
            {"role": "system", "content": "فقط یک جمله کوتاه فارسی بنویس."},
            {"role": "user", "content": "سلام، خودت را در یک جمله معرفی کن."},
        ],
        model=model,
        think=False,
    )
    assert outcome.content.strip()
    record = outcome.telemetry[-1]
    assert isinstance(record["output_tokens"], int)
    assert record["output_tokens"] > 0
    assert record["model_name"] == model
    assert record["completion_status"] in {
        "AI_ANALYSIS_COMPLETED",
        "AI_ANALYSIS_PARTIAL",
    }
