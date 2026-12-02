"""Opt-in P3-02 evidence from a real local Ollama/Qwen model.

The public CI runner has no Ollama model, so this test skips unless a local
service exposes Qwen.  Run it on the owner's Windows target:

    python -m pytest tests/test_p3_02_real_ollama.py -o addopts="" -q -s

Set ``P3_02_EVIDENCE_JSON`` to also write the three execution records.
A skip is never reported as success.
"""

from __future__ import annotations

import os
from pathlib import Path

import pytest

from local_office_ai.ai.runtime_validation import run_validation
from local_office_ai.core.settings import load_settings

pytestmark = pytest.mark.requires_ollama


def test_real_ollama_produces_three_verified_records():
    settings = load_settings()
    settings.ollama_base_url = os.environ.get("OLLAMA_BASE_URL", settings.ollama_base_url)
    report = run_validation(settings, model=os.environ.get("OLLAMA_MODEL", ""))
    if report.probe.status in {"unavailable", "no_qwen", "model_missing"}:
        pytest.skip(
            "Ollama/Qwen is not available in this environment; the owner must run this on Windows."
        )
    evidence = os.environ.get("P3_02_EVIDENCE_JSON")
    if evidence:
        report.write_json(Path(evidence))
    data = report.to_dict()
    assert report.status == "verified", data
    assert len(data["scenarios"]) == 3
    for scenario in data["scenarios"]:
        assert scenario["request_id"] != "Unavailable"
        assert scenario["validation"]["is_grounded"] is True
        assert scenario["python_authority"]["intact"] is True
        assert scenario["ai_contribution"]["narrative_admitted_to_report"] is True
        assert isinstance(scenario["tokens"]["output_tokens"], int)
        assert scenario["tokens"]["output_tokens"] > 0
    assert data["claims"]["numerical_authority_python"] is True
