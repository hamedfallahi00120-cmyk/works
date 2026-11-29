"""Phase 02 acceptance evidence from a real local Ollama/Qwen model.

Run this on the Windows target after activating the existing environment:

    F:\\Local-Office-AI\\venv\\Scripts\\python.exe scripts\\phase02_real_ollama_check.py

Optional real workbook analysis:

    ... phase02_real_ollama_check.py --file F:\\work\\sample.xlsx --output evidence.json

Exit codes: 0 = real model answered with measured output tokens, 2 = Ollama or
Qwen is unavailable, 3 = the model answer was empty or unusable.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

from local_office_ai.ai.analyzer import AIAnalyzer
from local_office_ai.ai.ollama_client import OllamaClient
from local_office_ai.ai.policies import AIOperation
from local_office_ai.ai.service import AIChatService
from local_office_ai.ai.telemetry import AI_ANALYSIS_FAILED
from local_office_ai.core.exceptions import AIServiceError
from local_office_ai.core.settings import load_settings


def _select_model(client: OllamaClient) -> str:
    for model in client.preferred_models():
        if "qwen" in model.name.lower():
            return model.name
    return ""


def main() -> int:
    parser = argparse.ArgumentParser(description="Real Qwen evidence for Phase 02")
    parser.add_argument("--model", default="", help="Exact Ollama model name, e.g. qwen3.5:9b")
    parser.add_argument("--file", type=Path, default=None, help="Optional Excel workbook to analyze")
    parser.add_argument("--output", type=Path, default=None, help="Write the JSON evidence here")
    args = parser.parse_args()

    settings = load_settings()
    client = OllamaClient(settings)
    try:
        model = args.model or _select_model(client)
    except AIServiceError as exc:
        print(json.dumps({"status": "unavailable", "reason": str(exc), "kind": exc.kind}, ensure_ascii=False))
        return 2
    if not model:
        print(json.dumps({"status": "unavailable", "reason": "no Qwen model in Ollama"}, ensure_ascii=False))
        return 2

    service = AIChatService(settings, client)
    evidence: dict = {"model": model, "ollama": settings.ollama_base_url, "runs": []}
    try:
        outcome = service.ask(
            operation=AIOperation.QUICK_QUESTION,
            messages=[
                {"role": "system", "content": "فقط یک جمله کوتاه فارسی بنویس."},
                {"role": "user", "content": "سلام، خودت را در یک جمله معرفی کن."},
            ],
            model=model,
            think=False,
        )
    except AIServiceError as exc:
        evidence["status"] = AI_ANALYSIS_FAILED
        evidence["error"] = str(exc)
        evidence["kind"] = exc.kind
        evidence["telemetry"] = list(exc.telemetry)
        print(json.dumps(evidence, ensure_ascii=False, indent=2))
        return 3 if exc.kind == "empty" else 2

    evidence["runs"].append(
        {
            "operation": "quick_question",
            "status": outcome.status,
            "content": outcome.content,
            "telemetry": outcome.telemetry,
        }
    )

    if args.file:
        from local_office_ai.app.workflow import ExcelIntelligenceWorkflow

        analysis = ExcelIntelligenceWorkflow(settings).analyze_only(args.file)
        analyzed = AIAnalyzer(settings, client).analyze(analysis, model=model, use_ai=True)
        evidence["runs"].append(
            {
                "operation": "single_file_analysis",
                "status": analyzed.status,
                "content": analyzed.response.summary,
                "telemetry": analyzed.telemetry,
                "metadata": analyzed.metadata,
            }
        )

    last = evidence["runs"][-1]
    measured = any(
        isinstance(item.get("output_tokens"), int) and item["output_tokens"] > 0
        for item in last["telemetry"]
    )
    evidence["status"] = last["status"]
    evidence["measured_output_tokens"] = measured
    text = json.dumps(evidence, ensure_ascii=False, indent=2)
    if args.output:
        args.output.write_text(text, encoding="utf-8")
    print(text)
    return 0 if measured and last["content"].strip() else 3


if __name__ == "__main__":
    sys.exit(main())
