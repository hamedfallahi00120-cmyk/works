"""P3-02 real Ollama/Qwen runtime validation evidence.

Run this on the Windows target with the existing virtual environment:

    F:\\Local-Office-AI\\venv\\Scripts\\python.exe scripts\\p3_02_real_ollama_validation.py ^
        --json data\\processed\\p3_02_runtime_validation.json ^
        --markdown data\\processed\\p3_02_runtime_validation.md

Optional real inputs instead of the built-in synthetic fixtures:

    ... --file F:\\work\\sample.xlsx --folder F:\\work\\monthly

Exit codes: 0 = all three scenarios verified, 2 = Ollama/Qwen unavailable
(UNVERIFIED), 3 = partial, 4 = failed.  A skip or an unavailable service is
never reported as success.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

from local_office_ai.ai.runtime_validation import (  # noqa: E402
    STATUS_FAILED,
    STATUS_PARTIAL,
    STATUS_UNVERIFIED,
    STATUS_VERIFIED,
    run_validation,
)
from local_office_ai.core.settings import load_settings  # noqa: E402

EXIT_CODES = {
    STATUS_VERIFIED: 0,
    STATUS_UNVERIFIED: 2,
    STATUS_PARTIAL: 3,
    STATUS_FAILED: 4,
}


def main() -> int:
    parser = argparse.ArgumentParser(description="P3-02 real Ollama/Qwen runtime validation")
    parser.add_argument("--model", default="", help="Exact Ollama model name, e.g. qwen3.5:9b")
    parser.add_argument("--file", type=Path, default=None, help="Workbook for the single-file scenarios")
    parser.add_argument("--folder", type=Path, default=None, help="Folder for the multi-file scenario")
    parser.add_argument("--json", type=Path, default=None, help="Write the JSON evidence here")
    parser.add_argument("--markdown", type=Path, default=None, help="Write the Markdown evidence here")
    parser.add_argument(
        "--timeout-seconds",
        type=float,
        default=None,
        help="Override every Ollama timeout (useful on CPU-only hosts)",
    )
    parser.add_argument(
        "--num-predict",
        type=int,
        default=None,
        help="Override the output token budget for both thinking and normal answers",
    )
    parser.add_argument(
        "--think",
        choices=("auto", "true", "false"),
        default=None,
        help="Force thinking on/off; 'auto' keeps the per-operation policy",
    )
    parser.add_argument(
        "--num-ctx",
        type=int,
        default=None,
        help="Override the Ollama context window",
    )
    args = parser.parse_args()

    settings = load_settings()
    if args.timeout_seconds is not None:
        settings.ollama_timeout_seconds = args.timeout_seconds
        for field in (
            "ollama_timeout_short_seconds",
            "ollama_timeout_single_file_seconds",
            "ollama_timeout_multi_file_seconds",
            "ollama_timeout_specialist_seconds",
            "ollama_timeout_report_seconds",
        ):
            setattr(settings, field, args.timeout_seconds)
    if args.num_predict is not None:
        settings.ollama_num_predict = args.num_predict
        settings.ollama_num_predict_thinking = args.num_predict
    if args.think is not None:
        settings.ollama_think = args.think
    if args.num_ctx is not None:
        settings.ollama_num_ctx = args.num_ctx
    report = run_validation(
        settings,
        model=args.model,
        input_file=args.file,
        folder=args.folder,
    )
    if args.json:
        report.write_json(args.json)
    if args.markdown:
        report.write_markdown(args.markdown)
    if args.json or args.markdown:
        print(report.to_markdown())
    else:
        print(report.to_json())
    return EXIT_CODES.get(report.status, 4)


if __name__ == "__main__":
    sys.exit(main())
