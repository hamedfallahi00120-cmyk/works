"""Record one machine-readable test-evidence document.

The release builder attaches test evidence to a package only when the evidence
names the same commit the package was built from.  This module is the single
producer of that document: the CI workflow writes it after the test step, and a
developer can write the same document locally with ``--source local``.

Counts that the input does not contain stay ``None``.  A missing measurement is
never reported as zero, because a package must not claim a suite result it did
not observe.

Usage (CI):

    python scripts/test_evidence.py --junit test-results/junit.xml \
        --stdout-file pytest-output.txt --conclusion success \
        --output test-evidence/test-evidence.json

Usage (local):

    python scripts/test_evidence.py --source local --commit "$(git rev-parse HEAD)" \
        --junit test-results/junit.xml --stdout-file pytest-output.txt \
        --output test-evidence/local.json
"""

from __future__ import annotations

import argparse
import json
import os
import platform
import re
import sys
import xml.etree.ElementTree as ElementTree
from datetime import datetime, timezone
from pathlib import Path

EVIDENCE_SCHEMA = "local-office-ai/test-evidence/1"
DEFAULT_COMMAND = 'python -m pytest tests -o addopts="" -q -ra -m "not requires_sample"'
CONCLUSIONS = ("success", "failure", "unknown")
SOURCES = ("ci", "local")

# pytest's terminal summary, e.g. "562 passed, 2 skipped, 38 deselected in 304.02s".
# An absent token means the count is unknown, so only matched tokens are recorded.
_SUMMARY_TOKENS = {
    "passed": r"(\d+) passed",
    "failed": r"(\d+) failed",
    "errors": r"(\d+) errors?",
    "skipped": r"(\d+) skipped",
    "deselected": r"(\d+) deselected",
    "xfailed": r"(\d+) xfailed",
    "xpassed": r"(\d+) xpassed",
    "warnings": r"(\d+) warnings?",
}
_FULL_COMMIT = re.compile(r"^[0-9a-f]{40}$")


def parse_junit(path: Path) -> dict[str, int | None]:
    """Read the aggregate counts from a pytest JUnit XML file.

    Only top-level suites are summed; a nested ``<testsuite>`` is already part
    of its parent's counts, so iterating every descendant would double-count.
    """
    try:
        root = ElementTree.parse(path).getroot()
    except (OSError, ElementTree.ParseError):
        return {}
    if root.tag == "testsuite":
        suites = [root]
    else:
        suites = [child for child in root if child.tag == "testsuite"]
    if not suites:
        return {}
    totals = {"passed": 0, "failed": 0, "errors": 0, "skipped": 0}
    for suite in suites:
        failed = int(suite.get("failures") or 0)
        errors = int(suite.get("errors") or 0)
        skipped = int(suite.get("skipped") or 0)
        tests = int(suite.get("tests") or 0)
        totals["failed"] += failed
        totals["errors"] += errors
        totals["skipped"] += skipped
        totals["passed"] += max(tests - failed - errors - skipped, 0)
    return totals


def parse_pytest_summary(text: str) -> dict[str, int | None]:
    """Read the counts from the last pytest summary line in ``text``."""
    counts: dict[str, int | None] = {}
    lines = [line for line in text.splitlines() if re.search(r"\bin \d+(?:\.\d+)?s\b", line)]
    for line in reversed(lines):
        for name, pattern in _SUMMARY_TOKENS.items():
            match = re.search(pattern, line)
            if match:
                counts[name] = int(match.group(1))
        if counts:
            break
    return counts


def merge_counts(*sources: dict[str, int | None]) -> dict[str, int | None]:
    """Merge count maps; the first source that knows a count wins."""
    merged: dict[str, int | None] = {}
    for source in sources:
        for name, value in source.items():
            if merged.get(name) is None and value is not None:
                merged[name] = value
    return merged


def _env(name: str) -> str:
    return os.environ.get(name, "").strip()


def build_record(
    *,
    source: str,
    commit: str,
    counts: dict[str, int | None],
    command: str = DEFAULT_COMMAND,
    conclusion: str = "unknown",
    branch: str = "",
    repository: str = "",
    run_id: str = "",
    run_url: str = "",
    workflow: str = "",
    attempt: str = "",
    event: str = "",
    recorded_at: str | None = None,
) -> dict[str, object]:
    """Build the evidence document; identity fields are never invented."""
    return {
        "schema": EVIDENCE_SCHEMA,
        "source": source,
        "commit": commit,
        "branch": branch,
        "repository": repository,
        "run_id": run_id,
        "run_url": run_url,
        "workflow": workflow,
        "attempt": attempt,
        "event": event,
        "conclusion": conclusion,
        "command": command,
        "counts": counts,
        "recorded_at": recorded_at or datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "python": platform.python_version(),
        "platform": platform.platform(),
    }


def normalize_record(record: dict[str, object]) -> dict[str, object]:
    """Validate and fill one evidence record without changing its identity."""
    if not isinstance(record, dict):
        raise ValueError("test evidence must be a JSON object")
    schema = record.get("schema")
    if schema != EVIDENCE_SCHEMA:
        raise ValueError(f"unsupported test-evidence schema: {schema!r}")
    commit = str(record.get("commit") or "").strip()
    if not _FULL_COMMIT.match(commit):
        raise ValueError(f"test evidence needs a full 40-character commit, got {commit!r}")
    source = str(record.get("source") or "").strip()
    if source not in SOURCES:
        raise ValueError(f"test-evidence source must be one of {SOURCES}, got {source!r}")
    conclusion = str(record.get("conclusion") or "unknown").strip()
    if conclusion not in CONCLUSIONS:
        raise ValueError(f"test-evidence conclusion must be one of {CONCLUSIONS}, got {conclusion!r}")
    counts = record.get("counts") or {}
    if not isinstance(counts, dict):
        raise ValueError("test-evidence counts must be an object")
    normalized_counts: dict[str, int | None] = {}
    for name, value in counts.items():
        if value is None:
            normalized_counts[name] = None
        elif isinstance(value, bool) or not isinstance(value, int) or value < 0:
            raise ValueError(f"test-evidence count {name!r} must be a non-negative integer or null")
        else:
            normalized_counts[name] = value
    normalized = dict(record)
    normalized.update(
        {
            "source": source,
            "commit": commit,
            "conclusion": conclusion,
            "counts": normalized_counts,
            "command": str(record.get("command") or DEFAULT_COMMAND),
            "run_id": str(record.get("run_id") or ""),
            "run_url": str(record.get("run_url") or ""),
            "workflow": str(record.get("workflow") or ""),
        }
    )
    return normalized


def counts_text(counts: dict[str, int | None]) -> str:
    """Render known counts; an unknown count is named, never shown as zero."""
    if not counts:
        return "counts unavailable"
    order = ("passed", "failed", "errors", "skipped", "deselected", "xfailed", "xpassed")
    parts = [f"{name}={counts[name]}" for name in order if counts.get(name) is not None]
    return ", ".join(parts) if parts else "counts unavailable"


def describe_record(record: dict[str, object]) -> str:
    """One human-readable manifest line for a record."""
    origin = record.get("source") or "unknown"
    identity = f"commit {record.get('commit')}"
    if record.get("run_id"):
        identity += f", run {record.get('run_id')}"
    if record.get("run_url"):
        identity += f", {record.get('run_url')}"
    return (
        f"{origin}: {record.get('command')} -> {counts_text(record.get('counts') or {})} "
        f"({identity}, conclusion {record.get('conclusion')})"
    )


def load_record(path: Path) -> dict[str, object]:
    return normalize_record(json.loads(path.read_text(encoding="utf-8")))


def write_record(record: dict[str, object], path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(record, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return path


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Record machine-readable test evidence.")
    parser.add_argument("--output", required=True, help="where to write the evidence JSON")
    parser.add_argument("--source", default="ci" if _env("GITHUB_RUN_ID") else "local", choices=SOURCES)
    parser.add_argument("--commit", default=_env("GITHUB_SHA"), help="the tested commit (full SHA)")
    parser.add_argument("--branch", default=_env("GITHUB_HEAD_REF") or _env("GITHUB_REF_NAME"))
    parser.add_argument("--repository", default=_env("GITHUB_REPOSITORY"))
    parser.add_argument("--run-id", default=_env("GITHUB_RUN_ID"))
    parser.add_argument("--workflow", default=_env("GITHUB_WORKFLOW"))
    parser.add_argument("--attempt", default=_env("GITHUB_RUN_ATTEMPT"))
    parser.add_argument("--event", default=_env("GITHUB_EVENT_NAME"))
    parser.add_argument("--command", default=DEFAULT_COMMAND)
    parser.add_argument("--conclusion", default="unknown", choices=CONCLUSIONS)
    parser.add_argument("--junit", default=None, help="pytest JUnit XML written by the run")
    parser.add_argument("--stdout-file", default=None, help="captured pytest output for the summary line")
    args = parser.parse_args(argv)

    junit_counts = parse_junit(Path(args.junit)) if args.junit else {}
    stdout_counts: dict[str, int | None] = {}
    if args.stdout_file:
        try:
            stdout_counts = parse_pytest_summary(Path(args.stdout_file).read_text(encoding="utf-8", errors="ignore"))
        except OSError:
            stdout_counts = {}
    counts = merge_counts(junit_counts, stdout_counts)
    run_url = ""
    if _env("GITHUB_SERVER_URL") and args.repository and args.run_id:
        run_url = f"{_env('GITHUB_SERVER_URL')}/{args.repository}/actions/runs/{args.run_id}"
    try:
        record = normalize_record(
            build_record(
                source=args.source,
                commit=args.commit,
                counts=counts,
                command=args.command,
                conclusion=args.conclusion,
                branch=args.branch,
                repository=args.repository,
                run_id=args.run_id,
                run_url=run_url,
                workflow=args.workflow,
                attempt=args.attempt,
                event=args.event,
            )
        )
    except ValueError as error:
        print(f"cannot record test evidence: {error}", file=sys.stderr)
        return 2
    write_record(record, Path(args.output))
    print(f"test evidence: {args.output}")
    print(f"  {describe_record(record)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
