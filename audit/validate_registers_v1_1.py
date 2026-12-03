#!/usr/bin/env python3
"""Validate the AUDIT-01 (v1.1) corrected registers.

This is the executable evidence for the documentation-only AUDIT-01 task.  It
checks that the corrected registers are internally consistent, that the
dependency graph is acyclic and obeys the required stage order, that the scoring
arithmetic is reproducible, and that every referenced path / function anchor
really exists at the audited baseline.

Exit code 0 = all checks pass, 1 = at least one failure.
"""

from __future__ import annotations

import csv
import re
from collections import Counter, defaultdict
from pathlib import Path

AUDIT = Path(__file__).resolve().parent
ROOT = AUDIT.parent
SRC = ROOT / "src" / "local_office_ai"

FAILURES: list[str] = []
CHECKS = 0


def check(condition: bool, message: str) -> None:
    global CHECKS
    CHECKS += 1
    if not condition:
        FAILURES.append(message)


def read_csv(name: str) -> list[dict]:
    with (AUDIT / name).open(encoding="utf-8-sig") as handle:
        return list(csv.DictReader(handle))


def function_exists(filename: str, function: str) -> bool:
    matches = list(SRC.rglob(filename)) + list((ROOT / "scripts").glob(filename))
    if not matches:
        return False
    pattern = re.compile(rf"^\s*(?:async\s+)?def\s+{re.escape(function)}\s*\(", re.MULTILINE)
    return any(pattern.search(path.read_text(encoding="utf-8", errors="ignore")) for path in matches)


def class_exists(filename: str, name: str) -> bool:
    matches = list(SRC.rglob(filename))
    if not matches:
        return False
    pattern = re.compile(rf"^class\s+{re.escape(name)}\b", re.MULTILINE)
    return any(pattern.search(path.read_text(encoding="utf-8", errors="ignore")) for path in matches)


def main() -> int:
    requirements = read_csv("requirement_register_v1_1.csv")
    defects = read_csv("defect_register_v1_1.csv")
    roadmap = read_csv("corrective_roadmap_v1_1.csv")
    edges = read_csv("dependency_graph_v1_1.csv")
    order = read_csv("dependency_order_v1_1.csv")
    crosswalk = read_csv("ext_crosswalk_v1_1.csv")
    scoring = read_csv("scoring_recalculation_v1_1.csv")
    summary = {row["metric"]: row["value"] for row in read_csv("scoring_summary_v1_1.csv")}
    trace = read_csv("traceability_matrix_v1_1.csv")

    # --- requirement register -------------------------------------------
    check(len(requirements) == 119, f"expected 119 requirements, got {len(requirements)}")
    req_ids = [r["requirement_id"] for r in requirements]
    check(len(req_ids) == len(set(req_ids)), "duplicate requirement_id")
    allowed_ns = {"AI", "FMT", "MS", "REP", "QG", "HW", "AUD"}
    check(all(r["namespace"] in allowed_ns for r in requirements),
          "unexpected requirement namespace")
    check(not any(r["requirement_id"].startswith("EXT-") for r in requirements),
          "requirement register still contains EXT-* ids (should be FMT-* + EXT crosswalk)")
    fmt_ids = {r["requirement_id"] for r in requirements if r["namespace"] == "FMT"}
    check(fmt_ids == {f"FMT-{i:02d}" for i in range(1, 17)},
          "FMT namespace is not exactly FMT-01..FMT-16")

    qg = {r["original_id"]: r for r in requirements if r["original_id"] in {"QG-01", "QG-02", "QG-03"}}
    for key in ("QG-01", "QG-02", "QG-03"):
        row = qg.get(key)
        check(row is not None, f"{key} missing")
        if row:
            check(row["verification_status"] != "VERIFIED",
                  f"{key} must not be VERIFIED without identifier evidence")
            check(row["mapping_status"] == "ASSUMED",
                  f"{key} mapping_status must be ASSUMED")
    status_counts = Counter(r["verification_status"] for r in requirements)
    check(status_counts["VERIFIED"] == 64,
          f"expected 64 VERIFIED after QG correction, got {status_counts['VERIFIED']}")
    check(status_counts["PARTIALLY VERIFIED"] == 25,
          f"expected 25 PARTIALLY VERIFIED, got {status_counts['PARTIALLY VERIFIED']}")
    check(sum(status_counts.values()) == 119, "status counts do not sum to 119")

    # --- defect register: four independent axes -------------------------
    check(len(defects) == 20, f"expected 20 defects, got {len(defects)}")
    defect_ids = [d["defect_id"] for d in defects]
    check(len(defect_ids) == len(set(defect_ids)), "duplicate defect_id")
    severities = {"CRITICAL", "HIGH", "MEDIUM", "LOW", "INFORMATIONAL"}
    priorities = {"P0", "P1", "P2", "P3"}
    blocking = {"YES", "NO"}
    verifications = {"VERIFIED", "PARTIALLY VERIFIED", "CODE-ONLY", "UNVERIFIED", "FAILED"}
    for d in defects:
        check(d["severity"] in severities, f"{d['defect_id']} bad severity")
        check(d["priority"] in priorities, f"{d['defect_id']} bad priority")
        check(d["release_blocking"] in blocking, f"{d['defect_id']} bad release_blocking")
        check(d["verification_status"] in verifications, f"{d['defect_id']} bad verification_status")
        check(bool(d["remediation_task"].strip()), f"{d['defect_id']} missing remediation_task")
        check(bool(d["acceptance_test"].strip()), f"{d['defect_id']} missing acceptance_test")
    check(sum(1 for d in defects if d["release_blocking"] == "YES") == 6,
          "expected exactly 6 release-blocking defects (P0)")
    check(sum(1 for d in defects if d["priority"] == "P0") == 6,
          "expected exactly 6 P0 defects")

    # D-02b / D-12 / D-13 remediation tracking
    by_id = {d["defect_id"]: d for d in defects}
    check(by_id["D-02b"]["remediation_task"] == "P0-2b", "D-02b not mapped to P0-2b")
    check("duplicate_control.py" not in by_id["D-02b"]["files"],
          "D-02b still misattributes duplicate_control.py")
    check(by_id["D-12"]["remediation_task"] == "P2-5", "D-12 not mapped to P2-5")
    check(by_id["D-13"]["remediation_task"] == "P2-6", "D-13 not mapped to P2-6")

    # --- roadmap and dependency graph -----------------------------------
    task_ids = {r["task_id"] for r in roadmap}
    check("P0-2b" in task_ids and "P2-5" in task_ids and "P2-6" in task_ids,
          "new remediation tasks missing from roadmap")
    for d in defects:
        check(d["remediation_task"] in task_ids,
              f"{d['defect_id']} task {d['remediation_task']} not in roadmap")
    for row in edges:
        check(row["task"] in task_ids, f"edge task {row['task']} unknown")
        check(row["depends_on"] in task_ids, f"edge prerequisite {row['depends_on']} unknown")

    # Cycle detection + order check
    graph: dict[str, set[str]] = defaultdict(set)
    for row in edges:
        graph[row["task"]].add(row["depends_on"])
    visiting: set[str] = set()
    done: set[str] = set()

    def has_cycle(node: str) -> bool:
        if node in done:
            return False
        if node in visiting:
            return True
        visiting.add(node)
        for prereq in graph.get(node, set()):
            if has_cycle(prereq):
                return True
        visiting.discard(node)
        done.add(node)
        return False

    check(not any(has_cycle(task) for task in task_ids), "dependency graph contains a cycle")
    order_list = [row["task"] for row in order]
    check(set(order_list) == task_ids, "topological order does not cover every task")
    position = {task: i for i, task in enumerate(order_list)}
    for row in edges:
        check(position[row["depends_on"]] < position[row["task"]],
              f"order violates {row['depends_on']} -> {row['task']}")

    # Required stage order: row indicators -> month-in-row -> multi-source -> temporal
    check(position["P1-0"] < position["P1-5"], "P1-0 (row indicators) must precede P1-5 (month-in-row)")
    check(position["P1-5"] < position["P1-6"], "P1-5 (month-in-row) must precede P1-6 (multi-source)")
    check(position["P1-6"] < position["P1-1"], "P1-6 (multi-source) must precede P1-1 (temporal comparison)")
    check(not ("P1-6" in graph.get("P1-2", set()) or "P1-2" in graph.get("P1-6", set())),
          "old P1-2 <-> P1-6 cycle still present")

    # --- EXT crosswalk ---------------------------------------------------
    check(len(crosswalk) == 7, f"expected 7 EXT capabilities, got {len(crosswalk)}")
    check([c["ext_id"] for c in crosswalk] == [f"EXT-{i:02d}" for i in range(1, 8)],
          "EXT ids are not exactly EXT-01..EXT-07")
    for row in crosswalk:
        for target in re.findall(r"FMT-\d{2}", row["maps_to_fmt"]):
            check(target in fmt_ids, f"{row['ext_id']} maps to unknown {target}")
    check(sum(1 for c in crosswalk if c["origin"].startswith("docs")) == 3,
          "EXT-01..03 must be marked as documented")

    # --- scoring arithmetic ---------------------------------------------
    domain_rows = [r for r in scoring if r["domain"] not in {"WEIGHTED", "SECURITY"}]
    for row in domain_rows:
        n = int(row["N"])
        credit = sum([
            int(row["verified"]) * 1.0,
            int(row["partially_verified"]) * 0.5,
            int(row["code_only"]) * 0.25,
        ])
        check(abs(credit - float(row["credit_sum"])) < 1e-6,
              f"{row['domain']} credit_sum mismatch")
        check(abs(credit / n - float(row["coverage_index"])) < 1e-4,
              f"{row['domain']} coverage_index mismatch")
    weighted = sum(float(r["weight"]) * float(r["coverage_index"]) for r in domain_rows)
    weighted += 0.10 * 0.60
    check(abs(5 * weighted - float(summary["coverage_weighted"])) < 1e-3,
          "weighted coverage does not reproduce")
    expected_sensitivity = 2.40 + 0.15 * (5 * (0.71875 - 0.8125))
    check(abs(expected_sensitivity - float(summary["sensitivity_total"])) < 1e-3,
          "QG sensitivity total does not reproduce")
    check(abs(float(summary["original_method_a"]) - 2.40) < 1e-9,
          "original Method A score was not preserved")

    # --- traceability ----------------------------------------------------
    check(len(trace) == 119, f"traceability matrix has {len(trace)} rows, expected 119")
    trace_ids = {row["requirement_id"] for row in trace}
    check(trace_ids == set(req_ids), "traceability matrix does not cover every requirement")
    for row in trace:
        check(bool(row["remediation_task"].strip()), f"{row['requirement_id']} has no task")
        check(bool(row["acceptance_test"].strip()), f"{row['requirement_id']} has no test")
        if row["defect_id"] != "—":
            check(row["defect_id"] in by_id, f"{row['requirement_id']} references unknown defect")

    # --- path / anchor verification -------------------------------------
    generated = {"RELEASE_FILES.sha256", "RELEASE_MANIFEST.json"}
    for d in defects:
        for token in d["files"].split(";"):
            token = token.strip()
            if not token or "*" in token or token in generated:
                continue
            candidates = [ROOT / token, SRC / token, SRC / token.split("/")[-1]]
            check(any(c.exists() for c in candidates),
                  f"{d['defect_id']} references missing path {token}")

    check((ROOT / "scripts" / "build_release.py").exists(), "scripts/build_release.py missing")
    check(not (ROOT / "scripts" / "verify_release.py").exists(),
          "scripts/verify_release.py unexpectedly exists")
    check(function_exists("build_release.py", "verify"), "build_release.py:verify missing")
    check((SRC / "ai" / "prompt_manager.py").exists(), "ai/prompt_manager.py missing")
    check(not (SRC / "ai" / "prompts.py").exists(), "ai/prompts.py unexpectedly exists")

    anchors = [
        ("data_qa.py", "_comparison_answers"),
        ("gate.py", "_request_fulfillment"),
        ("statistical_analysis.py", "_profile_column"),
        ("statistical_analysis.py", "_fill_numeric"),
        ("multi_source_engine.py", "_cross_source_comparisons"),
        ("accident_semantics.py", "build_accident_semantics"),
        ("indicator_periods.py", "_collect_block"),
        ("structure_intelligence.py", "_coverage"),
        ("period_integration.py", "build"),
        ("status.py", "run_status_from_gate"),
        ("folder_workflow.py", "scan"),
    ]
    for filename, function in anchors:
        check(function_exists(filename, function), f"anchor {filename}:{function} not found")
    check(class_exists("workers.py", "AnalysisWorker"), "workers.py:AnalysisWorker not found")

    # v1.1 must not reference the two known-bad paths except in original_note
    for d in defects:
        check("scripts/verify_release.py" not in d["proposed_fix"],
              f"{d['defect_id']} proposed_fix still uses verify_release.py")
        check("ai/prompts.py" not in d["files"], f"{d['defect_id']} files still uses ai/prompts.py")

    # --- optional Excel register check (skipped if openpyxl is absent) ----
    try:
        import openpyxl  # type: ignore
    except Exception:
        print("note: openpyxl not installed; Excel register check skipped")
    else:
        expected = {
            "FINAL_AUDIT_REGISTER_v1_1.xlsx": [
                "خلاصه اصلاح", "ماتریس الزامات", "ثبت ایرادات", "نگاشت EXT",
                "نقشه راه اصلاحات", "گراف وابستگی", "ترتیب اجرا", "امتیازدهی",
                "خلاصه امتیاز", "دروازه ۱۷ مرحله",
            ],
            "COMPLIANCE_MATRIX_v1_1.xlsx": [
                "خلاصه اصلاح", "ثبت ایرادات", "ماتریس الزامات",
                "نقشه راه اصلاحات", "گراف وابستگی", "ترتیب اجرا",
                "دروازه ۱۷ مرحله",
            ],
        }
        for filename, sheets in expected.items():
            path = AUDIT / filename
            check(path.exists(), f"{filename} missing")
            if not path.exists():
                continue
            wb = openpyxl.load_workbook(path, read_only=True)
            for sheet in sheets:
                check(sheet in wb.sheetnames, f"{filename} missing sheet {sheet}")
            if "ماتریس الزامات" in wb.sheetnames:
                check(wb["ماتریس الزامات"].max_row == 120,
                      f"{filename} requirement sheet is not 119 rows + header")
            if "ثبت ایرادات" in wb.sheetnames:
                check(wb["ثبت ایرادات"].max_row == 21,
                      f"{filename} defect sheet is not 20 rows + header")
            wb.close()

    # --- report ----------------------------------------------------------
    print(f"checks run: {CHECKS}")
    if FAILURES:
        print(f"FAILED: {len(FAILURES)}")
        for failure in FAILURES:
            print("  -", failure)
        return 1
    print("PASS: all register consistency checks passed")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
