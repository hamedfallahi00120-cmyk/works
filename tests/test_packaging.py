"""Deliverable layout: one main launcher, V4.2 quarantined, sample in data/input."""

from __future__ import annotations

from pathlib import Path

import pytest

from local_office_ai.core.settings import load_settings

ROOT = Path(__file__).resolve().parents[1]


def test_main_launchers_use_project_venv_only():
    for name in (
        "Run_Local_Office_AI.bat",
        "Run_Local_Office_AI_GUI.bat",
        "Run_Local_Office_AI_Modern.bat",
        "Run_Tests.bat",
    ):
        text = (ROOT / name).read_text(encoding="utf-8")
        assert "venv\\Scripts\\python.exe" in text
        assert "py -" not in text
        assert "py -m" not in text


def test_v42_files_are_in_legacy_not_root():
    assert not (ROOT / "Ollama_Excel_Assistant_V4_2.py").exists()
    assert (ROOT / "legacy" / "Ollama_Excel_Assistant_V4_2.py").is_file()
    assert (ROOT / "legacy" / "Run_Ollama_Excel_Assistant_V4_2.bat").is_file()


@pytest.mark.requires_sample
def test_sample_workbook_lives_in_data_input():
    assert (ROOT / "data" / "input" / "Book2_AI_V4_2_Monitored.xlsx").is_file()
    assert not (ROOT / "Book2_AI_V4_2_Monitored.xlsx").exists()


def test_settings_root_is_derived_from_project():
    settings = load_settings()
    assert settings.project_root == ROOT
    assert settings.synonyms_file == ROOT / "config" / "synonyms.json"
    assert settings.synonyms


def test_default_test_launcher_runs_the_public_gate():
    """The default run must not depend on the private workbook."""
    text = (ROOT / "Run_Tests.bat").read_text(encoding="utf-8")
    assert '-m "not requires_sample"' in text
    assert '-ra' in text
    # the full suite is opt-in and refused when the private workbook is absent
    assert "--all" in text
    assert "private reference workbook is missing" in text
    public_line = next(
        line for line in text.splitlines() if '-m "not requires_sample"' in line
    )
    assert "-ra" in public_line


def test_release_builder_is_shipped_and_uses_the_project_venv():
    script = ROOT / "scripts" / "build_release.py"
    launcher = ROOT / "Build_Release.bat"
    assert script.is_file()
    assert launcher.is_file()
    text = launcher.read_text(encoding="utf-8")
    assert "venv\\Scripts\\python.exe" in text
    assert "py -" not in text
    assert "scripts\\build_release.py" in text


def test_deploy_doc_never_claims_an_unverified_passing_suite():
    text = (ROOT / "DEPLOY.md").read_text(encoding="utf-8")
    assert "deselected" in text
    assert "NOT VERIFIED — OWNER WINDOWS TARGET ACCEPTANCE REQUIRED" in text
    lowered = text.lower()
    assert "همهٔ تست‌ها باید موفق شوند" not in lowered
    assert "no test evidence" not in lowered


def test_generated_reports_never_enter_version_control():
    text = (ROOT / ".gitignore").read_text(encoding="utf-8")
    assert "data/output/*" in text
    assert "!data/output/.gitkeep" in text
    # a narrow extension list let a generated .docx/.md report be committed
    for narrowed in ("data/output/*.xlsx", "data/output/*.json"):
        assert narrowed not in text
    assert "data/processed/*.json" in text
    assert "data/temp/*" in text
