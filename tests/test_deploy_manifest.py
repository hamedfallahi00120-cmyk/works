"""The deployment manifest must ship the modern entry points and no user data."""

from __future__ import annotations

import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
REQUIRED = {"run_ui.py", "Run_Local_Office_AI_Modern.bat"}
FORBIDDEN = ("data\\input", "data/input", "reports", "reference", "venv", "logs")


def _bat_text() -> str:
    return (ROOT / "Deploy_Update.bat").read_text(encoding="utf-8")


def _bat_manifest(text: str) -> set[str]:
    """Collect the names from every ``for %%X in (...)`` copy loop."""
    names: set[str] = set()
    for match in re.finditer(r"for %%[A-Z] in \(([^)]*)\) do", text):
        names.update(token.strip() for token in match.group(1).split() if token.strip())
    return names


def test_bat_ships_modern_entry_points():
    manifest = _bat_manifest(_bat_text())
    missing = REQUIRED - manifest
    assert not missing, f"Deploy_Update.bat does not copy: {sorted(missing)}"
    assert "run_engine.py" in manifest
    assert "src" in manifest
    assert "tests" in manifest


def test_bat_never_copies_user_data_or_environment():
    text = _bat_text()
    manifest = _bat_manifest(text)
    for token in ("data\\input", "data/input", "reports", "reference", "venv", "logs"):
        assert token not in manifest, f"Deploy_Update.bat must not copy {token}"
    lowered = text.lower()
    assert "del " not in lowered
    assert "rmdir" not in lowered
    assert "rd /s" not in lowered


def test_bat_does_not_overwrite_itself_while_running():
    assert "Deploy_Update.bat" not in _bat_manifest(_bat_text())


def test_bat_verifies_entry_points_after_copy():
    text = _bat_text()
    assert "Entry points verified" in text
    assert "missing after copy" in text


def test_manual_manifest_in_deploy_doc_is_complete():
    text = (ROOT / "DEPLOY.md").read_text(encoding="utf-8")
    section = text.split("## ۳. استقرار دستی", 1)
    assert len(section) == 2, "the manual deployment section is missing"
    block = section[1].split("```", 2)[1]
    for name in REQUIRED | {
        "run_engine.py",
        "src\\",
        "tests\\",
        ".github\\",
        "config\\settings.json",
        "RELEASE_MANIFEST.json",
        "RELEASE_FILES.sha256",
    }:
        assert name in block, f"DEPLOY.md manual list is missing {name}"
    for token in ("data\\input", "data\\output", "reports\\", "reference\\"):
        assert token not in block, f"DEPLOY.md manual list must not copy {token}"


# --------------------------------------------------------------------------- #
# Deployment safety: backup, staging, rollback, report, extras
# --------------------------------------------------------------------------- #
def test_bat_stages_before_it_touches_the_target():
    text = _bat_text()
    staged = text.index("staging the new files")
    backed_up = text.index("backing up the current target")
    applied = text.index("applying the update")
    assert staged < backed_up < applied, "stage -> backup -> apply is the required order"
    assert "%TEMP%\\loa_deploy_stage_" in text


def test_bat_backs_up_and_can_restore():
    text = _bat_text()
    assert 'set "BACKUP=%DST%\\backups\\deploy_%STAMP%"' in text
    assert "mkdir \"%BACKUP%\"" in text
    assert ":rollback" in text
    assert "goto :rollback" in text
    # a failed run must not report success
    assert "exit /b 8" in text


def test_bat_detects_copy_errors_and_verifies_copied_bytes():
    text = _bat_text()
    assert "copy failed for" in text
    assert "content mismatch after copy" in text
    assert "fc /b" in text


def test_bat_writes_a_deployment_report_and_lists_extras():
    text = _bat_text()
    assert "logs\\deploy_%STAMP%.log" in text
    assert "extra on target:" in text
    # every extra entry must also be written into the report by name, not just counted
    assert "extra target entries that this version does not ship" in text
    assert '>> "%REPORT%" echo   - %%E' in text
    assert "extra count: %EXTRA%" in text
    assert ">> \"%REPORT%\" echo   - none" in text
    # listing extras must not be a removal step
    lowered = text.lower()
    for forbidden in ("del ", "rmdir", "rd /s", "robocopy", "/mir"):
        assert forbidden not in lowered, f"deployment must not use {forbidden!r}"


def test_bat_ships_requirements_dev_for_the_test_gate():
    manifest = _bat_manifest(_bat_text())
    assert "requirements-dev.txt" in manifest
    text = _bat_text()
    assert 'pytest tests -o addopts="" -q -ra -m "not requires_sample"' in text, (
        "the deployment self-test must run the public gate"
    )
    assert "--all-tests" in text


def test_bat_handles_a_missing_or_corrupt_package_before_copying():
    text = _bat_text()
    assert "the source package is incomplete" in text
    assert "staging failed; the target was not touched" in text
    assert "nothing was copied" in text.lower() or "nothing was replaced" in text.lower()


def test_bat_ships_github_workflow_config_defaults_and_release_metadata():
    text = _bat_text()
    manifest = _bat_manifest(text)
    assert ".github" in manifest
    assert "RELEASE_MANIFEST.json" in manifest
    assert "RELEASE_FILES.sha256" in manifest
    assert ".github\\workflows\\python-ci.yml" in text
    assert "Config defaults are staged only to create missing files" in text
    assert "kept existing config" in text
    # the deployed manifest must match the copied package metadata
    assert "for %%F in (RELEASE_MANIFEST.json RELEASE_FILES.sha256) do (" in text
    assert r'copy /Y "%STAGE%\%%F"' in text
    staged = text.split("staging the new files", 1)[1].split(
        "backing up the current target", 1
    )[0]
    assert "RELEASE_MANIFEST.json" in staged
    assert "RELEASE_FILES.sha256" in staged


def test_bat_rollback_covers_github_and_release_metadata():
    text = _bat_text()
    rollback = text.split(":rollback", 1)[1]
    assert 'xcopy "%BACKUP%\\.github"' in rollback
    assert "RELEASE_MANIFEST.json" in rollback
    assert "RELEASE_FILES.sha256" in rollback
