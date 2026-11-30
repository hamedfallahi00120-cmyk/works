"""The integrated release package: contents, exclusions, manifest and integrity."""

from __future__ import annotations

import importlib.util
import json
import zipfile
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
BUILDER = ROOT / "scripts" / "build_release.py"


def _load_builder():
    spec = importlib.util.spec_from_file_location("loa_build_release", BUILDER)
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    builder = _load_builder()
    output = tmp_path_factory.mktemp("release")
    commit = "0123456789abcdef0123456789abcdef01234567"
    report = builder.build(
        output,
        commit=commit,
        test_evidence=["unit evidence line"],
        branch="test-branch",
        identity={
            "commit": commit,
            "branch": "test-branch",
            "head": "",
            "clean": True,
            "git_available": False,
            "dirty_paths": [],
            "file_source": "filesystem",
        },
    )
    return builder, report


def test_archive_name_carries_the_commit(built):
    _, report = built
    archive = Path(str(report["archive"]))
    assert archive.name == "Local-Office-AI_Integrated_Release_0123456789ab.zip"
    assert archive.is_file()
    assert Path(str(report["sidecar"])).is_file()


def test_archive_passes_its_own_integrity_check(built):
    _, report = built
    assert report["verified"] is True
    # RELEASE_NOTES.md is hashed; only RELEASE_FILES.sha256 and
    # RELEASE_MANIFEST.json are excluded from the listing (circular hashing).
    assert int(report["hashed_members"]) == int(report["members"]) - 2
    with zipfile.ZipFile(Path(str(report["archive"]))) as bundle:
        assert bundle.testzip() is None


def test_archive_has_no_duplicate_or_parallel_copy(built):
    _, report = built
    with zipfile.ZipFile(Path(str(report["archive"]))) as bundle:
        names = bundle.namelist()
    assert names == sorted(names), "members must be written in a fixed sorted order"
    assert len(names) == len(set(names)), "no duplicate members are allowed"
    assert names.count("src/local_office_ai/app/workflow.py") == 1


def test_archive_excludes_private_and_generated_content(built):
    _, report = built
    with zipfile.ZipFile(Path(str(report["archive"]))) as bundle:
        names = bundle.namelist()
    for forbidden in (
        ".git/",
        "venv/",
        ".venv/",
        "__pycache__/",
        ".pytest_cache/",
        "logs/",
        "reports/",
        "reference/",
        "tools/",
        "backups/",
        "dist/",
    ):
        assert not [name for name in names if name.startswith(forbidden)], forbidden
    assert "Local-Office-AI_UI_UX_Refined.zip" not in names
    assert not [name for name in names if name.endswith((".zip", ".pyc", ".log", ".tmp"))]
    data_files = [name for name in names if name.startswith("data/")]
    assert data_files and all(name.endswith(".gitkeep") for name in data_files)


def test_archive_ships_the_required_entry_points_and_metadata(built):
    _, report = built
    with zipfile.ZipFile(Path(str(report["archive"]))) as bundle:
        names = set(bundle.namelist())
    required = {
        "src/local_office_ai/app/workflow.py",
        "src/local_office_ai/ai/model_status.py",
        "src/local_office_ai/ai/progress.py",
        "src/local_office_ai/monitoring/gpu_backend.py",
        "src/local_office_ai/monitoring/status_report.py",
        "src/local_office_ai/quality/gate.py",
        "src/local_office_ai/quality/provenance.py",
        "src/local_office_ai/reporting/docx_report_writer.py",
        "tests/test_semantic_matching.py",
        "tests/test_duplicate_control.py",
        "tests/test_quality_gate.py",
        "tests/test_phase07_hardware_ux.py",
        "tests/test_end_to_end_acceptance.py",
        "tests/test_deploy_manifest.py",
        "tests/test_release_integrity.py",
        "scripts/test_evidence.py",
        "docs/NEXT_AGENT_START_HERE.md",
        "docs/RELEASE_INTEGRITY.md",
        "docs/quality_evidence.md",
        "docs/PROMPT_05B_ACCEPTANCE.md",
        "docs/PHASE_07_HARDWARE_UX_RELEASE.md",
        "docs/USER_GUIDE_FA.md",
        "docs/INSTALL_GUIDE_FA.md",
        "config/settings.json",
        "config/synonyms.json",
        "config/ui_settings.json",
        "legacy/Ollama_Excel_Assistant_V4_2.py",
        ".github/workflows/python-ci.yml",
        "run_engine.py",
        "run_ui.py",
        "Run_Local_Office_AI.bat",
        "Run_Local_Office_AI_GUI.bat",
        "Run_Local_Office_AI_Modern.bat",
        "Run_Tests.bat",
        "Deploy_Update.bat",
        "Build_Release.bat",
        "DEPLOY.md",
        "README.md",
        "AGENTS.md",
        "pytest.ini",
        "requirements.txt",
        "requirements-documents.txt",
        "requirements-dev.txt",
        ".gitignore",
        "RELEASE_MANIFEST.json",
        "RELEASE_NOTES.md",
        "RELEASE_FILES.sha256",
    }
    missing = required - names
    assert not missing, f"release package is missing: {sorted(missing)}"


def test_extracted_package_can_run_its_own_hygiene_test(built):
    """A packaged test that reads a repository file must not fail after extraction."""
    _, report = built
    with zipfile.ZipFile(Path(str(report["archive"]))) as bundle:
        names = set(bundle.namelist())
    assert ".gitignore" in names
    assert "data/input/.gitkeep" in names


def test_manifest_declares_honest_status(built):
    _, report = built
    with zipfile.ZipFile(Path(str(report["archive"]))) as bundle:
        manifest = json.loads(bundle.read("RELEASE_MANIFEST.json").decode("utf-8"))
        members = len(bundle.namelist())
    assert manifest["source_commit"] == "0123456789abcdef0123456789abcdef01234567"
    assert manifest["source_branch"] == "test-branch"
    from local_office_ai.core.version import __version__

    assert manifest["application_version"] == __version__
    assert manifest["release_stage"].startswith("Phase")
    assert manifest["included_files_count"] == members
    assert manifest["test_evidence"] == ["unit evidence line"]
    assert "NOT VERIFIED" in manifest["windows_target_status"]
    assert "OWNER WINDOWS TARGET" in manifest["real_file_acceptance_status"]
    assert manifest["sha256"]["algorithm"] == "sha256"
    assert len(manifest["sha256"]["value"]) == 64
    assert manifest["excluded_paths"], "the manifest must document excluded paths"
    assert manifest["known_limitations"]
    assert set(manifest["dependency_manifests"]) == {
        "requirements.txt",
        "requirements-documents.txt",
        "requirements-dev.txt",
    }
    assert all(len(value) == 64 for value in manifest["dependency_manifests"].values())
    assert manifest["deployment"]["script"] == "Deploy_Update.bat"
    assert "backups" in manifest["deployment"]["backup"]


def test_extracted_package_contains_a_usable_deployment_script(built):
    _, report = built
    import tempfile

    with tempfile.TemporaryDirectory() as workspace:
        with zipfile.ZipFile(Path(str(report["archive"]))) as bundle:
            bundle.extractall(workspace)
        root = Path(workspace)
        deploy = (root / "Deploy_Update.bat").read_text(encoding="utf-8")
        assert "backups" in deploy and "rollback" in deploy
        assert (root / "run_ui.py").is_file()
        assert (root / "src" / "local_office_ai" / "quality" / "gate.py").is_file()
        plan = (root / "RELEASE_NOTES.md").read_text(encoding="utf-8")
        assert "NOT VERIFIED" in plan


def test_secret_scan_refuses_a_credential(tmp_path, monkeypatch):
    builder = _load_builder()
    monkeypatch.setattr(builder, "ROOT", tmp_path)
    leaking = tmp_path / "leak.txt"
    marker = "gh" + "p_" + "examplevalue"
    leaking.write_text(f"token={marker}\n", encoding="utf-8")
    hits = builder.scan_for_secrets(["leak.txt"])
    assert hits and "leak.txt" in hits[0]


def test_secret_scan_ignores_ordinary_configuration(tmp_path, monkeypatch):
    builder = _load_builder()
    monkeypatch.setattr(builder, "ROOT", tmp_path)
    (tmp_path / "settings.json").write_text('{"theme": "dark"}\n', encoding="utf-8")
    assert builder.scan_for_secrets(["settings.json"]) == []
