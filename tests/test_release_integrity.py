"""Release integrity: reproducible build, SHA-256 listing and evidence identity.

These tests cover the D-06/H-04 finding: a release must represent the exact
commit and test evidence it was built from, the hash listing must cover every
packaged file, and verification must fail on any tampering.
"""

from __future__ import annotations

import importlib.util
import io
import json
import shutil
import subprocess
import sys
import threading
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
BUILDER = SCRIPTS / "build_release.py"
EVIDENCE = SCRIPTS / "test_evidence.py"
FAKE_COMMIT = "0123456789abcdef0123456789abcdef01234567"
OTHER_COMMIT = "fedcba9876543210fedcba9876543210fedcba98"
FIXED_ZIP_TIME = (1980, 1, 1, 0, 0, 0)


def _load(path: Path, name: str):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    sys.modules[name] = module
    spec.loader.exec_module(module)
    return module


@pytest.fixture(scope="module")
def builder():
    return _load(BUILDER, "loa_build_release_integrity")


@pytest.fixture(scope="module")
def evidence_module():
    return _load(EVIDENCE, "loa_test_evidence")


def fake_identity(commit: str = FAKE_COMMIT, *, clean: bool = True) -> dict[str, object]:
    return {
        "commit": commit,
        "branch": "test-branch",
        "head": "",
        "clean": clean,
        "git_available": False,
        "dirty_paths": [],
        "file_source": "filesystem",
    }


def evidence_record(
    commit: str = FAKE_COMMIT,
    *,
    source: str = "ci",
    conclusion: str = "success",
    passed: int | None = 562,
    run_id: str = "46284335760",
) -> dict[str, object]:
    return {
        "schema": "local-office-ai/test-evidence/1",
        "source": source,
        "commit": commit,
        "branch": "test-branch",
        "repository": "owner/repo",
        "run_id": run_id,
        "run_url": f"https://example.invalid/runs/{run_id}",
        "workflow": "Python PR Validation",
        "attempt": "1",
        "event": "pull_request",
        "conclusion": conclusion,
        "command": 'python -m pytest tests -o addopts="" -q -ra -m "not requires_sample"',
        "counts": {"passed": passed, "failed": 0, "errors": 0, "skipped": 2, "deselected": 38},
        "recorded_at": "2026-11-29T16:36:28+00:00",
        "python": "3.14.7",
        "platform": "Windows-2022Server",
    }


@pytest.fixture(scope="module")
def built(tmp_path_factory, builder):
    output = tmp_path_factory.mktemp("release_integrity")
    report = builder.build(
        output,
        commit=FAKE_COMMIT,
        test_evidence=[],
        branch="test-branch",
        identity=fake_identity(),
        evidence_records=[evidence_record()],
    )
    return builder, report


def rewrite_member(archive: Path, name: str, payload: bytes) -> None:
    """Replace one member and keep every other member's bytes unchanged."""
    with zipfile.ZipFile(archive) as source:
        members = {item: source.read(item) for item in source.namelist()}
    members[name] = payload
    with zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED) as target:
        for item in sorted(members):
            target.writestr(zipfile.ZipInfo(item, date_time=FIXED_ZIP_TIME), members[item])


def add_member(archive: Path, name: str, payload: bytes) -> None:
    with zipfile.ZipFile(archive) as source:
        members = {item: source.read(item) for item in source.namelist()}
    members[name] = payload
    with zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED) as target:
        for item in sorted(members):
            target.writestr(zipfile.ZipInfo(item, date_time=FIXED_ZIP_TIME), members[item])


# ------------------------------------------------------------------ manifest


def test_build_records_the_full_commit_and_its_identity(built):
    _, report = built
    with zipfile.ZipFile(Path(str(report["archive"]))) as bundle:
        manifest = json.loads(bundle.read("RELEASE_MANIFEST.json").decode("utf-8"))
    assert manifest["source_commit"] == FAKE_COMMIT
    assert len(manifest["source_commit"]) == 40
    assert manifest["source_commit_short"] == FAKE_COMMIT[:12]
    assert manifest["source_branch"] == "test-branch"
    assert manifest["source_tree_clean"] is True
    assert manifest["build_environment"]["python"]
    assert manifest["build_environment"]["platform"]
    assert manifest["created_at"].endswith("+00:00")
    assert manifest["package_contents"]["commit"] == FAKE_COMMIT
    assert "--verify" in manifest["verification_command"]


def test_file_counts_are_defined_and_consistent(built):
    _, report = built
    with zipfile.ZipFile(Path(str(report["archive"]))) as bundle:
        manifest = json.loads(bundle.read("RELEASE_MANIFEST.json").decode("utf-8"))
        names = bundle.namelist()
        listing = bundle.read("RELEASE_FILES.sha256").decode("utf-8").splitlines()
    counts = manifest["file_counts"]
    assert "content_files" in counts["definition"] and "metadata_files" in counts["definition"]
    assert counts["content_files"] == len([line for line in listing if line.strip()])
    assert counts["metadata_files"] == 2
    assert counts["total_members"] == len(names)
    assert counts["content_files"] + counts["metadata_files"] == counts["total_members"]
    assert manifest["included_files_count"] == len(names)
    assert report["hashed_members"] == counts["content_files"]
    assert manifest["metadata_excluded_from_hash_list"] == {
        "RELEASE_FILES.sha256": "a hash listing cannot contain its own digest",
        "RELEASE_MANIFEST.json": "the manifest records the digest of the hash listing, so listing it would be circular",
    }


def test_hash_listing_covers_every_content_file_and_no_metadata(built):
    _, report = built
    with zipfile.ZipFile(Path(str(report["archive"]))) as bundle:
        names = set(bundle.namelist())
        listing = bundle.read("RELEASE_FILES.sha256").decode("utf-8").splitlines()
    listed = {line.split("  ", 1)[1] for line in listing if line.strip()}
    assert "RELEASE_NOTES.md" in listed, "the generated notes must be hashed too"
    assert not listed & {"RELEASE_FILES.sha256", "RELEASE_MANIFEST.json"}
    assert listed == names - {"RELEASE_FILES.sha256", "RELEASE_MANIFEST.json"}
    assert len(listed) == len(listing)


def test_manifest_carries_the_ci_evidence_of_the_same_commit(built):
    _, report = built
    with zipfile.ZipFile(Path(str(report["archive"]))) as bundle:
        manifest = json.loads(bundle.read("RELEASE_MANIFEST.json").decode("utf-8"))
    assert manifest["test_evidence_ci_verified"] is True
    assert len(manifest["test_evidence_records"]) == 1
    record = manifest["test_evidence_records"][0]
    assert record["source"] == "ci"
    assert record["commit"] == manifest["source_commit"]
    assert record["counts"]["passed"] == 562
    assert any("passed=562" in line for line in manifest["test_evidence"])


def test_two_builds_of_the_same_content_produce_the_same_listing(built, tmp_path, builder):
    """Content, not wall-clock time, determines the hashes."""
    _, first = built
    second = builder.build(
        tmp_path,
        commit=FAKE_COMMIT,
        test_evidence=[],
        branch="test-branch",
        identity=fake_identity(),
        evidence_records=[evidence_record()],
    )
    assert second["content_digest"] == first["content_digest"]
    with zipfile.ZipFile(Path(str(first["archive"]))) as a, zipfile.ZipFile(
        Path(str(second["archive"]))
    ) as b:
        assert a.read("RELEASE_FILES.sha256") == b.read("RELEASE_FILES.sha256")
        for name in a.namelist():
            if name in {"RELEASE_MANIFEST.json"}:
                continue
            assert a.read(name) == b.read(name), name


# ------------------------------------------------------------------ tampering


def test_tampered_packaged_file_fails_verification(built, tmp_path):
    builder, report = built
    archive = tmp_path / Path(str(report["archive"])).name
    shutil.copy2(Path(str(report["archive"])), archive)
    rewrite_member(archive, "src/local_office_ai/app/workflow.py", b"# tampered\n")
    result = builder.verify_release(archive)
    assert not result.ok
    assert any("sha256_values" in failure for failure in result.failures)
    assert any("src/local_office_ai/app/workflow.py" in failure for failure in result.failures)


def test_tampered_manifest_digest_fails_verification(built, tmp_path):
    builder, report = built
    archive = tmp_path / Path(str(report["archive"])).name
    shutil.copy2(Path(str(report["archive"])), archive)
    with zipfile.ZipFile(archive) as bundle:
        manifest = json.loads(bundle.read("RELEASE_MANIFEST.json").decode("utf-8"))
    manifest["sha256"]["value"] = "0" * 64
    rewrite_member(archive, "RELEASE_MANIFEST.json", json.dumps(manifest).encode("utf-8"))
    result = builder.verify_release(archive)
    assert not result.ok
    assert any("manifest_digest" in failure for failure in result.failures)


def test_private_member_injected_into_the_archive_is_rejected(built, tmp_path):
    builder, report = built
    archive = tmp_path / Path(str(report["archive"])).name
    shutil.copy2(Path(str(report["archive"])), archive)
    add_member(archive, "venv/Lib/site-packages/private.py", b"# owner data\n")
    result = builder.verify_release(archive)
    assert not result.ok
    assert any("forbidden_members" in failure for failure in result.failures)


def test_unlisted_member_is_rejected(built, tmp_path):
    builder, report = built
    archive = tmp_path / Path(str(report["archive"])).name
    shutil.copy2(Path(str(report["archive"])), archive)
    add_member(archive, "docs/extra.md", b"# not in the listing\n")
    result = builder.verify_release(archive)
    assert not result.ok
    assert any("listing_complete" in failure for failure in result.failures)


def test_removed_listed_file_is_rejected(built, tmp_path):
    builder, report = built
    archive = tmp_path / Path(str(report["archive"])).name
    with zipfile.ZipFile(Path(str(report["archive"]))) as source:
        members = {item: source.read(item) for item in source.namelist()}
    members.pop("docs/RELEASE_INTEGRITY.md")
    with zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED) as target:
        for item in sorted(members):
            target.writestr(zipfile.ZipInfo(item, date_time=FIXED_ZIP_TIME), members[item])
    result = builder.verify_release(archive)
    assert not result.ok
    assert any("sha256_values" in failure for failure in result.failures)


def test_evidence_for_another_commit_fails_verification(built, tmp_path):
    builder, report = built
    archive = tmp_path / Path(str(report["archive"])).name
    shutil.copy2(Path(str(report["archive"])), archive)
    with zipfile.ZipFile(archive) as bundle:
        manifest = json.loads(bundle.read("RELEASE_MANIFEST.json").decode("utf-8"))
    manifest["test_evidence_records"] = [evidence_record(OTHER_COMMIT)]
    rewrite_member(archive, "RELEASE_MANIFEST.json", json.dumps(manifest).encode("utf-8"))
    result = builder.verify_release(archive)
    assert not result.ok
    assert any("test_evidence_identity" in failure for failure in result.failures)


def test_verification_requires_ci_evidence_when_asked(built, tmp_path):
    builder, report = built
    archive = tmp_path / Path(str(report["archive"])).name
    shutil.copy2(Path(str(report["archive"])), archive)
    with zipfile.ZipFile(archive) as bundle:
        manifest = json.loads(bundle.read("RELEASE_MANIFEST.json").decode("utf-8"))
    manifest["test_evidence_records"] = []
    manifest["test_evidence_ci_verified"] = False
    rewrite_member(archive, "RELEASE_MANIFEST.json", json.dumps(manifest).encode("utf-8"))
    assert builder.verify_release(archive).ok, "without --require-ci-evidence a local note is only a warning"
    result = builder.verify_release(archive, require_ci_evidence=True)
    assert not result.ok
    assert any("test_evidence_identity" in failure for failure in result.failures)


def test_expected_commit_mismatch_fails_verification(built):
    builder, report = built
    assert builder.verify_release(Path(str(report["archive"])), expected_commit=FAKE_COMMIT).ok
    result = builder.verify_release(Path(str(report["archive"])), expected_commit=OTHER_COMMIT)
    assert not result.ok
    assert any("source_commit_identity" in failure for failure in result.failures)
    short = builder.verify_release(Path(str(report["archive"])), expected_commit=FAKE_COMMIT[:7])
    assert not short.ok


def test_sidecar_mismatch_fails_verification(built, tmp_path):
    builder, report = built
    archive = tmp_path / Path(str(report["archive"])).name
    shutil.copy2(Path(str(report["archive"])), archive)
    archive.with_suffix(".zip.sha256").write_text(f"{'0' * 64}  {archive.name}\n", encoding="utf-8")
    result = builder.verify_release(archive)
    assert not result.ok
    assert any("archive_sidecar" in failure for failure in result.failures)


# --------------------------------------------------------------- source identity


def _git(repo: Path, *args: str) -> str:
    result = subprocess.run(
        ["git", *args],
        cwd=repo,
        capture_output=True,
        text=True,
        check=False,
    )
    assert result.returncode == 0, result.stderr
    return result.stdout.strip()


def _make_repo(tmp_path: Path) -> Path:
    repo = tmp_path / "repo"
    (repo / "docs").mkdir(parents=True)
    (repo / "docs" / "tracked.md").write_text("# tracked\n", encoding="utf-8")
    _git(repo, "init", "-q")
    _git(repo, "add", "-A")
    _git(repo, "-c", "user.email=test@example.invalid", "-c", "user.name=test", "commit", "-q", "-m", "init")
    return repo


def test_dirty_working_tree_is_refused(tmp_path, monkeypatch, builder):
    repo = _make_repo(tmp_path)
    monkeypatch.setattr(builder, "ROOT", repo)
    head = builder.git_value("rev-parse", "HEAD")
    clean = builder.resolve_source_identity(commit=head, require_clean=True)
    assert clean["clean"] is True and clean["commit"] == head
    (repo / "docs" / "tracked.md").write_text("# changed\n", encoding="utf-8")
    with pytest.raises(builder.ReleaseIdentityError):
        builder.resolve_source_identity(commit=head, require_clean=True)
    dirty = builder.resolve_source_identity(commit=head, require_clean=True, allow_dirty=True)
    assert dirty["clean"] is False


def test_commit_that_is_not_head_is_refused(tmp_path, monkeypatch, builder):
    repo = _make_repo(tmp_path)
    monkeypatch.setattr(builder, "ROOT", repo)
    with pytest.raises(builder.ReleaseIdentityError):
        builder.resolve_source_identity(commit=OTHER_COMMIT)
    with pytest.raises(builder.ReleaseIdentityError):
        builder.resolve_source_identity(commit="9a70cfe")


def test_package_file_list_comes_from_the_commit_tree(tmp_path, monkeypatch, builder):
    repo = _make_repo(tmp_path)
    (repo / "docs" / "untracked.md").write_text("# private note\n", encoding="utf-8")
    monkeypatch.setattr(builder, "ROOT", repo)
    head = builder.git_value("rev-parse", "HEAD")
    files = builder.collect_files(head)
    assert files == ["docs/tracked.md"]
    assert builder.resolve_source_identity(commit=head)["file_source"] == "git-tree"


def test_build_refuses_evidence_from_another_commit(builder, tmp_path):
    with pytest.raises(builder.ReleaseEvidenceError):
        builder.build(
            tmp_path,
            commit=FAKE_COMMIT,
            test_evidence=[],
            branch="test-branch",
            identity=fake_identity(),
            evidence_records=[evidence_record(OTHER_COMMIT)],
        )


# ----------------------------------------------------------------------- CLI


def test_verification_cli_returns_zero_for_a_good_archive(built):
    _, report = built
    result = subprocess.run(
        [sys.executable, str(BUILDER), "--verify", str(report["archive"])],
        capture_output=True,
        text=True,
        check=False,
    )
    assert result.returncode == 0, result.stdout + result.stderr
    assert "verification: OK" in result.stdout
    assert "[PASS] sha256_values" in result.stdout


def test_verification_cli_returns_one_for_a_tampered_archive(built, tmp_path):
    _, report = built
    archive = tmp_path / Path(str(report["archive"])).name
    shutil.copy2(Path(str(report["archive"])), archive)
    rewrite_member(archive, "run_engine.py", b"print('tampered')\n")
    result = subprocess.run(
        [sys.executable, str(BUILDER), "--verify", str(archive), "--json"],
        capture_output=True,
        text=True,
        check=False,
    )
    assert result.returncode == 1
    payload = json.loads(result.stdout)
    assert payload["verified"] is False
    assert any("sha256_values" in failure for failure in payload["failures"])


def test_cli_refuses_to_build_without_evidence(tmp_path, monkeypatch, builder):
    monkeypatch.setattr(builder, "resolve_source_identity", lambda **kwargs: fake_identity())
    calls: list[dict[str, object]] = []

    def fake_build(output, **kwargs):
        calls.append(kwargs)
        return {
            "archive": str(Path(output) / "archive.zip"),
            "source_commit": FAKE_COMMIT,
            "source_branch": "test-branch",
            "members": 10,
            "hashed_members": 8,
            "content_digest": "d",
            "archive_sha256": "a",
            "test_evidence_ci_verified": True,
            "verified": True,
        }

    monkeypatch.setattr(builder, "build", fake_build)
    assert builder.main(["--output-dir", str(tmp_path)]) == 1
    assert calls == []
    assert builder.main(["--output-dir", str(tmp_path), "--allow-unverified-evidence"]) == 0
    assert calls and calls[-1]["evidence_records"] == []

    local = tmp_path / "local.json"
    local.write_text(json.dumps(evidence_record(source="local")), encoding="utf-8")
    assert builder.main(["--output-dir", str(tmp_path), "--test-evidence-file", str(local)]) == 1


def test_cli_accepts_ci_evidence_for_the_build_commit(tmp_path, monkeypatch, builder):
    monkeypatch.setattr(builder, "resolve_source_identity", lambda **kwargs: fake_identity())
    monkeypatch.setattr(builder, "fetch_ci_evidence", lambda commit, **kwargs: evidence_record(commit))
    captured: dict[str, object] = {}

    def fake_build(output, **kwargs):
        captured.update(kwargs)
        return {
            "archive": str(Path(output) / "archive.zip"),
            "source_commit": FAKE_COMMIT,
            "source_branch": "test-branch",
            "members": 10,
            "hashed_members": 8,
            "content_digest": "d",
            "archive_sha256": "a",
            "test_evidence_ci_verified": True,
            "verified": True,
        }

    monkeypatch.setattr(builder, "build", fake_build)
    assert builder.main(["--output-dir", str(tmp_path), "--test-evidence-from-ci"]) == 0
    records = captured["evidence_records"]
    assert len(records) == 1 and records[0]["source"] == "ci"


def test_root_release_metadata_is_not_tracked():
    if not (ROOT / ".git").exists():
        pytest.skip("not a Git checkout")
    listed = subprocess.run(
        ["git", "ls-files", "RELEASE_MANIFEST.json", "RELEASE_FILES.sha256"],
        cwd=ROOT,
        capture_output=True,
        text=True,
        check=False,
    )
    assert listed.stdout.strip() == "", "release metadata is a build artifact, not source"
    ignore = (ROOT / ".gitignore").read_text(encoding="utf-8")
    assert "RELEASE_MANIFEST.json" in ignore
    assert "RELEASE_FILES.sha256" in ignore


# ------------------------------------------------------------- CI evidence fetch


class _FakeGitHub:
    """A minimal GitHub Actions API: runs, artifacts and the artifact ZIP."""

    def __init__(
        self,
        *,
        commit: str,
        conclusion: str,
        artifact_commit: str,
        passed: int = 562,
        reject_token: bool = False,
    ):
        self.commit = commit
        self.conclusion = conclusion
        self.artifact_commit = artifact_commit
        self.passed = passed
        self.reject_token = reject_token
        self.requests: list[str] = []
        self.server = ThreadingHTTPServer(("127.0.0.1", 0), self._handler())
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)

    @property
    def api_base(self) -> str:
        return f"http://127.0.0.1:{self.server.server_address[1]}"

    def __enter__(self):
        self.thread.start()
        return self

    def __exit__(self, *exc_info):
        self.server.shutdown()
        self.server.server_close()

    def _artifact_zip(self) -> bytes:
        payload = evidence_record(self.artifact_commit, passed=self.passed)
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w") as bundle:
            bundle.writestr("test-evidence/test-evidence.json", json.dumps(payload))
        return buffer.getvalue()

    def _handler(self):
        fake = self

        class Handler(BaseHTTPRequestHandler):
            def log_message(self, *args):  # keep the test output quiet
                return

            def _send(self, body: bytes, status: int = 200, content_type: str = "application/json"):
                self.send_response(status)
                self.send_header("Content-Type", content_type)
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)

            def do_GET(self):  # noqa: N802 - http.server API
                fake.requests.append(self.path)
                if fake.reject_token and self.headers.get("Authorization"):
                    self._send(b'{"message": "Bad credentials"}', status=401)
                    return
                if "/actions/runs?" in self.path:
                    body = {
                        "workflow_runs": [
                            {
                                "id": 46284335760,
                                "name": "Python PR Validation",
                                "head_sha": fake.commit,
                                "head_branch": "fix/branch",
                                "event": "pull_request",
                                "status": "completed",
                                "conclusion": fake.conclusion,
                                "created_at": "2026-11-30T10:00:00Z",
                                "html_url": "https://example.invalid/runs/46284335760",
                            }
                        ]
                    }
                    self._send(json.dumps(body).encode("utf-8"))
                elif self.path.endswith("/artifacts"):
                    body = {"artifacts": [{"id": 9, "name": "test-evidence", "expired": False}]}
                    self._send(json.dumps(body).encode("utf-8"))
                elif self.path.endswith("/artifacts/9/zip"):
                    self._send(fake._artifact_zip(), content_type="application/zip")
                else:
                    self._send(b"{}", status=404)

        return Handler


def test_ci_evidence_is_fetched_for_the_exact_commit(builder):
    with _FakeGitHub(commit=FAKE_COMMIT, conclusion="success", artifact_commit=FAKE_COMMIT) as fake:
        record = builder.fetch_ci_evidence(
            FAKE_COMMIT, repository="owner/repo", api_base=fake.api_base, timeout=5
        )
    assert record["source"] == "ci"
    assert record["commit"] == FAKE_COMMIT
    assert record["run_id"] == "46284335760"
    assert record["api_verified"] is True
    assert record["counts"]["passed"] == 562


def test_ci_evidence_rejects_a_failed_run(builder):
    with _FakeGitHub(commit=FAKE_COMMIT, conclusion="failure", artifact_commit=FAKE_COMMIT) as fake:
        with pytest.raises(builder.ReleaseEvidenceError):
            builder.fetch_ci_evidence(FAKE_COMMIT, repository="owner/repo", api_base=fake.api_base, timeout=5)


def test_ci_evidence_rejects_an_artifact_from_another_commit(builder):
    with _FakeGitHub(commit=FAKE_COMMIT, conclusion="success", artifact_commit=OTHER_COMMIT) as fake:
        with pytest.raises(builder.ReleaseEvidenceError):
            builder.fetch_ci_evidence(FAKE_COMMIT, repository="owner/repo", api_base=fake.api_base, timeout=5)


def test_ci_evidence_falls_back_to_anonymous_access(builder):
    """A stale token must not block evidence from a public repository."""
    with _FakeGitHub(
        commit=FAKE_COMMIT, conclusion="success", artifact_commit=FAKE_COMMIT, reject_token=True
    ) as fake:
        record = builder.fetch_ci_evidence(
            FAKE_COMMIT, repository="owner/repo", api_base=fake.api_base, token="stale", timeout=5
        )
    assert record["commit"] == FAKE_COMMIT
    runs_calls = [path for path in fake.requests if "/actions/runs?" in path]
    assert len(runs_calls) >= 2, "the rejected token request must be retried anonymously"


def test_ci_evidence_rejects_an_unknown_commit(builder):
    with _FakeGitHub(commit=OTHER_COMMIT, conclusion="success", artifact_commit=OTHER_COMMIT) as fake:
        with pytest.raises(builder.ReleaseEvidenceError):
            builder.fetch_ci_evidence(FAKE_COMMIT, repository="owner/repo", api_base=fake.api_base, timeout=5)


# ------------------------------------------------------------ evidence module


def test_pytest_summary_and_junit_counts_are_read_without_inventing_numbers(evidence_module, tmp_path):
    output = tmp_path / "pytest-output.txt"
    output.write_text(
        "....\n562 passed, 2 skipped, 38 deselected in 304.02s (0:05:04)\n", encoding="utf-8"
    )
    counts = evidence_module.parse_pytest_summary(output.read_text(encoding="utf-8"))
    assert counts == {"passed": 562, "skipped": 2, "deselected": 38}

    junit = tmp_path / "junit.xml"
    junit.write_text(
        '<?xml version="1.0"?><testsuites><testsuite tests="10" failures="1" errors="0" skipped="2"/>'
        "</testsuites>",
        encoding="utf-8",
    )
    assert evidence_module.parse_junit(junit) == {"passed": 7, "failed": 1, "errors": 0, "skipped": 2}

    empty = evidence_module.parse_pytest_summary("no summary here")
    assert empty == {}, "an unknown count must stay unknown, never zero"
    assert evidence_module.counts_text({}) == "counts unavailable"


def test_evidence_record_rejects_short_commits_and_unknown_sources(evidence_module):
    record = evidence_record()
    with pytest.raises(ValueError):
        evidence_module.normalize_record({**record, "commit": FAKE_COMMIT[:7]})
    with pytest.raises(ValueError):
        evidence_module.normalize_record({**record, "source": "somewhere"})
    with pytest.raises(ValueError):
        evidence_module.normalize_record({**record, "schema": "other/1"})
    normalized = evidence_module.normalize_record({**record, "counts": {"passed": 3, "skipped": None}})
    assert normalized["counts"]["skipped"] is None


def test_test_evidence_script_writes_a_record(tmp_path, evidence_module):
    output = tmp_path / "out" / "evidence.json"
    exit_code = evidence_module.main(
        [
            "--source",
            "local",
            "--commit",
            FAKE_COMMIT,
            "--conclusion",
            "success",
            "--output",
            str(output),
        ]
    )
    assert exit_code == 0
    record = json.loads(output.read_text(encoding="utf-8"))
    assert record["commit"] == FAKE_COMMIT
    assert record["counts"] == {}
    assert record["conclusion"] == "success"
