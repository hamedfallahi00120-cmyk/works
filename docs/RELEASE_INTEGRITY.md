# Release integrity: reproducible package, SHA-256 and evidence

This document is the contract for `scripts/build_release.py`, `Build_Release.bat`
and `.github/workflows/python-ci.yml`. It answers the audit finding D-06 / H-04
("the published package does not match the final code: 18 mismatched hashes and
stale test counts").

## 1. What was wrong

* The hash listing in the repository root (`RELEASE_FILES.sha256`) and the
  manifest (`RELEASE_MANIFEST.json`) were committed build artifacts. A committed
  artifact can never hash itself, so both went stale as soon as the next commit
  landed: the audit measured 18 mismatched hashes out of 224 files.
* The manifest recorded a 7-character commit (`9a70cfe`) and a branch name, not
  the full SHA, and its `test_evidence` was copied from an older run
  (`548 passed / 4 skipped / 36 deselected`) while CI reported
  `562 passed / 2 skipped / 38 deselected` for the audited commit.
* The builder took its file list from the working tree, so an untracked file
  could be packaged and a private file could slip in, and it never checked that
  the tree matched the commit.
* `RELEASE_NOTES.md` was packaged but missing from the hash listing, while the
  manifest claimed only two metadata files were excluded.
* `included_files_count` was computed as `len(files) + 3` — an unexplained
  constant that did not match the number of hashed files.
* There was no reusable way to verify an existing archive; the only check ran
  inside the build that had just written it.

## 2. What the builder guarantees now

| Requirement | Implementation |
| :--- | :--- |
| Explicit, clean source | `resolve_source_identity()` reads `git rev-parse HEAD`, refuses a SHA that is not 40 hex characters, refuses a commit that differs from `HEAD`, and refuses a dirty working tree (`git status --porcelain`). `--allow-dirty` is an explicit, recorded opt-out. |
| Exact commit content | `collect_files(commit)` lists files with `git ls-tree -r --name-only <commit>` and then applies the include/exclude policy. A file that is not committed cannot enter the package. The fallback walk is used only when the commit is unknown (an extracted package or a synthetic test commit) and is recorded as `package_contents.source = "filesystem"`. |
| Full identity | The manifest records `source_commit` (full 40-character SHA), `source_commit_short`, `source_branch`, `source_tree_clean`, `source_identity`, `application_version`, `release_stage`, `created_at` (UTC ISO-8601) and `build_environment` (Python version, implementation, platform, builder, evidence schema). |
| Real hashes | `RELEASE_FILES.sha256` is generated in the same run from the staged bytes, in `sha256sum` format (`<digest>  <path>`, sorted). |
| Documented exclusions | Only `RELEASE_FILES.sha256` (cannot contain its own digest) and `RELEASE_MANIFEST.json` (contains the digest of the listing) are excluded. The manifest repeats this in `metadata_excluded_from_hash_list`, with the reason for each file. |
| Count definitions | `file_counts` states the definition and the three numbers: `content_files` (rows in the hash listing), `metadata_files` (2), `total_members` (`content_files + metadata_files`, equal to the ZIP member count). `included_files_count` is the same `total_members` value, kept for backward compatibility. |
| Test evidence from CI | `scripts/test_evidence.py` writes one JSON record per run (commit, branch, run id, workflow, conclusion, command, counts, Python, platform). CI uploads it as the `test-evidence` artifact. `--test-evidence-from-ci` downloads it for the exact SHA through the GitHub API. |
| No copied counts | `build()` rejects any evidence record whose `commit` differs from the packaged commit (`ReleaseEvidenceError`). The CLI refuses to build without CI evidence unless `--allow-unverified-evidence` is given, and the manifest then records `test_evidence_ci_verified: false`. |
| Reusable verification | `--verify <archive>` runs every check below and returns exit code 0 or 1. |

### Build commands

```bat
rem owner Windows target (venv only; nothing is installed)
rem RELEASE_CI_TOKEN is optional for this public repository; set it for a private
rem repository or a higher API rate limit. GITHUB_TOKEN is used when it is unset.
set RELEASE_CI_TOKEN=<token>
Build_Release.bat --test-evidence-from-ci

rem offline or pre-CI build: the manifest states that evidence is not CI-verified
Build_Release.bat --allow-unverified-evidence --test-evidence "manual run ..."
```

### Verification command

```bat
venv\Scripts\python.exe scripts\build_release.py --verify dist\Local-Office-AI_Integrated_Release_<sha12>.zip ^
    --expect-commit <full 40-character SHA> --require-ci-evidence
```

`--json` prints the same result machine-readably. `Build_Release.bat` passes its
arguments through, so `Build_Release.bat --verify dist\<archive>.zip` works too.

## 3. What `--verify` checks

| Check | Meaning |
| :--- | :--- |
| `archive_present`, `archive_integrity` | the file exists, `zipfile.testzip()` finds no corrupt member, no duplicate members |
| `archive_order` | members are unique and sorted, so two builds of the same content list the same order |
| `required_members` | the entry points, launchers, deployment script, docs and the three metadata files are present |
| `forbidden_members` | no `.git/`, `venv/`, `.venv/`, `__pycache__/`, `logs/`, `reports/`, `reference/`, `tools/`, `backups/`, `dist/`, `test-results/`, `test-evidence/`, private workbook, old archive, `.pyc/.log/.tmp/.bak`, `.xlsx/.docx/.pptx/.pdf` |
| `listing_complete` | every archive member except the two metadata files is listed exactly once, no metadata file is listed, no absolute or `..` path |
| `sha256_values` | every listed file exists after extraction and matches its digest — **zero mismatches required** |
| `manifest_structure` | every required key exists, the commit is a full SHA, `created_at` is ISO-8601, `file_counts` agrees with the archive, `metadata_excluded_from_hash_list` names exactly the two metadata files, dependency digests are valid |
| `manifest_digest` | `sha256.value` equals the digest of `RELEASE_FILES.sha256` |
| `application_version`, `release_name` | the manifest version equals the packaged `src/local_office_ai/core/version.py`, and the release name carries the commit |
| `test_evidence_identity` | every record is valid, its commit equals the source commit, and (with `--require-ci-evidence`) a successful CI record with a run id and a real `passed` count exists |
| `source_commit_identity` | with `--expect-commit`, the archive was built from exactly that commit |
| `source_tree_clean` | the package was built from a clean tree (an unclean build is a warning, never a silent pass) |
| `honest_status` | `windows_target_status` and `real_file_acceptance_status` still say `NOT VERIFIED` |
| `archive_sidecar` | the `.zip.sha256` sidecar matches the archive bytes |

A failed check prints the reason and returns exit code 1. The build itself calls
the same verifier before it returns, so a package that does not verify is never
handed out.

## 4. Why the root metadata files were removed from version control

`RELEASE_MANIFEST.json` and `RELEASE_FILES.sha256` describe one archive of one
commit. A commit that contained them could never match them, because adding the
files changes the tree. They are therefore generated into `dist/` (and into the
archive) by every build, are listed in `.gitignore`, and a test asserts that they
are not tracked. `tests/test_release_package.py` checks the generated copies
inside the archive instead.

## 5. Test evidence pipeline

```
CI (windows-latest, Python 3.14.7)
  pytest ... --junitxml=test-results/junit.xml | tee pytest-output.txt
  scripts/test_evidence.py --junit ... --stdout-file ... --conclusion <step outcome>
      -> test-evidence/test-evidence.json   (counts that were not printed stay null)
  upload-artifact: test-evidence
```

The release build asks the GitHub API for
`/repos/{repo}/actions/runs?head_sha=<commit>`, keeps only completed runs whose
`head_sha` is exactly the requested commit, and downloads the `test-evidence`
artifact from a successful run. A failed run, a run for another commit, or a
missing artifact is an error; the builder never falls back to an older count.

Local evidence (`--test-evidence-file`, `--source local`) is accepted for
diagnosis but is never presented as CI evidence.

## 6. Limits

* The archive is reproducible in content, not byte-identical: `RELEASE_NOTES.md`
  is a pure function of the commit, branch, repository, file count and evidence,
  so `RELEASE_FILES.sha256` and every content file are identical between two
  builds of the same commit. `RELEASE_MANIFEST.json` carries `created_at`,
  `build_environment` and the evidence records, so the manifest and the archive
  digest differ between builds. `tests/test_release_integrity.py` asserts the
  identical listing and identical content bytes.
* Verification proves that the archive matches the commit and the evidence it
  names. It does not prove that the tests are correct, that the owner's real
  workbooks analyse correctly, or that Windows, GPU, OCR or real Qwen features
  work. Those stay `NOT VERIFIED` in the manifest.
* `requires_sample` tests need the owner's private workbook; they are
  deselected by the public gate and are never counted as passing.
