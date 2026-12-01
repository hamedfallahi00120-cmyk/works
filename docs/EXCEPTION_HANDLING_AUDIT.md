# Controlled exception handling audit (P2-03, audit finding D-10)

Scope: every broad `except Exception` handler in `src/local_office_ai/`.
Baseline: `main` at `0601f57` (P2-02 merged). This document records the
inventory, the classification contract and the handlers that were narrowed,
made visible or left deliberately broad.

The goal is not to remove `except Exception`; it is to make every remaining
broad handler explain *why* it is broad and prove that a real failure is not
silently converted into a valid-looking result.

## Classification contract

`local_office_ai.core.error_boundary` defines the categories. A broad handler
must carry an inline `# boundary: <category>` marker on the `except` line.

| Category | Why the catch is broad | Obligation |
| --- | --- | --- |
| `data-processing` | A library parser raises several unrelated exception types for one malformed input | Re-raise, or record a warning/status/gate finding that the operator sees |
| `ui-boundary` | A worker, CLI or window must not crash the process | Emit the failure signal / print the error, and log it |
| `external-service` | Ollama, ComfyUI, OCR engine, sensors: not ours to fix | Degrade to a documented fallback and record it |
| `optional-fallback` | Optional metadata or feature; absence is normal | Continue with the documented default |
| `cleanup` | Cleanup must not mask the original exception | Always re-raise |
| `defensive` | Best-effort read of a private/version-specific attribute or config value | Keep the documented default |

`VISIBLE_CATEGORIES` (`data-processing`, `ui-boundary`, `external-service`)
must do at least one of: call `record_failure`, log through a module logger,
re-raise, append to `warnings`/`errors`, emit a UI signal, or set a
status/gate finding.

`record_failure` logs one structured line (category, component, operation,
exception type, identifier-only context) with the message flattened and
truncated to 300 characters. Callers pass identifiers only (file name,
worksheet, page, block address), never raw cell values, credentials or
document text.

### Mapping to the audit questions

| Audit question | Categories | Representative handlers |
| --- | --- | --- |
| Hide data-processing failures | `data-processing` | `workbook_inspector.inspect_workbook`, `folder_workflow.run` (per-file), `document_set_workflow.run`, `ingestion.reader._read_pdf` page tables, `docx_validation.validate_docx_output`, `quality.gate` package checks |
| Convert errors into defaults | `optional-fallback`, `defensive` | `_docx_footnotes` returns `[]`, `_external_links` returns `0`, PPTX chart type becomes `"unknown"`, workbook close is ignored |
| Intentional optional fallbacks | `optional-fallback` | `AIProgress._emit` ignores a broken callback, reference Word inspection becomes a warning, a broken Word style table keeps the rest of the inspection |
| Protect UI worker boundaries | `ui-boundary` | `ui/desktop/workers.py` (11), `ui/wizard.py` (5), `ui/cli.py::main`, `preview._load`, `state.resolved_output_format`/`set_output_format`, `fonts._supports_persian`, page `_output_note` |
| Handle external service failures | `external-service` | `ai/analyzer.py`, `ai/image_studio.py`, `ai/ollama_client.py` error body, `monitoring.resource_monitor`, `monitoring.status_report`, `ui/desktop/hardware.py` sensors, OCR in `ingestion.reader._read_pdf` |

## Inventory (current HEAD)

Measured with an AST walk on `main` at `0601f57`: **85** broad handlers.
After this stage **68** remain, all classified. The 17-handler difference is
not a deleted safety net: 17 handlers were narrowed to explicit exception
tuples (13 listed sites; two of them cover several handlers each) and none was
removed without a replacement contract.

| Category | Handlers |
| --- | --- |
| `data-processing` | 24 |
| `ui-boundary` | 24 |
| `external-service` | 11 |
| `cleanup` | 6 |
| `optional-fallback` | 3 |



## Handlers narrowed to an explicit exception contract

Seventeen handlers across the sites below.

| File | Handler | Was | Now |
| --- | --- | --- | --- |
| `ingestion/reader.py` | DOCX header/footer part | `Exception` | `AttributeError, KeyError, ValueError` |
| `ingestion/reader.py` | PPTX slide title | `Exception` | `AttributeError, ValueError` |
| `ingestion/reader.py` | PPTX speaker notes | `Exception` | `AttributeError, KeyError, ValueError` |
| `ingestion/reader.py` | PPTX chart type/categories/series/relationship | `Exception` | explicit attribute/index/key/type/value/import tuple |
| `ingestion/reader.py` | DOCX footnotes part | `Exception` | `OSError, KeyError, SyntaxError, ValueError, BadZipFile` |
| `excel/reader.py` | Workbook close | `Exception` | `OSError, ValueError` |
| `excel/reader.py` | External-link probe | `Exception` | `AttributeError, TypeError` |
| `excel/workbook_inspector.py` | Defined names / external links | `Exception` | `AttributeError, TypeError` |
| `excel/accident_semantics.py` | Cell to `Decimal` | `Exception` | `ArithmeticError, TypeError, ValueError` |
| `excel/ranking_answers.py` | Main period fallback | `Exception` | `AttributeError, KeyError, TypeError, ValueError` |
| `ai/ollama_client.py` | HTTP error body read | `Exception` | `OSError, ValueError` |
| `quality/gate.py` | Attach validation to a generation result | `Exception` | `AttributeError, TypeError` |
| `reporting/template.py` | Document RTL defaults | `Exception` | `AttributeError, KeyError, TypeError, ValueError` |

## Failures that were previously too quiet

| Location | Before | Now |
| --- | --- | --- |
| `excel/workbook_inspector.py` | A sheet that could not be inspected produced an empty `SheetMeta` with a note only in the audit-only «ساختار فایل» sheet | The same note is also appended to `WorkbookBundle.warnings`, which reaches `AnalysisResult.warnings` in every profile, plus a structured log |
| `app/folder_workflow.py` | A corrupt `.xlsx` was dropped by `scan()`; the run reported «فایل قابل پردازش پیدا نشد» | `scan_unsupported` always lists invalid workbooks; the file appears in `FolderResult.unsupported` and `warnings` with its reason |
| `ingestion/reader.py` (PDF page) | A failed `page.extract_tables()` produced an empty table list with no record | The page record carries `table_extraction_failed` and a warning; the document warning names the page |
| `ui/desktop/workers.py`, `ui/wizard.py`, `ui/desktop/preview.py`, `ui/cli.py` | The operator saw the error, but nothing reached the log file | The user-visible signal/print is kept and a structured log line is added |
| `ui/desktop/hardware.py`, `ui/desktop/fonts.py`, `ui/desktop/state.py`, `ui/desktop/workflow_options.py`, page `_output_note` | Silent fallback to `None`/default | Debug log with the exception type; the fallback itself is unchanged |

Deliberately still silent: `ai/progress.py::AIProgress._emit` ignores a broken
progress callback so that progress reporting can never break analysis. It is
classified `optional-fallback` and has no user-visible consequence.

## Enforcement

`tests/test_p2_03_exception_boundaries.py`:

- every broad handler carries a known `boundary:` marker;
- no bare `except:` or `except BaseException`;
- every handler in `VISIBLE_CATEGORIES` logs, re-raises or records a visible
  warning/status;
- every `cleanup` handler re-raises;
- `record_failure` emits structured fields, flattens/truncates the message and
  attaches a traceback only at `ERROR`;
- a corrupt DOCX still raises `EngineError`;
- a failing sheet inspection is reported in `meta` and in the run warnings;
- a corrupt workbook in a folder run is listed in `unsupported`;
- a UI worker failure is logged as `ui-boundary` and still produces the
  operator-facing message;
- an unexpected model failure is logged and stays `AI_ANALYSIS_FAILED` with
  `python_analysis: executed` and `model_analysis: not_executed`, so an offline
  rule-based answer is never presented as a successful Qwen analysis.

## Known limits

- `record_failure` logs the exception *message* (bounded to 300 characters).
  A third-party library that embeds cell content in its exception text can
  still leak a fragment; callers never add cell values themselves.
- The static checks read the source with `ast`; they prove classification and
  visibility, not that each handler's narrowed tuple is complete for every
  future library version.
- Real Windows, GPU, OCR and Ollama behaviour remains owner-side; the sandbox
  exercises the boundaries with synthetic workbooks and injected failures.

## Full inventory

Line numbers drift as the code changes, so the table is keyed by file
and enclosing function; `tests/test_p2_03_exception_boundaries.py` walks the
AST and fails on any unclassified handler.

| Category | File | Enclosing function |
| --- | --- | --- |
| `cleanup` | `ai/progress.py` | `stage` |
| `cleanup` | `app/folder_workflow.py` | `build_folder` |
| `cleanup` | `excel/mixed_report_writer.py` | `build` |
| `cleanup` | `excel/report_writer.py` | `build` |
| `cleanup` | `reporting/docx_report_writer.py` | `_save_atomic` |
| `cleanup` | `reporting/docx_writer.py` | `_save_atomic` |
| `data-processing` | `app/document_set_workflow.py` | `run` |
| `data-processing` | `app/folder_workflow.py` | `run` |
| `data-processing` | `app/folder_workflow.py` | `run` |
| `data-processing` | `excel/report_writer.py` | `_verify` |
| `data-processing` | `excel/workbook_inspector.py` | `inspect_workbook` |
| `data-processing` | `ingestion/reader.py` | `_ocr_pil_image` |
| `data-processing` | `ingestion/reader.py` | `_ocr_pil_image` |
| `data-processing` | `ingestion/reader.py` | `_read_docx` |
| `data-processing` | `ingestion/reader.py` | `_read_image` |
| `data-processing` | `ingestion/reader.py` | `_read_pdf` |
| `data-processing` | `ingestion/reader.py` | `_read_pdf` |
| `data-processing` | `ingestion/reader.py` | `_read_pptx` |
| `data-processing` | `quality/acceptance.py` | `_collect` |
| `data-processing` | `quality/acceptance.py` | `run` |
| `data-processing` | `quality/gate.py` | `_document_integrity` |
| `data-processing` | `quality/gate.py` | `_report_completeness` |
| `data-processing` | `reporting/docx_report_writer.py` | `_build_from_template` |
| `data-processing` | `reporting/docx_validation.py` | `validate_docx_output` |
| `data-processing` | `reporting/docx_validation.py` | `validate_docx_output` |
| `data-processing` | `reporting/docx_validation.py` | `validate_docx_output` |
| `data-processing` | `reporting/docx_writer.py` | `render` |
| `data-processing` | `reporting/publication.py` | `publish_artifact` |
| `data-processing` | `reporting/template.py` | `inspect_docx_template` |
| `data-processing` | `reporting/xlsx_report.py` | `build` |
| `external-service` | `ai/analyzer.py` | `analyze` |
| `external-service` | `ai/image_studio.py` | `prepare_prompt` |
| `external-service` | `ingestion/reader.py` | `_read_pdf` |
| `external-service` | `monitoring/resource_monitor.py` | `_gpu_loop` |
| `external-service` | `monitoring/resource_monitor.py` | `_system_loop` |
| `external-service` | `monitoring/status_report.py` | `collect_hardware_status` |
| `external-service` | `ui/desktop/hardware.py` | `_psutil_cpu_temperature` |
| `external-service` | `ui/desktop/hardware.py` | `_read_cpu` |
| `external-service` | `ui/desktop/hardware.py` | `_read_cpu` |
| `external-service` | `ui/desktop/hardware.py` | `_read_cpu` |
| `external-service` | `ui/desktop/hardware.py` | `_read_ram` |
| `optional-fallback` | `ai/progress.py` | `_emit` |
| `optional-fallback` | `quality/acceptance.py` | `run` |
| `optional-fallback` | `reporting/template.py` | `inspect_docx_template` |
| `ui-boundary` | `ui/cli.py` | `main` |
| `ui-boundary` | `ui/desktop/fonts.py` | `_supports_persian` |
| `ui-boundary` | `ui/desktop/pages/file_analysis.py` | `_output_note` |
| `ui-boundary` | `ui/desktop/pages/folder_analysis.py` | `_output_note` |
| `ui-boundary` | `ui/desktop/preview.py` | `_load` |
| `ui-boundary` | `ui/desktop/state.py` | `resolved_output_format` |
| `ui-boundary` | `ui/desktop/state.py` | `set_output_format` |
| `ui-boundary` | `ui/desktop/workers.py` | `run` |
| `ui-boundary` | `ui/desktop/workers.py` | `run` |
| `ui-boundary` | `ui/desktop/workers.py` | `run` |
| `ui-boundary` | `ui/desktop/workers.py` | `run` |
| `ui-boundary` | `ui/desktop/workers.py` | `run` |
| `ui-boundary` | `ui/desktop/workers.py` | `run` |
| `ui-boundary` | `ui/desktop/workers.py` | `run` |
| `ui-boundary` | `ui/desktop/workers.py` | `run` |
| `ui-boundary` | `ui/desktop/workers.py` | `run` |
| `ui-boundary` | `ui/desktop/workers.py` | `run` |
| `ui-boundary` | `ui/desktop/workers.py` | `run` |
| `ui-boundary` | `ui/desktop/workflow_options.py` | `_default_label` |
| `ui-boundary` | `ui/wizard.py` | `folder_worker` |
| `ui-boundary` | `ui/wizard.py` | `work` |
| `ui-boundary` | `ui/wizard.py` | `work` |
| `ui-boundary` | `ui/wizard.py` | `work` |
| `ui-boundary` | `ui/wizard.py` | `worker` |
