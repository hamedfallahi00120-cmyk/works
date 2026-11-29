# Phase 04 — Multi-source intelligence and domain reasoning

This phase turns the already-traceable Phase 03 sources into one cross-source
analysis. Python still owns extraction, arithmetic and validation; Qwen only
explains values Python recorded.

## Pipeline

`Assume → independent extraction → provenance/quality → normalization → domain
detection → semantic matching → Python calculations → Qwen reasoning → validation
→ evidence package → report`.

Single-file, folder, document-set and multi-format runs now share the same
analysis primitives:

- `excel/domain_profiles.py` — deterministic domain detection over filename,
  sheet names, titles, headers, block titles, row labels and document text.
  Accident, violation, finance, loan, HR, performance, administrative and
  statistical profiles exist. Loan vocabulary is only allowed when its own
  evidence exists and no stronger accident/violation evidence is present
  (AI-04).
- `excel/indicator_periods.py` — row-oriented indicator comparison across
  annual, quarterly, half-year, seasonal, monthly and daily period columns.
  A missing side stays `None`; a zero baseline yields `percent=None`.
- `excel/period_integration.py` — year/quarter/half-year bucket support, not a
  month-only matrix.
- `excel/accident_semantics.py` — separate accident counts, fatal accidents,
  fatalities, injury accidents, injured people and damage.
- `excel/multi_source_engine.py` — source profiles, primary/secondary/pattern
  roles, field matches, within-source period changes, same-indicator comparisons
  between two different sources, unit/period/value conflicts with cell
  addresses, coverage gaps, geography differences and duplicate/total/subset
  evidence (exact groups and record-level duplicates are separate kinds).
  Word/PDF/PPTX/CSV/TXT/images are read through `ingestion.reader`; document
  domain evidence comes from its title, text and table headers. A Word report
  pattern without numeric tables is `pattern_only` and never a data source.
- `quality/evidence.py` — one evidence package. Every claim has a claim ID,
  type (`observed_fact`, `calculated_fact`, `supported_interpretation`,
  `hypothesis`, `recommendation`, `unknown`), source IDs and locations, raw and
  calculated values, method, Qwen request ID, Python validation, confidence and
  limitations. Model text is admitted only when every quoted number is in the
  approved set; otherwise the claim becomes `unknown` with `FAIL`.
- `reasoning/pipeline.py` — observed/calculated facts, supported
  interpretations, hypotheses (including a non-causal relationship hypothesis
  for a relationship request), recommendations, unknowns, limitations, causal
  answers and Qwen role usage (`requested`, `performed`, `used`,
  `request_id`). A narrative already admitted by the workflow is not admitted
  twice, and every one of the fourteen Qwen roles is reported when a real model
  response was used.
- `app/workflow.py` / `app/folder_workflow.py` — single-file runs get
  indicator periods, accident semantics, domain, evidence and reasoning;
  folder runs build the multi-source report, evidence and reasoning after all
  files, and read extra Word/PDF/PPTX sources as supporting/pattern documents.
- `ai/context_builder.py` / `ai/analyzer.py` — multi-source, indicator,
  accident, evidence and reasoning facts enter the model context and the
  approved-number allow-list. A too-large prompt is trimmed in stages; the
  `http_400_context_shrink` reason survives a second prompt fit.
- `excel/report_writer.py`, `app/folder_workflow.py`, `reporting/multi_source.py`
  — audit sheets «بسته شواهد» and «استدلال و پیشنهادها» (including Qwen roles
  and per-call usage), and folder sheet «هوشمندی چندمنبعی» (source roles,
  period/source comparisons, field matches, coverage gaps, duplicates,
  geography, Qwen roles, recommendations and evidence). DOCX folder content
  gets the same source roles, conflicts, shared-indicator comparisons, gaps,
  duplicates, fact/inference counts, recommendations and limitations.

## Guarantees kept

- No cross-source sum without evidence of independence, non-overlap and
  compatible unit/period.
- Grand totals, subtotals, parent categories and «سایر» overlaps stay excluded
  or `REVIEW`; nothing is deleted because a model suggested it.
- An unmeasurable value is `None`, never `0`.
- A missing period, unit or source is named in `limitations`.
- `accepted` is still a claim that requires every gate stage `PASS`, the
  requested format, a reopened DOCX and grounded numbers. Phase 04 does not
  weaken that rule.

## Tests actually run here

```bash
python -m pytest tests/test_phase04_multi_source.py -o addopts="" -q
# 19 passed
python -m pytest tests -o addopts="" -q -ra -m "not requires_sample"
# 485 passed, 3 skipped, 36 deselected (PySide6/Ollama unavailable in the sandbox;
# 36 sample-workbook tests are opt-in)
```

`tests/test_phase04_multi_source.py` covers single-file evidence/reasoning,
annual two-period comparison, zero baseline, causal refusal, unapproved model
numbers, Word pattern versus data, configured multi-source roles, different
units as a conflict, duplicate groups and record duplicates blocking
aggregation, grand-total relations, same-indicator comparison between two
sources with both cell addresses, different column names mapped through a
configured synonym, a missing period side kept as `None`/`previous_missing`,
document domain evidence, folder AI off/on (call contract), no duplicate model
narrative, all Qwen roles and third-document folder/DOCX delivery.

## Honest limits

- The owner's three reference files (`5ماهه تصادفات.xlsx`,
  `شهريار 5 ماهه 1405.xlsx`, `دیییییی.docx`) are not in this repository. The
  sandbox tests use synthetic workbooks and a synthetic Word package; they do
  not prove the owner's real-file acceptance.
- The sandbox has no Ollama/Qwen model, so the `use_ai=True` test asserts the
  analyzer call contract with a real `AIOutcome` instead of a model response.
  The real narrative claim must be checked on the Windows target.
- Domain vocabulary is deliberately small. An unknown synonym is reported as
  ambiguous rather than guessed; add it to `config/synonyms.json` or the domain
  profile with evidence.
- Multi-source matching is pairwise; very large folders can be slow.
- Word is always a report pattern, and PDF/PPTX/other documents are supporting
  evidence. A historical numeric table in any of them does not become a data
  source; its values are not pooled into Excel totals.
- The relationship hypothesis is a reviewable statement, not a correlation
  test; no controlled design or statistical significance is claimed.
