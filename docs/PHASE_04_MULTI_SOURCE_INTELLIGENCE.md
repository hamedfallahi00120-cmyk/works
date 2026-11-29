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
  roles, field matches, cross-source comparisons, unit/period/value conflicts,
  coverage gaps, geography differences and duplicate/total/subset evidence.
  Word/PDF/PPTX/CSV/TXT/images are read through `ingestion.reader`; a Word
  report pattern without numeric tables is `pattern_only` and never a data
  source.
- `quality/evidence.py` — one evidence package. Every claim has a claim ID,
  type (`observed_fact`, `calculated_fact`, `supported_interpretation`,
  `hypothesis`, `recommendation`, `unknown`), source IDs and locations, raw and
  calculated values, method, Qwen request ID, Python validation, confidence and
  limitations. Model text is admitted only when every quoted number is in the
  approved set; otherwise the claim becomes `unknown` with `FAIL`.
- `reasoning/pipeline.py` — observed/calculated facts, supported
  interpretations, hypotheses, recommendations, unknowns, limitations, causal
  answers and Qwen role usage (`requested`, `performed`, `used`,
  `request_id`).
- `app/workflow.py` / `app/folder_workflow.py` — single-file runs get
  indicator periods, accident semantics, domain, evidence and reasoning;
  folder runs build the multi-source report, evidence and reasoning after all
  files, and read extra Word/PDF/PPTX sources as supporting/pattern documents.
- `ai/context_builder.py` / `ai/analyzer.py` — multi-source, indicator,
  accident, evidence and reasoning facts enter the model context and the
  approved-number allow-list. A too-large prompt is trimmed in stages; the
  `http_400_context_shrink` reason survives a second prompt fit.
- `excel/report_writer.py`, `app/folder_workflow.py`, `reporting/multi_source.py`
  — audit sheets «بسته شواهد» and «استدلال و پیشنهادها», and folder sheet
  «هوشمندی چندمنبعی»; DOCX folder content gets source roles, conflicts, gaps,
  fact/inference counts, recommendations and limitations.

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
# 12 passed
python -m pytest tests -o addopts="" -q -ra -m "not requires_sample"
# 478 passed, 3 skipped, 36 deselected (PySide6/Ollama unavailable in the sandbox;
# 36 sample-workbook tests are opt-in)
```

`tests/test_phase04_multi_source.py` covers single-file evidence/reasoning,
annual two-period comparison, zero baseline, causal refusal, unapproved model
numbers, Word pattern versus data, configured multi-source roles, different
units as a conflict, duplicate groups blocking aggregation, folder AI off/on
(call contract), third-document folder delivery and output-type separation.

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
- Word/PDF/PPTX extracted tables are supporting evidence. When they contain
  reliable numeric tables they become secondary sources, but no cross-file
  total is allowed without the same aggregation checks.
