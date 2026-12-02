# Repository guide (Local Office AI)

Python package that reads, profiles and statistically analyzes administrative/organizational
Excel workbooks (Persian/English), computes every figure with `Decimal`, and writes a
formatted Persian report workbook. Loan/obligation reconciliation is an optional domain
module for workbooks that actually contain those columns, not the product's core.
Optional local LLM (Ollama/Qwen) writes narrative only; optional ComfyUI image studio.

## Verified handoff state and mandatory next-stage protocol

The read-only Phase 0 audit is already complete and is recorded in
`PHASE0_BASELINE_AUDIT.md`. **Do not repeat Phase 0, create a replacement audit, or
restart the project from scratch.** The sanitized project handover is
`MASTER_PROJECT_HANDOVER_PUBLIC.txt`; the live evidence ledger is
`docs/quality_evidence.md`; the concise start instructions are
`docs/NEXT_AGENT_START_HERE.md`.

GitHub reports the repository as **public** (some older documents call it private).
The preparation baseline was on `fix/multisource-extraction-integrity`. `main` is at
`b33e9a0` (Phase 06, PR #19) and contains **all** stages 01A to 05B plus Phases 03,
04, 05 and 06: PR #4 `f572c47`, #5 `113cc1f`, #6 `d173465`, #7 `891b662`, #8 `0b075a8`,
#9 `18fb3d4`, #10 `4741a98`, #11 `8f77c25`, #12 `96f1e1a`, #13 `9784d31`, #17 `cae8c32`,
#18 `e129bc5`, #19 `b33e9a0`. Phase 07 is implemented on
`phase-07-hardware-ux-stable-release` (PR #20, draft); owner Windows acceptance is
pending. Never work directly on `main`.

The Phase-1a preparation baseline (isolated sandbox evidence, four focused tests
T2/T3/T4/T9, the quality ledger, the Phase 0 audit and the sanitized handover) is
historical; every prompt stage is built on top of it and is merged.

Prompt 01A is implemented and merged:
- T2 (G3/R3) is fixed: totals keywords match on word boundaries, so `کلانتری ۱۲`,
  `تکلیف`, `جمعیت` and `کلاسه پرونده` are ordinary labels while `جمع کل` still totals.
- T3 (G5/R4) is fixed: `سال`, `ماه` and `روز` columns whose content agrees
  (integer years, months 1..12, days 1..31) become `DataRole.TEMPORAL_KEY`, never measures.
- T9 (G11/R8) is fixed: a `.docx` output is a real Word package. Prompt 04B builds a
  standalone Word report when no template is supplied, and never writes Excel content
  under a Word name.

T2 and T3 no longer carry xfail markers; they must keep passing normally. Do not
reintroduce substring totals matching or let temporal keys back into numeric measures.

All stages 01A to 05B and Phase 03/04 are merged to `main`; Phase 05 is on its own branch.
The sections below describe each stage's behaviour. Prompt 03A is merged as PR #8 (it was
once open) and Prompt 05B is merged as PR #13 (it was once a local branch). The real
acceptance files were never available in the sandbox, so no real-file acceptance is
claimed; see
`docs/PROMPT_05B_ACCEPTANCE.md`. Release stabilization adds documentation corrections,
`Deploy_Update.bat` hardening, `scripts/build_release.py`, `Build_Release.bat` and their
tests; it changes no analysis, calculation, report or UI behaviour.
See the sections below.

### Prompt 01A extraction model

- `excel/period_detection.py` — period tokens from five evidence sources
  (`column_header`, `sheet_name`, `block_title`, `row_label`, `filename`). Every token
  keeps its evidence text, address, source and confidence; `status` is `detected`,
  `not_detected` or `conflicting`. No period is invented when evidence is insufficient.
  Scalar-source disagreements are reported, never resolved by preferring one source.
  A scalar month (`فروردین` sheet) and a single scalar year (filename) are joined into
  `فروردین 1403`; multiple scalar years stay separate because the pairing would be a guess.
  Row-label evidence requires a numeric value on the same row, so a section title or note
  is never mistaken for a period label. A bare year in a `سال`/`year` temporal-key column
  is row-label evidence too; it stays a `TEMPORAL_KEY`, never a measure.
- `excel/extraction_model.py` — `WorkbookModel → SheetModel → BlockModel → ColumnModel/
  CellRecord/MergedRangeRecord`. It projects the existing detectors (it does not
  re-detect): block boundaries, header rows, parent/sub/period headers, business and
  semantic roles, merged ranges with anchor values, original cell values, formulas,
  cell addresses, period evidence and confidences. Attached as
  `AnalysisResult.extraction` and serialized into the processed JSON.
- `SheetIntelligence` now also carries `filename_years`, `periods`, `period_evidence`,
  `period_sources`, `period_status` and `period_confidence`; filename years take part in
  `metadata_conflicts` (`filename_vs_sheet_name_year`, `filename_vs_title_year`).
- `DataRole.GROUP` separates low-cardinality group columns (`گروه`, `دسته`, `نوع` ...)
  from free text; `DATA_ROLE_FA` maps it to «گروه‌بندی».
- The audit profile writes the new «مدل استخراج» sheet; the clean profile never does.
- `TableDetector` now stops a block at a lone long text row after data begins when the next
  non-empty row is a header (or the region ends), so a second table's title is not swallowed
  into the first block's data range. A sheet with two stacked tables yields two blocks with
  their own boundaries, titles and periods.

Known limits: row-label period evidence is scanned for the first 300 data rows per block
(500 for sheet intelligence), and cells are capped at 4000 per block (`cells_truncated`
flags the cap). Block boundaries, headers and columns stay complete even when cells are
truncated.

### Prompt 01B multi-block extraction and totals

- `excel/row_classification.py` — the shared classifier for `data`, `category`,
  `group_heading`, `subtotal`, `total`, `difference`, `percentage`, `note`, `footer`,
  `title`, `header` and `blank`. It classifies only; it never aggregates.
- `sheet_analyzer.py` — `summary_label_role()` checks subtotal before grand total;
  `SUBTOTAL_KEYWORDS`, `GRAND_TOTAL_KEYWORDS`, `DIFFERENCE_KEYWORDS`, `PERCENT_KEYWORDS`
  and `NOTE_KEYWORDS` are explicit. Totals phrases use word boundaries, so `کلانتری`,
  `تکلیف`, `جمعیت`, `کلاسه پرونده` and `کلاسی` are not totals. The `جمع کل` phrase does
  not match inside `جمع کلاسی`; the standalone `جمع` still marks that label as a generic
  total.
- `table_detector.py` — a totals row with real data below it is a subtotal and stays in
  the table; a terminal totals row is the grand total. `block_end_row` keeps comparison,
  percentage and note rows attached. Detection resumes after the block, so a following
  table is not swallowed.
- `core/models.py` — `TableCandidate.block_end`, `block_end_row`, `subtotal_rows`,
  `grand_total_rows` and `block_address`, all serialized.
- `structure_intelligence.py` / `app/workflow.py` — `block_analyses` and
  `block_relationships`; every analyzable block gets its own statistics, row roles,
  summary rows and boundaries. Blocks are linked only when headers or periods agree, and
  are never summed across automatically.
- `extraction_model.py` — each `BlockModel` carries row roles, summary rows, block end,
  subtotal/grand-total rows and merged ranges through the block end.
- `data_extractor.py` — subtotal rows are excluded from normalized data, declared totals
  and loan/obligation records.
- The audit profile writes «بلوک‌های استخراج»; the clean profile never does.
- `tests/test_multiblock_extraction.py` (16 tests) covers the eight required Prompt 01B
  cases plus multiple subtotals, notes around the grand total, a section title after a
  grand total, row-role distinctions including a category row with a numeric code,
  subtotal exclusion and workflow traceability for every block.
  `tests/test_output_quality.py` guards the audit-only block sheet.

### Prompt 02A semantic classification and data quality

- `excel/semantic_vocabulary.py` — leaf vocabulary and value-pattern evidence for
  identifier, measure, temporal, unit, scale, currency, negative-allowed and
  unique-identifier decisions. A measure word in the header blocks the fixed-width and
  digit-text code rules, so a ten-digit monetary amount stays a measure.
- `excel/semantic_classification.py` — `SemanticRole` (`identifier`, `temporal_key`,
  `measure`, `category`, `group`, `subtotal`, `grand_total`, `descriptive`, plus
  `calculated` and `unknown`), `SemanticField`, `SemanticBlock`, `WorkbookSemantics` and
  `SemanticClassifier`. Every field keeps its role, confidence, business/statistical role,
  unit and evidence. Subtotal and grand-total rows come from `row_classification`.
- `excel/data_quality.py` — `QualityStatus` (`PASS`/`WARNING`/`FAIL`), `QualityFinding`,
  `QualityReport` and `DataQualityAnalyzer`. The eight required checks are
  `missing_values`, `invalid_numeric`, `unexpected_text`, `negative_values`,
  `duplicate_identifiers`, `inconsistent_units`, `conflicting_periods` and
  `suspicious_values`. Quality runs on every analyzable block; findings keep the sheet,
  block address, cell, column, count and samples, and values are never repaired.
  Severity is requirement-based: complete measure `PASS`, some blanks `WARNING`,
  conflicting period or broken unique identifier `FAIL`. `conflicting_periods` compares
  scalar sources with each other and with column-header/row-label periods. A measure-word
  header with all-text values is `unexpected_text`; `DESCRIPTIVE_HEADER_WORDS` keeps
  «توضیحات مبلغ» descriptive.
- `sheet_analyzer.py` — `assign_statistical_roles` uses the shared identifier evidence and
  checks temporal keys before identifiers; formula ratios never override a key role.
- `core/models.py` — `AnalysisResult.semantics` and `AnalysisResult.quality`, serialized
  into the processed JSON.
- `app/workflow.py` — semantics and quality are built after table detection and before
  statistics.
- The audit profile writes «نقش‌های معنایی» and «کیفیت داده (تفصیلی)» (with a block
  column); the clean profile never does. The clean «اعتبارسنجی داده» sheet shows a compact
  quality summary and only non-`PASS` findings.
- `tests/test_semantic_quality.py` (24 tests) covers numeric identifiers versus measures,
  date/year/month keys versus measures, missing values, invalid numeric content,
  unexpected text, negative values, unit inconsistencies, conflicting periods,
  duplicate identifiers and record numbers, administrative/vehicle/region and plural code
  headers, English and Arabic-Indic digits, all-text measure columns, category headers
  that mention a measure word, metadata evidence and per-block quality with real openpyxl
  workbooks. `tests/test_output_quality.py` guards the two audit-only sheets.

### Prompt 02B statistical reconciliation and calculation integrity

- `excel/statistical_reconciliation.py` — deterministic `Decimal` engine for
  component-to-total, subtotal-to-grand-total, group-to-subgroup, monthly-to-period and
  cross-period checks. `AggregationEvidence` rejects grand-total, subtotal, percentage
  and difference roles, overlapping category tags and mixed units; note/footer rows are
  excluded by the shared row classifier. A missing component stays `None` and yields
  `WARNING`, never zero. `compute_change` records absolute change, percentage change,
  direction and a zero/missing baseline without dividing by zero. `compute_ratio` and
  `compute_average` refuse a missing denominator; a ratio column with no detectable
  weight column yields `WARNING` and no simple mean, and a weighted average is used
  whenever a weight column exists. `Tolerance.for_workbook` combines rounding and
  relative tolerance, and every result records expected, calculated, difference,
  tolerance, `PASS`/`WARNING`/`FAIL`, explanation, sheet, block, measure and source
  addresses.
- `app/workflow.py` — reconciliation is built after semantics, quality and the period
  matrix. `AnalysisResult.statistical_reconciliation` is serialized into the processed
  JSON.
- The audit profile writes «تطبیق آماری و صحت محاسبات»; the clean «اعتبارسنجی داده»
  sheet shows a compact summary plus non-`PASS` reconciliation, comparison and average
  findings and report warnings.
- `ai/context_builder.py` includes reconciliation facts and warnings and adds every
  approved value to `allowed_numbers`; `ai/analyzer.py` treats any statistical `FAIL`
  (reconciliation, comparison or average) as a real mismatch. Qwen explains recorded
  results and may not recalculate them.
- `tests/test_statistical_reconciliation.py` (36 tests) covers the nine required cases
  with real openpyxl workbooks: correct/incorrect component totals, subtotal/grand total
  (including data after the last subtotal), nested and overlapping categories, zero
  baseline, missing denominators, weighted versus unweighted averages, rounding
  tolerances (absolute and relative), increase/decrease interpretation, mixed units from
  a «واحد» column, percentage totals that must not be reconciled as counts, ambiguous
  weight columns, monthly-to-period reconciliation, incomplete/empty months, missing
  declared totals, cross-period comparison, serialization, clean/audit output profiles,
  warnings and the AI allow-list.
- Known limits: automatic block reconciliation relies on declared total/subtotal rows
  and the shared row classifier. Prompt 03B detects a probable parent-category row and
  excludes it from the automatic component sum, downgrading a matching result to
  `WARNING` for review. Overlapping administrative classifications without explicit
  tags still cannot be proven safe from labels alone; use `reconcile_hierarchy` with
  `HierarchyNode` or `AggregationComponent.categories` for those structures.
  `compare_categories` is a deterministic API for aligned category maps; the engine does
  not infer category pairs from every layout. A ratio column without a detectable weight
  column, or with more than one possible weight column, yields `WARNING` and no average
  because the denominator is not certain. An unusable period matrix, or two periods with
  no common complete month, adds a report warning instead of a silent omission.

### Prompt 03A semantic source matching and period alignment

- `excel/period_alignment.py` — `NormalizedPeriod`, `parse_period`, `parse_periods` and
  `compare_period_sets`. It parses Jalali/Gregorian years, months, days, numeric dates,
  named months, consecutive multi-month periods (`مرداد و شهریور 1403`,
  `January and February 2024`), quarters, halves, seasons, ranges (including compact
  `1403/01/01-1403/03/31` and `1403-1404`) and dates embedded in headers
  (`تعداد پرونده 1403/04`). Persian/Arabic-Indic digits are normalized first. A
  month name paired with a year from the other calendar (`تیر 2024`, `July 1403`) is
  not a period. An exact bare year counts inside the converter band (1178–1633
  Jalali, 1700–2200 Gregorian); a bare year embedded in a title is limited to
  1300–1500 Jalali / 1900–2100 Gregorian. A long free-text cell, `ردیف 12` and
  `کد 1234` are not periods; a code number next to a real year is ignored, and
  multiple plausible years yield no period. A multi-month phrase without an ordinal
  (`سه ماهه 1403`) or non-consecutive month names (`مرداد و مهر 1403`) yields no
  period, never a bare year. Comparison returns
  an explained relation (`equivalent`, `contains`, `within`, `overlapping`,
  `incompatible`, `unknown`) with real overlap dates. No period is invented.
- `excel/semantic_matching.py` — controlled cross-source matching. `SourceField` keeps
  source file, sheet, block, column letter, original header, normalized label, canonical
  tokens, role, unit (dimension/canonical/scale), periods, title, row labels, samples,
  shared identifier columns and identifier values, and evidence. Label evidence
  separates content words from measure words and uses a small cross-language
  administrative vocabulary plus configured synonyms. Aggregation words are
  identity-bearing: `مبلغ` is not matched to `مبلغ کل` or `میانگین مبلغ`. Units are
  compared by dimension and scale; periods by date range. A pair is `matched` when
  label/role/unit identity agree; `comparable` is true only when units are equal (or
  both absent) and periods are equivalent. Each field and decision carries an explicit
  period status (`detected`, `not_detected`, `conflicting`, `partial`). The same
  indicator in different periods stays mapped with `comparable=False`; a missing period
  is `probable`, never `matched`; a category/identifier pair with at least 80% sampled
  value overlap is `probable` with `comparable=False`; two close candidates are
  `ambiguous` with every candidate kept; similar names for different indicators are
  `rejected` with the reason. Row-label overlap, shared identifier values and
  table-title similarity are supporting evidence, so reordered tables with an extra
  descriptive column can still align. It never aggregates.
- `semantic_classification.py` — `SemanticField` carries the column period and samples;
  `SemanticBlock` carries row labels from the primary identifier/category column
  (descriptive columns such as `شرح` are skipped).
  `semantic_vocabulary.identifier_evidence` does not treat a weak identifier word as an
  identifier when a measure word is present, so `تعداد پرونده` is a count measure while
  `شماره پرونده` remains an identifier.
- `app/workflow.py` / `core/models.py` — `AnalysisResult.semantic_matching` is built after
  semantics, quality and structure intelligence (so sheet-level period evidence is
  available) and serialized into the processed JSON.
- `app/folder_workflow.py` — `FolderResult.matching` is built with
  `match_across_sources` over all analyzed files; the folder report writes
  «تطبیق شاخص‌ها بین منابع» and a summary line.
- `report_writer.py` / `generic_report.py` — the audit profile writes
  «تطبیق معنایی منابع» with Persian period/unit labels and period status; the clean
  profile never writes it.
- `tests/test_semantic_matching.py` (24 tests) covers the seven required cases with real
  openpyxl workbooks, category-value overlap (probable, not definitive), shared
  identifier values, aggregation-label rejection, a configured synonym mapping equivalent categories,
  reordered tables with an extra descriptive column, conflicting periods, month titles under a year-only sheet name
  (including two month blocks in one sheet), multi-month named periods, multi-period
  sets that require full coverage, the period parser, serialization, audit-only output
  and cross-file folder matching.
  `tests/test_output_quality.py` guards the audit-only sheet.

Known limits: the matching vocabulary is deliberately small; an unknown domain synonym
is reported as `ambiguous`/`rejected` rather than guessed. A Jalali month and a Gregorian
month with the same name are `overlapping`, not `equivalent`, because their date ranges
differ; only identical ranges are comparable. Matching is pairwise and has no field cap
yet, so very large folders can be slow. `comparable=True` only permits a later comparison;
it does not aggregate, and Prompt 02B reconciliation rules still apply.

### Prompt 03B duplicate detection, derived sheets and safe aggregation

- `excel/duplicate_control.py` — deterministic `Decimal`/hash engine that records
  repeated content, copied summaries, formula-derived sheets, parent/child categories,
  subtotal/grand-total rows and overlapping administrative groups before any cross-source
  total. It never deletes, repairs or aggregates a value.
- `BlockProfile` — per-block fingerprints (`table_hash`, `content_hash`, `summary_hash`),
  trimmed row signatures, key/category values, record keys, summary rows, formula and
  cross-sheet-reference counts and the block's primary period. Positional `ردیف`/`row`
  columns are not record identifiers. A summary row enters the summary fingerprint only
  when at least one measure cell has a value, so an empty formula total is not mistaken
  for a copied summary.
- `SheetRole` — `primary`, `summary`, `derived`, `duplicate`, `unknown`, each with
  confidence and evidence. Formula evidence comes from whole-sheet formula scans
  (`SheetIntelligence.formula_cells` / `cross_sheet_formula_cells`), so a small summary
  sheet that never becomes a table is still classified. A sheet-name/title summary word
  is a probable `summary` (0.55) only when no formula/duplicate evidence exists.
- `DuplicateGroup` — exact content groups and summary-fingerprint groups are split by
  reporting period, so two months with equal totals are not called duplicates. Near
  duplicates require ≥75% header-token overlap and ≥80% row overlap. `safe_to_aggregate`
  is always `False`.
- `CategoryRelation` — `parent_of` (probable, `confirmed=False`), `grand_total_of`
  (confirmed when the declared total equals the collapsed child rows) and `overlap`
  (shared identifier/category values, only for period-compatible blocks). Nested parents
  are collapsed before a grand total so a parent is never added to its children.
- `AggregationDecision` — one decision per field pair with six explicit checks:
  indicator equivalence, period compatibility, unit compatibility, category
  relationship, source independence and non-overlapping coverage. `ALLOWED` requires all
  six `PASS`; any `BLOCK` makes it `BLOCKED`; the rest is `REVIEW`. `comparable=False`
  keeps coverage at `REVIEW`, and a pair inside one block is never independent.
- `DuplicateControlReport` — sheets, blocks, groups, record duplicates, relations,
  decisions, exclusions and warnings; `cross_source_status(metric, sources)` only
  considers decisions whose two members come from different files. Serialized as
  `AnalysisResult.duplicate_control` into the processed JSON.
- `app/folder_workflow.py` — `FolderResult.duplicate_control` is built after semantic
  matching. The folder report writes «کنترل تکرار و تجمیع بین فایل‌ها» and the
  «مقایسه بین فایل‌ها» sheet suppresses «جمع فایل‌ها»/share with a status when the
  contributors' cross-source status is not `ALLOWED`; a single contributing file is
  always safe because nothing is added across files. «پاسخ درخواست» omits the share for
  an unsafe cross-file sum but keeps the most/least comparison.
- `report_writer.py` / `generic_report.py` — audit-only «کنترل تکرار و تجمیع» with sheet
  roles, duplicate groups, record duplicates, relations, decisions and every exclusion;
  the clean profile never writes it. The clean «اعتبارسنجی داده» shows a compact role /
  decision summary, the duplicate-control warnings and up to 40 blocked/review decisions.
- `structure_intelligence.py` — `formula_cells` and `cross_sheet_formula_cells` on every
  `SheetIntelligence`, computed from the whole sheet even when no table is detected.
- `statistical_reconciliation.py` — a probable/confirmed parent-category row recorded by
  duplicate control is excluded from the automatic component sum, so a parent is never
  added to its children. A matching result with a probable relation is `WARNING`, not
  `PASS`, and its explanation names the excluded parent rows.
- `tests/test_duplicate_control.py` (19 tests) uses real openpyxl workbooks and covers
  exact duplicate tables in different worksheets, copied summaries across workbooks,
  formula-based summary sheets, parent/child categories, subtotal and grand-total
  duplication, overlapping administrative classifications, independent sources with the
  same metric, similar-looking but independent datasets, a derived sheet without summary
  labels, copied total rows with different detail, record-level duplicates (kept, not
  removed), identical values in different periods, a mixed sheet with one duplicate and
  one unique block (stays primary), a cross-sheet total formula in a data sheet (stays
  primary), an unknown sheet, parent rows excluded from automatic reconciliation,
  selected-file decision scope, serialization and the audit/clean output profiles.
  `tests/test_output_quality.py` guards the audit-only sheet.
- Known limits: duplicate/overlap detection is fingerprint- and period-based; a real
  duplicate whose values were edited slightly is `REVIEW`, not proof. Without cached
  formula values (a file never opened by Excel) a total row has no fingerprint, so it is
  not grouped. A formula-derived sheet is recognised when cross-sheet formulas cover at
  least half of its data rows; a data sheet with only a total formula stays primary.
  Formula references are matched by sheet name; external-workbook links are not followed. Row-number columns are excluded from identifiers, so a table with no real
  key gets `REVIEW` coverage rather than a guessed overlap. The folder comparison refuses
  a cross-file total only when its decision is not `ALLOWED`; it does not rewrite any
  per-file figure.

### Prompt 04A output-format routing and DOCX template architecture

- `reporting/formats.py` — `OutputFormat` (`XLSX`, `DOCX`, `PDF`), `OutputIntent`,
  `detect_requested_formats`, `resolve_output_intent`, `ensure_extension_matches` and
  `ensure_xlsx_delivery`. Format is resolved once from explicit `--format`, the output
  suffix, the Persian/English request text and the configured default. Contradictory
  signals raise `ReportFormatError`; a bare «فایل اکسل» describes the input, so only
  «گزارش/خروجی اکسل» counts as an output request. PDF is recognised but generation is
  explicitly unsupported.
- `reporting/specification.py` — `ReportSpecification` (format, path, profile, optional
  template, `preserve_template_figures`), `ReportContent`/`ReportValue`/`ReportSection`,
  and `ReportGenerationResult`. An explicit DOCX template must be readable, and the
  output path may not equal the template.
  `ReportContent.from_analysis` builds values only from the validated `AnalysisResult`
  (calculations, descriptive statistics, request answers, warnings, anomalies) and keeps
  each value's source and address. It never reads a template.
- `reporting/template.py` — `inspect_docx_template` records page size, orientation,
  margins, header/footer distances, gutter, section/paragraph bidi, RTL runs, fonts,
  paragraph styles, heading hierarchy, tables (style, header row, `bidiVisual`), headers
  and footers per section/variant, numbering definitions and every `{{...}}` placeholder
  with its location. `ReportTemplate.is_data_source` is always `False`; static numbers
  found in the template are reported as formatting artifacts, never as report data.
- `reporting/docx_writer.py` — `DocxTemplateRenderer` copies the template and replaces
  placeholders in body paragraphs, table cells and header/footer paragraphs. It preserves
  sections, margins, styles, heading levels, table styles, numbering and RTL settings;
  a placeholder split across runs is merged into the first run so that run's formatting
  is kept. Unknown placeholders stay untouched and are reported. Output is saved through
  an atomic temp file and checked as a valid DOCX package.
- `reporting/generator.py` — `ReportGenerator.plan` selects exactly one writer
  (`ExcelReportWriter` or `DocxReportWriter`) and `generate` routes to it.
  `RunResult.report` carries the `ReportGenerationResult`. `ReportTemplate.inspect(...)`
  is a convenience alias for `inspect_docx_template`.
- `app/workflow.py` / `coordinator.py` / `ui/cli.py` — `--format`, optional `--template`,
  `--keep-template-figures` and `--inspect-template`; the workflow resolves the intent
  before analysis. `settings.report_format`
  and `settings.docx_template` provide defaults; the configured template applies only to
  Word output, so it cannot break an Excel run, while an explicit `--template` with a
  non-Word format is rejected. `app/folder_workflow.py` and
  `app/document_set_workflow.py` are Excel-only and reject DOCX/PDF requests with an
  explicit error; the CLI also rejects `--folder --template`.
- `excel/report_writer.py`, `excel/mixed_report_writer.py` and
  `FolderReportWriter.build_folder` validate `.xlsx` at the writer boundary, so a
  mismatched suffix cannot reach a workbook writer.
- `tests/test_report_output_formats.py` (24 tests) uses real openpyxl workbooks and real
  python-docx templates: format tokens/suffixes, explicit/suffix/request/default routing,
  conflicts, extension validation, PDF rejection, template inspection (layout, margins,
  styles, headings, tables, headers/footers, numbering, RTL), placeholder detection across
  body/table/header/footer, style/layout preservation after rendering, unknown
  placeholders, missing/corrupt/unsupported templates, template/data separation, a
  configured Word template that must not break Excel output, a folder run that rejects
  `--template`, zero-valued request answers, template preservation when an output name
  would collide with the old temp name, and CLI DOCX generation. Input-file extensions
  (`report.docx`, «فایل docx») are not mistaken for output requests. T9 now passes
  normally; its strict xfail marker was removed.
- Known limits of this stage: it defines the contract and a placeholder renderer; Prompt
  04B adds the native layout writer. A template is optional for Word output. A placeholder
  that crosses a run containing a tab, line break or field is left untouched and warned.
  Placeholders inside hyperlinks, text boxes, footnotes or comments are not rewritten;
  body paragraphs, table cells and headers/footers are covered. Folder and multi-source
  reports remain XLSX-only. PDF is recognised but not generated.

### Prompt 04B DOCX report writer and Persian RTL rendering

- `reporting/docx_rtl.py` — real OOXML RTL primitives: section `w:bidi`/`w:rtlGutter`,
  paragraph `w:bidi`, run `w:rtl`/`w:bCs`, complex-script fonts (`w:rFonts/@w:cs`) and
  `w:szCs`, RTL tables (`w:bidiVisual`), repeated header rows (`w:tblHeader`), header
  shading, built-in `PAGE`/`NUMPAGES` fields and header/footer iteration. Alignment alone
  is never treated as RTL.
- `reporting/docx_report_writer.py` — `DocxReportWriter` with two modes. Standalone builds
  a complete A4 report: title page, styled Persian headings, executive summary, RTL
  tables with captions, source/statistical notes, page breaks, header/footer with real
  page numbers, warnings, conclusions and recommendations. Template mode preserves the
  template's sections, margins, styles, headings, tables, numbering and RTL settings,
  replaces placeholders, strips static historical figures unless
  `strip_static_figures=False`, inserts the body at `{{content}}`/`{{body}}`/`[[CONTENT]]`
  or appends it, adds generated content under a heading the template already contains
  instead of skipping the section, and fills a table whose header row matches a template
  table instead of duplicating it. Every generated file is reopened and validated before
  it is returned; an invalid file is never delivered.
- `reporting/docx_validation.py` — `validate_docx_output`/`ensure_valid_docx`: confirms
  the DOCX ZIP members, parses every XML part, reopens with python-docx, checks required
  headings, the required table header rows and count, RTL sections/runs/tables, header/footer, a
  real PAGE field, unresolved placeholders and that every numeric claim outside Word
  fields is in `ReportContent.approved_numbers()`. Word field numbers are excluded, benign
  template numbering is optional, and a preserved template figure can be allowed
  explicitly.
- `reporting/specification.py` — `ReportContent.from_analysis` now also emits metric,
  descriptive-statistics, request-answer, quality and reconciliation tables plus identity,
  issue and answer values, all with source addresses. `placeholder_values()` and
  `approved_numbers()` are the only bridge a template or narrative may use. AI narrative
  is admitted only when every number it quotes is approved; a dropped narrative or finding
  is reported as a warning.
- `reporting/formats.py` / `generator.py` — `OutputFormat.DOCX.writer_name` is
  `DocxReportWriter`; `requires_template` is `False`. `ReportSpecification` accepts an
  optional template and `preserve_template_figures`; `ReportGenerator` passes
  `strip_static_figures=not preserve_template_figures`.
- `app/workflow.py` / `coordinator.py` / `ui/cli.py` — `--keep-template-figures` keeps
  template figures only when explicitly requested; a Word request without a template now
  builds a standalone report instead of failing.
- `tests/test_docx_report_writer.py` (25 tests) uses real openpyxl workbooks and real
  python-docx templates: valid DOCX packages, Persian paragraph RTL (bidi/rtl/cs/szCs and
  `w:lang/@w:bidi`), RTL tables with repeated shaded headers, template margins/styles/
  headings/tables/header/footer preservation, placeholder replacement, historical-figure
  removal and explicit preservation (including formatted runs), no-anchor append,
  generated content under an existing heading, reuse of a matching template table,
  numeric grounding (including tampered output and ungrounded Qwen text), manual table/
  header validation, missing
  templates, invalid output paths (wrong suffix, PDF, output=template, directory, nested
  creation), reopen/validate, generation-result serialization and CLI end-to-end Word runs
  with and without a template; an anchor with surrounding template text keeps that text.
- Known limits: the writer targets Word's built-in styles and a small explicit typography
  set; it does not embed custom fonts (the Windows target must have B Nazanin or Word
  substitutes it). Template placeholders inside hyperlinks, text boxes, footnotes and
  comments remain outside the replacement pass (Prompt 04A limit). An existing template
  heading is not written twice: generated content is added under it, while a matching
  template table is filled by replacing its data rows. The match is exact on normalized
  header cells, so a template table with different headers receives a new table instead;
  a table whose header row had merged cells may not be reused. Prompt 05B adds folder
  and multi-source DOCX delivery through `reporting/multi_source.py` and the same
  writer. PDF is recognised but not generated. The Windows rendering itself cannot be
  verified on Linux; tests assert the OOXML properties Word reads.

### Prompt 05A quality gate and data provenance

- `quality/models.py` — one `PASS` / `WARNING` / `FAIL` model for all thirteen stages
  introduced by 05A: source availability, file readability, extraction completeness,
  block detection, period identification, semantic classification, data quality,
  statistical validity, duplicate/overlap detection, cross-source reconciliation,
  provenance completeness, output-format correctness and final document integrity.
  Phase 06 adds source integrity, AI participation, request fulfillment and report completeness for seventeen stages. `GateFinding`,
  `GateStageResult` and `QualityGateReport` carry status, checks, evidence, blocking
  failures and the provenance ledger. A warning never sets
  `QualityGateReport.is_complete_success`; a blocking `FAIL` sets `blocked=True` and
  `can_claim_valid_report=False`.
- `quality/provenance.py` — `ProvenanceLedger` / `ProvenanceRecord` /
  `ProvenanceSource` built from values Python already calculated. A record keeps the
  source filename, sheet, block, cell or range, original and normalized labels, original
  and normalized values, period, unit, operation, formula/transformation, source cells
  with their raw values and formulas, related records and validation status. Declared
  totals are source records; calculations, generic statistics, period totals, request
  answers, reconciliations, comparisons and averages are derived records. A derived
  record must point to at least one source cell/range; a missing required field or a
  derived value without a source is a blocking provenance failure. Loan defaults are not
  treated as figures of a non-loan workbook.
- `quality/gate.py` — `QualityGate.evaluate` reuses the existing `DataQualityAnalyzer`,
  `StatisticalReconciliation`, `DuplicateControlAnalyzer`, extraction model, semantics,
  period evidence and `ProvenanceLedger`; it does not create a second validator.
  `QualityGate.evaluate_folder` applies the same stages to multi-file reports,
  merges per-file ledgers and refuses unsafe cross-file totals. Stages 1–11 and request
  fulfillment are evaluated before the writer reads the analysis; AI participation is
  evaluated once the model ran; output format and document integrity only after
  generation.
- `core/models.py` — `AnalysisResult.provenance`, `AnalysisResult.quality_gate`,
  `RunResult.quality_gate`; all serialize into the processed JSON. `FolderResult` carries
  the folder gate. `RunResult.status` is `failed` for a blocking gate failure, `completed`
  only for a clean `PASS` with unchanged input, and `completed_with_warnings` for a
  warning or non-blocking failure. Do not present a warning as complete success.
- `app/workflow.py`, `app/folder_workflow.py`, `app/coordinator.py` — attach the gate,
  record blocking failures in `errors`, and print the gate status, stage counts and the
  valid-report/complete-success claim in the console summary. The desktop result page,
  folder result page, banner and composer hint render a blocked/failed run as
  «ناموفق — گزارش معتبر نیست», never as an ordinary warning or completed report.
- `excel/report_writer.py`, `reporting/specification.py` — the audit profile writes
  «دروازه کیفیت» and «ردیابی منبع (شواهد)»; the clean profile never writes them and
  shows only a compact gate summary in «اعتبارسنجی داده». `ReportContent` carries the
  gate and provenance summary for the Word writer. A template never becomes a data
  source.
- `tests/test_quality_gate.py` (9 tests) covers complete provenance, missing cell
  references, derived values with source references, failed extraction, statistical
  validation failure, warning propagation, blocking critical failures, status
  consistency and merged folder/cross-source evidence. `tests/test_workflow_generic.py`
  and `tests/test_output_quality.py` now expect `completed_with_warnings` where a
  no-table/vague file or an unsafe cross-file total is not complete success.
- Known limits: a reconciliation that produced no numeric value is reported by the
  reconciliation engine, not the provenance ledger; a formula-only total with no cached
  value is `WARNING` (unverifiable), not a mismatch. A report with no data table is a
  warning/non-blocking failure, not a valid data analysis. Prompt 05B extends the folder
  gate to DOCX output and attaches stages 12–13 to the generated Word file.

### Prompt 05B end-to-end acceptance and false-success prevention

- `excel/indicator_periods.py` — indicators in rows with one measure column per period
  (`شاخص | 1404 | 1405`) are compared per indicator. Values stay `Decimal`; absolute
  change and percent change are computed only when both periods exist and the baseline is
  non-zero; a missing side yields `WARNING`, never zero. Declared total rows are kept as
  `role="total"` comparisons and are never added to components. Comparisons are grouped
  per source file; observations from two files are never pooled into one previous/current
  pair. A month sheet whose columns repeat one metric base (`تعداد کل | 1403 | 1404`)
  stays a monthly series only when its row labels really are months; a region/indicator
  table with repeated «تعداد» over years still yields row indicators.
- `excel/accident_semantics.py` — separates `accident_count`, `fatal_accident_count`,
  `fatality_count`, `injury_accident_count`, `injury_count` and `damage`; verifies
  declared totals only against independent components; reports missing casualty
  statistics by name instead of equating fatal accidents with fatalities. A bare severity
  label (`فوتی`, `جرحی`) is flagged as ambiguous rather than silently treated as a person
  count.
- `reporting/multi_source.py` — validated Persian report content for folder and
  multi-source runs: source status, cross-period indicator comparisons with cell
  addresses, semantic matching, duplicate/aggregation decisions, exclusions, statistical
  reconciliation, accident/fatality breakdown, quality gate, provenance, warnings,
  conclusions, recommendations and source/statistical notes. Only validated values enter;
  the Word template is never a data source.
- `app/folder_workflow.py` — folder runs resolve `xlsx`/`docx` once, reject a Word
  template with a non-Word format, and route DOCX to `DocxReportWriter` after the
  analysis, gate and content are ready. PDF is still rejected. The folder gate now
  evaluates the generated Word file (stages 12–13) and records indicator provenance.
- `quality/provenance.py` — `add_indicator_provenance` links each cross-period comparison
  to its two source cells; a missing side keeps the present cell and is `WARNING`; both
  missing produces no record. Comparison provenance records the present value, so it is
  never an empty required field.
- `quality/acceptance.py` — `AcceptanceRunner` performs the declared-input run, builds
  the DOCX, reopens/validates it, checks grounded numbers, provenance and the quality
  gate, verifies optional historical checkpoints against independently extracted values,
  and writes a fifteen-section JSON/Markdown audit with semantic roles, per-source
  comparisons, cross-source row-indicator matches, duplicate decisions, accident findings
  and provenance samples. A checkpoint needs an exact normalized label (or explicit
  alias); a near label or a label repeated across files is `UNVERIFIED`. Final status is
  `accepted`, `partial`, `failed` or `unverified`; a skipped input, unreadable file,
  ignored block, unidentified period, critical `FAIL`, wrong format, invalid DOCX or
  unverified numeric claim can never be reported as accepted. Acceptance requires DOCX;
  an XLSX/PDF output is `failed`.
- `ui/cli.py` — `--acceptance`, repeatable `--acceptance-input`, `--checkpoints` and
  `--acceptance-dir`; exit codes 0 accepted, 3 partial, 4 failed, 5 unverified.
  `--folder` now accepts `--format docx` and an optional template.
- `excel/statistical_reconciliation.py` — two component labels that both contain an
  overlap word (`سایر`, `متفرقه`, `other`) are not a justified sum; the evidence records
  the overlap and the result is not `PASS`.
- `excel/structure_intelligence.py` / `excel/period_integration.py` — a row-oriented
  period table is kept out of the monthly metric grid so no metric named `1404/1405` is
  invented and no false incomplete-month warning is raised.
- `excel/sheet_analyzer.py` — a label plus at least two plausible reporting-period
  columns is a valid header, including periods embedded in a measure header
  (`شاخص | تعداد 1404 | تعداد 1405`); a totals row (`جمع | 1404 | 1500`) is not promoted
  to a header.
- `tests/test_end_to_end_acceptance.py` (24 tests) uses real openpyxl workbooks and real
  DOCX packages: period header detection, totals-row rejection, per-indicator comparison,
  zero baseline, accident/casualty separation, ambiguous severity labels, missing
  casualty statistics, overlapping `سایر` labels, valid multi-source DOCX, template-mode
  folder DOCX, PDF rejection, two-Excel-plus-Word acceptance with per-source comparisons,
  non-DOCX rejection, CLI exit code, unverified missing input, missing Word reference,
  checkpoint mismatch/near-label without forcing the report, conflicting-period failure
  and audit files for a partial run.
- Known limits and honest status: the two named workbooks and the old Word document are
  not in this repository. The sandbox run uses synthetic workbooks only to exercise the
  pipeline and the checkpoint mechanism; it is **not** independent verification of the
  owner's files. The owner must run the exact acceptance command on the Windows target.
  See `docs/PROMPT_05B_ACCEPTANCE.md` for the command, the 15-section audit and the list
  of unverified stages.

### Phase 02 AI/Ollama reliability (branch `fix/phase-02-ai-ollama-reliability`)

- `ai/policies.py` resolves one `OperationPolicy` per operation: thinking mode, timeout,
  `num_predict`, stream, keep-alive and context/prompt character ceilings. `auto` thinking
  is `false` for quick/single-file, `true` for multi-source/specialist/report; an explicit
  `think=` argument wins. `ollama_think=true|false` forces a value.
- `ai/budget.py` splits `num_ctx` into reserved output and input tokens, then into
  conservative character budgets (1.5 chars/token × 0.90). Never raise `num_ctx` without
  a RAM/VRAM check.
- `ai/ollama_client.py` sends `think`, `keep_alive`, `stream`, `num_ctx` and `num_predict`
  explicitly, supports `/api/chat` and `/api/generate`, NDJSON streaming and
  non-streaming, and classifies errors as `connection`, `timeout`, `http_400`, `http_4xx`,
  `http_404`, `http_500`, `invalid_json`, `cancelled`. Only connection/5xx are retried;
  400/timeout/cancelled are not.
- `ai/service.py` is the only model entry point. It owns empty-answer handling: empty
  `content` is never success; a thinking-only reply gets one retry with thinking disabled;
  a second empty reply raises `AIResponseError(kind="empty", status="AI_ANALYSIS_FAILED")`.
  It never substitutes another model.
- `ai/telemetry.py` records request/conversation ID, model, operation, thinking mode,
  tokens, all durations, retries, error, final response usage, start/finish timestamps.
  Missing measurements are `Unavailable`, never zero.
- Statuses are `AI_ANALYSIS_COMPLETED`, `AI_ANALYSIS_PARTIAL`, `AI_ANALYSIS_FAILED` and
  `OFFLINE_RULE_BASED_ANALYSIS`. The UI badge and Excel AI sheet must show the status, not
  just `model`/`offline`.
- `AIAnalyzer` fits the prompt under the token budget, records `trim_reasons`, shrinks once
  on HTTP 400 (`http_400_context_shrink`) and rebuilds with a compact system prompt as a
  last resort.
- Document-set workflow, desktop chat and image prompt use `AIChatService`; do not call
  `OllamaClient.chat()` directly from a new path.
- `offline_summary()` has loan, generic-dataset and neutral paths. Only real non-zero loan
  figures select the loan path; a workbook without a valid dataset profile gets neutral
  wording (AI-04).
- `tests/test_ollama_reliability.py` (25 tests) and the opt-in
  `tests/test_real_ollama_phase02.py` cover the contract. Real Qwen evidence is still
  owner-side on Windows; the sandbox has no Ollama model.
- See `docs/PHASE_02_AI_OLLAMA_RELIABILITY.md` for the full comparison, remaining limits,
  rollback and the owner acceptance command.

### Phase 03 document ingestion and structured extraction

- `excel/row_roles.py` is the stable public row-role contract: `HEADER`, `DATA`,
  `SUBTOTAL`, `TOTAL`, `NOTE`, `PERCENTAGE`, `IDENTIFIER`, `EMPTY`, `UNKNOWN`.
  `STRUCTURAL_ROLES` (header/subtotal/total/note/percentage/empty) never enter a sum,
  mean or group aggregate. A row whose numeric cells all belong to identifier columns is
  `IDENTIFIER`, never a measure.
- `SheetMeta` also records `print_area`, `print_titles`, `row_page_breaks` and
  `column_page_breaks`; `max_normalized_rows` (20 000) bounds the standardized-row view
  without dropping structural rows from traceability.
- `excel/units.py` reads units and scale words from the header only (`تومان`, `ریال`,
  `نفر`, `مورد`, `دستگاه`, `درصد`, `هزار/میلیون/میلیارد/همت`, English aliases). A
  percentage column keeps its mean but reports no arithmetic sum.
- `sheet_analyzer.find_header` is adaptive: it probes `header_scan_rows`, then doubles
  the window until the region ends. Never reintroduce a fixed 20/25-row cap.
  `detect_header_band` expands upward into a merged parent row, and
  `TableDetector._drop_merge_overlaps` keeps one table per merged header band.
- `ExtractionModelBuilder` stores `standard_row_roles` and `standard_summary_rows` on
  every block, plus column unit/percentage fields.
- `ingestion/records.py` is the intermediate record standard. `ExtractionRecord` keeps
  source file/hash, sheet/page/slide, table/row/column IDs, cell range, raw value,
  normalized value, data type, row role, unit, extraction method, confidence and
  validation status. Raw is never replaced by normalized. `ExtractionReport` adds
  coverage, duplicate rows, issues and JSON/Markdown writers. A no-table document is a
  warning when text/charts exist and a failure when nothing was extracted.
- `ingestion/reader.py` extracts Word body order, headings, tables, horizontal and
  vertical merged cells (deduplicated by stable XML path, not object id),
  headers/footers, footnotes and dates; PDF page classification (`text`, `mixed`,
  `scanned`, `image`, `empty`), OCR fallback only when no text layer, page numbers,
  image quality, OCR confidence, unreadable pages and text tables; PowerPoint text,
  tables, charts, notes, slide order, the embedded chart-workbook relationship and each
  series' data references.
- Mixed-document reports add `گزارش استخراج` and `خطاها و داده ناقص`. Single-workbook
  runs attach `AnalysisResult.extraction_report` and write
  `<stem>_<hash>_extraction_report.json/.md` to `data/processed/`.
- `tests/test_phase03_extraction.py` (39 tests) covers adaptive headers, merged headers,
  row roles, hidden sheets/rows/columns, repeated headers, blank cells, a synthetic
  25-column five-month accident workbook with two zones, passage names, explicit
  accident/casualty indicators and zone subtotals, an accident workbook with two stacked
  sections, Word/PDF/PPTX extraction (including vertical merges, mixed PDF pages and PDF
  tables), broken documents, incomplete CSV, units/percentages, cached formulas, print
  areas/page breaks, Arabic digits, temporal-key protection, secondary-column subtotals,
  text-in-measure warnings, identifier-only rows, direct image OCR evidence, duplicate
  rows and report files.
- Real accident/workbook acceptance is owner-side. See
  `docs/PHASE_03_DOCUMENT_INGESTION.md` for the exact scope, limits and commands.

### Phase 04 multi-source intelligence and domain reasoning

- `excel/domain_profiles.py` — evidence-scored domain detection over filename,
  sheet names, titles, headers, block titles, row labels and document text.
  `DOMAIN_ACCIDENT`, `DOMAIN_VIOLATION`, `DOMAIN_FINANCE`, optional
  `DOMAIN_LOAN`, HR, performance, administrative and statistical profiles.
  Loan wording is allowed only with its own evidence and no stronger
  accident/violation evidence (AI-04).
- `excel/indicator_periods.py` — row indicators compared across annual,
  quarterly, half-year, seasonal, monthly and daily columns. Missing values stay
  `None`; a zero baseline yields `percent=None`.
- `excel/multi_source_engine.py` — `SourceProfile`, `SourceRole`
  (primary/secondary/pattern/supporting/unknown), `FieldMatch`,
  `CrossSourceComparison` (`kind="period_change"` or `"shared_indicator"`),
  `SourceConflict` (with cell addresses), `CoverageGap`,
  `GeographicDifference`, `DuplicateEvidence` (exact groups and record-level
  duplicates as separate kinds) and `MultiSourceReport`. It reads existing
  analyzers only and never recalculates. `analyze_multi_source` accepts analyzed
  workbooks plus `documents` read by `ingestion.reader`; document domain
  evidence comes from the title, text and table headers. Word is always
  `pattern_only`, even with historical numeric tables; other non-Excel
  documents are `supporting_document`; neither is a current-data source.
- `quality/evidence.py` — `EvidenceSource`, `EvidenceClaim`, `EvidencePackage`
  and `EvidenceBuilder`. Claims are `observed_fact`, `calculated_fact`,
  `supported_interpretation`, `hypothesis`, `recommendation` and `unknown`,
  each with source IDs/locations, raw and calculated values, method, Qwen
  request ID, Python validation, confidence and limitations. A model number
  outside the approved set becomes `unknown`/`FAIL`; it is never accepted.
- `reasoning/pipeline.py` — build facts, supported interpretations, hypotheses
  (including a non-causal relationship hypothesis), unknowns, at least ten
  recommendations (problem, evidence, analysis, action, responsible unit,
  success metric), limitations, causal-request refusal and Qwen role accounting
  (`requested`, `performed`, `used`, `request_id`). A model narrative already
  admitted by the workflow is not added twice; all fourteen Qwen roles are
  reported when the model response was used, and `used_in_output` reflects a
  successful non-empty call instead of being forced true.
- `app/workflow.py` attaches indicator periods, accident semantics, domain,
  evidence and reasoning to every single-file result. `app/folder_workflow.py`
  builds `multi_source`, evidence and reasoning after all files; selected
  Word/PDF/PPTX sources are read through `DocumentReader` as supporting/pattern
  documents and counted as read, not failed.
- `ai/context_builder.py` passes indicator, accident, multi-source, evidence and
  reasoning facts and add their values to `allowed_numbers`. The analyzer keeps
  `trim_reasons` across a second prompt fit, so a genuine HTTP 400 shrink stays
  visible.
- Excel audit profile writes «بسته شواهد» and «استدلال و پیشنهادها» with Qwen
  roles and per-call usage; folder XLSX writes «هوشمندی چندمنبعی» with source
  roles, comparisons, field matches, gaps, duplicates, geography and Qwen
  roles; folder DOCX content includes the same source roles, conflicts,
  shared-indicator comparisons, gaps, duplicates, fact/inference counts,
  recommendations and limitations.
- `tests/test_phase04_multi_source.py` (19 tests) uses real openpyxl workbooks
  and real DOCX packages. It covers evidence IDs/source resolution, annual
  comparison, zero baseline, causal refusal, unapproved model numbers, Word
  pattern separation, different units, duplicate groups and record duplicates,
  grand-total relations, shared-indicator comparison between sources with both
  cell addresses, different column names mapped through a synonym, missing
  period sides kept as `None`, document domain evidence, folder AI off/on,
  third-document folder/DOCX delivery and no duplicate model narrative. The
  sandbox has no Ollama model, so the `use_ai=True` case asserts the analyzer
  call contract with a real `AIOutcome`; the owner must verify real Qwen
  narrative on Windows.
- Known limits: the owner's real files are not in the repository; matching is
  pairwise; an unknown synonym is ambiguous rather than guessed; extracted
  document tables are supporting evidence and their values are not pooled into
  Excel totals; the relationship statement is a hypothesis, not a correlation
  test.

### Phase 05 professional reporting and document generation

- `reporting/specification.py` is the single content model for both deliverables.
  `ReportSource`, `ReportTable` (`TBL-*`/`E-TBL-*`), `ReportDataset`, `ReportChart`,
  `ReportEvidence` and `ReportOccasion` carry stable ids, source addresses and
  evidence links. `ReportContent.validate()` rejects duplicate ids, malformed charts,
  row/column mismatches and unsourced occasions; ungrounded AI narrative is removed
  earlier and kept in `unverified_narrative`. `approved_numbers()` and
  `placeholder_values()` remain the only bridge for templates and AI narrative.
- `reporting/charts.py` builds `ReportChart` objects only from values Python already
  calculated. A chart needs at least two real categories and a non-empty series; a
  blank or single-category chart is rejected, never drawn with demo numbers.
- `reporting/docx_charts.py` writes native DrawingML chart parts (`word/charts/chart101.xml`
  and later) with title, legend, axes, unit, `c:numCache`, `c:strCache`, source note and
  evidence id. `reporting/docx_validation.py` parses every chart part, requires
  `c:chart`/`c:numCache`/`c:cat`, and compares cached values with
  `ReportContent.charts`; a tampered chart invalidates the output.
- `DocxReportWriter` writes the Phase 05 section order: introduction, purpose and scope,
  sources, executive summary, statistical and comparative analysis, tables, charts,
  findings, recommendations, management conclusion, limitations and references. It
  keeps the existing template mode and adds `reporting/template_rewrite.py`:
  stale years, previous-period narrative and unsourced occasion sections are removed;
  names, positions, signatures and the `{{content}}` anchor are preserved, never
  invented.
- `reporting/fonts.py` resolves B Nazanin first and Tahoma second. The writer scans the
  known Windows/Linux font folders once per process and records the result; if neither
  family is present, the fallback name is recorded and Word substitutes it. Fonts are
  not embedded.
  `settings.docx_font` and `settings.docx_fallback_font` override the defaults. The
  analytical Excel writer uses the same resolved family instead of hard-coding a font.
- `reporting/xlsx_report.py` writes the `--profile analytical` workbook: management
  summary, source register, raw and normalized data, statistical indicators,
  multi-source comparison, period and trend analysis, native charts, validation and
  warnings, and an evidence register. Validation also carries the duplicate-control,
  quality and reconciliation tables. For a folder/multi-source run the same workbook
  merges every source's raw and normalized datasets, prefixes table titles and dataset
  ids by filename, and writes one source register plus the shared evidence register.
  Every sheet is RTL. The classic `clean` and `audit` XLSX profiles are unchanged.
- `app/folder_workflow.py` resolves XLSX vs DOCX once. A folder DOCX request builds
  `ReportContent` from the shared `reporting/multi_source.py` content (sources, charts,
  datasets, quality and evidence) and passes it through the same `DocxReportWriter` as
  a single-file Word report; a folder analytical XLSX request uses `XlsxReportWriter`
  on the same content. The source files are never modified.
- Word and Excel share `ReportContent`; `ReportTable.excel_sheet` maps a Word table to
  its Excel sheet and `ReportTable.evidence_id` links a conclusion to its evidence.
  `tests/test_phase05_reporting.py` (27 tests) covers real-only charts, native DOCX
  charts, tampered-chart rejection, font fallback, stale template removal, identity
  preservation, unsourced occasions, single-file and folder analytical sheets, folder
  Word sections, report-date selection, RTL, Excel charts, wrong suffix, no demo chart,
  duplicate-control evidence, table evidence ids in both renderers and Word/Excel parity.
- Known limits: Microsoft Word rendering and font availability are owner-side Windows
  checks; the sandbox asserts OOXML properties only. Template rewrite is cue-based, so
  a historical sentence without a stale year or known cue stays as template text and is
  reported for review. Charts require real data. Folder Word/analytical content is
  assembled from per-file validated `ReportContent`; it never pools raw figures into a
  new cross-file total. PDF is still unsupported.

### Phase 06 quality gates, delivery status and acceptance

- `quality/models.py` defines the fixed seventeen-stage `GateStage` order: source availability, source
  integrity, readability, extraction completeness, block detection, period
  identification, semantic classification, data quality, statistical validity,
  duplicate detection, cross-source reconciliation, provenance completeness, AI
  participation, request fulfillment, output format, document integrity and report
  completeness.
  `QualityGateReport` keeps the pre-production report inside the final report and
  exposes `missing_stages`; `OUTPUT_FORMAT` and `DOCUMENT_INTEGRITY` are only
  evaluated after a real writer produced a real file.
- `quality/status.py` is the delivery contract: `RunStatus` (`COMPLETED`,
  `COMPLETED_WITH_WARNINGS`, `PARTIALLY_COMPLETED`, `FAILED`, `BLOCKED`),
  `run_status_from_gate`, `exit_code_for_run_status`, `request_requires_ai`,
  `resolve_ai_status` and the Persian labels. CLI exit codes are 0/0/3/4/5 and
  `USAGE` stays 2. An unknown status is never success.
- A critical-stage failure blocks the pre-production gate. The single-file,
  folder and document-set workflows check it before the writer; a blocked run
  returns `BLOCKED`, writes no report and never calls the generator.
- `AI_PARTICIPATION` records `AI_COMPLETED`, `AI_PARTIAL`, `AI_FAILED`,
  `AI_OFFLINE_ONLY` or `AI_NOT_REQUESTED`. A requested model that failed, was
  partial or stayed offline is never presented as a successful intelligent
  analysis. A required-AI failure makes the run `PARTIALLY_COMPLETED`; it does
  not block the report but never returns exit code 0.
- `REQUEST_FULFILLMENT` reads the real intent and real `request_answers`,
  `indicator_periods` and `multi_source` comparisons. A requested comparison
  with no produced comparison is `FAIL`; ranking/trend gaps are `WARNING`.
- `app/workflow.py`, `app/folder_workflow.py`, `app/document_set_workflow.py`,
  `quality/acceptance.py` and `ui/cli.py` share the same gate and statuses.
  `--require-ai` is an explicit requirement; `--acceptance` returns 0/3/4/5.
- The desktop result, folder result, banner and composer hint show blocked and
  partially completed runs as invalid/partial, never as an ordinary warning.
- `tests/test_phase06_quality_gates.py` (19 tests) covers the status vocabulary,
  exit codes, blocked pre-gate stop (no output file), the final seventeen-stage
  report, source-hash integrity, AI status mapping, required-AI failure, request
  comparison fulfillment and non-fulfillment, document-set gating, explicit
  offline AI status in folder XLSX/DOCX reports and the CLI `--require-ai` switch.
- Verified in this sandbox: public gate `531 passed, 2 skipped, 37 deselected`;
  the 38 `requires_sample` tests are 35 errors, 1 failure and 2 skips because the
  private workbook is not shipped. Real Qwen and real owner files remain
  owner-side. See `docs/PHASE_06_QUALITY_GATES.md`.

### Phase 07 hardware, UX and stable release (branch `phase-07-hardware-ux-stable-release`)

- `ai/model_status.py` reads the real loaded model from `/api/ps` plus `/api/show`:
  model name, size, `size_vram`, processor placement (`gpu`/`partial`/`cpu`/`unknown`),
  context length, parameter size, quantization, `loaded_idle`/`inference`/`not_loaded`/`offline`.
  VRAM is never invented; a missing value is «در دسترس نیست». `model_loading_label`
  («بارگذاری‌شده/بارگذاری نشده/نامشخص») is separate from `inference_state_label`.
- `ai/ollama_client.py` adds `running_models()` (`/api/ps`), `version()` and bounded
  timeouts on discovery calls. `AIChatService` remains the only chat entry point.
- `monitoring/gpu_backend.py` reports GPU offload honestly: `verified` only when
  `size_vram > 0`; `not_observed` for a loaded CPU-only model; `unverified` otherwise.
  RX 580/Polaris is never declared GPU-supported without a real offload observation.
  No driver/runtime/tool is installed or replaced.
- `monitoring/status_report.py` and `run_engine.py --hardware-status [--json PATH]`
  produce the read-only hardware/Ollama/GPU report. Missing values are never zero.
- `enable_resource_monitoring` is now `True` by default; the clean profile still
  writes no technical monitoring sheet. `build_performance_report` can skip the
  expensive environment probe (`include_environment=False`) for normal runs.
- `ui/desktop/hardware.py` records LibreHardwareMonitor state (`available`,
  `sensor_count`, `last_sample_at`, `last_error`, retry window) and never fabricates
  a sensor. `LhmStatus.state_label` is «متصل/قطع/بررسی نشده». The panel shows the
  state and reason; the floating widget reuses the same monitor.
- `ui/desktop/chrome.py` adds an Ollama runtime chip and hardware tiles (active model,
  model VRAM, processor placement) with last-sample timestamps. `OllamaWorker` emits
  runtime status; `OllamaRuntimeWorker` refreshes it while the panel is open.
- `ai/progress.py` defines the visible phases (waiting, extracting, processing,
  calling Qwen, model thinking, receiving response, validating, reporting,
  completed/partial/failed). `AIAnalyzer.analyze(..., progress=...)` emits them
  through the existing `شروع مرحله/پایان مرحله` messages; thinking is a state,
  never chain-of-thought content. The results summary shows whether Qwen was
  called, whether a final response arrived, whether it was validated, what Python
  did and when it finished. An offline/rule-based answer is never labelled as a
  model answer; that label requires `mode == "model"`.
- `ui/desktop/preview.py` previews Word reports (headings, paragraphs, tables) and
  `ReportsScanWorker` lists `.xlsx/.xlsm/.docx`; the reports page is no longer
  Excel-only.
- `core/version.py` is the single application version (`0.7.0`, stage Phase 07)
  used by the sidebar and the release manifest.
- `scripts/build_release.py` records `application_version`, `release_stage`,
  dependency-manifest hashes, deployment/backup policy and package contents in
  `RELEASE_MANIFEST.json`.
- `Deploy_Update.bat` now stages/backs up/applies/rolls back `.github`, stages
  `config` defaults without overwriting existing values, and copies
  `RELEASE_MANIFEST.json`/`RELEASE_FILES.sha256` with the package. `tests/
  test_deploy_manifest.py` enforces it.
- `tests/test_phase07_hardware_ux.py` covers `/api/ps` + `/api/show` parsing,
  VRAM/placement/context, inference and offline states, GPU offload evidence,
  RX 580 unverified status, LHM last sample/outage, resource-monitoring defaults,
  performance environment skipping, AI progress phases and Word preview.
- Honest status: **NOT APPROVED — OWNER WINDOWS ACCEPTANCE REQUIRED**. Real RX 580,
  LHM, Ollama/Qwen, GPU counters and the desktop window are owner-side checks.
  See `docs/PHASE_07_HARDWARE_UX_RELEASE.md`, `docs/USER_GUIDE_FA.md` and
  `docs/INSTALL_GUIDE_FA.md`.

### P1-02 month-per-row period integration

- `excel/month_rows.py` — `MonthRow`, `MonthRowSeries`, `PeriodKey` and
  `detect_month_rows`. It records month labels stored as table rows
  (`ماه | تعداد`) with the original label, the label and value cell addresses,
  the `Decimal` value and one canonical `PeriodKey` (year + Jalali month). Only an exact month
  name (optionally followed by `ماه` and a four-digit year) qualifies, so
  `پرونده‌های فروردین`, `جمع فروردین`, `ردیف 12` and `کلانتری ۱۲` stay ordinary
  labels. The year comes from a label year, an explicit `سال`/`year` column, the
  table title, the worksheet name or the file name; a missing or conflicting
  year is `status="ambiguous"` with an explicit warning and never a guess. A
  duplicate month label is named with both cell addresses and neither value is
  chosen or summed; a month without a numeric value and a month that is absent
  are both reported, never zero-filled. Numeric identifier and temporal-key
  columns are never read as measures.
- `structure_intelligence.py` — `SheetIntelligence.month_rows` (serialized) plus
  the series warnings on `SheetIntelligence.warnings`.
- `period_integration.py` — resolved month rows become ordinary monthly
  `PeriodTotal` cells (`origin="row"`, `granularity="month"`, month, year and
  cell address), so ranking, comparison, `period_months`, totals and the request
  answers work unchanged; the measure, label and year columns are excluded from
  the annual column totals so the same cells are never counted twice. An
  ambiguous series consumes nothing, so a workbook without a reliable year keeps
  its ordinary year bucket. `PeriodIntegration.month_row_sources` records
  «برگه «X» — سال Y، N ماه» and the `month_rows` check is written into the
  «کنترل صحت جمع ماهانه» section of the delivered comparison sheet.
- `statistical_reconciliation.py` — a series made only of row-origin cells is not
  reconciled against a period total, because the month row *is* the observation
  and a sum of those cells would only verify itself.
- `indicator_observations.py` — a block whose month labels were resolved as a
  month-row series is **not** published again as row indicators; its rows are
  listed in `excluded_rows` («برچسب ماه است و … در ماتریس دوره‌ها ثبت شده») and
  the `unconfirmed_layout` warning is not raised. The monthly matrix stays the
  single owner of those cells.
- Month-per-sheet workbooks are unchanged; `tests/test_p1_02_row_oriented_periods.py`
  (24 tests) covers the acceptance example (highest month `اردیبهشت` = 150,
  granularity `month`), every year evidence source, missing/conflicting years,
  duplicate labels, missing months, blank values, arbitrary labels, numeric
  identifier columns, row-level year conflicts, a month list with no `ماه`
  header, label/value addresses, no double modelling as row indicators,
  serialization, delivery and the month-per-sheet regression.

### P1-04 request intent and ranking delivery

- `ai/request_analyzer.py` separates the requested operation from the target
  metric, the requested period, the comparison period, the grouping dimension
  and the ranking dimension (`month`, `indicator`, `row`, `source`). Operation
  words (`بیشترین`, `کمترین`, `بالاترین`, `رتبه‌بندی`), years and month names
  are never metric names. `ranking_wants_least` records a lowest-first request;
  `ranking_dimension_label` gives the Persian label for the report sheets.
  `measure_hint` keeps one measure word (`تعداد`, `مجموع`, `مبلغ`, `میانگین` ...)
  as a hint about the *kind* of figure, never as a metric; two different measure
  words leave it empty instead of guessing.
- `excel/ranking_answers.py` — `RankingEntry`, `RankingResult`, `RankingReport`,
  `order_entries`, `rank_months`, `rank_indicators`, `rank_rows`, `rank_sources`
  and `build_rankings`. A ranking is answered from four existing evidence
  sources only: the monthly `PeriodIntegration` (complete months of the
  requested period), row-oriented indicator observations, the normalized rows of
  the primary table, and comparable cross-source values. Every entry keeps its
  file, worksheet, block and cell address and stays `Decimal`. Units, periods,
  scope and month completeness are checked before ranking; ties share a rank and
  keep their source order; a missing value is never zero. `metric_not_found`,
  `single_candidate`, `unit_conflict`, `period_conflict`, `scope_conflict`,
  `not_comparable`, `incomplete_period` and `no_data` are explicit failure
  statuses, never an empty success. A `جمع`/subtotal row and a percentage column
  are never ranked.
- `excel/data_qa.py` — one `ranking` answer per verified ranking (title, text,
  value, label+address source, detail) and one `ranking_unavailable` answer when
  nothing could be ranked. `RequestAnswer.ranking` keeps the full result, and
  `analysis.ranking` carries the same report to the gate and the writers.
- `quality/provenance.py` — `add_ranking_provenance` records every ranked value
  as a derived, important record pointing at its source cell, with rank, period,
  unit and the source file name (a folder ranking names the contributing file).
  It runs inside `build_provenance_ledger` and on the folder's merged ledger, so
  the provenance stage and the evidence package see the ranked figures.
- `reporting/delivery.py` — `DeliveredRanking`, `extract_delivered_rankings`,
  `delivered_rankings_from_content` and `covers_expected` read the ranking table
  back from the delivered XLSX/DOCX.
- `quality/gate.py` — a ranking request whose ranking was not produced is
  `FAIL` (`request-ranking`), not `WARNING`; a computed ranking missing from the
  final artifact is `FAIL` (`request-ranking-not-delivered`); a cross-file
  request needs the folder-level ranking (`ranking_available`). The stage
  evidence lists the failure reasons and the available metrics.
- `excel/request_report.py`, `reporting/specification.py`, `reporting/multi_source.py`,
  `app/folder_workflow.py` — the ranking table (rank, label, value, period, unit,
  source cell) is written into «پاسخ درخواست», the analytical workbook, the Word
  report and «خلاصه پوشه»; the interpretation rows show operation, target metric,
  requested/comparison period and ranking/grouping dimension.
- `ai/context_builder.py` — every ranked value and the entry count join
  `allowed_numbers`, so the model may quote a ranked figure only because Python
  approved it.
- `tests/test_p1_04_request_intent_ranking.py` (27 tests, real openpyxl
  workbooks and real DOCX): intent separation for the three acceptance requests,
  operation words/years/month names never becoming metrics, a measure word
  choosing the count column, row ranking with addresses and excluded totals/
  blanks, tied ranks, competition ordering, month ranking (highest and lowest),
  row-oriented indicator ranking, cross-source ranking of comparable values,
  mixed units/periods/scope refused, unfulfilled ranking as `FAIL` with exit code
  4, unknown metric not guessed, clean/analytical XLSX, single-file DOCX and
  folder XLSX/DOCX delivery, a computed ranking missing from the artifact,
  folder cross-source failure, ranking provenance in the single-file and folder
  ledgers, serialization and the model allow-list.
- Verified acceptance in this sandbox: «کدام شاخص بیشترین تعداد را دارد؟» →
  `ضرب و جرح 300 (شاخص‌ها!B3)`, «کدام ماه بیشترین تعداد تصادف را دارد؟» →
  `اردیبهشت 90 (تصادفات 1403!B3)`, «رتبه‌بندی مناطق بر اساس مجموع تخلفات» →
  `منطقه دو 40 (داده!B3)`, each with gate `PASS` and exit code 0.
- Honest status: the sandbox proves the wiring and the arithmetic on synthetic
  workbooks; the owner's real files, Word rendering and real Qwen remain
  owner-side checks.

### P2-01 temporal coverage validity

- `DataCoverage.first_period` / `last_period` are reporting values only. They are
  set from a parsed date (Jalali text, Gregorian `datetime`, Excel date cell) or a
  recognised temporal key whose values satisfy the range (day 1..31, month 1..12,
  year 1300..1500 / 1900..2100). They are ordered by the value, not by row order.
- A worksheet row number is never converted into a day. When no valid temporal key
  exists, `temporal_status="unavailable"`, both fields stay empty and the audit
  «کیفیت و پوشش داده» sheet prints «در دسترس نیست».
- Physical location is preserved separately as `first_row` / `last_row` and shown
  only in the «اولین ردیف داده (مکان منبع)» / «آخرین ردیف داده (مکان منبع)» columns.
- Day-by-day completeness (`expected_observations`, `missing_labels`) is computed
  only when the key really is a day column; a year or month key never fabricates
  missing days. `_reconstructed_dates` also refuses a value outside 1..31 and a
  month/year key header.
- `tests/test_p2_01_temporal_coverage.py` (12 tests) covers a no-date workbook,
  Jalali text dates, Gregorian datetimes, the rendered audit sheet, a day-number
  key, a year key, a month key, clean/analytical profile independence and
  serialization. Audit finding D-05 is closed.

### P2-02 percentage semantics and normalization

- `excel/normalization.py` owns one percentage contract: a cell with an explicit
  percent marker is a fractional ratio (`۲۵ درصد`, `25%`, `۲۵٪`, `25 percent`,
  `25 per cent`, `25 pct`, `25％`, `۲۵﹪`, `٢٥٪`, `٢٥ بالمئة`, `٢٥ في المئة` all
  become `Decimal("0.25")`). `strip_percent_markers` is the single recogniser used
  by `parse_number`, `parse_value` and `looks_like_number`; `PERCENT_MARKERS`
  covers `%`, `٪`, `％`, `﹪`.
- `excel/units.py` recognises the same percentage headers (`درصد`, `%`, `٪`,
  `percent`, `percentage`, `per cent`, `pct`, `بالمئة`, `في المئة`) so a
  percentage column never receives an arithmetic total.
- A bare number is never forced to a ratio: `25` stays `25`, `0.25` stays
  `0.25`. The marker, not the column header, decides. The raw source text is
  preserved on `NormalizedValue.raw`.
- A percentage word inside prose (`۲۵ درصد از کل`, `25% increase`) does not turn
  the whole cell into a number; `parse_value` keeps it text while `parse_number`
  reports `0.25` with the `embedded-in-text` method.
- Percentage change computed by the reporting layer is a different quantity and
  stays in percentage points. `request_report._period_compare_sheet` and
  `folder_workflow._file_comparison` now use `PERCENT_POINTS_FORMAT`
  (`0.00"%"`), not Excel's `%` format, which would multiply the stored points by
  100 again. Display formatting stays separate from the value.
- `tests/test_percentage_semantics.py` (24 tests) covers eighteen equivalent
  spellings (Persian, Arabic-Indic, Arabic words, English and symbols), header
  unit detection in every language, raw preservation, bare numbers, prose, a mixed
  `درصد` column whose mean is `0.25` and total is `None`, a real period-comparison
  cell stored as `19.35` with a points format, and the folder share cell (`100`
  points). Audit finding D-11 is closed.

### P2-03 controlled exception handling (audit finding D-10)

- `core/error_boundary.py` — `FailureCategory` (`data-processing`,
  `optional-fallback`, `ui-boundary`, `external-service`, `cleanup`,
  `defensive`), `BOUNDARY_CATEGORIES`, `VISIBLE_CATEGORIES`, `describe_exception`
  and `record_failure`. Every broad `except Exception` carries an inline
  `# boundary: <category>` marker; `record_failure` logs one structured line
  (category, component, operation, exception type, identifier-only context) and
  returns a flattened, 300-character-bounded description for a warning or gate
  finding. Callers never pass raw cell values or document text.
- `docs/EXCEPTION_HANDLING_AUDIT.md` is the inventory: 85 broad handlers on
  `main` at `0601f57`, 17 narrowed to explicit tuples, 68 remaining and
  classified (24 data-processing, 24 ui-boundary, 11 external-service,
  6 cleanup, 3 optional-fallback) plus the visibility fixes.
- Failures that used to be too quiet are now visible: a sheet that cannot be
  inspected adds a run warning (not only an audit-only note); a corrupt `.xlsx`
  in a folder run is listed in `FolderResult.unsupported` instead of
  disappearing into «فایل قابل پردازش پیدا نشد»; a failed PDF
  `extract_tables()` records `table_extraction_failed` and a page warning;
  UI workers, the Tk wizard, the desktop preview and the CLI log the failure
  they already showed the operator.
- Narrowed (not deleted) handlers: DOCX header/footer/footnotes, PPTX title/
  notes/chart parts, workbook close and external-link probes, defined names,
  `Decimal` cell parsing, ranking main-period fallback, Ollama HTTP error-body
  read, gate validation attach and template RTL defaults.
- Deliberately silent: `AIProgress._emit` (a broken progress callback must not
  break analysis); classified `optional-fallback`.
- `tests/test_p2_03_exception_boundaries.py` (13 tests) enforces the marker,
  forbids bare/`BaseException` handlers, requires every visible handler to log
  or record, requires cleanup to re-raise, checks structured/bounded logging,
  and exercises a corrupt DOCX, a failing sheet inspection, a corrupt workbook
  in a folder run, a UI worker failure and an unexpected model failure (which
  stays `AI_ANALYSIS_FAILED` with `python_analysis: executed`). Never add a
  broad handler without a marker, and never let a data-processing catch return
  a valid-looking result.

### P2-04 prompt-injection defense (audit finding D-15)

- `ai/trust_boundary.py` is the deterministic trust layer. Application
  instructions exist only in the system message; every imported workbook or
  document string is rendered inside `<<<UNTRUSTED_DOCUMENT nonce=…>>>` or
  `<<<DATA_PACKAGE nonce=…>>>` with a per-prompt `secrets.token_hex(8)` nonce.
  `sanitize_untrusted_text` drops C0/C1 controls and bidi/invisible formatting
  (ZWNJ is preserved), `escape_fences` neutralises marker tokens and the live
  nonce, and `fit_untrusted_blocks` keeps fences balanced under a budget. A
  nonce shorter than 8 characters is never used for substring replacement.
- `scan_injection` records evidence for instruction override, role hijack,
  prompt exfiltration, fabrication, concealment, zero substitution, numeric
  tampering, output control and delimiter forgery in Persian and English. It
  normalises NFKC, zero-width/combining characters, tatweel, digits and spaces,
  so spaced/obfuscated text is still detected. It is advisory evidence, never
  the defense.
- `check_response_trust` is the real guard: `missing_data_concealed`,
  `source_instruction_followed` and `unapproved_numbers_under_injection` set
  `is_grounded=False`. `response_validator` `strict=True` removes the
  "small count ≤ 100 is benign" exemption when the source carried injection
  evidence; only calendar years stay exempt.
- `ai/prompt_manager.py` owns `PromptPackage` and the only prompt builders.
  `SYSTEM_PROMPT`, `SYSTEM_PROMPT_COMPACT` and `SYSTEM_PROMPT_MINIMAL` all carry
  the trust rules; the minimal prompt is the last-resort fallback and a
  hard-truncated prompt still closes its fence.
- `ai/context_builder.py` adds the compact `trust_boundary` fact section from
  document-derived strings (sheet titles, headers, cell samples, sampled rows,
  block titles, warnings); it deliberately omits the policy wording (that lives
  in the system prompt) so a tight context budget is not spent twice.
- `app/document_set_workflow.py` splits each source into `SourceEvidence`
  (verified statistics vs untrusted text). Sheet names, headers, table titles
  and cells stay inside the untrusted block; verified labels are sanitised.
  `DocumentSetResult` carries `ai_trust`, `trust_violations` and `ai_grounded`.
- `app/workflow.py` copies model warnings and contradictions into
  `analysis.warnings`. `excel/report_writer.py`, `excel/mixed_report_writer.py`
  and `reporting/specification.py` never print an ungrounded model narrative as
  the executive summary of an XLSX or Word report; the report says the model
  text was rejected. `quality/evidence.py` keeps a rejected answer as telemetry
  only, so it never becomes a `CLM-*` claim in the evidence register. The
  desktop follow-up prompt fences Python statistics in `VERIFIED_FACTS` and
  extracted text in `UNTRUSTED_DOCUMENT`, and does not reuse a rejected summary.
- `tests/test_p2_04_prompt_injection.py` (60 tests; the Qt follow-up test skips
  without the Qt runtime libraries) covers sanitisation, fence balancing,
  English/Persian/obfuscated payloads (including tatweel and digit variants),
  clean labels, system/data separation, strict grounding, concealment/obedience
  contradictions (including ZWNJ variants), single-file and document-set
  end-to-end delivery, indirect table-cell injection, block titles, a rejected
  claim dropped from Word content and the evidence register, preservation of
  legitimate Persian text, and hard truncation. Residual risks (novel phrasing, label bias, non-Persian
  payloads, real Qwen behaviour) are documented in
  `docs/P2_04_PROMPT_INJECTION_DEFENSE.md`; never claim complete security.

### P3-02 real Ollama/Qwen runtime validation

- `ai/runtime_validation.py` probes `/api/version`, `/api/tags`, `/api/show`
  and `/api/ps`, then runs three scenarios through the existing service and
  analyzer: a short administrative question, a complex analytical
  interpretation and a real `FolderWorkflow` multi-file run.
- Each record keeps model id, request/conversation id, measured token counts,
  durations, thinking mode, completion state, validation result, a digest of
  the Python facts, the allowed-number count, a bounded model-text excerpt, the
  actual model contribution and retry/attempt/done-reason reliability fields.
  A missing token count stays `Unavailable`; a partial total is never reported
  as a total; nothing is estimated.
- `verified` requires all three scenarios `AI_ANALYSIS_COMPLETED`, grounded,
  with measured output tokens, a Qwen identity from `/api/show`, unchanged
  Python snapshots and — for the folder scenario — the model summary found in
  the delivered workbook. `partial`, `failed` and `unverified` are explicit;
  `unverified` is never success.
- `scripts/p3_02_real_ollama_validation.py` exits 0/3/4/2 for
  verified/partial/failed/unverified and accepts `--timeout-seconds`,
  `--num-predict` and `--think`. The opt-in `tests/test_p3_02_real_ollama.py`
  skips without a real model.
- Verified real run in this sandbox on 2026-12-02: Ollama 0.40.19,
  `qwen3.5:9b` (qwen35, 9.0B, Q4_K_M, CPU `size_vram=0`), three scenarios
  `AI_ANALYSIS_COMPLETED` and grounded, 457/490/404 output tokens, zero
  unsupported numbers, zero changed Python values, folder summary delivered in
  the workbook, and one real HTTP 500 retry in the folder call. Evidence:
  `docs/evidence/P3_02_REAL_RUN_2026-12-02.json` and
  `docs/P3_02_REAL_OLLAMA_VALIDATION.md`.
- The run used `--think false` explicitly because the sandbox is CPU-only; the
  model advertises thinking and the owner must verify the default `auto`
  policy on Windows. Owner files, Windows rendering and GPU placement remain
  owner-side checks.
- `ai/response_validator.py` now uses `_claims_mismatch`: a verified match
  reported as «اختلاف صفر» / «مغایرتی وجود ندارد» is not a fabricated
  discrepancy, while a positive «اختلاف ۵ واحدی» / «مغایرت جدی» still fails.
  This false positive was found by the real Qwen run.
- `allowed_numbers` now carries the workbook and per-sheet structure/period
  confidence in both ratio and percent forms. A real Qwen answer quoted the
  Python confidence `0.38`, which Python had computed but the allow-list only
  held as `38`; that false negative is fixed and guarded by
  `test_allowed_numbers_include_structure_confidence`. A second opt-in pytest
  run then passed all three scenarios with 33 approved numbers.


### P3-03 final Windows and real-data acceptance register

- `quality/windows_acceptance.py` defines exactly ten owner-side scenarios
  (`accident_workbooks`, `violation_workbooks`, `historical_word_template`,
  `text_pdf`, `scanned_pdf_ocr`, `mixed_format_workflow`, `jalali_periods`,
  `real_qwen`, `desktop_ui_rtl`, `hardware_gpu`) and evaluates each from a real
  artifact: the existing workflow, the DOCX writer and its validator, the
  document reader, the P3-02 evidence JSON, a UI probe JSON or the hardware
  status report.
- Scenario statuses are `VERIFIED`, `PARTIALLY VERIFIED`, `UNVERIFIED` and
  `FAILED`. A synthetic or unmarked input can never be `VERIFIED`; scenarios
  1–7 require an explicit `owner_data` flag. A missing GPU, OCR engine, model or
  Qt runtime is `UNVERIFIED`/`UNAVAILABLE`, never zero.
- Readiness is `ready_for_administrative_use` only when all ten scenarios are
  `VERIFIED` and the release identity matches; `conditionally_ready` when only
  partial/unreleased evidence exists; `not_ready` on any failure; `unverified`
  when evidence is missing. Exit codes 0/3/4/5.
- `verify_release_identity` compares `source_commit` with `git rev-parse HEAD`,
  `application_version` with `__version__`, and verifies every file listed by
  `RELEASE_FILES.sha256` against its recorded digest and the manifest's
  `sha256.value`. A missing manifest or listing is `unverified`; a mismatch or
  tampered file is `fail`.
- Each scenario records its purpose, required input, host environment, warning
  and error counts, evidence reference and limitations. Analysis warnings are
  counted, not copied, because their text can contain sheet labels and values.
- Evidence is sanitized: file name, kind, size/folder file count and SHA-256
  only. Cell values, document text, folder file names and absolute owner paths
  are never written.
- `scripts/p3_03_ui_probe.py` opens the real `MainWindow`, records layout
  direction, font, widget count, window size, screenshot digest and pixel
  variance, then exits.
- `ui/cli.py` adds `--windows-acceptance`, `--windows-input SCENARIO=PATH`,
  `--windows-evidence SCENARIO=PATH`, `--windows-owner-data`,
  `--windows-live-ai`, `--windows-ai-input PATH` and `--release-manifest`.
- The `real_qwen` scenario checks measured output tokens, model identity and a
  Windows evidence host; Linux evidence is `PARTIALLY VERIFIED`, never
  Windows-verified.
- The `hardware_gpu` scenario requires positive VRAM for `VERIFIED`; a bare
  `offload_status=verified` without VRAM is `PARTIALLY VERIFIED`.
- `tests/test_p3_03_windows_acceptance.py` (28 tests) uses real openpyxl
  workbooks, real DOCX templates and real text/image PDFs.
- Honest status: the harness is verified on Linux; the owner Windows execution
  of the ten scenarios is **UNVERIFIED / BLOCKED** in this sandbox. See
  `docs/P3_03_WINDOWS_ACCEPTANCE.md` for the exact owner commands.


### Instructions for the next AI agent

1. Fetch the repository and start from the branch that contains the latest accepted
   work (see `docs/quality_evidence.md` for the verified state).
2. Verify the checked-out branch, HEAD SHA and clean working tree. Do not switch to
   `main` for implementation.
3. Read `docs/NEXT_AGENT_START_HERE.md`, `MASTER_PROJECT_HANDOVER_PUBLIC.txt`,
   `PHASE0_BASELINE_AUDIT.md`, this guide and `docs/quality_evidence.md`.
4. Treat the Phase 0 audit and its recorded evidence as the accepted project baseline.
   Do not repeat the full audit or ask the user to resend these repository documents.
5. Prompt 01A (**Data Model, Workbook Structure, and Metadata Extraction**), Prompt 01B
   (**Multi-Block Extraction, Table Boundaries, and Total Detection**), Prompt 02A
   (**Semantic Classification and Data Quality Validation**), Prompt 02B
   (**Statistical Reconciliation and Calculation Integrity**), Prompt 03A
   (**Semantic Source Matching and Period Alignment**), Prompt 03B
   (**Duplicate Detection, Derived Sheets, and Safe Aggregation**), Prompt 04A
   (**Output Format Routing and Word Template Architecture**), Prompt 04B
   (**DOCX Report Writer and Persian RTL Rendering**), Prompt 05A
   (**Quality Gate Architecture and Data Provenance**) and Prompt 05B
   (**End-to-End Acceptance Testing and False-Success Prevention**), Phase 03
   (**Document Ingestion and Structured Extraction**), Phase 04
   (**Multi-Source Intelligence and Domain Reasoning**) and Phase 05
   (**Professional Reporting and Document Generation**) and Phase 06
   (**Quality Gates, Regression and End-to-End Acceptance**, PR #19) are merged to
   `main`. Phase 07 (**Hardware, UX and Stable Release**, PR #20) is on
   `phase-07-hardware-ux-stable-release` and awaits owner Windows acceptance. Do not
   repeat them or substitute audit Phase 1a for them. The release-stabilization stage added
   documentation corrections, deployment hardening and the release package; it did not
   re-implement anything. The next engineering action starts only after the owner
   accepts the current state.
6. Follow the supplied shared execution contract: one dedicated branch per stage,
   focused tests, actual evidence, no merge/push to `main`, no rewrite of project
   architecture, Python as the numeric source of truth, and Qwen for narrative only.
7. The three original administrative files and the private reference workbook are not
   in GitHub. Do not fabricate them, commit them, or claim real-file acceptance. The
   owner performs those tests locally on the Windows target.
8. Keep the Windows target `F:\Local-Office-AI\venv`, system Python, `F:\work`,
   `legacy/` and all original input documents untouched. Never recreate or upgrade
   the owner's Windows environment.
9. Deployment and packaging are part of the contract: `Deploy_Update.bat` must stage,
   back up, copy, verify, report and be able to roll back without ever removing a target
   file; `scripts/build_release.py` (via `Build_Release.bat`) must keep the package
   deterministic, exclude user data/venv/tools/reference/old archives, record SHA-256 and
   verify the archive by extracting it. `tests/test_deploy_manifest.py`,
   `tests/test_packaging.py`, `tests/test_release_package.py` and
   `tests/test_release_integrity.py` enforce this.

### Release integrity (P0-05 / D-06)

- A release is built from an explicit full 40-character commit that equals `HEAD`; the
  file list comes from `git ls-tree` of that commit, so an untracked or private file can
  never be packaged. A dirty tree is refused unless `--allow-dirty` is recorded.
- `RELEASE_FILES.sha256` hashes every content file including the generated
  `RELEASE_NOTES.md`. Only `RELEASE_FILES.sha256` (own digest) and
  `RELEASE_MANIFEST.json` (holds the listing digest) are excluded; the manifest repeats
  the exclusion and its reason in `metadata_excluded_from_hash_list`.
- `file_counts` defines `content_files` / `metadata_files` / `total_members`;
  `included_files_count` equals `total_members`. Never reintroduce an unexplained
  `len(files) + N`.
- `scripts/test_evidence.py` writes the evidence document; CI uploads it as the
  `test-evidence` artifact. `--test-evidence-from-ci` fetches it for the exact SHA and
  `build()` rejects a record whose commit differs. Without CI evidence the CLI refuses
  unless `--allow-unverified-evidence` is given, and the manifest then records
  `test_evidence_ci_verified: false`.
- `scripts/build_release.py --verify <archive> [--expect-commit <sha>]
  [--require-ci-evidence]` is the reusable verifier: archive integrity, required and
  forbidden members, complete hash listing with zero mismatches, manifest structure and
  digest, source-commit identity, test-evidence identity, honest `NOT VERIFIED` status
  and the `.sha256` sidecar. Exit code 0/1.
- `RELEASE_MANIFEST.json` and `RELEASE_FILES.sha256` are generated artifacts and are
  git-ignored; a committed copy can never match its own commit. See
  `docs/RELEASE_INTEGRITY.md`.

Any reported test count must come from the actual command run in the current environment.
The 38 tests marked `requires_sample` depend on a non-public workbook and are excluded
from the CI gate with `-m "not requires_sample"`; they are not counted as successful.

## Layout
- `src/local_office_ai/core/` — settings (JSON override), logging, exceptions, dataclasses.
- `src/local_office_ai/excel/` — read → inspect → detect tables → normalize → profile →
  descriptive stats → frequencies → groups/crosstabs → trend/correlation → outliers →
  quality → optional loan calculations/reconciliation → report writer.
  `semantic_vocabulary.py`, `semantic_classification.py` and `data_quality.py` classify
  field roles and record quality findings before statistics.
  `statistical_reconciliation.py` validates declared totals, groups and periods without
  summing unrelated rows, and exposes explicit hierarchy/category comparison APIs for
  structures that cannot be inferred from a flat table.
  `indicator_periods.py` compares row-oriented indicators across period columns;
  `accident_semantics.py` separates accident counts from casualties.
  `statistical_analysis.py` is the general engine; `generic_report.py` holds the generic
  report sheets as a mixin. `validation.py` holds the 9-check quality checklist.
- `src/local_office_ai/ingestion/` — multi-format readers (`reader.py`), bounded table
  profiling (`statistics.py`) and the Phase-03 record/report standard (`records.py`).
- `src/local_office_ai/ai/` — Ollama client, context builder, prompts, response validator,
  analyzer (model + deterministic fallback), ComfyUI image studio.
- `src/local_office_ai/quality/` — the central gate and evidence layer:
  `models.py` (`PASS`/`WARNING`/`FAIL`, seventeen stages, gate report, provenance
  records), `status.py` (delivery statuses and CLI exit codes),
  `provenance.py` (ledger built from existing values and cells),
  `gate.py` (`QualityGate.evaluate` / `evaluate_folder`, reusing the existing analyzers)
  and `acceptance.py` (`AcceptanceRunner`, checkpoints, fifteen-section audit).
- `src/local_office_ai/reporting/` — output-format decision layer and DOCX template
  contract: `formats.py` (format resolution/validation), `multi_source.py` (validated
  folder/multi-source DOCX content), `specification.py`
  (`ReportSpecification`, validated `ReportContent`), `template.py` (DOCX inspection),
  `docx_writer.py` (template-mode placeholder rendering), `docx_report_writer.py`
  (standalone/template Word writer), `docx_rtl.py` (OOXML RTL primitives),
  `docx_validation.py` (reopen/validate a delivered DOCX), `charts.py` (real chart
  model), `docx_charts.py` (native DrawingML chart parts), `fonts.py` (B Nazanin/Tahoma
  resolution), `template_rewrite.py` (stale-year/occasion structural rewrite),
  `xlsx_report.py` (analytical workbook) and `generator.py` (writer routing).
- `src/local_office_ai/monitoring/` — psutil sampler + Windows GPU counters (`typeperf`).
- `src/local_office_ai/app/` — workflow stages and coordinator.
- `src/local_office_ai/ui/` — argparse CLI, optional Tkinter wizard, and `event_bridge`
  (workers post `UiEvent`s; only `root.after` touches widgets).
- `src/local_office_ai/ui/desktop/` — primary modern PySide6/RTL interface: pages, RTL
  theme, Persian font discovery, QThread workers, results/preview, an optional
  hardware panel and an optional desktop `floating_monitor.py` widget (frameless,
  always-on-top, tray, persisted geometry, optional Windows autostart). Entry point
  is `run_ui.py` / `Run_Local_Office_AI_Modern.bat`; `--floating-only` starts just
  the widget.
- `tests/` — pytest suite with real in-process HTTP servers for Ollama/ComfyUI.
- `legacy/` — untouched V4.2 script and its global-`py` launcher. Never make these primary.
- `data/input/` — sample workbook (NOT present in this repository; tests needing it fail).
  `reference/v5_sample_report/` — design reference only (also not present).
- `Deploy_Update.bat` / `DEPLOY.md` — the single code-only deployment policy. The script
  stages in `%TEMP%`, backs the target up into `backups\deploy_<stamp>`, copies, verifies
  entry points and copied bytes, writes `logs\deploy_<stamp>.log`, lists extra target
  entries without deleting them, and rolls back on failure. It must copy `run_ui.py` and
  `Run_Local_Office_AI_Modern.bat` and must never copy `venv`, `data\input`,
  `data\output`, `data\processed`, `logs`, `reports` or `reference`.
  `tests/test_deploy_manifest.py` parses the list and the policy.
- `scripts/build_release.py` + `Build_Release.bat` — build
  `dist\Local-Office-AI_Integrated_Release_<commit>.zip` with `RELEASE_MANIFEST.json`,
  `RELEASE_NOTES.md`, `RELEASE_FILES.sha256`, a fixed member order, a secret scan, and an
  extraction re-verification. `tests/test_release_package.py` checks it.

## Commands
```bash
python -m pip install -r requirements.txt -r requirements-documents.txt -r requirements-dev.txt
python -m pytest tests -o addopts="" -q -ra -m "not requires_sample"   # public gate (CI): private workbook not shipped
python -m pytest tests/test_phase03_extraction.py -o addopts="" -q     # Phase 03 focused acceptance
python -m pytest tests -o addopts="" -q -ra          # full suite; only when data/input/Book2_AI_V4_2_Monitored.xlsx exists
Run_Tests.bat                                        # Windows: same public gate in venv; --all for the full suite
Build_Release.bat --test-evidence-from-ci             # build dist zip from clean HEAD + the CI evidence for that SHA
python scripts/build_release.py --verify dist/<archive>.zip --expect-commit <full sha> --require-ci-evidence
Deploy_Update.bat F:\Local-Office-AI                 # stage, back up, copy, verify, report
Deploy_Update.bat F:\Local-Office-AI --test          # deploy and then run the public gate
python run_engine.py --file <xlsx> --no-ai --yes
python run_engine.py --file <xlsx> --request "مقایسه 1404 با 1403 و بیشترین ماه" --no-ai
python run_engine.py --folder data/input --request "جمع شاخص‌ها را مقایسه کن" --no-ai
python run_engine.py --folder data/input --output report.docx --no-ai
python run_engine.py --acceptance --acceptance-input a.xlsx --acceptance-input b.xlsx \
  --acceptance-input old.docx --checkpoints checkpoints.json --output report.docx --no-ai
python run_engine.py --file <xlsx> --audit --no-ai     # full traceability output
python run_engine.py --check-structure --file <xlsx>
python run_engine.py --inspect-template templates/report.docx   # DOCX structure/styles/placeholders
python run_engine.py --file <xlsx> --format docx --template templates/report.docx --no-ai --yes
python run_engine.py --file <xlsx> --output report.docx --template templates/report.docx --no-ai --yes
python run_engine.py --file <xlsx> --profile analytical --no-ai --yes --output report.xlsx
python run_engine.py --file <xlsx> --format docx --no-ai --yes --output report.docx
```

## Report profiles
- Default is `report_profile="clean"`: only sheets the request needs (`پاسخ درخواست`,
  `داشبورد`, `خلاصه اجرایی`, monthly/comparison/statistics sheets when the data supports
  them, `شناسنامه داده`, `اعتبارسنجی داده`, `موارد نیازمند بررسی`). No monitoring, raw-data,
  provenance or AI-execution sheets ever reach the delivered workbook.
- `--audit` (or `report_profile="audit"`) adds the technical/traceability sheets for
  developer debugging; `tests/conftest.py` opts into it so regression tests keep coverage.
- `--profile analytical` (`report_profile="analytical"`) routes an XLSX request to
  `reporting/xlsx_report.py`, the Phase 05 shared-content workbook with native charts and
  an evidence register. It does not replace the clean/audit workbook.
- `excel/report_writer.py::_plan` is the single source of truth for which sheet is written.
- Resource monitoring is optional: `WorkflowOptions.monitor` stays `None` in normal runs.
- The AI/provenance sheet is audit-only. With a live model the narrative is rendered inside
  `خلاصه اجرایی` (and `پاسخ درخواست`), so a clean workbook still has exactly the requested
  sheets. `test_clean_profile_keeps_model_narrative_out_of_a_technical_sheet` guards it.
- The modern PySide6 UI mirrors the CLI: a `درخواست (فارسی)` field feeds `request=`,
  `AnalysisWorker` runs `Coordinator`, and the `تحلیل پوشه` button runs selected files
  through `FolderWorkflow` in a QThread. The legacy Tk bridge remains as a rollback path.
- Folder reports carry `درخواست کاربر`, `تفسیر درخواست` and a Decimal-built `پاسخ درخواست`
  row in `خلاصه پوشه`; `FolderResult.request` preserves the raw text.

## Output formats
- `OutputFormat` distinguishes `XLSX`, `DOCX` and `PDF`. Selection order is explicit
  `--format`, output suffix, request text, then `settings.report_format`. Contradictory
  signals are rejected instead of guessed.
- Word output is a standalone report by default; `--template` is optional and the output
  must end in `.docx`. A Word request never falls back to an Excel workbook.
- PDF is recognised but generation is not implemented; it fails with a clear error.
- Folder and multi-source reports support DOCX via `reporting/multi_source.py`; PDF is
  still rejected, and a Word template requires Word output.
- Template figures are presentation artifacts. Report numbers come only from
  `ReportContent.from_analysis` / `AnalysisResult`.

## Request-aware analysis
- `ai/request_analyzer.py` parses Persian requests into scope, target metrics, months, years.
- `excel/data_qa.py::answer_request` produces grounded answers: scope, metadata/label
  conflicts, ranking per metric, period comparison, quality, incomplete periods. Every
  number comes from `PeriodIntegration`; the model only phrases it.
- `excel/period_integration.py` builds month × period matrix from the year band of each
  sheet, excludes derived sheets, and marks incomplete months (day coverage below the
  calendar length) so totals/ranking never mix partial months. A month that is incomplete
  but equally covered in both compared periods is included and noted.
- Context building keeps `period_analysis` and `request_answers` through every trimming
  stage (they are normally what the request needs) and reports `main_period` so the model
  ranks the right year.
- `app/folder_workflow.py` analyzes a folder, validates each Excel package, optionally
  filters to an explicit selected subset, dedupes by content hash and writes a cross-file
  comparison; source files are never modified.

## Year-label reality check
Monthly workbooks often disagree: sheet name says 1404, sheet title says 1405, the year
band says 1404/1405, and a `هفت ماهه` sheet sums the first column of every sheet while
labelling it 1403. The engine reports the conflict (`metadata_conflicts`) and never picks
a winner; comparison uses only sheets that carry both requested years. `آمار روزانه 1404.xlsx`
is such a file: 4 sheets labelled 1403/1404, 4 labelled 1404/1405, heaviest overlap is
مرداد..آبان.
```

## Rules
- Python is the only authority for arithmetic. Never let model output alter figures.
- Resolve the output format before selecting a writer. Never write an Excel workbook under
  a `.docx`/`.pdf` name, never silently downgrade a Word request to Excel, and never use a
  template's historical figures as report data.
- A numeric identifier (postal code, personnel number, vehicle/region code, record number,
  year/month key) is never a measure. Use `semantic_vocabulary.identifier_evidence`; do not
  add a header-only ID check that ignores value patterns.
- Data-quality findings carry `PASS`/`WARNING`/`FAIL` and a sheet/cell location. Never
  delete, repair or coerce a questionable value. The clean profile lists non-`PASS`
  findings only; the audit profile keeps the full «کیفیت داده (تفصیلی)» sheet.
- Never sum rows just because they are numeric. A reconciliation needs a justified
  relationship: distinct non-overlapping components, one unit, no total/subtotal/
  percentage/difference row as a component, and a real expected value. A missing
  component stays `None` (`WARNING`), never zero. A zero or missing baseline yields
  `percent=None`, never a fabricated percentage. Use the weighted average when a ratio
  column and a weight column exist; never present the simple mean as the weighted result.
  Every result records expected, calculated, difference, tolerance, status, explanation
  and source addresses. A reconciliation `FAIL` is a real mismatch for the AI validator.
- General statistics must stay type-aware and non-destructive: missing values and IQR
  outliers are counted/labelled, never silently deleted.
- Do not make loan/financial columns a prerequisite for selecting the primary table or
  building the report. Skip loan sheets when no loan records exist.
- Unmeasurable metrics are `None`/"در دسترس نبود", never `0`.
- Never write to the input workbook; reports go to `data/output/` via atomic temp file,
  the machine-readable JSON (with raw cells) goes to `data/processed/`.
- No sheet names, column letters, or sample figures hard-coded in engine logic.
- Table detection must stay layout-agnostic; new heuristics need a test in
  `tests/test_sheet_structure.py`, `tests/test_workflow_generic.py` or
  `tests/test_structure_intelligence.py`.
- Multi-row headers keep parent and child identity (`parent_header`, `sub_header`, `period`).
  A merged parent must extend the detected span to every child column, including the final pair.
- Row roles (total/difference/percentage/note/footer) stay outside descriptive observations.
  Cross-sheet totals exclude incomplete periods and list them in `excluded_incomplete`.
- Empty cells, real zeros, invalid values and formula errors are counted separately. Never
  coerce a blank to zero. Identifier/temporal keys never enter means, variance or correlation.
- AI context is built by Python in chunks under `max_ai_context_chars`/`max_ai_prompt_chars`.
  Before every model call the prompt is also checked against `ollama_num_ctx` with a reserved
  output budget; oversized prompts are trimmed instead of relying on an HTTP 400 retry.
  Model failures must degrade to the rule-based summary without crashing; report provenance
  separately for Python, real model, rule-based fallback and failed chunks.
- Persian text in user-facing strings; code/comments/docstrings in English.
- Tkinter is imported lazily only (headless CI has no `libtk8.6.so`). Worker threads must
  never call Tk; use `UiBridge` (`Queue` + confirmation `Event`) and `root.after`.
- In the PySide6 UI, workers never touch widgets: only signals cross to the main thread.
  Keep the hardware panel collapsed by default and isolated from the report writer.
- The floating widget must reuse `HardwareMonitor` through `HardwareWorker`; never add a
  second sensor implementation. It samples only while visible, persists geometry/opacity
  in `ui_settings.json`, and keeps `None` as «در دسترس نیست». Windows autostart is
  opt-in, writes only `HKCU\...\Run`, and is reported as unsupported elsewhere.
- `Deploy_Update.bat` and `DEPLOY.md` must keep the same code-only manifest: entry points
  in, user data (`venv`, `data\input`, `data\output`, `data\processed`, `logs`, `reports`,
  `reference`) out. `tests/test_deploy_manifest.py` enforces it.
- A missing monthly grid is reported as «دوره ماهانه شناسایی نشد», never as «0 ماه».
- Scale words (هزار/میلیون/میلیارد/همت) multiply the parsed `Decimal`; never drop them.
- A marked percentage is a fractional ratio in every spelling (`۲۵ درصد`, `25%`,
  `۲۵٪`, `25 percent` → `0.25`); a bare number stays as written. Computed
  percentage change stays in points and uses a points display format, never
  Excel's scaling `%` format.
- `config/synonyms.json` is a matching aid only: never rewrite `institution_raw` or cell text.
- AI number comparison uses `NumberComparisonPolicy` with zero tolerance. Do not reintroduce
  a relative tolerance for financial figures.
- Semantic column roles must consider header and real content; conflicting headers produce
  a reason string, not a silent role.
- Trend/correlation language must stay descriptive: correlation is not causation.
- Generic report sheets are conditional; never emit empty loan audit/reconciliation sheets.
- Delivery criteria are output quality and correctness, not internal telemetry: no test,
  performance, GPU, RAM or "AI execution" sheet in the delivered workbook.
- Only day-number date columns may drive calendar completeness; row numbers must never be
  read as days (`labels_are_days` in `structure_intelligence.py`).
- A few mismatching declared totals (under 10% of audited totals) stay a warning, not a
  failed checklist, because Python figures remain authoritative.
- Acceptance is a claim, not a label. `accepted` requires every stage `PASS`, the
  requested format, a reopened/valid DOCX, grounded numbers, complete provenance and
  matched checkpoints. A skipped file, ignored block, unidentified period, critical
  failure, wrong format or unverified number is `partial`/`failed`; missing Excel inputs
  are `unverified`. Never turn one of these into success.
- A historical checkpoint is verification evidence only. Compare it with the independently
  extracted value; on mismatch keep the extracted value and record the difference. Never
  write a checkpoint into the report and never adjust the report to match it.
- Accident counts, fatal accidents, fatalities, injury accidents and injured people are
  different quantities. Missing casualty statistics must be named, not inferred.

## Desktop UI structure (RTL refinement pass)
- `ui/desktop/theme.py` — `Palette` + `palette_for(theme)`, `build_stylesheet(...)`, `apply_palette`.
  Every colour, radius and control height for both themes lives here; pages never hard-code colours.
- `ui/desktop/components.py` — shared primitives: `Card`, `SectionHeader`, `Badge`, `MetricTile`,
  `CallbackButton`, `IconButton`, `NavigationButton`, `EmptyState`, `BarChart`, plus the layout
  helpers `form_row()` and `horizontal_line()`.
- `ui/desktop/chrome.py` — window chrome: `Sidebar` (sectioned nav from `NAV_SECTIONS`, collapsible
  to a 68 px icon rail), `TopBar`, `HardwarePanel`, `StatusBar`.
- `ui/desktop/source.py` — `SourceListCard` (multi-file/folder picker + file table) and
  `RequestComposer` (Persian request box, suggestion chips, primary action). Home, file and
  folder pages reuse these two instead of re-implementing source selection.
- `ui/desktop/results.py` — results card with tabs (خلاصه/یافته‌ها/جداول/نمودار/هشدارها).
- `ui/desktop/formatting.py` — `ltr()`, `rtl()`, number/percent helpers, `align_table_header()`.
- Rules: never restore `QGraphicsDropShadowEffect`/`QGraphicsOpacityEffect` on page or card
  widgets — on the Windows target they painted solid black rectangles over the content, and page
  cross-fades were removed for the same reason (the symptom was the black, seemingly empty boxes
  in the 1366×768 screenshots). Prefer real layouts over fixed widths/heights so 1366×768…1920×1080
  all stay tidy, and keep sidebar icon+label rows built from a layout, not a rich-text label.
- Qt's own Persian translation (`qtbase_fa`) is installed in `desktop/app.py::_install_translations`;
  without it every `QFileDialog`/`QMessageBox` label is English ("New folder", "OK", "Cancel").
  Keep the translator referenced, otherwise Qt garbage-collects it and the labels revert.
- `RequestComposer.set_output_note()` states where the report is written (file/folder pages), and
  `MainWindow._sync_compact()` hides the home hero subtitle below 820 px so the primary action
  stays reachable at 1366×768.
- Typography defaults live in `ui_settings.py` / `config/ui_settings.json`: body 13 pt, headings
  19 pt, family auto-detected by `fonts.py` (bundled font folders first, then installed Persian
  system fonts; Vazirmatn was detected on the reference run). The chosen family is applied to
  the QApplication font and re-applied to QSS on every theme change.
- Offscreen preview for UI work: `QT_QPA_PLATFORM=offscreen python run_ui.py` is not enough for
  screenshots; grab widgets with `window.grab().save(...)` from a small harness script.

## Environment notes
- Target host is `F:\Local-Office-AI` with `venv\Scripts\python.exe` (Python 3.14).
  Never use global `py`, create a new venv, reinstall Python, or download Ollama models.
- Original V4.2 files live in `legacy/` and must not be modified.
- Windows GPU paths and the Tk window cannot be verified on Linux; keep both "unavailable"
  branches honest and state them in the delivery report.
