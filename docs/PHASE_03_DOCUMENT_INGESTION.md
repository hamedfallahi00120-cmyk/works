# Phase 03 — Document Ingestion and Structured Extraction

This document records the Phase 03 implementation and its verified sandbox evidence. It
does **not** claim acceptance on the owner's Windows target or on the private reference
workbooks, which are not in this repository.

## 1. Scope delivered

- Adaptive Excel header discovery (EXT-01).
- Merge-aware header consolidation so one header band is one table (EXT-02).
- A stable public row-role vocabulary and identifier protection (EXT-03).
- A per-cell intermediate record standard with source, location, raw value,
  normalized value, role, unit, method, confidence and validation status.
- Extraction reports: coverage, normalization coverage, duplicate rows, issues and
  incomplete data.
- Word body order, headings, tables, merged cells, headers/footers, footnotes and dates.
- PDF page classification (text/image/mixed/scanned), OCR fallback only when needed,
  page numbers, image-quality notes, OCR confidence and unreadable-page records.
- PowerPoint text, tables, charts, notes and slide order.
- Synthetic acceptance coverage for the five-month accident structure, multi-sheet,
  hidden sheet/row/column, merged headers, repeated printed headers, blank cells,
  formulas, Persian/Arabic digits, percentages, units and incomplete documents.

## 2. Excel extraction changes

### EXT-01 — adaptive header search

`SheetAnalyzer.find_header` no longer stops at a fixed 20/25-row window. It probes the
configured window first, then doubles the window until the region ends. The first
acceptable header still wins, so stacked tables keep their order. The probe scenario
now passes for 20, 30 and 45 introduction rows.

`TableDetector._find_title` follows the whole region instead of a four-row window.

### EXT-02 — merged header consolidation

- `SheetAnalyzer.detect_header_band` expands upward into a merged parent row when the
  row is text-only and its horizontal merges form the parent level.
- `TableDetector._drop_merge_overlaps` rejects header candidates that overlap in
  columns, start inside the same header band and cover the same data rows. The wider
  span wins. Genuine side-by-side tables have disjoint columns and are untouched.
- A merged parent such as `فوتی` over `راننده/سرنشین` now yields one table with
  `header_rows=[2, 3]` and four columns, not two overlapping tables.

### EXT-03 — row roles

`excel/row_roles.py` defines the public contract:

| Role | Meaning |
| :--- | :--- |
| `HEADER` | Header or subheader row |
| `DATA` | Measured data row |
| `SUBTOTAL` | Intermediate total |
| `TOTAL` | Grand total |
| `NOTE` | Explanation or footer |
| `PERCENTAGE` | Percentage/comparison row |
| `IDENTIFIER` | Row whose numeric cells are identifiers, not measures |
| `EMPTY` | Empty row |
| `UNKNOWN` | Structural/category row that is not a measured record |

Structural roles are excluded from every aggregation. `ExtractionModelBuilder` stores
`standard_row_roles` and `standard_summary_rows` on each block. The statistical channel
uses the same structural set, so a subtotal or grand total is never counted twice.

Identifier protection was tightened:

- `StatisticalAnalyzer` honours `DataRole.IDENTIFIER` instead of re-deriving only from a
  small header-word list.
- A sequential integer column is a row identifier only when it starts at 0 or 1. A
  measure that happens to be 4, 5, 6 is no longer misread as a record number.
- Identifier columns keep their count but no sum/mean/median/extremes.
- Percentage columns keep values and mean/median but report no arithmetic sum.

`FinancialCalculator.summarize_table` also skips declared subtotal/total rows, summary
labels and percentage columns. The group aggregation uses the same structural set, so a
zone subtotal is never added to its own components. A summary label may also sit in a
secondary column (zone name in column A, «جمع» in column B); the whole leading row is
checked, not only the leftmost label. Percentage, temporal and identifier columns are
never chosen as the group measure.

### Print layout, formulas and normalized rows

- `SheetMeta` records `print_area`, `print_titles`, `row_page_breaks` and
  `column_page_breaks`, so a multi-page printed table keeps its print evidence.
- Repeated page headers still become separate blocks with their own boundaries.
- Formula cells keep the formula text and, when the workbook has a cached value, the
  calculated value too. A formula without a cached value is a warning, never zero.
- `max_normalized_rows` (default 20 000) replaced the old 500-row cap for the
  standardized-row view. Structural rows (subtotal, total, percentage, note, footer)
  are excluded and every row carries its `row_role`.

### Units

`excel/units.py` reads units from the header (`تومان`, `ریال`, `نفر`, `مورد`, `دستگاه`,
`درصد`, scale words, and English aliases). The canonical unit, dimension, scale and
percentage flag are stored on `ColumnModel`, `ColumnStats` and every extraction record.

## 3. Intermediate record standard

`ingestion/records.py` defines `ExtractionRecord` with:

`source_file`, `source_hash`, `location_type`, `location`, `table_id`, `row_id`,
`column_id`, `cell_range`, `original_value`, `normalized_value`, `data_type`,
`row_role`, `unit`, `extraction_method`, `confidence`, `validation_status`,
plus `header` and `notes`.

The raw value is always preserved. A blank cell becomes an explicit `empty` record with
`WARNING`; it is never replaced by zero. Formula cells record the formula text in the
notes and the cached value when the workbook has one.

`ExtractionReport` adds:

- table coverage (rows, columns, cells, non-empty, normalized, missing, invalid,
  identifier cells, measure cells, duplicate rows);
- duplicate row groups (reported, never deleted);
- issues with severity `PASS` / `WARNING` / `FAIL`;
- format summary (pages, slides, tables, charts, headings, headers/footers, footnotes,
  dates, metadata);
- JSON and Markdown writers.

## 4. Word, PDF and PowerPoint

### Word

`DocumentReader._read_docx` now walks the document body in order, so headings, paragraphs
and tables keep their real sequence. It records heading style names, header/footer
variants per section, footnote text from `word/footnotes.xml`, and date tokens.

Merged cells: `python-docx` returns the same underlying `w:tc` for every grid column a
horizontal merge covers and for every row a vertical merge covers. `_docx_table_rows`
identifies the cell by its XML path (not the unstable Python object id), emits each
unique cell once and records horizontal/vertical merge evidence. A merged header or a
vertically merged region is therefore not repeated in every grid position.

### PDF

Each page is classified from real evidence:

- text layer present, no images: `text`;
- text and images: `mixed`;
- images covering at least 55% of the page, no text: `scanned`;
- smaller images, no text: `image`;
- nothing: `empty` / unreadable.

OCR runs only for pages without a text layer. The report records page number, kind,
text characters, table count, image count, image area ratio, image quality, OCR usage,
OCR confidence, unreadable flag and per-page warnings. A page that cannot be read is
recorded as unreadable; no value is fabricated. A page with both a text layer and an
image is `mixed_pdf` and is never sent through OCR. Text tables are extracted with
`pdfplumber` and keep their page number.

### PowerPoint

The reader records slide text, titles, tables, speaker notes and charts in slide order.
Chart categories and series values are copied from the embedded chart, never
recomputed. Notes and titles are part of the body sequence. When the chart package has
an embedded workbook relationship, its target, relationship id, `data_link_status=embedded_workbook`
and each series' `c:f` data references are recorded; otherwise the status is
`cached_series_only`.

## 5. Reports in the delivered workbook

Mixed-document runs add two sheets:

- `گزارش استخراج`: one row per source with table count, record count, coverage,
  normalization coverage, duplicate rows, issue count and status.
- `خطاها و داده ناقص`: every issue with source, location, table, row, column, kind and
  message. `FAIL` rows are red, warnings are yellow.

JSON and Markdown reports are written to `data/processed/` when intermediate output is
enabled. Single-workbook runs attach `analysis.extraction_report` and serialize it into
the processed JSON; the audit profile keeps the full technical evidence.

## 6. Five-month accident acceptance

The real five-month accident workbook is **not in this repository**. The test fixture is
a synthetic, anonymized workbook with the same structural shape:

- report period `۱۴۰۵/۰۱/۰۱` to `۱۴۰۵/۰۵/۳۱`;
- 25 columns;
- merged parent headers (`مشخصات`, `فوتی`, `جرحی`, `خسارتی`, `سایر شاخص‌ها`);
- passage names and two geographic zones;
- explicit accident/casualty columns, including a bare ambiguous `فوتی` column;
- zone subtotals and a grand total;
- a note row.

The test verifies:

- one 25-column table with header rows `[2, 3]`;
- two subtotal rows and one grand-total row;
- data-row sum of `فوتی | راننده` is 4, not 11 (zone totals are not added again);
- accident semantics detects `fatality_count`, `injury_count`,
  `damage_accident_count`, `fatal_accident_count` and `injury_accident_count`;
- two zones and all passage names are recorded (`geographic_scope_identified`);
- zone subtotal rows are recorded as excluded (`zone_subtotal_rows_excluded`);
- the bare severity label is reported as ambiguous;
- missing required accident statistics are named;
- the extraction report contains header, data, subtotal and total records;
- a second accident test puts two stacked sections in one sheet and checks that both
  tables, both zones and all four passages are found.

This is structural verification of the engine, **not** independent verification of the
owner's real file.

## 7. Tests

New file: `tests/test_phase03_extraction.py` (39 tests). It covers:

1. Simple Excel with a 20/30/45-row introduction.
2. Multi-sheet Excel, including a hidden sheet, hidden row and hidden column.
3. Excel with merged headers.
4. Excel with long/repeated headers and two stacked tables.
5. Excel with subtotals, grand total and a note row.
6. Synthetic five-month accident workbook.
7. Word with text, heading, table, merged cells, header/footer, footnote and dates.
8. Text PDF.
9. Scanned PDF with OCR fallback.
10. Blank/unreadable PDF.
11. PPTX with chart and speaker notes.
12. Broken DOCX/PDF.
13. Incomplete CSV.
14. Intermediate record fields and report files.
15. Units and percentages.
16. Duplicate rows.
17. Mixed report extraction/incomplete sheets.
18. An 826-row × 25-column workbook with a 50 000-cell-per-block cap, verifying that
    every cell is traceable, all 826 normalized rows keep `row_role=data`, and the
    grand total is not counted twice.
19. Cached formula value next to the preserved formula text.
20. Print area, print titles and row page breaks.
21. Temporal key column is never averaged.
22. Secondary-column subtotal label is excluded from totals and group sums.
23. Arabic-Indic digits and Arabic percent sign.
24. Text inside a numeric measure is a warning, not a silent missing value.
25. Mixed PDF text+image without OCR; text PDF table with page number.
26. Word vertical merged cell is not repeated.
27. Identifier-only row keeps `IDENTIFIER` role.
28. Accident multi-section workbook; zones/passages and explicit indicators.
29. A workbook with no detectable table is an extraction `FAIL`, never a successful
    empty extraction; a blank PDF is also `FAIL`, while a readable incomplete CSV only
    warns.
30. A direct image document records OCR page evidence, quality and confidence.
31. An image whose OCR returns no text is unreadable and is an extraction `FAIL`.

Run in this sandbox:

```text
python -m pytest tests -o addopts="" -q -m "not requires_sample"
-> 466 passed, 3 skipped, 36 deselected
```

The 36 deselected tests require the non-public reference workbook and are not counted as
successes. They were not enabled because the private file is absent.

## 8. Known limits

- Real accident/workbook acceptance is owner-side on the Windows target.
- PDF table extraction depends on `pdfplumber` and the PDF layout. Complex layouts may
  still need OCR or human review.
- OCR requires Tesseract and `fas.traineddata`; without them the page is marked
  unreadable instead of guessed.
- Word placeholders inside hyperlinks, text boxes, footnotes and comments are outside the
  table/paragraph replacement pass (unchanged from earlier stages).
- PowerPoint chart extraction records the embedded workbook relationship when present
  and always records the cached series; it does not follow external workbook links.
- The header-window doubling is adaptive but still bounded by the content region. A table
  separated from its title by a large blank gap becomes a separate region by design.
- Duplicate rows are reported, never removed.
- A formula-only total without a cached value has no computed value; the formula text is
  preserved and the value is marked missing. Word/PowerPoint/PDF table sizes are still
  capped by `max_rows_per_table`, but the cap is reported and never silent.

## 9. Owner acceptance command

On the Windows target, run the same public gate and then the real-file checks:

```powershell
& "F:\Local-Office-AI\venv\Scripts\python.exe" -m pytest tests -o addopts="" -q -ra -m "not requires_sample"
& "F:\Local-Office-AI\venv\Scripts\python.exe" run_engine.py --file "F:\work\<accident>.xlsx" --audit --no-ai --yes
```

Then inspect:

- the audit `مدل استخراج` and `بلوک‌های استخراج` sheets;
- `data/processed/<name>_<hash>_extraction_report.json` / `.md`;
- the `گزارش استخراج` and `خطاها و داده ناقص` sheets in a folder run.

The owner's `F:\work` files and reference documents must stay read-only. No private
document is committed or used by the public test gate.
