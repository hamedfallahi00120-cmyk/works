# Phase 05 — Professional reporting and document generation

Phase 05 turns the validated analysis into two independent deliverables built from one
content model:

1. a Persian, RTL Word report (`DOCX`);
2. an analytical Excel workbook (`XLSX`, profile `analytical`).

The two renderers never calculate a figure. `ReportContent.from_analysis` copies the
values Python already produced; the Word and Excel writers only format and place them.
The same `ReportChart` objects feed both files, so a Word chart and its Excel counterpart
carry identical cached numbers.

## Shared content model

`reporting/specification.py` now carries:

- `ReportSource` — source file, role, status, period and metrics;
- `ReportTable` — stable `TBL-*` id, evidence id `E-TBL-*`, Word caption, Excel sheet
  mapping, source note and statistical note;
- `ReportDataset` — raw and normalized rows with sheet/range provenance;
- `ReportChart` — categories, series, unit, source note and evidence id;
- `ReportEvidence` — claim type, statement, source address, value, method, validation and
  limitations;
- `ReportOccasion` — only admitted when it has a real source; an unsourced occasion is
  dropped instead of guessed;
- `ReportFinding`, `ReportContent.warnings`, `unverified_narrative`, `quality_gate`,
  `provenance_summary`, `executive_summary`, `conclusions` and `recommendations`.

`ReportContent.validate()` rejects duplicate table/chart/evidence ids, malformed chart
data, row/column mismatches and unsourced occasions. Ungrounded AI narrative is removed
before validation and recorded in `unverified_narrative`. `approved_numbers()` and
`placeholder_values()` are the only bridge a template or AI narrative may use.

## Fonts

`reporting/fonts.py` chooses B Nazanin first and Tahoma second. The writer scans known
Windows/Linux font folders once per process (`default_installed_fonts`, cached). If
only Tahoma exists, Tahoma is chosen; if neither name is installed, the fallback name
(Tahoma) is still written and the note says Word will substitute it. If the environment
cannot be inspected, the primary name is kept and the note states the fallback. Fonts
are never embedded. `settings.docx_font` and `settings.docx_fallback_font` override the
defaults. The analytical Excel writer uses the same resolved family for every cell
style; it no longer hard-codes B Nazanin.

## Word report

`DocxReportWriter` builds a standalone A4 report with these sections:

1. مقدمه
2. هدف و دامنه تحلیل
3. معرفی منابع
4. خلاصه اجرایی
5. تحلیل آماری
6. تحلیل تطبیقی
7. جداول
8. نمودارها
9. یافته‌ها
10. پیشنهادها
11. نتیجه‌گیری مدیریتی
12. محدودیت‌های اطلاعات
13. فهرست منابع

The writer keeps the existing template mode: template sections, margins, styles,
heading levels, tables, numbering, headers/footers and RTL settings are preserved.
`reporting/template_rewrite.py` adds the structural rewrite required by Phase 05:

- stale years are detected against the current report period;
- previous-period narrative («سال گذشته»، «دوره قبل» ...) is removed;
- occasion sections and occasion paragraphs without a current source are removed;
- names, positions and signature lines are **never** invented; they are preserved and
  reported as unverified template text;
- the content anchor (`{{content}}`, `{{body}}`, `[[CONTENT]]`) is kept and generated
  content is inserted there.

### Native Word charts

`reporting/docx_charts.py` writes real DrawingML chart parts (`word/charts/chart101.xml`
and later), relationships and content types. It does not embed an image and does not use
placeholder numbers. Each chart has:

- a title and legend;
- a category axis and a value axis;
- an explicit unit;
- cached `Decimal` values (`c:numCache`) and categories (`c:strCache`);
- a source note and statistical note in the document;
- a matching `ReportChart` entry in the shared content.

`reporting/docx_validation.py` reopens the delivered file, parses every chart part,
requires `c:chart`, `c:numCache` and `c:cat`, and compares the cached values with the
approved `ReportContent.charts` values. A tampered or missing chart makes the output
invalid, so it is never delivered.

### Persian and RTL

`reporting/docx_rtl.py` already supplies section `w:bidi`/`w:rtlGutter`, paragraph
`w:bidi`, run `w:rtl`/`w:bCs`, complex-script fonts (`w:rFonts/@w:cs`), `w:szCs`, RTL
tables (`w:bidiVisual`), repeated header rows, header shading and real `PAGE`/`NUMPAGES`
fields. Phase 05 adds `reporting/fonts.py`:

- `resolve_docx_font(available_fonts, primary="B Nazanin", fallback="Tahoma")`;
- B Nazanin is preferred, Tahoma is the documented fallback;
- when Tahoma exists but B Nazanin does not, Tahoma is chosen and recorded;
- when neither exists, Tahoma is still recorded and the note says Word substitutes it;
- when the environment cannot be inspected, the primary name is kept and the fallback
  is stated in the notes — Word substitutes it if the font is missing;
- fonts are not embedded; the Windows target should have B Nazanin, Tahoma or another
  installed Persian font.

Settings `docx_font` and `docx_fallback_font` override the defaults; the generator passes
them to the writer.

## Analytical Excel workbook

`--profile analytical` (or `report_profile="analytical"`) routes an XLSX request to
`reporting/xlsx_report.py` instead of the classic clean/audit workbook. Sheets:

- `خلاصه مدیریتی`
- `ثبت منابع`
- `داده خام استخراج‌شده`
- `داده نرمال‌شده`
- `شاخص‌های آماری`
- `مقایسه چندمنبعی`
- `تحلیل دوره`
- `تحلیل روند`
- `نمودارها`
- `اعتبارسنجی و هشدارها`
- `ثبت شواهد`

Every sheet is RTL (`sheet_view.rightToLeft = True`). Raw and normalized rows keep their
source sheet/range note; a capped raw view is marked truncated. `اعتبارسنجی و هشدارها`
also carries the duplicate-control table (sheet roles, duplicate groups, record
duplicates, aggregation decisions and exclusions), so a reader can see why a total is
safe or blocked. `ثبت شواهد` lists every claim with its source, address, value, method,
Python validation, confidence and limitations. `نمودارها` uses native openpyxl
charts from the same `ReportChart` objects as Word; the chart data lives in a hidden
`داده نمودارها` sheet so every chart remains inspectable. When no chart has real data,
the sheet states that no chart was produced instead of drawing a demo.

The workbook is saved through a temporary file and reopened with openpyxl before it is
returned; a missing required sheet or unreadable file raises `ReportFormatError`.

## Word / Excel parity

- `ReportContent` is the only input to both writers.
- `ReportTable.excel_sheet` maps a Word table to its Excel sheet.
- `ReportTable.evidence_id` and `ReportEvidence.evidence_id` link a conclusion to its
  source.
- `tests/test_phase05_reporting.py` builds both outputs from the same content and checks
  that a validated metric appears with the same value in the Word text and the Excel
  `شاخص‌های آماری` sheet.

## Commands

```bash
# Word report, standalone or from a template
python run_engine.py --file data/input/report.xlsx --format docx --no-ai --yes
python run_engine.py --file data/input/report.xlsx --format docx \
  --template templates/old-report.docx --no-ai --yes

# Analytical Excel workbook
python run_engine.py --file data/input/report.xlsx --profile analytical --no-ai --yes \
  --output data/output/report_analytical.xlsx

# Both deliverables from one analysis
python run_engine.py --file data/input/report.xlsx --format docx --no-ai --yes \
  --output data/output/report.docx
python run_engine.py --file data/input/report.xlsx --profile analytical --no-ai --yes \
  --output data/output/report.xlsx

# Folder/multi-source deliverables use the same content model
python run_engine.py --folder data/input --format docx --no-ai --yes \
  --output data/output/folder.docx
python run_engine.py --folder data/input --profile analytical --no-ai --yes \
  --output data/output/folder.xlsx

# Explicit report date (Jalali or Gregorian); default is the current date
python run_engine.py --file data/input/report.xlsx --profile analytical --no-ai --yes \
  --report-date 1404/01/15 --output data/output/report.xlsx
```

## Tests

```bash
python -m pytest tests/test_phase05_reporting.py -o addopts="" -q
-> 27 passed

python -m pytest tests -o addopts="" -q -m "not requires_sample"
-> 512 passed, 3 skipped, 36 deselected
```

The Phase 05 tests use real openpyxl workbooks, real DOCX packages and real chart XML.
They cover: real-only chart values, chart rejection without data, native DOCX chart parts
and cached values, tampered chart rejection, chart unit/source, font fallback, template
stale-year/occasion removal, identity preservation, current-period preservation,
unsourced occasion omission, single-file analytical sheet set, folder analytical
workbook with merged raw/normalized datasets and source register, folder Word sections,
explicit report-date selection, RTL sheets, native Excel charts, wrong-suffix rejection,
no demo chart, Word/Excel parity, table evidence ids in both renderers, duplicate-control
evidence and duplicate chart-id validation.

## Honest limits

- Microsoft Word rendering is not available on Linux. The tests assert the OOXML
  properties Word reads (`w:bidi`, `w:rtl`, `w:bidiVisual`, `c:chart`, `c:numCache`), not
  the pixels in Word. The owner must open the delivered file on the Windows target.
- Fonts are referenced by name, not embedded. If B Nazanin and Tahoma are both missing,
  Word substitutes another font; the note says so.
- Template rewrite is deterministic and cue-based. A historical sentence without a
  stale year or a known cue is not silently rewritten; it remains template text and is
  reported for review. Names, positions and signatures are never generated.
- Charts exist only where the analysis has at least two real categories and a non-empty
  series. Sparse or incomplete data yields no chart, never a fabricated one.
- Occasions are admitted only with a source. Without a source, the occasion is omitted.
- The classic `clean` and `audit` Excel profiles are unchanged; `analytical` is the
  Phase 05 shared-content workbook. A folder run now supports both Word and analytical
  Excel: the folder content merges per-file validated datasets/tables and never creates
  an unsafe cross-file sum.
- Folder Word/analytical tables are assembled from each file's validated `ReportContent`.
  A table keeps its file-qualified title and source note; charts are deduplicated by id
  and title, not regenerated from a second calculation path.
- PDF remains recognised but unsupported.
- The three real reference files are not in the repository. The owner must run the
  acceptance commands on `F:\Local-Office-AI` and compare the Word and Excel outputs.
