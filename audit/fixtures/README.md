# Synthetic audit fixtures

The v1 audit evidence in `audit/evidence/processed/` was produced from workbooks
in `/tmp/audit` that were never committed. Those inputs are gone, so the
evidence could not be reproduced independently.

`generate_audit_fixtures.py` recreates equivalent, safe fixtures:

| Fixture | Finding it exercises |
| :--- | :--- |
| `yearcols.xlsx` | D-01 — period comparison computed but not delivered |
| `sample_accident.xlsx` | D-02b — descriptive statistics re-count the parent row |
| `acc.xlsx` | D-04 — row-oriented accident semantics are empty |
| `monthly.xlsx` | D-17 — month-in-row is not recognised |
| `textonly.xlsx` | D-16 — a no-table workbook still claims a valid report |
| `a.xlsx` / `b.xlsx` | D-19 — single-column cross-source conflict is missed |
| `mordad.xlsx` / `shahrivar.xlsx` | D-03 — consecutive periods are not compared |
| `dup.xlsx` | E-20 — duplicate worksheets |
| `persian.xlsx` | E-21 — Persian numeric normalization |

## Run

```bash
python audit/fixtures/generate_audit_fixtures.py
# optional:
python audit/fixtures/generate_audit_fixtures.py --out /tmp/audit-fixtures
```

Generated files land in `audit/fixtures/generated/`, which is git-ignored. They
contain no owner data, institution names or real records.

## Honest limits

- Byte-identical reproduction of the v1 evidence hashes is **not** possible: the
  original `/tmp/audit` files are gone and openpyxl embeds workbook metadata.
- The fixtures reproduce the *structure* that triggers each finding, not the
  exact values or file hashes recorded in `audit/evidence/processed/`.
- Evidence E-02 (a specific GitHub Actions run) and E-04 (the release manifest
  built from commit `9a70cfe`) are external artifacts and cannot be reproduced
  from this repository alone.
