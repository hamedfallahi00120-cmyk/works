#!/usr/bin/env python3
"""Generate safe, synthetic audit fixtures for AUDIT-01.

The v1 audit evidence in ``audit/evidence/processed/`` was produced from
workbooks in ``/tmp/audit`` that were never committed, so the evidence could not
be reproduced independently.  This script recreates equivalent, non-sensitive
fixtures.  It contains no owner data, no institution names and no real records.

Usage:
    python audit/fixtures/generate_audit_fixtures.py [--out DIR]

Default output: ``audit/fixtures/generated`` (git-ignored).
"""

from __future__ import annotations

import argparse
from pathlib import Path

from openpyxl import Workbook


def _save(wb: Workbook, path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def year_columns(path: Path) -> Path:
    """Wide table: one row per indicator, one measure column per year (D-01)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "داده"
    ws.append(["شاخص", "1403", "1404"])
    ws.append(["تصادفات", 1200, 1350])
    ws.append(["تخلفات", 800, 760])
    ws.append(["فوتی", 40, 52])
    ws.append(["جرحی", 300, 340])
    return _save(wb, path)


def accident_parent_child(path: Path) -> Path:
    """Parent row plus three children: 120 = 8 + 45 + 67 (D-02b)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "مرداد 1404"
    ws.append(["گزارش آماری مرداد 1404"])
    ws.append(["شاخص", "تعداد"])
    ws.append(["تصادفات", 120])   # parent
    ws.append(["فوتی", 8])
    ws.append(["جرحی", 45])
    ws.append(["خسارت", 67])
    ws.append(["جمع", 120])
    return _save(wb, path)


def row_oriented_accident(path: Path) -> Path:
    """Indicator in rows with a single measure column (D-04)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "تصادفات"
    ws.append(["شاخص", "تعداد"])
    ws.append(["تصادفات", 500])
    ws.append(["تصادفات فوتی", 12])
    ws.append(["فوتی", 15])
    ws.append(["تصادفات جرحی", 88])
    ws.append(["جرحی", 120])
    ws.append(["خسارت", 900])
    return _save(wb, path)


def month_in_row(path: Path) -> Path:
    """Months stored as rows in a single sheet (D-17)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "1404"
    ws.append(["ماه", "تعداد"])
    ws.append(["فروردین", 100])
    ws.append(["اردیبهشت", 150])
    ws.append(["خرداد", 120])
    ws.append(["تیر", 90])
    return _save(wb, path)


def text_only(path: Path) -> Path:
    """No table at all (D-16)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "یادداشت"
    ws["A1"] = "این فایل هیچ جدول قابل استخراجی ندارد."
    ws["A2"] = "فقط دو سلول متنی."
    return _save(wb, path)


def single_metric_source(path: Path, value: int, title: str) -> Path:
    """One indicator with one measure column, used for cross-source conflict (D-19)."""
    wb = Workbook()
    ws = wb.active
    ws.title = title
    ws.append(["شاخص", "تعداد"])
    ws.append(["تصادفات", value])
    return _save(wb, path)


def monthly_file(path: Path, month: str, value: int) -> Path:
    """A month-per-sheet workbook used for consecutive-period comparison (D-03)."""
    wb = Workbook()
    ws = wb.active
    ws.title = month
    ws.append([f"گزارش {month}"])
    ws.append(["شاخص", "تعداد"])
    ws.append(["تصادفات", value])
    return _save(wb, path)


def duplicate_sheets(path: Path) -> Path:
    """Two identical worksheets (E-20)."""
    wb = Workbook()
    first = wb.active
    first.title = "فروردین"
    rows = [["شاخص", "تعداد"], ["تصادفات", 100], ["فوتی", 4]]
    for row in rows:
        first.append(row)
    second = wb.create_sheet("فروردین - کپی")
    for row in rows:
        second.append(row)
    return _save(wb, path)


def persian_numbers(path: Path) -> Path:
    """Simple three-row measure table (E-21)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "داده"
    ws.append(["شرح", "مبلغ"])
    ws.append(["الف", 120])
    ws.append(["ب", 8])
    ws.append(["ج", 45])
    return _save(wb, path)


def build(out: Path) -> list[Path]:
    return [
        year_columns(out / "yearcols.xlsx"),
        accident_parent_child(out / "sample_accident.xlsx"),
        row_oriented_accident(out / "acc.xlsx"),
        month_in_row(out / "monthly.xlsx"),
        text_only(out / "textonly.xlsx"),
        single_metric_source(out / "a.xlsx", 500, "الف"),
        single_metric_source(out / "b.xlsx", 520, "ب"),
        monthly_file(out / "mordad.xlsx", "مرداد", 500),
        monthly_file(out / "shahrivar.xlsx", "شهریور", 520),
        duplicate_sheets(out / "dup.xlsx"),
        persian_numbers(out / "persian.xlsx"),
    ]


def verify_built(paths: list[Path]) -> list[str]:
    """Reopen every fixture and assert the structure each finding depends on."""
    from openpyxl import load_workbook

    failures: list[str] = []

    def expect(condition: bool, message: str) -> None:
        if not condition:
            failures.append(message)

    def cells(path: Path, sheet: str, *addresses: str):
        wb = load_workbook(path, data_only=True)
        try:
            ws = wb[sheet]
            return [ws[address].value for address in addresses]
        finally:
            wb.close()

    year = paths[0]
    expect(cells(year, "داده", "A2", "B2", "C2") == ["تصادفات", 1200, 1350],
           "yearcols.xlsx: D-01 rows are not 1200/1350")

    accident = paths[1]
    expect(cells(accident, "مرداد 1404", "B3", "B4", "B5", "B6", "B7")
           == [120, 8, 45, 67, 120],
           "sample_accident.xlsx: parent/children/total are not 120/8/45/67/120")

    row_acc = paths[2]
    expect(cells(row_acc, "تصادفات", "A2", "B2", "A3") == ["تصادفات", 500, "تصادفات فوتی"],
           "acc.xlsx: row-oriented indicator layout is wrong")

    monthly = paths[3]
    expect(cells(monthly, "1404", "A3", "B3") == ["اردیبهشت", 150],
           "monthly.xlsx: highest month is not اردیبهشت/150")

    text = paths[4]
    expect(cells(text, "یادداشت", "A1")[0].startswith("این فایل"),
           "textonly.xlsx: no-table text is missing")

    expect(cells(paths[5], "الف", "B2")[0] == 500, "a.xlsx: value is not 500")
    expect(cells(paths[6], "ب", "B2")[0] == 520, "b.xlsx: value is not 520")
    expect(cells(paths[7], "مرداد", "B3")[0] == 500, "mordad.xlsx: value is not 500")
    expect(cells(paths[8], "شهریور", "B3")[0] == 520, "shahrivar.xlsx: value is not 520")

    dup = paths[9]
    wb = load_workbook(dup, data_only=True)
    try:
        expect(len(wb.sheetnames) == 2, "dup.xlsx: expected two sheets")
        first = [[c.value for c in row] for row in wb[wb.sheetnames[0]].iter_rows()]
        second = [[c.value for c in row] for row in wb[wb.sheetnames[1]].iter_rows()]
        expect(first == second, "dup.xlsx: the two sheets are not identical")
    finally:
        wb.close()

    expect(cells(paths[10], "داده", "B2", "B3", "B4") == [120, 8, 45],
           "persian.xlsx: values are not 120/8/45")

    return failures


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, default=Path(__file__).resolve().parent / "generated")
    args = parser.parse_args()
    created = build(args.out)
    failures = verify_built(created)
    if failures:
        print(f"created {len(created)} fixtures but {len(failures)} verification checks failed:")
        for failure in failures:
            print("  -", failure)
        return 1
    print(f"created and verified {len(created)} synthetic fixtures in {args.out}")
    for path in created:
        print("  ", path.name)
    print("\nThese files are synthetic and contain no owner data.")
    print("Re-run the audit workflows against them to reproduce the findings;")
    print("byte-identical hashes are not expected because workbook metadata differs.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
