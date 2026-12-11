#!/usr/bin/env python3
"""
Repair the six-monthly START dates in the per-year sheets.

Slots 3-6 were filled by dragging, so the START year never incremented
(e.g. '08-12-2026' repeated four times). The END dates are correct, so the
reminder logic was never affected - but the register reads wrong.

Rule: slot N starts the day after slot N-1 ends, and the END date is left
exactly as it is. Nothing else in the workbook is touched.
"""
import datetime
import re
import shutil
import sys

import openpyxl

XLSX = "../Master File Scholar Details 2023-26.xlsx"
TARGETS = {"2024-25": (2, 3), "2025-26": (3, 13)}   # sheet -> (first row, last row)
COLS = {8: "1st", 9: "2nd", 10: "3rd", 11: "4th", 12: "5th", 13: "6th"}
TOKEN = re.compile(r"\d{1,2}\s*[/.-]\s*\d{1,2}\s*[/.-]\s*\d{2,4}")


def parse(s):
    m = re.match(r"^(\d{1,2})\s*[/.-]\s*(\d{1,2})\s*[/.-]\s*(\d{2,4})$", s.strip())
    if not m:
        return None
    d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if y < 100:
        y += 2000
    try:
        return datetime.date(y, mo, d)
    except ValueError:
        return None


def same_shape(sample, dt):
    """Render dt using the separator and year width of the sample token."""
    sep = "-" if "-" in sample else ("/" if "/" in sample else "-")
    yr = sample.split(sep)[-1].strip()
    y = f"{dt.year}" if len(yr) == 4 else f"{dt.year % 100:02d}"
    return f"{dt.day:02d}{sep}{dt.month:02d}{sep}{y}"


def main(apply_changes):
    wb = openpyxl.load_workbook(XLSX)
    changes = []

    for sheet, (r0, r1) in TARGETS.items():
        ws = wb[sheet]
        for r in range(r0, r1 + 1):
            prev_end = None
            for c in sorted(COLS):
                cell = ws.cell(row=r, column=c)
                txt = str(cell.value or "")
                toks = TOKEN.findall(txt)
                if len(toks) < 2:
                    prev_end = None
                    continue
                start, end = parse(toks[0]), parse(toks[-1])
                if not start or not end:
                    prev_end = None
                    continue

                if prev_end:
                    want = prev_end + datetime.timedelta(days=1)
                    if start != want:
                        new_start = same_shape(toks[0], want)
                        new_txt = txt.replace(toks[0], new_start, 1)
                        changes.append((sheet, r, COLS[c],
                                        ws.cell(row=r, column=2).value, txt, new_txt))
                        if apply_changes:
                            cell.value = new_txt
                prev_end = end

    print(f"{len(changes)} cell(s) need correcting\n")
    shown = set()
    for sheet, r, slot, name, old, new in changes:
        key = (sheet, slot, old, new)
        if key in shown:
            continue
        shown.add(key)
        print(f"  [{sheet}] {slot:4}  {old!r}\n            -> {new!r}")

    if apply_changes:
        wb.save(XLSX)
        print(f"\nSaved: {XLSX}")
    else:
        print("\n(dry run - pass --apply to write)")


if __name__ == "__main__":
    main("--apply" in sys.argv)
