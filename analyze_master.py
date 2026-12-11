#!/usr/bin/env python3
"""
Analyse 'Master File Scholar Details 2023-26.xlsx' and work out each scholar's
NEXT six-monthly (RAC) presentation.

Improvement over the August version: the new workbook pre-fills all six period
date ranges for the 2024-25 and 2025-26 batches, so the schedule is now
EXPLICIT. We therefore use:

    completed = roman numerals in 'SIX MONTHLY REPORT COMPLETED'
    next slot = lowest 1..6 not in completed
    next date = END date of that slot's range

and only fall back to "last filled end + 6 months" for the older batches whose
later slots are still blank.
"""
import datetime
import os
import json
import re
import sys

import openpyxl
from dateutil.relativedelta import relativedelta

XLSX = os.environ.get(
    "RAC_XLSX",
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "..",
                 "Master File Scholar Details 2023-26.xlsx"))

# Canonical spelling of each supervisor's name, keyed off their address.
# Kept in supervisors.json, which is NOT in version control: it holds real
# people's addresses. Copy supervisors.example.json to supervisors.json.
# Optional - without it the register's own spelling is used.
_CANON_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "supervisors.json")
try:
    with open(_CANON_FILE, encoding="utf-8") as _f:
        CANON = json.load(_f)
except FileNotFoundError:
    CANON = {}
    print(f"note: {os.path.basename(_CANON_FILE)} not found - supervisors will "
          f"be named as the register spells them.")
MIN_BATCH_YEAR = 2023   # cutoff, not a list: 2026-27 and later join automatically

BATCH_RE = re.compile(r"\b(20\d{2})\s*[-\u2013/]\s*(?:20)?\d{2}\b")


def batch_year(b):
    m = BATCH_RE.search(str(b or ""))
    return int(m.group(1)) if m else None


def norm_batch(s):
    y = batch_year(s)
    return None if y is None else f"{y}-{(y + 1) % 100:02d}"

ROMAN = {"I": 1, "II": 2, "III": 3, "IV": 4, "V": 5, "VI": 6}
ORD = {1: "1st", 2: "2nd", 3: "3rd", 4: "4th", 5: "5th", 6: "6th"}


def parse_d(s):
    s = str(s).strip().replace(" ", "")
    m = re.match(r"^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})$", s)
    if not m:
        return None
    d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if y < 100:
        y += 2000
    try:
        return datetime.date(y, mo, d)
    except ValueError:
        return None


DATE_TOKEN = re.compile(r"\d{1,2}\s*[/.-]\s*\d{1,2}\s*[/.-]\s*\d{2,4}")


def period_end(cell):
    """End date of a period range.

    Handles '24/01/26- 23/07/26', '30/03/26 - 29/09/26' and
    '08-12-2026 to 07-06-2027'. Do NOT split on '-': the DD-MM-YYYY form uses
    it as its own separator. Instead pull out every date-shaped token and take
    the last. A cell with only ONE parseable token is an incomplete range
    (e.g. a malformed '10/05/2024-09/112024') and returns None
    rather than silently handing back the start date as if it were the end.
    """
    if not cell:
        return None
    toks = [t for t in (parse_d(m.group()) for m in DATE_TOKEN.finditer(str(cell))) if t]
    return toks[-1] if len(toks) >= 2 else None


def past_rac_stage(r):
    """True once the scholar is beyond six-monthly RACs.

    Thesis submitted or viva done ends the RAC cycle outright; a completed
    pre-submission seminar does too. 'DUE' or blank in those columns does not.
    """
    if r["thesis"].strip() or r["viva"].strip():
        return True
    return "complet" in r["presub"].strip().lower()


def completed_set(cell):
    if not cell:
        return set()
    out = set()
    for tok in re.split(r"[,\s]+", str(cell).upper()):
        tok = tok.strip(".,")
        if tok in ROMAN:
            out.add(ROMAN[tok])
    return out


def harvest(ws, batch_hint=None):
    """Yield raw rows from a sheet, tolerating repeated header/batch rows."""
    rows = []
    batch = batch_hint
    # locate the column offset by finding the header row
    for r in range(1, ws.max_row + 1):
        vals = [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
        txt = [str(v).strip() if v is not None else "" for v in vals]
        joined = " | ".join(txt)

        if "SL.NO." in joined.upper():
            # header row - find where the columns start
            try:
                off = next(i for i, t in enumerate(txt) if t.upper() == "SL.NO.")
            except StopIteration:
                continue
            cur_off = off
            continue

        nb = norm_batch(joined)
        if nb and sum(1 for t in txt if t) <= 2:
            batch = nb
            continue

        if "cur_off" not in dir():
            cur_off = 1

        name = txt[cur_off + 1] if cur_off + 1 < len(txt) else ""
        email = txt[cur_off + 4] if cur_off + 4 < len(txt) else ""
        if not name or "@" not in email:
            continue
        rows.append(dict(
            batch=batch,
            name=name.strip(),
            guide=txt[cur_off + 3].strip(),
            email=email.strip().lower(),
            periods=[txt[cur_off + 7 + i] if cur_off + 7 + i < len(txt) else ""
                     for i in range(6)],
            completed=txt[cur_off + 13] if cur_off + 13 < len(txt) else "",
            due=txt[cur_off + 14] if cur_off + 14 < len(txt) else "",
            presub=txt[cur_off + 15] if cur_off + 15 < len(txt) else "",
            thesis=txt[cur_off + 16] if cur_off + 16 < len(txt) else "",
            viva=txt[cur_off + 17] if cur_off + 17 < len(txt) else "",
            sheet=ws.title,
        ))
    return rows


def richness(r):
    return sum(1 for p in r["periods"] if period_end(p))


def load():
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    pool = []
    for ws in wb.worksheets:
        if ws.title.lower() == "sheet1":
            continue  # legacy duplicate without emails
        hint = norm_batch(ws.title)
        pool.extend(harvest(ws, hint))

    # one entry per scholar: keep the row with the most usable dates
    best = {}
    for r in pool:
        k = re.sub(r"[^a-z]", "", r["name"].lower())
        if k not in best or richness(r) > richness(best[k]):
            best[k] = r
    all_rows = list(best.values())
    unknown = [r for r in all_rows if batch_year(r["batch"]) is None]
    for r in unknown:
        print(f"WARNING: unreadable batch, skipped: {r['name']} "
              f"[sheet {r['sheet']}, batch {r['batch'] or 'none'}]")
    return [r for r in all_rows
            if (y := batch_year(r["batch"])) is not None and y >= MIN_BATCH_YEAR]


def resolve(r):
    """Return (next_slot, next_date, basis) or (None, None, reason)."""
    ends = [period_end(p) for p in r["periods"]]
    done = completed_set(r["completed"])
    last_idx = max([i for i, e in enumerate(ends, 1) if e], default=0)

    if past_rac_stage(r):
        bits = [b for b in (r["presub"], r["thesis"], r["viva"]) if b.strip()]
        return None, None, "past RAC stage (" + "/".join(bits) + ")"

    nxt = next((i for i in range(1, 7) if i not in done), None)
    if nxt is None:
        return None, None, "all six completed"
    if ends[nxt - 1]:
        return nxt, ends[nxt - 1], "explicit"
    if last_idx:
        return nxt, ends[last_idx - 1] + relativedelta(months=6 * (nxt - last_idx)), "projected"
    return None, None, "no dates in sheet"


def main():
    today = (datetime.date.fromisoformat(sys.argv[1])
             if len(sys.argv) > 1 else datetime.date.today())
    rows = sorted(load(), key=lambda x: (str(x["batch"]), x["name"]))
    print(f"Workbook : {os.path.abspath(XLSX)}")
    print(f"Run date : {today}   ({len(rows)} scholars)\n")

    out = []
    for r in rows:
        slot, date, basis = resolve(r)
        days = (date - today).days if date else None
        out.append((r, slot, date, basis, days))

    hdr = f"{'BATCH':8} {'SCHOLAR':26} {'SUPERVISOR':26} {'NEXT':>5} {'DATE':12} {'DAYS':>6} BASIS"
    print(hdr)
    print("-" * len(hdr))
    for r, slot, date, basis, days in out:
        print(f"{str(r['batch'] or '?'):8} {r['name'][:24]:26} "
              f"{CANON.get(r['email'], r['guide'])[:24]:26} "
              f"{ORD.get(slot, '-'):>5} {str(date or '-'):12} "
              f"{(str(days) if days is not None else '-'):>6} {basis}")

    print("\n--- DUE WITHIN 15 DAYS ---")
    hits = [x for x in out if x[4] is not None and 0 <= x[4] <= 15]
    for r, slot, date, basis, days in sorted(hits, key=lambda x: x[2]):
        print(f"  {date}  (in {days}d)  {r['name']}  [{ORD[slot]}]  -> "
              f"{CANON.get(r['email'], r['guide'])} <{r['email']}>")
    if not hits:
        print("  (none)")

    print("\n--- OVERDUE (more than 10 days past, not marked completed) ---")
    od = [x for x in out if x[4] is not None and x[4] < -10]
    for r, slot, date, basis, days in sorted(od, key=lambda x: x[2]):
        print(f"  {date}  ({-days}d late)  {r['name']}  [{ORD[slot]}]  -> "
              f"{CANON.get(r['email'], r['guide'])}   sheet says: '{r['due']}'")
    if not od:
        print("  (none)")


if __name__ == "__main__":
    main()
