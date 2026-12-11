# GGV Ph.D. six-monthly (RAC) reminder

Reminds research supervisors **15 days before** each scholar's six-monthly
Research Advisory Committee presentation, and chases the ones already missed.

Department of Physical Education, Guru Ghasidas Vishwavidyalaya, Bilaspur (C.G.).

## Why it runs on Google's servers

An earlier version ran from a `launchd` job on a laptop. Over 112 days it fired
**9 times instead of about 112**: `StartCalendarInterval` silently skips a run
whenever the machine is asleep or switched off, and says nothing about it. macOS
also blocks background jobs from reading `~/Desktop`, which broke the first
install outright.

So the scheduler had to leave the machine. `RacReminder.gs` is a Google Apps
Script bound to the register, driven by a time-based trigger. Nothing depends on
any particular computer: a laptop that is off, or reformatted, changes nothing.

## How it decides

The next presentation is the lowest Roman numeral **not** listed in the
`SIX MONTHLY REPORT COMPLETED` column. Its date is the **end** of that slot's
range; where the slot is blank, the script projects six months from the last
filled end date and says so.

- 15 days ahead → remind the supervisor.
- 10 days past the date, still not marked complete → overdue, then chased every
  30 days until the register is updated.
- One mail per supervisor listing all of their scholars, never one per scholar.
- A hidden `_ReminderLog` tab stops anyone being chased twice for the same date.
- Scholars past the RAC stage (pre-submission, thesis or viva recorded) drop out.
- Admission batches from `MIN_BATCH_YEAR` onward are covered. A new tab named
  `2026-27` is picked up on its own — the script needs no edit. A tab whose name
  yields no batch year is skipped **with a warning naming the scholar**, so
  nobody disappears quietly.

## Files

| file | what it is |
|---|---|
| `RacReminder.gs` | the whole system; paste into the sheet's bound Apps Script |
| `Config.example.gs` | template for the second Apps Script file holding real names |
| `analyze_master.py` | an independent re-implementation, used to check the above |
| `supervisors.example.json` | template for the same map on the Python side |
| `fix_start_dates.py` | one-off repair of dragged-fill start dates in the workbook |
| `make_guide_docx.py` | builds the trilingual how-to-update guide (English, Malayalam, Hindi) |

## Setting it up

1. Open the register in Google Sheets, then **Extensions → Apps Script**.
2. Paste `RacReminder.gs` over the sample code and save.
3. Add a **second** script file named `Config.gs`, copied from
   `Config.example.gs`, and fill in the coordinator, the office address and the
   supervisors.
4. Run `selfTest`. It fails loudly if `Config.gs` is missing.
5. Run `testRun` with `DRY_RUN = true` and read the drafts it leaves in Gmail.
6. Only then set `DRY_RUN = false` and run `installTrigger` and
   `installDigestTrigger`.

For the Python checker, copy `supervisors.example.json` to `supervisors.json`.
Point it at a workbook with `RAC_XLSX=...`, and `make_guide_docx.py` at a
register with `RAC_SHEET_URL=...`.

## What is deliberately not here

No real register, and no real person. Scholars' names, supervisors' addresses
and the sheet's own id are **not** in this repository and never were — not in a
file, not in the history. They live in `Config.gs` and `supervisors.json`,
which `.gitignore` excludes, and are passed in through environment variables.

Both templates carry made-up addresses, so a clone runs without touching
anyone's data. The name map is optional in any case: a supervisor who is
missing from it still gets their mail, addressed with whatever spelling the
register itself uses.

## Safe things to run

`previewSchedule`, `previewDigest` and `selfTest` touch no mail and are safe
even with `DRY_RUN = false`. `selfTest` asserts both the helpers and the
settings, so a half-finished paste into the editor cannot pass unnoticed.

Setup lives in the header comment of `RacReminder.gs`.

## Checking it is alive

Both triggers notify the owning account **immediately** on failure, and a
monthly digest goes out on the 1st: what was sent last month, who is overdue,
what is due next, and any problems in the register.

That digest is the point. A system that sends nothing looks exactly like a
system that has died — the monthly note is what tells the two apart. It also
covers the one failure the e-mail alarm cannot: a trigger that has been deleted
or disabled cannot report its own absence.

## Verification done before it went live

- The schedule was computed twice, independently — once by `RacReminder.gs` and
  once by `analyze_master.py`. For all 44 scholars both agreed exactly on the
  slot, the date and the reasoning.
- The date format was tested, not assumed: if `DD/MM/YYYY` were read the wrong
  way round the six-monthly periods would not come out at six months. 180 of
  them do, and every exception was examined.
- Nothing was sent during testing. Everything was produced as drafts, read, and
  only then switched to live.

## Notes for whoever maintains this

- Dates in the register are `DD/MM/YYYY`. Never split a range on `-`:
  `08-12-2026 to 07-06-2027` uses it as a separator. Extract date-shaped tokens
  and take the last.
- A time-driven trigger calls its handler **with an event object**. Never add a
  "preview" flag as a handler's first parameter — it would always read as true
  and the real run would quietly do nothing. Build and send are separate
  functions here for exactly that reason.
- Edits must be made in the Google Sheet. The desktop workbook is only a record;
  changing it has no effect on what goes out.

## Licence

Code is under the **MIT Licence** (`LICENSE`). The documentation — this README
and the explanatory prose — is under **CC BY 4.0** (`LICENSE-docs`).

Written for the Department of Physical Education, Guru Ghasidas
Vishwavidyalaya, Bilaspur. It is a general six-monthly reminder, so it should
fit any department that keeps a similar register; the parts that are specific
to one department are the configuration, not the code.
