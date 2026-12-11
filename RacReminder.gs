/**
 * RAC / Six-monthly presentation reminder
 * Department of Physical Education, Guru Ghasidas Vishwavidyalaya, Bilaspur (C.G.)
 *
 * Runs on Google's servers via a daily time-driven trigger. Nothing depends on
 * any particular computer, so reformatting a machine does not affect it.
 * Mail is sent from whichever Google account owns this script - that account's
 * address is the From line, so install it under the office account, not a
 * personal one.
 *
 * SETUP (once)
 *  1. Upload the workbook to this account's Drive and open it as a Google Sheet.
 *  2. Extensions -> Apps Script. Delete the sample code, paste this file, Save.
 *  2a. Add a SECOND file named Config.gs, copied from Config.example.gs, and
 *      fill in the supervisors and the office address. Without it `selfTest`
 *      fails and no mail is addressed correctly.
 *  3. Run `testRun` once. Google will ask for authorisation - approve it.
 *     With DRY_RUN = true this only writes Gmail DRAFTS, nothing is sent.
 *  4. Check the drafts. When satisfied, set DRY_RUN = false.
 *  5. Run `installTrigger` once. It now runs every day by itself.
 *
 * Verify anytime with `previewSchedule` - logs every scholar's next RAC date
 * without touching Gmail.
 */

// ---------------------------------------------------------------- settings
var DRY_RUN         = false;   // true = create drafts only; false = actually send
var LEAD_DAYS       = 15;     // remind this many days before a presentation
var GRACE_DAYS      = 10;     // days past the date before calling it overdue
var OVERDUE_EVERY   = 30;     // re-remind about an overdue RAC every N days
var LOG_SHEET       = '_ReminderLog';   // dedupe ledger, created automatically
var SKIP_SHEETS     = ['Sheet1'];       // legacy sheet with no e-mail column

// Every admission batch from this year onward is reminded. 2022-23 is left out
// deliberately: those scholars are at the pre-submission / thesis end of the
// programme and their DUE column ('NIL', 'ALL 4 RAC DUE') does not agree with a
// plain six-slot reading, so chasing them would raise false alarms.
//
// This is a CUTOFF, not a list - a new tab (2026-27, 2027-28, ...) is picked up
// on its own, with no edit to this script. Name new tabs like '2026-27'.
var MIN_BATCH_YEAR  = 2023;

// Real names and addresses live in a SECOND script file, Config.gs, which is
// deliberately not in version control. Copy Config.example.gs into a new file
// called Config.gs in the Apps Script editor and fill it in.
//
// Read it only through the four accessors below. They answer safely when
// Config.gs is absent, so a missing config shows up as selfTest failing rather
// than as letters going out addressed to a raw e-mail address.
function canonMap()      { return (typeof CANON      !== 'undefined') ? CANON      : {}; }
function ccAddress()     { return (typeof CC_TO      !== 'undefined') ? CC_TO      : ''; }
function digestAddress() { return (typeof DIGEST_TO  !== 'undefined') ? DIGEST_TO  : ''; }
function coordinator()   {
  return (typeof COORDINATOR !== 'undefined') ? COORDINATOR : 'The Ph.D. Coordinator';
}
function configLoaded() {
  return typeof CANON !== 'undefined' && typeof CC_TO !== 'undefined' &&
         typeof DIGEST_TO !== 'undefined' && typeof COORDINATOR !== 'undefined';
}

var LAST_WARNINGS = [];   // filled by harvest(), read by the digest

var DEPT = 'Department of Physical Education';
var UNIV = 'Guru Ghasidas Vishwavidyalaya, Bilaspur (C.G.)';


var ROMAN = { I: 1, II: 2, III: 3, IV: 4, V: 5, VI: 6 };
var ORD   = { 1: '1st', 2: '2nd', 3: '3rd', 4: '4th', 5: '5th', 6: '6th' };
var MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July',
              'August', 'September', 'October', 'November', 'December'];

// ---------------------------------------------------------------- date utils
function mkDate(d, m, y) {
  if (y < 100) y += 2000;
  var dt = new Date(y, m - 1, d);
  // reject rolled-over values like 31 February
  if (dt.getDate() !== d || dt.getMonth() !== m - 1) return null;
  return dt;
}

/** Every date-shaped token in a cell, in order. */
function dateTokens(text) {
  var out = [], re = /(\d{1,2})\s*[\/.-]\s*(\d{1,2})\s*[\/.-]\s*(\d{2,4})/g, m;
  while ((m = re.exec(text)) !== null) {
    var dt = mkDate(parseInt(m[1], 10), parseInt(m[2], 10), parseInt(m[3], 10));
    if (dt) out.push(dt);
  }
  return out;
}

/**
 * End date of a period range.
 * Handles '24/01/26- 23/07/26', '30/03/26 - 29/09/26' and
 * '08-12-2026 to 07-06-2027'. Never split on '-': the DD-MM-YYYY form uses it
 * as its own separator. A cell holding only ONE date is an incomplete range
 * (e.g. the malformed '10/05/2024-09/112024') and yields null rather than
 * passing the start date off as the end.
 */
function periodEnd(cell) {
  if (cell === null || cell === undefined) return null;
  if (cell instanceof Date) return null;        // a lone real date, not a range
  var toks = dateTokens(String(cell));
  return toks.length >= 2 ? toks[toks.length - 1] : null;
}

function addMonths(dt, n) {
  var d = new Date(dt.getTime());
  var day = d.getDate();
  d.setDate(1);
  d.setMonth(d.getMonth() + n);
  var last = new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate();
  d.setDate(Math.min(day, last));
  return d;
}

function dayDiff(a, b) {
  var ms = new Date(a.getFullYear(), a.getMonth(), a.getDate()) -
           new Date(b.getFullYear(), b.getMonth(), b.getDate());
  return Math.round(ms / 86400000);
}

function fmt(dt) {
  return ('0' + dt.getDate()).slice(-2) + ' ' + MONTHS[dt.getMonth()] + ' ' + dt.getFullYear();
}

function iso(dt) {
  return Utilities.formatDate(dt, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

// ---------------------------------------------------------------- read sheet
function completedSet(cell) {
  var out = {};
  String(cell || '').toUpperCase().split(/[,\s]+/).forEach(function (t) {
    t = t.replace(/[.,]/g, '');
    if (ROMAN[t]) out[ROMAN[t]] = true;
  });
  return out;
}

/** Pull scholar rows out of every sheet, tolerating repeated header rows. */
function harvest() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var pool = [];

  ss.getSheets().forEach(function (sh) {
    var title = sh.getName();
    if (title === LOG_SHEET) return;
    if (SKIP_SHEETS.indexOf(title) !== -1) return;

    var batchHint = normBatch(title);
    var data = sh.getDataRange().getValues();
    var off = null, batch = batchHint;

    for (var r = 0; r < data.length; r++) {
      var row = data[r].map(function (v) {
        return (v === null || v === undefined) ? '' :
               (v instanceof Date ? iso(v) : String(v).trim());
      });
      var joined = row.join(' | ').toUpperCase();

      if (joined.indexOf('SL.NO.') !== -1) {
        for (var c = 0; c < row.length; c++) {
          if (row[c].toUpperCase() === 'SL.NO.') { off = c; break; }
        }
        continue;
      }

      var bm = normBatch(joined);
      var filled = row.filter(function (t) { return t !== ''; }).length;
      if (bm && filled <= 2) { batch = bm; continue; }

      if (off === null) continue;
      var name  = row[off + 1] || '';
      var email = row[off + 4] || '';
      if (!name || email.indexOf('@') === -1) continue;

      var periods = [];
      for (var i = 0; i < 6; i++) periods.push(row[off + 7 + i] || '');

      pool.push({
        batch: batch, name: name, guide: row[off + 3] || '',
        email: email.toLowerCase(), periods: periods,
        completed: row[off + 13] || '', due: row[off + 14] || '',
        presub: row[off + 15] || '', thesis: row[off + 16] || '',
        viva: row[off + 17] || '', sheet: title
      });
    }
  });

  // one entry per scholar - keep whichever row carries the most usable dates
  var best = {};
  pool.forEach(function (r) {
    var k = r.name.toLowerCase().replace(/[^a-z]/g, '');
    var score = r.periods.filter(function (p) { return periodEnd(p); }).length;
    if (!best[k] || score > best[k]._score) { r._score = score; best[k] = r; }
  });

  var all = Object.keys(best).map(function (k) { return best[k]; });

  // Anything we could not read a batch year from is dropped, but never in
  // silence - an oddly named tab must not make scholars quietly disappear.
  var unknown = all.filter(function (r) { return batchYear(r.batch) === null; });
  LAST_WARNINGS = [];
  if (unknown.length) {
    Logger.log('WARNING: ' + unknown.length + ' scholar(s) have an unreadable ' +
               'batch and were skipped. Check the tab name (expected e.g. 2026-27):');
    unknown.forEach(function (r) {
      var line = r.name + '  [sheet: ' + r.sheet + ', batch: ' +
                 (r.batch || 'none') + ']';
      Logger.log('   ' + line);
      LAST_WARNINGS.push('Skipped, unreadable batch: ' + line);
    });
  }

  return all.filter(function (r) {
    var y = batchYear(r.batch);
    return y !== null && y >= MIN_BATCH_YEAR;
  });
}

/**
 * Starting year of an admission batch, or null.
 * Accepts '2026-27', '2026-2027', '2026 - 27', '2026/27'.
 */
function batchYear(b) {
  var m = /\b(20\d{2})\s*[-\u2013\/]\s*(?:20)?\d{2}\b/.exec(String(b || ''));
  return m ? parseInt(m[1], 10) : null;
}

/** Normalise a batch label to 'YYYY-YY', or null if it is not one. */
function normBatch(s) {
  var y = batchYear(s);
  return y === null ? null : y + '-' + ('0' + ((y + 1) % 100)).slice(-2);
}

/** True once the scholar is beyond the six-monthly RAC cycle. */
function pastRacStage(r) {
  if (String(r.thesis).trim() || String(r.viva).trim()) return true;
  return String(r.presub).toLowerCase().indexOf('complet') !== -1;
}

/** -> { slot, date, basis } or { slot:null, basis:reason } */
function resolveNext(r) {
  if (pastRacStage(r)) {
    var bits = [r.presub, r.thesis, r.viva].filter(function (b) { return String(b).trim(); });
    return { slot: null, date: null, basis: 'past RAC stage (' + bits.join('/') + ')' };
  }

  var ends = r.periods.map(periodEnd);
  var done = completedSet(r.completed);

  var lastIdx = 0;
  for (var i = 1; i <= 6; i++) if (ends[i - 1]) lastIdx = i;

  var nxt = null;
  for (var j = 1; j <= 6; j++) if (!done[j]) { nxt = j; break; }
  if (nxt === null) return { slot: null, date: null, basis: 'all six completed' };

  if (ends[nxt - 1]) return { slot: nxt, date: ends[nxt - 1], basis: 'explicit' };
  if (lastIdx)       return { slot: nxt, date: addMonths(ends[lastIdx - 1], 6 * (nxt - lastIdx)),
                              basis: 'projected' };
  return { slot: null, date: null, basis: 'no dates in sheet' };
}

// ---------------------------------------------------------------- ledger
function logSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(LOG_SHEET);
    sh.appendRow(['key', 'last sent (yyyy-mm-dd)', 'supervisor', 'scholar', 'kind']);
    sh.hideSheet();
  }
  return sh;
}

function readLedger(sh) {
  var out = {}, v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) if (v[i][0]) out[v[i][0]] = String(v[i][1]);
  return out;
}

function dueAgain(ledger, key, today, every) {
  var last = ledger[key];
  if (!last) return true;
  if (every === null) return false;
  var p = last.split('-');
  return dayDiff(today, new Date(+p[0], +p[1] - 1, +p[2])) >= every;
}

// ---------------------------------------------------------------- compose
function buildBody(sup, up, od, today) {
  var both = up.length > 0 && od.length > 0;
  var L = ['Respected ' + sup + ',', '',
           'This is a reminder from the ' + DEPT + ', ' + UNIV + ', regarding the ' +
           'six-monthly progress presentation (RAC) of the research scholars working ' +
           'under your supervision.', ''];

  if (up.length) {
    L.push((both ? 'A. ' : '') + 'PRESENTATION(S) DUE WITHIN THE NEXT ' + LEAD_DAYS + ' DAYS', '');
    up.forEach(function (s) {
      L.push('   ' + s.name + ' (Batch ' + s.batch + ')');
      L.push('      ' + ORD[s.slot] + ' six-monthly presentation - due on ' + fmt(s.date));
      L.push('');
    });
    L.push('   You are requested to ensure that the scholar(s) named above submit the',
           '   six-monthly progress report and remain present for the RAC presentation',
           '   on the scheduled date.', '');
  }

  if (od.length) {
    L.push((both ? 'B. ' : '') + 'PRESENTATION(S) ALREADY OVERDUE', '');
    od.forEach(function (s) {
      L.push('   ' + s.name + ' (Batch ' + s.batch + ')');
      L.push('      ' + ORD[s.slot] + ' six-monthly presentation - was due on ' +
             fmt(s.date) + ' (' + dayDiff(today, s.date) + ' days overdue)');
      if (String(s.due).trim()) L.push('      Departmental record: ' + s.due);
      L.push('');
    });
    L.push('   Kindly arrange for the pending presentation(s) to be completed at the',
           '   earliest and intimate the Department so that the records may be updated.', '');
  }

  L.push('The status above is drawn from the departmental register of research scholars.',
         'If any entry does not match your record, please inform the Department so that',
         'it can be corrected.', '', 'With regards,', '', coordinator(), DEPT, UNIV);
  return L.join('\n');
}

// ---------------------------------------------------------------- main
function runReminders() {
  var today  = new Date();
  var target = new Date(today.getTime()); target.setDate(target.getDate() + LEAD_DAYS);

  var sh = logSheet();
  var ledger = readLedger(sh);
  var groups = {};

  harvest().forEach(function (r) {
    var res = resolveNext(r);
    if (!res.date) return;
    var rec = { name: r.name, batch: r.batch || '?', email: r.email,
                guide: r.guide, due: r.due, slot: res.slot, date: res.date };
    var key = r.email + '|' + r.name + '|' + iso(res.date);
    var delta = dayDiff(res.date, today);

    if (delta >= 0 && delta <= LEAD_DAYS) {
      if (dueAgain(ledger, key + '|up', today, null)) {
        (groups[r.email] = groups[r.email] || { up: [], od: [] }).up.push(rec);
      }
    } else if (delta < -GRACE_DAYS) {
      if (dueAgain(ledger, key + '|od', today, OVERDUE_EVERY)) {
        (groups[r.email] = groups[r.email] || { up: [], od: [] }).od.push(rec);
      }
    }
  });

  var emails = Object.keys(groups);
  if (!emails.length) {
    Logger.log('Nothing due on ' + iso(today) + '.');
    return;
  }

  var sent = 0;
  emails.sort().forEach(function (addr) {
    var g = groups[addr];
    // A supervisor new to the register will not be in CANON, so fall back to
    // the name the sheet carries - never greet a professor by e-mail address.
    var sup = canonMap()[addr] || guideName(g) || addr;
    var byDate = function (a, b) { return a.date - b.date; };
    g.up.sort(byDate); g.od.sort(byDate);

    var subject = g.up.length
      ? 'Reminder: Six-monthly (RAC) presentation due ' + fmt(g.up[0].date)
      : 'Reminder: Pending six-monthly (RAC) presentation(s)';
    var body = buildBody(sup, g.up, g.od, today);
    var opts = { name: 'Ph.D. Section, ' + DEPT };
    var cc = ccAddress();
    if (cc) opts.cc = cc;

    if (DRY_RUN) {
      GmailApp.createDraft(addr, '[DRAFT] ' + subject, body, opts);
    } else {
      GmailApp.sendEmail(addr, subject, body, opts);
    }

    var stamp = iso(today), rows = [];
    g.up.forEach(function (s) {
      rows.push([addr + '|' + s.name + '|' + iso(s.date) + '|up', stamp, sup, s.name, 'upcoming']);
    });
    g.od.forEach(function (s) {
      rows.push([addr + '|' + s.name + '|' + iso(s.date) + '|od', stamp, sup, s.name, 'overdue']);
    });
    rows.forEach(function (row) { sh.appendRow(row); });

    sent++;
    Logger.log((DRY_RUN ? 'DRAFTED  ' : 'SENT     ') + addr +
               '  upcoming=' + g.up.length + ' overdue=' + g.od.length);
  });

  Logger.log((DRY_RUN ? 'Drafted ' : 'Sent ') + sent + ' reminder(s) on ' + iso(today) + '.');
}

// ---------------------------------------------------------------- helpers
/** Safe check: logs every scholar's next RAC date, touches no mail. */
function previewSchedule() {
  var today = new Date();
  Logger.log('Run date: ' + iso(today));
  var rows = harvest().map(function (r) {
    var res = resolveNext(r);
    return { r: r, res: res, d: res.date ? dayDiff(res.date, today) : null };
  });
  rows.sort(function (a, b) {
    if (a.d === null) return 1;
    if (b.d === null) return -1;
    return a.d - b.d;
  });
  rows.forEach(function (x) {
    Logger.log([
      (x.r.batch || '?'), x.r.name,
      (canonMap()[x.r.email] || x.r.guide),
      x.res.slot ? ORD[x.res.slot] : '-',
      x.res.date ? iso(x.res.date) : '-',
      x.d === null ? '-' : (x.d + 'd'),
      x.res.basis
    ].join('  |  '));
  });
}

/** Run once with DRY_RUN = true to authorise and inspect the drafts. */
function testRun() {
  Logger.log('DRY_RUN is ' + DRY_RUN);
  runReminders();
}

/** Install the daily trigger. Safe to re-run: clears its own old triggers. */
function installTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'runReminders') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('runReminders').timeBased().everyDays(1).atHour(9).create();
  Logger.log('Daily trigger installed for ~09:00 ' + Session.getScriptTimeZone());
}

/**
 * One-off repair: the six-monthly START dates in slots 3-6 of the per-year
 * sheets were filled by dragging, so the start year never incremented
 * (e.g. '08-12-2026' four times over). END dates are correct, so reminders
 * were never wrong - but the register reads wrong.
 *
 * Rule: slot N starts the day after slot N-1 ends. END dates are left alone.
 * Run `fixStartDates` with DO_WRITE false first to see what it would change.
 */
var FIX_TARGETS = { '2024-25': [2, 3], '2025-26': [3, 13] };  // sheet -> [firstRow, lastRow]

function fixStartDates() { fixStartDatesImpl(true); }
function previewStartDateFix() { fixStartDatesImpl(false); }

function fixStartDatesImpl(doWrite) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var changed = 0;

  Object.keys(FIX_TARGETS).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) { Logger.log('sheet not found: ' + name); return; }
    var rows = FIX_TARGETS[name];

    for (var r = rows[0]; r <= rows[1]; r++) {
      var prevEnd = null;
      for (var c = 8; c <= 13; c++) {               // H..M = 1st..6th
        var cell = sh.getRange(r, c);
        var txt = String(cell.getValue() || '');
        var toks = txt.match(DATE_TOKEN_G());
        if (!toks || toks.length < 2) { prevEnd = null; continue; }

        var start = parseToken(toks[0]), end = parseToken(toks[toks.length - 1]);
        if (!start || !end) { prevEnd = null; continue; }

        if (prevEnd) {
          var want = new Date(prevEnd.getTime());
          want.setDate(want.getDate() + 1);
          if (want.getTime() !== start.getTime()) {
            var repl = sameShape(toks[0], want);
            var out = txt.replace(toks[0], repl);
            Logger.log((doWrite ? 'FIX  ' : 'would fix  ') + name + ' r' + r +
                       ' slot' + (c - 7) + '  ' + txt + '   ->   ' + out);
            if (doWrite) cell.setValue(out);
            changed++;
          }
        }
        prevEnd = end;
      }
    }
  });
  Logger.log((doWrite ? 'Corrected ' : 'Would correct ') + changed + ' cell(s).');
}

function DATE_TOKEN_G() { return /\d{1,2}\s*[\/.-]\s*\d{1,2}\s*[\/.-]\s*\d{2,4}/g; }

function parseToken(s) {
  var m = String(s).match(/^(\d{1,2})\s*[\/.-]\s*(\d{1,2})\s*[\/.-]\s*(\d{2,4})$/);
  if (!m) return null;
  return mkDate(parseInt(m[1], 10), parseInt(m[2], 10), parseInt(m[3], 10));
}

/** Render dt with the separator and year width of the sample token. */
function sameShape(sample, dt) {
  var sep = sample.indexOf('-') !== -1 ? '-' : (sample.indexOf('/') !== -1 ? '/' : '-');
  var parts = sample.split(sep);
  var yr = parts[parts.length - 1].trim();
  var y = yr.length === 4 ? String(dt.getFullYear())
                          : ('0' + (dt.getFullYear() % 100)).slice(-2);
  return ('0' + dt.getDate()).slice(-2) + sep + ('0' + (dt.getMonth() + 1)).slice(-2) + sep + y;
}

/**
 * Best name for a supervisor from the grouped rows: the longest spelling the
 * sheet gives, cleaned up. Returns '' when the sheet has no name at all.
 */
function guideName(g) {
  var names = [];
  [].concat(g.up || [], g.od || []).forEach(function (x) {
    var n = String(x.guide || '').replace(/\s+/g, ' ').trim();
    if (n) names.push(n);
  });
  if (!names.length) return '';
  names.sort(function (a, b) { return b.length - a.length; });
  return names[0];
}

/**
 * Checks the batch and salutation helpers without touching Gmail.
 * Safe to run at any time, including with DRY_RUN = false.
 */
function selfTest() {
  var fails = 0;
  function eq(got, want, label) {
    var good = String(got) === String(want);
    if (!good) fails++;
    Logger.log((good ? 'ok   ' : 'FAIL ') + label +
               '  got=' + got + '  want=' + want);
  }
  function ok(cond, label) {
    if (!cond) fails++;
    Logger.log((cond ? 'ok   ' : 'FAIL ') + label);
  }

  eq(batchYear('2026-27'),       2026, "batchYear('2026-27')");
  eq(batchYear('2026-2027'),     2026, "batchYear('2026-2027')");
  eq(batchYear('2026 - 27'),     2026, "batchYear('2026 - 27')");
  eq(batchYear('New Admissions'), null, "batchYear('New Admissions')");
  eq(normBatch('2026-2027'),  '2026-27', "normBatch('2026-2027')");
  eq(normBatch('2029-2030'),  '2029-30', "normBatch('2029-2030')");
  eq(normBatch('Master'),         null,  "normBatch('Master')");

  eq(guideName({ up: [{ guide: 'Dr.  A  Kumar' }], od: [] }),
     'Dr. A Kumar', 'guideName collapses spaces');
  eq(guideName({ up: [{ guide: 'Dr. A Kumar' }], od: [{ guide: 'Dr. Ashok Kumar' }] }),
     'Dr. Ashok Kumar', 'guideName prefers the fuller spelling');
  eq(guideName({ up: [{ guide: '' }], od: [] }), '', 'guideName with no name');

  // the cutoff itself
  eq(batchYear('2022-23') >= MIN_BATCH_YEAR, false, '2022-23 excluded');
  eq(batchYear('2023-24') >= MIN_BATCH_YEAR, true,  '2023-24 included');
  eq(batchYear('2031-32') >= MIN_BATCH_YEAR, true,  '2031-32 included');

  // settings, so a mis-paste into the editor cannot go unnoticed
  eq(DRY_RUN,         false,                'DRY_RUN (false = really sends)');
  eq(LEAD_DAYS,       15,                   'LEAD_DAYS');
  eq(MIN_BATCH_YEAR,  2023,                 'MIN_BATCH_YEAR');
  ok(configLoaded(), 'Config.gs is loaded (CANON, CC_TO, DIGEST_TO, COORDINATOR)');
  ok(/@/.test(ccAddress()), 'CC_TO looks like an address');
  ok(/@/.test(digestAddress()), 'DIGEST_TO looks like an address');
  ok(Object.keys(canonMap()).length > 0, 'CANON has at least one supervisor');

  Logger.log(fails ? (fails + ' CHECK(S) FAILED') : 'all checks passed');
}

/**
 * Monthly status note, sent on the 1st.
 *
 * A system that sends nothing looks exactly like a system that has died. This
 * note is the difference: if it stops arriving, something is wrong. It also
 * saves anyone having to open the sheet to see what is coming.
 */
function monthlyDigest() {
  var d = buildDigest();
  if (DRY_RUN) {
    GmailApp.createDraft(digestAddress(), '[DRAFT] ' + d.subject, d.body);
    Logger.log('DRY_RUN - digest drafted, not sent.');
  } else {
    GmailApp.sendEmail(digestAddress(), d.subject, d.body);
    Logger.log('Digest sent to ' + digestAddress());
  }
  Logger.log(d.body);
}

/**
 * Builds the digest text. Kept separate from monthlyDigest so that the preview
 * cannot send, and so no "preview" flag is passed as an argument - a time-driven
 * trigger calls its handler WITH an event object, which any such flag would
 * read as true, and the real note would never go out.
 */
function buildDigest() {
  var today = new Date();
  var first = new Date(today.getFullYear(), today.getMonth(), 1);
  var prevEnd = new Date(first.getTime() - 86400000);
  var pY = prevEnd.getFullYear(), pM = prevEnd.getMonth();
  var MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July',
                'August', 'September', 'October', 'November', 'December'];

  // --- what went out last calendar month, from the ledger
  var sh = logSheet();
  var vals = sh.getDataRange().getValues();
  var lastMonth = [];
  for (var i = 1; i < vals.length; i++) {
    var d = String(vals[i][1] || '').split('-');
    if (d.length !== 3) continue;
    if (+d[0] === pY && +d[1] - 1 === pM) {
      lastMonth.push({ date: vals[i][1], sup: vals[i][2], scholar: vals[i][3],
                       kind: vals[i][4] });
    }
  }
  lastMonth.sort(function (a, b) { return String(a.date) < String(b.date) ? -1 : 1; });

  // --- where the register stands right now
  var rows = harvest();
  var warnings = LAST_WARNINGS.slice();
  var overdue = [], upcoming = [], undated = [];

  rows.forEach(function (r) {
    var res = resolveNext(r);
    if (!res.date) { undated.push(r.name + '  (' + res.basis + ')'); return; }
    var delta = dayDiff(res.date, today);
    var rec = { name: r.name, batch: r.batch, slot: res.slot, date: res.date,
                guide: canonMap()[r.email] || r.guide, days: delta };
    if (delta < -GRACE_DAYS) overdue.push(rec); else if (delta >= 0) upcoming.push(rec);
  });
  var byDate = function (a, b) { return a.date - b.date; };
  overdue.sort(byDate); upcoming.sort(byDate);

  // --- compose
  var L = [];
  L.push('RAC reminder system - monthly status, ' + MONTHS[today.getMonth()] + ' ' +
         today.getFullYear(), '');
  L.push('This note goes out on the 1st of every month. A system that sends nothing');
  L.push('looks the same as one that has stopped working - if this note ever fails to');
  L.push('arrive, please assume something has broken and have it checked.', '');

  L.push('--- SENT IN ' + MONTHS[pM].toUpperCase() + ' ' + pY + ' ---');
  if (!lastMonth.length) {
    L.push('   Nothing fell due, so no reminders were sent.');
  } else {
    L.push('   ' + lastMonth.length + ' reminder line(s):');
    lastMonth.forEach(function (x) {
      L.push('   ' + x.date + '  ' + x.sup + '  ->  ' + x.scholar + '  (' + x.kind + ')');
    });
  }
  L.push('');

  L.push('--- OVERDUE NOW ---');
  if (!overdue.length) {
    L.push('   None. Every presentation so far is marked complete.');
  } else {
    overdue.forEach(function (r) {
      L.push('   ' + fmt(r.date) + '  ' + r.name + ' (' + r.batch + '), ' +
             ORD[r.slot] + ' RAC - ' + (-r.days) + ' days late');
      L.push('        supervisor: ' + r.guide);
    });
    L.push('   These are being chased every ' + OVERDUE_EVERY + ' days until the');
    L.push('   register is marked complete.');
  }
  L.push('');

  L.push('--- NEXT DUE ---');
  if (!upcoming.length) {
    L.push('   Nothing scheduled ahead. If that looks wrong, the six-monthly');
    L.push('   periods may be missing from the sheet.');
  } else {
    var d0 = iso(upcoming[0].date);
    var wave = upcoming.filter(function (r) { return iso(r.date) === d0; });
    var warn = new Date(upcoming[0].date.getTime());
    warn.setDate(warn.getDate() - LEAD_DAYS);
    L.push('   ' + fmt(upcoming[0].date) + ' - ' + wave.length + ' scholar(s), ' +
           ORD[wave[0].slot] + ' RAC.');
    L.push('   Their supervisors will be written to on ' + fmt(warn) + '.');
    if (upcoming.length > wave.length) {
      L.push('   (' + (upcoming.length - wave.length) + ' more scholar(s) fall due later.)');
    }
  }
  L.push('');

  L.push('--- REGISTER HEALTH ---');
  L.push('   ' + rows.length + ' scholar(s) tracked, admission batches ' +
         MIN_BATCH_YEAR + '-' + ((MIN_BATCH_YEAR + 1) % 100) + ' onward.');
  if (undated.length) {
    L.push('   ' + undated.length + ' scholar(s) have no usable six-monthly dates:');
    undated.forEach(function (t) { L.push('      ' + t); });
  }
  if (warnings.length) {
    warnings.forEach(function (w) { L.push('   ' + w); });
  }
  if (!undated.length && !warnings.length) L.push('   No problems found.');
  L.push('');

  L.push('Settings: remind ' + LEAD_DAYS + ' days ahead; a presentation is called');
  L.push('overdue ' + GRACE_DAYS + ' days after its date, then chased every ' +
         OVERDUE_EVERY + ' days.');
  L.push('Sent automatically by the Ph.D. reminder script. Nobody needs to reply.');

  return {
    subject: 'RAC reminder system - monthly status, ' + MONTHS[today.getMonth()] +
             ' ' + today.getFullYear() +
             (overdue.length ? '  (' + overdue.length + ' overdue)' : ''),
    body: L.join('\n')
  };
}

/** Safe: logs the digest. Writes no draft and sends no mail. */
function previewDigest() {
  var d = buildDigest();
  Logger.log('SUBJECT: ' + d.subject);
  Logger.log(d.body);
}

/** Run once: monthly status note on the 1st, around 09:00. */
function installDigestTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'monthlyDigest') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('monthlyDigest')
    .timeBased().onMonthDay(1).atHour(9).inTimezone('Asia/Kolkata').create();
  Logger.log('Monthly digest trigger installed for the 1st, ~09:00 Asia/Kolkata');
}

/** Wipe the dedupe ledger so the next run treats everything as fresh. */
function clearLedger() {
  var sh = logSheet();
  var n = sh.getLastRow();
  if (n > 1) sh.deleteRows(2, n - 1);
  Logger.log('Ledger cleared (' + Math.max(0, n - 1) + ' row(s) removed).');
}

function removeTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'runReminders') ScriptApp.deleteTrigger(t);
  });
  Logger.log('Trigger removed.');
}
