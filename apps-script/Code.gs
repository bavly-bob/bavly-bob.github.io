// Tasks API + reminder job. Paste into the Sheet's Apps Script editor (Extensions > Apps Script).
// Project Settings > Time zone and File > Settings > Time zone must both be Africa/Cairo
// (setupTrigger checks). Not deployed with the site.

const TZ = 'Africa/Cairo';
const SHEET = 'Tasks';
const MAIL_TO = 'bavlypeter84@gmail.com';
const SITE_URL = ''; // fill in the Vercel URL after the first deploy
const LEAD_MIN = 120;   // default reminder lead for timed tasks
const LATE_MIN = 360;   // never remind more than 6h past due
const DATE_RE = /^\d{4}-\d{2}-\d{2}$/;
const TIME_RE = /^([01]\d|2[0-3]):[0-5]\d$/;
const LEAD_RULE = 'Column J: blank or not a number = 120 min before due; a number 0 or more = that many min before; ' +
  'a negative number = never remind. Date-only tasks remind at 09:00 unless J is negative. ' +
  'No due date, done, or notified_at set = no reminder.';

// ---------- API ----------

// GET answers only ping, with no key, so the probe can check reachability. Everything else is a POST
// with the key in the body, so the key never lands in a URL, browser history or proxy log.
function doGet(e) {
  const action = e && e.parameter ? e.parameter.action : '';
  return out(action === 'ping' ? { ok: true, version: 1 } : { ok: false, error: 'invalid' });
}

function doPost(e) {
  const raw = e && e.postData ? e.postData.contents : '';
  if (Utilities.newBlob(raw).getBytes().length > 4096) return out({ ok: false, error: 'invalid' });
  let p;
  try { p = JSON.parse(raw); } catch (err) { return out({ ok: false, error: 'invalid' }); }
  try {
    return out(handle(p || {}));
  } catch (err) {
    console.error('api failed: ' + (err && err.stack || err));
    return out({ ok: false, error: 'server' });
  }
}

function handle(p) {
  const key = PropertiesService.getScriptProperties().getProperty('WRITE_KEY');
  if (!key || p.key !== key) return { ok: false, error: 'unauthorized' };
  switch (p.action) {
    case 'ping': return { ok: true, version: 1 };
    case 'list': return { ok: true, tasks: readRows().map(r => r.task) };
    case 'add': case 'set_done': case 'delete': return write(p);
  }
  return { ok: false, error: 'invalid' };
}

function write(p) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: false, error: 'locked' };
  try {
    const sh = sheet(), now = isoNow();
    if (p.action === 'add') {
      const t = {
        id: Utilities.getUuid(), title: str(p.title), course: str(p.course),
        due_date: str(p.due_date), due_time: str(p.due_time), done: false,
        notes: str(p.notes), updated_at: now, notified_at: '',
      };
      if (!t.title || t.title.length > 200 || !validDate(t.due_date) || (t.due_time && !TIME_RE.test(t.due_time))) {
        return { ok: false, error: 'invalid' };
      }
      const r = sh.getLastRow() + 1;
      // Plain-text format first, so Sheets does not turn "2026-12-07" into a date.
      sh.getRangeList([`A${r}:E${r}`, `G${r}:I${r}`]).setNumberFormat('@');
      sh.getRange(r, 1, 1, 9).setValues([[t.id, t.title, t.course, t.due_date, t.due_time, false, t.notes, now, '']]);
      return { ok: true, task: t };
    }
    const found = findTask(p.id);
    if (!found) return { ok: false, error: 'not_found' };
    // Instinct edits the sheet directly, outside this lock, so a row can move between the read above and
    // the write below. Re-check the id at that row; if it moved, report locked and the page retries once.
    if (!idAt(sh, found.row, p.id)) return { ok: false, error: 'locked' };
    if (p.action === 'delete') {
      sh.deleteRow(found.row);
      return { ok: true, deleted: true };
    }
    if (typeof p.done !== 'boolean') return { ok: false, error: 'invalid' };
    sh.getRange(found.row, 6).setValue(p.done);
    sh.getRange(found.row, 8).setNumberFormat('@').setValue(now);
    found.task.done = p.done;
    found.task.updated_at = now;
    return { ok: true, task: found.task };
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}

// ---------- Sheet access ----------

function sheet() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET);
  if (!sh) throw new Error(`No tab named "${SHEET}" in this spreadsheet. Rename the tab back, or change SHEET in Code.gs.`);
  return sh;
}

function readRows() {
  return parseRows(sheet().getDataRange().getValues());
}

// [{row, lead, task}] for every row it can parse; bad rows are skipped, not fatal. Row 1 is the header.
function parseRows(vals) {
  const rows = [];
  for (let i = 1; i < vals.length; i++) {
    const v = vals[i];
    const task = {
      id: str(v[0]), title: str(v[1]), course: str(v[2]),
      due_date: cell(v[3], 'yyyy-MM-dd'), due_time: cell(v[4], 'HH:mm'),
      done: v[5] === true || String(v[5]).trim().toUpperCase() === 'TRUE',
      notes: str(v[6]),
      updated_at: cell(v[7], "yyyy-MM-dd'T'HH:mm:ssXXX"),
      notified_at: cell(v[8], "yyyy-MM-dd'T'HH:mm:ssXXX"),
    };
    if (!task.id || !validDate(task.due_date) || (task.due_time && !TIME_RE.test(task.due_time))) continue;
    rows.push({ row: i + 1, lead: v[9], task });
  }
  return rows;
}

function findTask(id) {
  return readRows().find(x => x.task.id === id);
}

function idAt(sh, row, id) {
  return str(sh.getRange(row, 1).getValue()) === id;
}

// Someone typing into the sheet can still produce a real Date cell; read it back as Cairo text.
// Correct only while the spreadsheet's own time zone is also Cairo, which setupTrigger checks.
function cell(v, fmt) {
  return v instanceof Date ? Utilities.formatDate(v, TZ, fmt) : str(v);
}

function str(v) { return v == null ? '' : String(v).trim(); }

function validDate(d) {
  if (d === '') return true;
  if (!DATE_RE.test(d)) return false;
  const dt = new Date(d + 'T00:00:00Z');
  return !isNaN(dt) && dt.toISOString().slice(0, 10) === d; // rejects 2026-02-31
}

function isoNow() {
  return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ssXXX");
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- Reminders ----------

// Real instant (ms) of a Cairo wall-clock date and time. The offset comes from the tz database via
// Utilities.formatDate, so it is +02:00 or +03:00 as Cairo's DST rules say, never hard-coded.
function cairoMs(date, time) {
  const naive = Date.UTC(+date.slice(0, 4), +date.slice(5, 7) - 1, +date.slice(8, 10), +time.slice(0, 2), +time.slice(3, 5));
  const off = ms => {
    const m = Utilities.formatDate(new Date(ms), TZ, 'XXX').match(/([+-])(\d\d):(\d\d)/);
    return (m[1] === '-' ? -1 : 1) * (+m[2] * 60 + +m[3]) * 60000;
  };
  return naive - off(naive - off(naive)); // second pass settles times next to a DST change
}

// Rule: see LEAD_RULE. lead: raw column J value. now: epoch ms. hour: current Cairo hour (0-23).
function shouldRemind(t, lead, now, hour) {
  if (t.done || !t.due_date || t.notified_at) return false;
  const n = typeof lead === 'number' && isFinite(lead) ? lead : LEAD_MIN; // text and booleans mean default
  if (n < 0) return false; // explicit off switch
  if (hour >= 23 || hour < 7) return false; // quiet hours: the 07:00 run sends it if still in the window
  const due = cairoMs(t.due_date, t.due_time || '23:59');
  const at = t.due_time ? due - n * 60000 : cairoMs(t.due_date, '09:00');
  return now >= at && now < due + LATE_MIN * 60000;
}

function dueText(t) {
  const day = Utilities.formatDate(new Date(t.due_date + 'T12:00:00Z'), 'UTC', 'EEE d MMM'); // calendar date only
  return t.due_time ? `${day}, ${t.due_time}` : day;
}

const isQuotaError = err => /too many times|quota|limit exceeded/i.test(String(err));

// Trigger entry point. Logs a clear message on failure, then rethrows so Google's trigger-failure email still arrives.
function sendDueReminders() {
  try {
    remindNow();
  } catch (err) {
    console.error('sendDueReminders failed: ' + (err && err.stack || err));
    throw err;
  }
}

// Delivery is at-least-once, not exactly-once. notified_at is written only after MailApp returns, so if
// that write fails, the row cannot be found again, or the run is killed between the send and the write,
// the next run emails the same task again. A duplicate email is the accepted failure; a missed one is not.
function remindNow() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return console.warn('sendDueReminders: lock busy, skipping this run');
  try {
    const sh = sheet(), now = new Date(), nowMs = now.getTime();
    const hour = +Utilities.formatDate(now, TZ, 'H');
    let sent = 0;
    for (const r of readRows()) {
      if (!shouldRemind(r.task, r.lead, nowMs, hour)) continue;
      // Instinct edits the sheet without this lock: re-read the row right before sending, in case it was
      // ticked, reminded or deleted since the first read.
      const cur = findTask(r.task.id);
      if (!cur || !shouldRemind(cur.task, cur.lead, nowMs, hour)) continue;
      const t = cur.task, when = dueText(t);
      try {
        MailApp.sendEmail(MAIL_TO, `[Task] ${t.title} due ${when}`, [
          t.title,
          t.course && `Course: ${t.course}`,
          `Due: ${when} (Cairo)`,
          t.notes && `Notes: ${t.notes}`,
          SITE_URL,
        ].filter(Boolean).join('\n'));
      } catch (err) {
        console.error('reminder send failed for ' + t.id + ': ' + err); // notified_at stays empty, next run retries
        if (isQuotaError(err)) { console.error('mail quota reached, stopping this run'); break; }
        continue;
      }
      sent++;
      try {
        // The send took time and the row may have moved: find it by id again before writing.
        const after = findTask(t.id);
        if (!after || !idAt(sh, after.row, t.id)) { console.warn('task ' + t.id + ' moved or vanished after send; notified_at not written'); continue; }
        sh.getRange(after.row, 9).setNumberFormat('@').setValue(isoNow());
        SpreadsheetApp.flush();
      } catch (err) {
        console.error('notified_at write failed for ' + t.id + ' (may email again): ' + err);
      }
    }
    Logger.log('sendDueReminders: sent ' + sent + '. ' + LEAD_RULE);
  } finally {
    lock.releaseLock();
  }
}

// ---------- One-time setup (run from the editor) ----------

function checkTimezones() {
  const ss = SpreadsheetApp.getActive().getSpreadsheetTimeZone(), sc = Session.getScriptTimeZone();
  if (ss !== TZ || sc !== TZ) {
    throw new Error(`Both time zones must be ${TZ}. Spreadsheet (File > Settings): ${ss}. Script (Project Settings): ${sc}.`);
  }
}

function setupKey() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('WRITE_KEY')) return Logger.log('WRITE_KEY already set; change it in Script Properties to rotate.');
  props.setProperty('WRITE_KEY', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''));
  Logger.log('WRITE_KEY created. Copy it from Project Settings > Script Properties.');
}

function setupTrigger() {
  checkTimezones();
  sheet(); // fails now, with a clear message, if the Tasks tab is missing
  if (ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'sendDueReminders')) return Logger.log('Trigger exists.');
  ScriptApp.newTrigger('sendDueReminders').timeBased().everyMinutes(15).create();
  Logger.log('Trigger created.');
}

// Self-check for the reminder rules and row lookup. Run from the editor; sends nothing, touches no sheet.
function testReminders() {
  const t = o => Object.assign({ done: false, due_date: '2026-12-07', due_time: '', notified_at: '' }, o);
  const at = (d, h) => [cairoMs(d, h), +h.slice(0, 2)]; // [now ms, Cairo hour]
  const cases = [
    [t({ due_time: '14:00' }), '', at('2026-12-07', '12:00'), true],                    // exactly 2h before
    [t({ due_time: '14:01' }), '', at('2026-12-07', '12:00'), false],                   // not yet
    [t({ due_time: '16:00' }), 240, at('2026-12-07', '12:00'), true],                   // column J override
    [t({ due_time: '14:00', notified_at: 'x' }), '', at('2026-12-07', '12:00'), false], // already sent
    [t({ due_time: '14:00', done: true }), '', at('2026-12-07', '12:00'), false],       // done
    [t({ due_date: '' }), '', at('2026-12-07', '12:00'), false],                        // no date
    [t({}), '', at('2026-12-07', '09:00'), true],                                       // date-only: 09:00
    [t({}), '', at('2026-12-07', '08:59'), false],
    [t({ due_time: '23:59' }), '', at('2026-12-07', '22:00'), true],                    // 23:59 is due at 21:59, before quiet hours
    [t({ due_time: '10:00' }), '', at('2026-12-07', '16:00'), false],                   // 6h past due
    // Quiet hours: due 05:00, so the reminder falls due at 03:00. Held overnight, sent by the 07:00 run
    // (2h past due), and dropped once the task is 6h past due.
    [t({ due_date: '2026-12-08', due_time: '05:00' }), '', at('2026-12-08', '03:00'), false],
    [t({ due_date: '2026-12-08', due_time: '05:00' }), '', at('2026-12-08', '06:45'), false],
    [t({ due_date: '2026-12-08', due_time: '05:00' }), '', at('2026-12-08', '07:00'), true],
    [t({ due_date: '2026-12-08', due_time: '05:00' }), '', at('2026-12-08', '11:00'), false],
    // DST starts 2027-04-30 00:00 (clocks jump to 01:00). Due 08:00 (+03:00) minus 600 min is 21:00 the
    // evening before (+02:00): 10 real hours, not the 11 wall-clock hours a fixed offset would give.
    [t({ due_date: '2027-04-30', due_time: '08:00' }), 600, at('2027-04-29', '21:00'), true],
    [t({ due_date: '2027-04-30', due_time: '08:00' }), 600, at('2027-04-29', '20:59'), false],
    // Column J off switch: a negative number silences timed and date-only rows alike.
    [t({ due_time: '14:00' }), -1, at('2026-12-07', '13:00'), false],
    [t({}), -1, at('2026-12-07', '09:00'), false],
    // Column J must be a real number: numeric text and booleans fall back to the 120-min default.
    [t({ due_time: '14:00' }), '300', at('2026-12-07', '10:00'), false],
    [t({ due_time: '14:00' }), '-1', at('2026-12-07', '12:00'), true],
    [t({ due_time: '14:00' }), true, at('2026-12-07', '12:00'), true],
  ];
  cases.forEach(([task, lead, [now, hour], want], i) => {
    if (shouldRemind(task, lead, now, hour) !== want) throw new Error('testReminders case ' + i + ' failed');
  });
  // Blank lead = 120 min: silent at 121 min before due, reminds at 120.
  const due14 = t({ due_time: '14:00' });
  if (shouldRemind(due14, '', ...at('2026-12-07', '11:59')) || !shouldRemind(due14, '', ...at('2026-12-07', '12:00'))) throw new Error('blank lead');
  // Exactly once: the run writes notified_at after sending, so the next run (same minute) sends nothing.
  const once = t({ due_time: '14:00' }), [n1, h1] = at('2026-12-07', '12:30');
  if (!shouldRemind(once, '', n1, h1)) throw new Error('first run');
  once.notified_at = '2026-12-07T12:30:00+02:00';
  if (shouldRemind(once, '', n1, h1)) throw new Error('second run');
  // Row re-find: a row inserted above the task during a send shifts it down, and the lookup by id follows it.
  const head = ['id', 'title', 'course', 'due_date', 'due_time', 'done', 'notes', 'updated_at', 'notified_at', 'remind_lead_min'];
  const rowOf = (vals, id) => (parseRows(vals).find(x => x.task.id === id) || {}).row;
  const vals = [head, ['a', 'A', '', '2026-12-07', '', false, '', '', '', ''], ['b', 'B', '', '2026-12-07', '14:00', false, '', '', '', '']];
  if (rowOf(vals, 'b') !== 3) throw new Error('find before insert');
  vals.splice(1, 0, ['new', 'N', '', '', '', false, '', '', '', '']);
  if (rowOf(vals, 'b') !== 4) throw new Error('re-find after insert');
  vals.splice(2, 1); // row 'a' deleted
  if (rowOf(vals, 'b') !== 3 || rowOf(vals, 'a') !== undefined) throw new Error('re-find after delete');
  if (cairoMs('2026-12-07', '12:00') !== Date.UTC(2026, 11, 7, 10)) throw new Error('winter offset');
  if (cairoMs('2027-07-01', '12:00') !== Date.UTC(2027, 6, 1, 9)) throw new Error('summer offset');
  if (dueText(t({ due_date: '2026-12-18', due_time: '23:59' })) !== 'Fri 18 Dec, 23:59') throw new Error('dueText');
  Logger.log('testReminders: all ' + cases.length + ' cases and the row re-find checks pass. ' + LEAD_RULE);
}
