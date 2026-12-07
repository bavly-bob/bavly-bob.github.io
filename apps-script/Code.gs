// Tasks API + reminder job. Paste into the Sheet's Apps Script editor (Extensions > Apps Script).
// Project Settings > Time zone must be Africa/Cairo. Not deployed with the site.

const TZ = 'Africa/Cairo';
const SHEET = 'Tasks';
const MAIL_TO = 'bavlypeter84@gmail.com';
const SITE_URL = ''; // fill in the Vercel URL after the first deploy
const LEAD_MIN = 120;   // default reminder lead for timed tasks
const LATE_MIN = 360;   // never remind more than 6h past due
const DATE_RE = /^\d{4}-\d{2}-\d{2}$/;
const TIME_RE = /^([01]\d|2[0-3]):[0-5]\d$/;

// ---------- API ----------

function doGet(e) {
  return handle(e.parameter || {});
}

function doPost(e) {
  const raw = e.postData ? e.postData.contents : '';
  if (Utilities.newBlob(raw).getBytes().length > 4096) return out({ ok: false, error: 'invalid' });
  let p;
  try { p = JSON.parse(raw); } catch (err) { return out({ ok: false, error: 'invalid' }); }
  return handle(p || {});
}

function handle(p) {
  const key = PropertiesService.getScriptProperties().getProperty('WRITE_KEY');
  if (!key || p.key !== key) return out({ ok: false, error: 'unauthorized' });
  switch (p.action) {
    case 'ping': return out({ ok: true, version: 1 });
    case 'list': return out({ ok: true, tasks: readRows().map(r => r.task) });
    case 'add': case 'set_done': case 'delete': return out(write(p));
  }
  return out({ ok: false, error: 'invalid' });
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
    const found = readRows().find(x => x.task.id === p.id);
    if (!found) return { ok: false, error: 'not_found' };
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
  return SpreadsheetApp.getActive().getSheetByName(SHEET);
}

// Returns [{row, lead, task}] for every row it can parse; bad rows are skipped, not fatal.
function readRows() {
  const sh = sheet(), tz = sh.getParent().getSpreadsheetTimeZone();
  const vals = sh.getDataRange().getValues();
  const rows = [];
  for (let i = 1; i < vals.length; i++) {
    const v = vals[i];
    const task = {
      id: str(v[0]), title: str(v[1]), course: str(v[2]),
      due_date: cell(v[3], tz, 'yyyy-MM-dd'), due_time: cell(v[4], tz, 'HH:mm'),
      done: v[5] === true || String(v[5]).trim().toUpperCase() === 'TRUE',
      notes: str(v[6]),
      updated_at: cell(v[7], tz, "yyyy-MM-dd'T'HH:mm:ssXXX"),
      notified_at: cell(v[8], tz, "yyyy-MM-dd'T'HH:mm:ssXXX"),
    };
    if (!task.id || !validDate(task.due_date) || (task.due_time && !TIME_RE.test(task.due_time))) continue;
    rows.push({ row: i + 1, lead: v[9], task });
  }
  return rows;
}

// Someone typing into the sheet can still produce a real Date cell; read it back as text.
function cell(v, tz, fmt) {
  return v instanceof Date ? Utilities.formatDate(v, tz, fmt) : str(v);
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

const LEAD_RULE = 'Column J: blank = 120 min before due; 0 or more = that many min before; negative = never remind. ' +
  'Date-only tasks remind at 09:00 unless J is negative. No due date, done, or notified_at set = no reminder.';

// Rule: see LEAD_RULE. now: epoch ms; hour: the current Cairo hour (0-23).
function shouldRemind(t, lead, now, hour) {
  if (t.done || !t.due_date || t.notified_at) return false;
  const n = lead === '' || lead == null ? NaN : Number(lead);
  if (n < 0) return false; // explicit off switch
  if (hour >= 23 || hour < 7) return false; // quiet hours: the 07:00 run sends it if still in the window
  const due = cairoMs(t.due_date, t.due_time || '23:59');
  const at = t.due_time ? due - (isFinite(n) ? n : LEAD_MIN) * 60000 : cairoMs(t.due_date, '09:00');
  return now >= at && now < due + LATE_MIN * 60000;
}

function dueText(t) {
  const day = Utilities.formatDate(new Date(t.due_date + 'T12:00:00Z'), 'UTC', 'EEE d MMM'); // calendar date only
  return t.due_time ? `${day}, ${t.due_time}` : day;
}

function sendDueReminders() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    const sh = sheet(), now = new Date();
    const hour = +Utilities.formatDate(now, TZ, 'H');
    let sent = 0;
    readRows().forEach(r => {
      const t = r.task;
      if (!shouldRemind(t, r.lead, now.getTime(), hour)) return;
      try {
        const when = dueText(t);
        MailApp.sendEmail(MAIL_TO, `[Task] ${t.title} due ${when}`, [
          t.title,
          t.course && `Course: ${t.course}`,
          `Due: ${when} (Cairo)`,
          t.notes && `Notes: ${t.notes}`,
          SITE_URL,
        ].filter(Boolean).join('\n'));
        sh.getRange(r.row, 9).setNumberFormat('@').setValue(isoNow());
        SpreadsheetApp.flush();
        sent++;
      } catch (err) {
        console.error('reminder failed for ' + t.id + ': ' + err); // left empty, next run retries
      }
    });
    Logger.log('sendDueReminders: sent ' + sent + '. ' + LEAD_RULE);
  } finally {
    lock.releaseLock();
  }
}

// ---------- One-time setup (run from the editor) ----------

function setupKey() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('WRITE_KEY')) return Logger.log('WRITE_KEY already set; change it in Script Properties to rotate.');
  props.setProperty('WRITE_KEY', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''));
  Logger.log('WRITE_KEY created. Copy it from Project Settings > Script Properties.');
}

function setupTrigger() {
  if (ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'sendDueReminders')) return Logger.log('Trigger exists.');
  ScriptApp.newTrigger('sendDueReminders').timeBased().everyMinutes(15).create();
  Logger.log('Trigger created.');
}

// Self-check for the reminder rules. Run from the editor; sends nothing.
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
    [t({ due_time: '23:59' }), '', at('2026-12-07', '22:00'), true],                    // before quiet hours
    [t({ due_time: '23:59' }), '', at('2026-12-07', '23:15'), false],                   // quiet hours
    [t({ due_time: '23:59' }), '', at('2026-12-08', '07:00'), false],                   // held, >6h past: dropped
    [t({ due_date: '2026-12-08', due_time: '02:00' }), '', at('2026-12-08', '07:00'), true], // held, sent 07:00
    [t({ due_time: '10:00' }), '', at('2026-12-07', '16:00'), false],                   // 6h past due
    // DST starts 2027-04-30 00:00 (clocks jump to 01:00). Due 08:00 (+03:00) minus 600 min is 21:00 the
    // evening before (+02:00): 10 real hours, not the 11 wall-clock hours a fixed offset would give.
    [t({ due_date: '2027-04-30', due_time: '08:00' }), 600, at('2027-04-29', '21:00'), true],
    [t({ due_date: '2027-04-30', due_time: '08:00' }), 600, at('2027-04-29', '20:59'), false],
    // Column J off switch: a negative lead silences timed and date-only rows alike.
    [t({ due_time: '14:00' }), -1, at('2026-12-07', '13:00'), false],
    [t({}), -1, at('2026-12-07', '09:00'), false],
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
  if (cairoMs('2026-12-07', '12:00') !== Date.UTC(2026, 11, 7, 10)) throw new Error('winter offset');
  if (cairoMs('2027-07-01', '12:00') !== Date.UTC(2027, 6, 1, 9)) throw new Error('summer offset');
  if (dueText(t({ due_date: '2026-12-18', due_time: '23:59' })) !== 'Fri 18 Dec, 23:59') throw new Error('dueText');
  Logger.log('testReminders: all ' + cases.length + ' cases pass. ' + LEAD_RULE);
}
