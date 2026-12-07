const API = document.body.dataset.api;
const TZ = 'Africa/Cairo';
const KEY = 'tasks.key', CACHE = 'tasks.cache';
const $ = s => document.querySelector(s);
const SECTIONS = [['overdue', 'Overdue'], ['today', 'Today'], ['tomorrow', 'Tomorrow'], ['week', 'Next 7 days'], ['later', 'Later'], ['done', 'Done']];
let tasks = null; // null = no successful load and no cache, so the page never claims "Nothing open."
let loadedAt = 0; // when the list in `tasks` was last fetched

// ---------- Cairo time ----------

const cairoFmt = new Intl.DateTimeFormat('en-CA', { timeZone: TZ, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23' });
const naive = (d, t) => Date.UTC(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8, 10), +t.slice(0, 2), +t.slice(3, 5));

// Cairo wall clock of an instant, as ['YYYY-MM-DD', 'HH:MM'].
function cairoWall(ms) {
  const p = Object.fromEntries(cairoFmt.formatToParts(new Date(ms)).map(x => [x.type, x.value]));
  return [`${p.year}-${p.month}-${p.day}`, `${p.hour}:${p.minute}`];
}

// Real instant of a Cairo date and time. The offset comes from the browser's tz database, so DST is right.
function cairoMs(d, t) {
  const n = naive(d, t);
  const off = ms => naive(...cairoWall(ms)) - (ms - (ms % 60000));
  return n - off(n - off(n)); // second pass settles times next to a DST change
}

const dayLabel = d => new Date(d + 'T12:00:00Z').toLocaleDateString('en-GB', { timeZone: 'UTC', weekday: 'short', day: 'numeric', month: 'short' });
const clock = ms => new Date(ms).toLocaleTimeString('en-US', { timeZone: TZ, hour: 'numeric', minute: '2-digit' });
const hm = ms => new Date(ms).toLocaleTimeString('en-GB', { timeZone: TZ, hour: '2-digit', minute: '2-digit' });

function dur(m) {
  if (m < 60) return `${m}m`;
  if (m < 1440) return `${Math.floor(m / 60)}h` + (m % 60 ? ` ${m % 60}m` : '');
  const h = Math.floor((m % 1440) / 60);
  return `${Math.floor(m / 1440)}d` + (h ? ` ${h}h` : '');
}

// now: epoch ms (whole minute); today: Cairo date 'YYYY-MM-DD'.
function describe(t, now, today) {
  const date = t.due_date, time = date ? t.due_time : '';
  if (!date) return { sec: t.done ? 'done' : 'later', text: 'No date' };
  const due = cairoMs(date, time || '23:59');
  const full = dayLabel(date) + (time ? `, ${time}` : '');
  if (t.done) return { sec: 'done', text: full };
  if (due < now) return { sec: 'overdue', text: `${full}, overdue by ${dur(Math.round((now - due) / 60000))}`, overdue: true };
  const diff = (naive(date, '00:00') - naive(today, '00:00')) / 864e5; // calendar days, unaffected by DST
  if (diff === 0) return { sec: 'today', text: time ? `Today, ${time}, in ${dur(Math.round((due - now) / 60000))}` : 'Today' };
  if (diff === 1) return { sec: 'tomorrow', text: 'Tomorrow' + (time ? `, ${time}` : '') };
  if (diff <= 7) return { sec: 'week', text: full };
  return { sec: 'later', text: dayLabel(date) };
}

// Due date, then time (blank last in its day), then title; no date sorts last.
const sortKey = t => (t.due_date || '9999-99-99') + (t.due_date && t.due_time || '99:99');
const byDue = (a, b) => sortKey(a.t).localeCompare(sortKey(b.t)) || a.t.title.localeCompare(b.t.title);
const byDoneNewest = (a, b) => (Date.parse(b.t.updated_at) || 0) - (Date.parse(a.t.updated_at) || 0);

// ---------- Rendering ----------

function render() {
  const now = Date.now() - (Date.now() % 60000), today = cairoWall(now)[0], groups = {};
  (tasks || []).forEach(t => { const d = describe(t, now, today); (groups[d.sec] ||= []).push({ t, ...d }); });
  const lists = $('#lists');
  lists.replaceChildren();
  for (const [sec, name] of SECTIONS) {
    const items = groups[sec];
    if (!items) continue;
    items.sort(sec === 'done' ? byDoneNewest : byDue);
    const box = document.createElement(sec === 'done' ? 'details' : 'section');
    const head = document.createElement(sec === 'done' ? 'summary' : 'h2');
    head.textContent = `${name} (${items.length})`;
    const ul = document.createElement('ul');
    ul.append(...items.map(row));
    box.append(head, ul);
    lists.append(box);
  }
  $('#empty').hidden = !tasks || tasks.some(t => !t.done);
}

function row({ t, text, overdue }) {
  const li = $('#rowTpl').content.firstElementChild.cloneNode(true);
  const mark = () => li.classList.toggle('overdue', !!overdue && !cb.checked);
  const cb = li.querySelector('input');
  cb.checked = t.done;
  mark();
  cb.onchange = async () => { mark(); await tick(t, cb); mark(); };
  li.querySelector('.title').textContent = t.title;
  const chip = li.querySelector('.chip');
  if (t.course) chip.textContent = t.course; else chip.remove();
  li.querySelector('.due').textContent = text;
  const bell = li.querySelector('.bell');
  const sent = Date.parse(t.notified_at);
  if (t.notified_at) {
    bell.textContent = '🔔 reminder' + (isNaN(sent) ? '' : ` ${hm(sent)}`);
    bell.title = 'Reminder email sent';
  } else bell.remove();
  li.querySelector('.del').onclick = () => del(t);
  return li;
}

function banner(msg, retry) {
  $('#bannerText').textContent = msg;
  $('#retry').hidden = !retry;
  $('#banner').hidden = false;
}
const hideBanner = () => { $('#banner').hidden = true; };

function fail(res, what) {
  if (res.error === 'unauthorized') return; // key screen already shown
  banner(res.error === 'locked' ? 'Busy, try again in a second.' : res.error === 'offline' ? `${what}: no connection.` : `${what}.`);
}

// Keeps the offline copy in step with every successful write, so a deleted task cannot come back from cache.
function saveCache() {
  if (loadedAt) localStorage.setItem(CACHE, JSON.stringify({ at: loadedAt, tasks }));
}

// ---------- API ----------
// Every call is a POST with the key in the body, so the key never appears in a URL.

async function call(body, retried) {
  let res;
  try {
    const r = await fetch(API, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ key: localStorage.getItem(KEY), ...body }) });
    res = await r.json();
  } catch {
    res = { ok: false, error: navigator.onLine ? 'network' : 'offline' };
  }
  if (res.error === 'unauthorized') askKey('That key was not accepted');
  if (res.error === 'locked' && !retried) {
    banner('Busy, try again in a second.');
    await new Promise(r => setTimeout(r, 1000));
    return call(body, true);
  }
  return res;
}

async function load() {
  if (!localStorage.getItem(KEY)) return askKey('');
  $('#keyScreen').hidden = true;
  $('#app').hidden = false;
  const res = await call({ action: 'list' });
  if (res.error === 'unauthorized') return;
  if (res.ok) {
    tasks = res.tasks;
    loadedAt = Date.now();
    saveCache();
    $('#updated').textContent = `Updated ${clock(loadedAt)}`;
    hideBanner();
  } else {
    const why = res.error === 'offline' ? 'No connection.' : res.error === 'locked' ? 'Busy, try again in a second.' : 'Could not load the list.';
    const cached = JSON.parse(localStorage.getItem(CACHE) || 'null');
    if (cached) {
      tasks = cached.tasks;
      loadedAt = cached.at;
      $('#updated').textContent = `Updated ${clock(cached.at)}`;
      banner(`${why} Showing the last saved copy from ${clock(cached.at)}.`);
    } else banner(why, true);
  }
  render();
}

async function tick(t, cb) {
  const done = cb.checked;
  cb.disabled = true;
  const res = await call({ action: 'set_done', id: t.id, done });
  cb.disabled = false;
  if (res.ok) {
    Object.assign(t, res.task); // stays in place until the next load moves it
    saveCache();
    hideBanner();
  } else {
    cb.checked = !done;
    fail(res, 'The change was not saved');
  }
}

async function del(t) {
  if (!confirm('Delete this task?')) return;
  const res = await call({ action: 'delete', id: t.id });
  if (res.ok || res.error === 'not_found') { // not_found: already gone from the sheet
    tasks = tasks.filter(x => x !== t);
    saveCache();
    hideBanner();
    render();
  } else fail(res, 'The task was not deleted');
}

function askKey(msg) {
  localStorage.removeItem(KEY);
  localStorage.removeItem(CACHE);
  tasks = null;
  loadedAt = 0;
  $('#keyMsg').textContent = msg;
  $('#app').hidden = true;
  $('#keyScreen').hidden = false;
  $('#keyInput').focus();
}

// ---------- Wiring ----------

$('#keyScreen').onsubmit = e => {
  e.preventDefault();
  localStorage.setItem(KEY, $('#keyInput').value.trim());
  $('#keyInput').value = '';
  load();
};

// A time means nothing without a date, so the time field only opens once a date is set.
const addForm = $('#add'), f = addForm.elements;
function syncTime() {
  f.time.disabled = !f.date.value;
  if (!f.date.value) f.time.value = '';
}
addForm.addEventListener('input', syncTime);

addForm.onsubmit = async e => {
  e.preventDefault();
  const btn = addForm.querySelector('button');
  btn.disabled = true;
  const res = await call({ action: 'add', title: f.title.value.trim(), course: f.course.value.trim(), due_date: f.date.value, due_time: f.date.value ? f.time.value : '', notes: '' });
  btn.disabled = false;
  if (res.ok) {
    (tasks ||= []).push(res.task);
    saveCache();
    addForm.reset();
    syncTime();
    hideBanner();
    render();
    f.title.focus();
  } else fail(res, 'The task was not added');
};

$('#refresh').onclick = load;
$('#retry').onclick = load;
document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'visible' && localStorage.getItem(KEY)) load();
});
load();
