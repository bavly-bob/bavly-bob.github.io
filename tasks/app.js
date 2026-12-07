const API = document.body.dataset.api;
const TZ = 'Africa/Cairo';
const KEY = 'tasks.key', CACHE = 'tasks.cache';
const $ = s => document.querySelector(s);
const SECTIONS = [['overdue', 'Overdue'], ['today', 'Today'], ['tomorrow', 'Tomorrow'], ['week', 'Next 7 days'], ['later', 'Later'], ['done', 'Done']];
let tasks = null; // null = never loaded and no cache

// ---------- Cairo time ----------
// All due maths uses Cairo wall-clock minutes (a "naive" UTC timestamp), so the device timezone never matters.

const cairoParts = new Intl.DateTimeFormat('en-CA', { timeZone: TZ, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23' });
const mins = (d, t) => Date.UTC(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8, 10), +t.slice(0, 2), +t.slice(3, 5)) / 60000;

function cairoNow() {
  const p = Object.fromEntries(cairoParts.formatToParts(new Date()).map(x => [x.type, x.value]));
  return mins(`${p.year}-${p.month}-${p.day}`, `${p.hour}:${p.minute}`);
}

const dayLabel = m => new Date(m * 60000).toLocaleDateString('en-GB', { timeZone: 'UTC', weekday: 'short', day: 'numeric', month: 'short' });
const clock = ms => new Date(ms).toLocaleTimeString('en-US', { timeZone: TZ, hour: 'numeric', minute: '2-digit' });
const hm = ms => new Date(ms).toLocaleTimeString('en-GB', { timeZone: TZ, hour: '2-digit', minute: '2-digit' });

function dur(m) {
  if (m < 60) return `${m}m`;
  if (m < 1440) return `${Math.floor(m / 60)}h` + (m % 60 ? ` ${m % 60}m` : '');
  const h = Math.floor((m % 1440) / 60);
  return `${Math.floor(m / 1440)}d` + (h ? ` ${h}h` : '');
}

function describe(t, now) {
  const date = t.due_date, time = date ? t.due_time : '';
  if (!date) return { sec: t.done ? 'done' : 'later', text: 'No date' };
  const due = mins(date, time || '23:59');
  const full = dayLabel(due) + (time ? `, ${time}` : '');
  if (t.done) return { sec: 'done', text: full };
  if (due < now) return { sec: 'overdue', text: `${full}, overdue by ${dur(now - due)}`, overdue: true };
  const diff = Math.floor(due / 1440) - Math.floor(now / 1440);
  if (diff === 0) return { sec: 'today', text: time ? `Today, ${time}, in ${dur(due - now)}` : 'Today' };
  if (diff === 1) return { sec: 'tomorrow', text: 'Tomorrow' + (time ? `, ${time}` : '') };
  if (diff <= 7) return { sec: 'week', text: full };
  return { sec: 'later', text: dayLabel(due) };
}

// Due date, then time (blank last in its day), then title; no date sorts last.
const sortKey = t => (t.due_date || '9999-99-99') + (t.due_date && t.due_time || '99:99');
const byDue = (a, b) => sortKey(a.t).localeCompare(sortKey(b.t)) || a.t.title.localeCompare(b.t.title);
const byDoneNewest = (a, b) => (Date.parse(b.t.updated_at) || 0) - (Date.parse(a.t.updated_at) || 0);

// ---------- Rendering ----------

function render() {
  const now = cairoNow(), groups = {};
  (tasks || []).forEach(t => { const d = describe(t, now); (groups[d.sec] ||= []).push({ t, ...d }); });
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
  li.classList.toggle('overdue', !!overdue);
  const cb = li.querySelector('input');
  cb.checked = t.done;
  cb.onchange = () => tick(t, cb);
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

// ---------- API ----------

async function call(body, retried) {
  const key = localStorage.getItem(KEY);
  let res;
  try {
    const r = body
      ? await fetch(API, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ key, ...body }) })
      : await fetch(`${API}?action=list&key=${encodeURIComponent(key)}`);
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
  const res = await call();
  if (res.error === 'unauthorized') return;
  if (res.ok) {
    tasks = res.tasks;
    const at = Date.now();
    localStorage.setItem(CACHE, JSON.stringify({ at, tasks }));
    $('#updated').textContent = `Updated ${clock(at)}`;
    hideBanner();
  } else {
    const why = res.error === 'offline' ? 'No connection.' : 'Could not load the list.';
    const cached = JSON.parse(localStorage.getItem(CACHE) || 'null');
    if (cached) {
      tasks = cached.tasks;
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
    hideBanner();
    render();
  } else fail(res, 'The task was not deleted');
}

function askKey(msg) {
  localStorage.removeItem(KEY);
  localStorage.removeItem(CACHE);
  tasks = null;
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

$('#add').onsubmit = async e => {
  e.preventDefault();
  const f = e.target.elements, btn = e.target.querySelector('button');
  btn.disabled = true;
  const res = await call({ action: 'add', title: f.title.value.trim(), course: f.course.value.trim(), due_date: f.date.value, due_time: f.time.value, notes: '' });
  btn.disabled = false;
  if (res.ok) {
    (tasks ||= []).push(res.task);
    e.target.reset();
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
