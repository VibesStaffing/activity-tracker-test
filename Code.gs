// Vibes Daily Activity Tracker - TEST / DEMO data service (Google Apps Script)
// Owner: Samir Haidar (Samir@vibes.ae). Stores the tracker's demo data in THIS spreadsheet only.
// It only READS the live Projects 2027 sheet and the Team Schedule 2027 sheet (never writes to them).
// PINs are kept only as hashes in Script Properties.
const SS = SpreadsheetApp.getActive();
const TZ = 'Asia/Dubai';
const PROJ_SS = '1l_d1xu3hIZ5UicX6Rvcrf5ZMenyBoSjX8GQHKOkOpeM'; // Vibes Projects 2027 (read only)
const SCHED_SS = '1TXfEYbRwfMbYlVe1jclZMPlb5bdozESMWpWePfL3DHs'; // Vibes Team Schedule 2027 (read only)
const EH = ['ID', 'Work date', 'Person', 'Division', 'Start', 'End', 'Minutes', 'Project ID', 'Project', 'Category', 'Task', 'Status', 'Recorded by', 'Added next day', 'Created', 'Updated', 'Device', 'Data (do not edit)'];
const PLH = ['Key', 'Person', 'Division', 'Work date', 'Submitted', 'On time', 'Tasks', 'Planned minutes', 'Data (do not edit)'];
const AH = ['Date & time', 'By', 'Action', 'Person', 'Work date', 'Details', 'Device'];
const CH = ['Name', 'Value (do not edit)'];
const DEF_CATS = ['Calls & meetings', 'Client follow-up', 'Staff booking & scheduling', 'Recruitment & sourcing', 'Costing & budget', 'Onsite / event operations', 'Admin & reporting', 'Other'];
const DEF_ASSIGN = ['Faisal Khurshid Ali', 'Zaid Almatloob', 'Elena Nechushkina', 'Ahmad Saaydoun', 'Katrina Ramos', 'Alaa Abdulkhalik'];
const TH = ['ID', 'Assigned to', 'Division', 'Task', 'Project', 'Team project', 'Due', 'Priority', 'Status', 'Assigned by', 'Created', 'Updated', 'Data (do not edit)'];
const GH = ['ID', 'Team project', 'Linked project', 'From', 'To', 'Members', 'Lead', 'Created by', 'Status', 'Data (do not edit)'];
const MH = ['ID', 'Date & time', 'By', 'To', 'On', 'Comment', 'Seen', 'Data (do not edit)'];
const DIVS = ['FOH AUH', 'FOH DXB', 'HO', 'Hospitality', 'TA'];

function sheet_(name, head) {
  let s = SS.getSheetByName(name);
  if (!s) {
    s = SS.insertSheet(name); s.appendRow(head); s.setFrozenRows(1);
    s.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#0b0b0b').setFontColor('#ffffff');
  }
  return s;
}
function setupSheets() {
  sheet_('Entries', EH); sheet_('Plans', PLH); sheet_('Tasks', TH); sheet_('Team projects', GH); sheet_('Comments', MH); sheet_('Audit log', AH); sheet_('Settings', CH);
  const d = SS.getSheetByName('Sheet1'); if (d && SS.getSheets().length > 4) SS.deleteSheet(d);
}
function hash_(p) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'vibes-tracker-test:' + String(p))); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() { return out_({ ok: true, app: 'vibes-tracker-test' }); }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function hm_(d) { return Utilities.formatDate(d || new Date(), TZ, 'HH:mm'); }
function stamp_(d) { return Utilities.formatDate(d || new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss"); }
function isDate_(v) { return /^\d{4}-\d{2}-\d{2}$/.test(String(v || '')); }
function isHM_(v) { return /^([01]\d|2[0-3]):[0-5]\d$/.test(String(v || '')); }
function mins_(a, b) { if (!isHM_(a) || !isHM_(b)) return 0; const x = (+b.slice(0, 2) * 60 + +b.slice(3)) - (+a.slice(0, 2) * 60 + +a.slice(3)); return x < 0 ? x + 1440 : x; }
function addDays_(d, n) { const t = new Date(d + 'T12:00:00Z'); t.setUTCDate(t.getUTCDate() + n); return t.toISOString().slice(0, 10); }
function dayDiff_(a, b) { return Math.round((new Date(b + 'T12:00:00Z') - new Date(a + 'T12:00:00Z')) / 864e5); }
function str_(v, n) { return String(v == null ? '' : v).slice(0, n); }

// ---------- Settings ----------
function readCfg_() {
  const v = sheet_('Settings', CH).getDataRange().getValues(); const c = {};
  for (let i = 1; i < v.length; i++) { try { c[v[i][0]] = JSON.parse(v[i][1]); } catch (e) {} }
  return { cats: Array.isArray(c.cats) && c.cats.length ? c.cats : DEF_CATS, due: isHM_(c.due) ? c.due : '09:00', off: c.off || {}, habits: Array.isArray(c.habits) ? c.habits : [], assign: Array.isArray(c.assign) ? c.assign : DEF_ASSIGN };
}
function writeCfg_(k, val) {
  const s = sheet_('Settings', CH); const v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) { if (v[i][0] === k) { s.getRange(i + 1, 2).setValue(JSON.stringify(val)); return; } }
  s.appendRow([k, JSON.stringify(val)]);
}

// ---------- Read-only feeds from the live apps ----------
function staff_() {
  const c = CacheService.getScriptCache(); const hit = c.get('staff'); if (hit) return JSON.parse(hit);
  let list = [];
  try {
    const v = SpreadsheetApp.openById(SCHED_SS).getSheetByName('Settings').getDataRange().getValues();
    for (let i = 1; i < v.length; i++) if (v[i][0] === 'staff') { list = JSON.parse(v[i][1]); break; }
  } catch (e) {}
  const t = today_();
  list = (list || []).filter(p => p && p.name && p.on !== false && !(p.to && p.to < t))
    .map(p => ({ id: str_(p.id, 30), name: str_(p.name, 80), div: str_(p.div, 30), pos: str_(p.pos, 60), type: p.type === 'Temporary' ? 'Temporary' : 'Full time' }));
  c.put('staff', JSON.stringify(list), 600);
  return list;
}
function people_() {
  const cfg = readCfg_();
  return staff_().map(p => Object.assign({}, p, { track: DIVS.indexOf(p.div) >= 0 && cfg.off[p.id] !== true }));
}
function projects_() {
  const c = CacheService.getScriptCache(); const hit = c.get('proj'); if (hit) return JSON.parse(hit);
  const out = []; const t = today_(); const lo = addDays_(t, -21), hi = addDays_(t, 21);
  const d = v => Object.prototype.toString.call(v) === '[object Date]' ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : str_(v, 10);
  try {
    const v = SpreadsheetApp.openById(PROJ_SS).getSheetByName('Projects').getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      const r = v[i]; if (!r[0]) continue;
      const st = d(r[6]), en = d(r[7]) || st, status = str_(r[2], 30);
      if (/cancel|lost/i.test(status)) continue;
      if (st && (en < lo || st > hi)) continue;
      out.push({ id: str_(r[0], 20), div: str_(r[1], 20), name: str_(r[3], 70), client: str_(r[4], 50), from: st, to: en });
    }
  } catch (e) {}
  out.sort((a, b) => (a.from || '').localeCompare(b.from || '') || a.name.localeCompare(b.name));
  const list = out.slice(0, 400);
  c.put('proj', JSON.stringify(list), 600);
  return list;
}

// ---------- Data ----------
function readEntries_(from, to) {
  const v = sheet_('Entries', EH).getDataRange().getValues(); const res = [];
  for (let i = 1; i < v.length; i++) {
    if (!v[i][17]) continue;
    try { const e = JSON.parse(v[i][17]); e.row = i + 1; if (e.st === 'running' || (e.date >= from && e.date <= to)) res.push(e); } catch (x) {}
  }
  return res;
}
function findEntry_(id) {
  const s = sheet_('Entries', EH); const n = s.getLastRow(); if (n < 2) return null;
  const ids = s.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) {
    const e = JSON.parse(s.getRange(i + 2, 18).getValue() || '{}'); e.row = i + 2; return e;
  }
  return null;
}
function entryRow_(e) {
  return [e.id, e.date, e.who, e.div || '', e.start || '', e.end || '', e.mins || 0, e.proj || '', e.projName || '', e.cat || '', e.task || '',
    e.st || '', e.src === 'timer' ? 'Live timer' : 'Typed', e.late ? ('Yes (+' + e.late + ' day' + (e.late > 1 ? 's' : '') + ')') : '', e.created || '', e.updated || '', e.dev || '',
    JSON.stringify(Object.assign({}, e, { row: undefined }))];
}
function putEntry_(e) {
  const s = sheet_('Entries', EH); const row = e.row; delete e.row;
  if (row) s.getRange(row, 1, 1, EH.length).setValues([entryRow_(e)]); else s.appendRow(entryRow_(e));
}
// generic sheets where the last column holds the JSON record and column A the ID
function readJ_(name, head) {
  const v = sheet_(name, head).getDataRange().getValues(); const res = []; const k = head.length - 1;
  for (let i = 1; i < v.length; i++) { if (!v[i][k]) continue; try { const o = JSON.parse(v[i][k]); o.row = i + 1; res.push(o); } catch (x) {} }
  return res;
}
function putJ_(name, head, o, rowFn) {
  const s = sheet_(name, head); const row = o.row; delete o.row; const vals = rowFn(o).concat([JSON.stringify(o)]);
  if (row) s.getRange(row, 1, 1, head.length).setValues([vals]); else s.appendRow(vals);
}
const taskRow_ = t => [t.id, t.to, t.div || '', t.title, t.projName || '', t.teamName || '', t.due + (t.dueTime ? ' ' + t.dueTime : ''), t.prio === 'urgent' ? 'Urgent' : 'Normal', t.st, t.by, t.created, t.updated];
const teamRow_ = g => [g.id, g.name, g.projName || '', g.from, g.to, (g.members || []).join(', '), g.lead || '', g.by, g.closed ? 'Closed' : 'Active'];
const comRow_ = c => [c.id, c.t, c.by, c.to, (c.refType === 'task' ? 'Task: ' : 'Activity: ') + (c.refTitle || ''), c.text, c.seen || ''];
function stripRow_(a) { return a.map(o => { delete o.row; return o; }); }
function readPlans_(from, to) {
  const v = sheet_('Plans', PLH).getDataRange().getValues(); const res = [];
  for (let i = 1; i < v.length; i++) { if (!v[i][8]) continue; try { const p = JSON.parse(v[i][8]); if (p.date >= from && p.date <= to) res.push(p); } catch (x) {} }
  return res;
}
function audit_(by, action, who, date, det, dev) { sheet_('Audit log', AH).appendRow([new Date(), by || '', action, who || '', date ? "'" + date : '', str_(det, 500), str_(dev, 40)]); }
function readAudit_(from, to) {
  const v = sheet_('Audit log', AH).getDataRange().getValues(); const res = [];
  for (let i = Math.max(1, v.length - 3000); i < v.length; i++) {
    const isD = x => Object.prototype.toString.call(x) === '[object Date]';
    const t = isD(v[i][0]) ? stamp_(v[i][0]) : String(v[i][0]); const d = t.slice(0, 10);
    const wd = isD(v[i][4]) ? Utilities.formatDate(v[i][4], TZ, 'yyyy-MM-dd') : String(v[i][4] || '').replace(/^'/, '');
    if ((d >= from && d <= to) || (wd && wd >= from && wd <= to)) res.push({ t: t, by: v[i][1], a: v[i][2], who: v[i][3], date: wd, det: String(v[i][5]), dev: String(v[i][6]) });
  }
  return res.slice(-1500);
}
function cleanEntry_(x, cats) {
  const e = {
    date: isDate_(x.date) ? x.date : today_(), start: isHM_(x.start) ? x.start : '', end: isHM_(x.end) ? x.end : '',
    proj: str_(x.proj, 20), projName: str_(x.projName, 80), cat: cats.indexOf(x.cat) >= 0 ? x.cat : 'Other', task: str_(x.task, 200),
    st: ['done', 'progress', 'paused'].indexOf(x.st) >= 0 ? x.st : 'done', urgent: !!x.urgent, note: str_(x.note, 300)
  };
  e.mins = e.start && e.end ? mins_(e.start, e.end) : Math.max(0, Math.min(1440, Number(x.mins) || 0));
  return e;
}
function newId_() { return 'E' + Date.now().toString(36) + Math.floor(Math.random() * 1296).toString(36); }

// ---------- Demo sample data ----------
function seed_(by) {
  const ppl = people_().filter(p => p.track); const pr = projects_(); const cats = readCfg_().cats;
  const t = today_(); const rows = [], plans = [];
  const pick = a => a[Math.floor(Math.random() * a.length)];
  const fmt = m => ('0' + Math.floor(m / 60) % 24).slice(-2) + ':' + ('0' + m % 60).slice(-2);
  const projFor = div => { const l = pr.filter(p => p.div === div); return l.length ? l : (pr.length ? pr : [{ id: '', name: 'Internal' }]); };
  const tasks = ['Follow up with client', 'Book staff for the shift', 'Send the briefing pack', 'Check attendance sheet', 'Update the costing', 'Call supervisors', 'Interview candidates', 'Prepare the budget', 'Encode staff on Staffwise', 'Reply to client email'];
  for (let back = 4; back >= 0; back--) {
    const date = addDays_(t, -back); const dow = new Date(date + 'T12:00:00Z').getUTCDay();
    ppl.forEach((p, pi) => {
      if (dow === 0 && pi % 4) return; // a few people on Sunday
      if ((pi + back) % 9 === 0) return; // someone without entries each day
      const pl = projFor(p.div); const items = [];
      const lateP = (pi + back) % 5 === 0, noPlan = (pi + back) % 7 === 0;
      let m = 8 * 60 + 40 + (pi % 5) * 7; const end = back === 0 ? Math.min(hm2m_(hm_()), 18 * 60) : 18 * 60 + (pi % 3) * 50;
      let k = 0;
      while (m < end - 20 && k < 7) {
        const len = 25 + ((pi * 7 + k * 13 + back * 5) % 6) * 20; const pj = pick(pl); const cat = pick(cats.slice(0, cats.length - 1));
        const urgent = (pi + k + back) % 11 === 0; const typed = (pi + k) % 4 === 0; const nextDay = back > 0 && (pi + k + back) % 13 === 0;
        const s = fmt(m), e = fmt(Math.min(m + len, end));
        const created = nextDay ? addDays_(date, 1) + 'T08:4' + (k % 10) + ':00' : date + 'T' + (typed ? fmt(Math.min(m + len + 15, 23 * 60 + 50)) : e) + ':00';
        const running = back === 0 && m + len >= end && k > 0 && pi % 3 === 0;
        rows.push({
          id: newId_() + pi + k, date: date, who: p.name, div: p.div, start: s, end: running ? '' : e, mins: running ? 0 : mins_(s, e), proj: pj.id, projName: pj.name, cat: urgent ? cats[0] : cat,
          task: pick(tasks), st: running ? 'running' : 'done', urgent: urgent, src: typed || nextDay ? 'typed' : 'timer', late: nextDay ? 1 : 0, created: created, updated: created, dev: 'demo', demo: 1
        });
        if (!urgent && items.length < 5) items.push({ proj: pj.id, projName: pj.name, cat: cat, task: pick(tasks), est: len });
        m += len + (k === 2 ? 45 : 5); k++;
      }
      if (!noPlan && items.length) plans.push({ who: p.name, div: p.div, date: date, items: items, sub: date + 'T' + (lateP ? '10:1' + (pi % 10) : '08:' + (30 + pi % 29)) + ':00', ontime: !lateP, demo: 1 });
    });
  }
  const s = sheet_('Entries', EH); if (rows.length) s.getRange(s.getLastRow() + 1, 1, rows.length, EH.length).setValues(rows.map(entryRow_));
  const q = sheet_('Plans', PLH); if (plans.length) q.getRange(q.getLastRow() + 1, 1, plans.length, PLH.length).setValues(plans.map(planRow_));
  // sample team project + assigned tasks + comments
  const auh = ppl.filter(p => p.div === 'FOH AUH'); const pj = projFor('FOH AUH')[0] || { id: '', name: 'Internal' };
  const tasksOut = [];
  if (auh.length >= 3) {
    const mem = auh.slice(0, 4).map(p => p.name); const g = { id: 'G' + newId_(), name: (pj.name || 'Special project') + ' – setup week', proj: pj.id, projName: pj.name, from: addDays_(t, -1), to: addDays_(t, 4), members: mem, lead: mem[0], note: 'Sample team project', by: 'Samir Haidar', created: t + 'T08:00:00', updated: t + 'T08:00:00', demo: 1 };
    putJ_('Team projects', GH, g, teamRow_);
    const plan = ['Confirm headcount with client', 'Shortlist candidates', 'Send offers', 'Prepare briefing pack', 'Accreditation list', 'Uniform sizes', 'Final roster', 'Site walk-through'];
    for (let d = 0; d < 6; d++) mem.forEach((n, i) => {
      const due = addDays_(g.from, d); const title = plan[(d * 2 + i) % plan.length];
      const st = due < t ? 'done' : (due === t && i % 2 === 0 ? 'progress' : 'open');
      tasksOut.push({ id: 'T' + newId_() + d + i, grp: '', to: n, div: 'FOH AUH', title: title, note: '', proj: pj.id, projName: pj.name, cat: '', due: due, dueTime: '', prio: d === 1 && i === 1 ? 'urgent' : 'normal', team: g.id, teamName: g.name, by: 'Samir Haidar', st: st, created: g.created, updated: g.created, seen: due < t ? g.created : '', doneAt: st === 'done' ? due + 'T16:00:00' : '', demo: 1 });
    });
  }
  ppl.filter(p => p.type === 'Temporary').slice(0, 3).forEach((p, i) => tasksOut.push({ id: 'T' + newId_() + 'm' + i, grp: '', to: p.name, div: p.div, title: ['Call the 10 new ushers to confirm', 'Update attendance sheet for yesterday', 'Collect passport copies'][i], note: '', proj: '', projName: '', cat: '', due: t, dueTime: i === 0 ? '13:00' : '', prio: i === 0 ? 'urgent' : 'normal', team: '', teamName: '', by: (ppl.find(q => q.div === p.div && DEF_ASSIGN.indexOf(q.name) >= 0) || { name: 'Samir Haidar' }).name, st: 'open', created: t + 'T09:10:00', updated: t + 'T09:10:00', seen: '', demo: 1 }));
  if (tasksOut.length) { const q2 = sheet_('Tasks', TH); q2.getRange(q2.getLastRow() + 1, 1, tasksOut.length, TH.length).setValues(tasksOut.map(o => taskRow_(o).concat([JSON.stringify(o)]))); }
  const ce = rows.filter(e => e.date === t && e.st === 'done').slice(0, 2);
  ce.forEach((e, i) => putJ_('Comments', MH, { id: 'C' + newId_() + i, t: t + 'T1' + (1 + i) + ':05:00', by: 'Samir Haidar', to: e.who, ref: e.id, refType: 'entry', refTitle: (e.projName ? e.projName + ' · ' : '') + e.task, text: ['Good, please share the final number with me by 3pm.', 'Can you also copy Finance on this?'][i], seen: '', demo: 1 }, comRow_));
  audit_(by, 'Sample data loaded', '', '', rows.length + ' activities, ' + plans.length + ' plans', '');
  return rows.length;
}
// online presence: who used the app in the last ~70 seconds, and when each person was last seen
function seen_(r, role, P) {
  const by = String(r.by || '').slice(0, 60); if (!by) return;
  const c = CacheService.getScriptCache(), now = Date.now();
  c.put('p_' + by, JSON.stringify({ t: now, tab: String(r.tab || '').slice(0, 20), away: !!r.away, proj: String(r.proj || '').slice(0, 80), role: role }), 180);
  if (!c.get('l_' + by)) { P.setProperty('ls_' + by, String(now)); c.put('l_' + by, '1', 300); }
}
function online_(P) {
  const all = P.getProperties(), names = Object.keys(all).filter(k => k.indexOf('ls_') === 0).map(k => k.slice(3));
  const got = names.length ? CacheService.getScriptCache().getAll(names.map(n => 'p_' + n)) : {};
  const now = Date.now(), on = [], seen = {};
  names.forEach(n => { seen[n] = Number(all['ls_' + n]) || 0; const v = got['p_' + n]; if (v) { try { const o = JSON.parse(v); if (now - o.t < 70000) { o.name = n; on.push(o); } seen[n] = Math.max(seen[n], o.t); } catch (e) {} } });
  return { online: on, seen: seen, now: now };
}
function person_(ppl, n) { return ppl.find(p => p.name === n); }
function hm2m_(h) { return +h.slice(0, 2) * 60 + +h.slice(3); }
function planRow_(p) { return [p.who + '|' + p.date, p.who, p.div || '', p.date, p.sub, p.ontime ? 'Yes' : 'Late', p.items.length, p.items.reduce((a, b) => a + (Number(b.est) || 0), 0), JSON.stringify(p)]; }
function clear_(by) {
  ['Entries', 'Plans', 'Tasks', 'Team projects', 'Comments'].forEach(n => { const s = SS.getSheetByName(n); if (s && s.getLastRow() > 1) s.deleteRows(2, s.getLastRow() - 1); });
  audit_(by, 'All demo data cleared', '', '', '', '');
}

// ---------- Web app ----------
function doPost0_(e) {
  let r; try { r = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, err: 'bad' }); }
  const P = PropertiesService.getScriptProperties();
  const H = { admin: P.getProperty('ADMIN'), full: P.getProperty('FULL'), temp: P.getProperty('TEMP'), view: P.getProperty('VIEW') };
  if (r.action === 'status') return out_({ ok: true, setup: !H.admin });
  if (r.action === 'report') return rkReport_(r, P, () => {
    const from = isDate_(r.from) ? r.from : addDays_(today_(), -30), to = isDate_(r.to) ? r.to : today_();
    return { from: from, to: to, people: people_(), entries: readEntries_(from, to).map(x => { delete x.row; return x; }), plans: readPlans_(from, to),
      tasks: stripRow_(readJ_('Tasks', TH).filter(t => t.st !== 'deleted')), teams: stripRow_(readJ_('Team projects', GH).filter(g => !g.deleted)),
      comments: stripRow_(readJ_('Comments', MH).filter(x => x.t.slice(0, 10) >= from && x.t.slice(0, 10) <= to + 'z')) };
  });
  if (r.action === 'setup') {
    if (H.admin) return out_({ ok: false, err: 'done' });
    const k = ['admin', 'full', 'temp', 'view'], v = k.map(x => String(r[x] || ''));
    if (v.some(x => x.length < 4) || new Set(v).size !== 4) return out_({ ok: false, err: 'pin' });
    k.forEach((x, i) => P.setProperty(x.toUpperCase(), hash_(v[i]))); setupSheets(); audit_('Setup', 'PINs set', '', '', '', '');
    return out_({ ok: true, role: 'admin' });
  }
  const h = hash_(r.pin || '');
  const role = h === H.admin ? 'admin' : h === H.full ? 'full' : h === H.temp ? 'temp' : h === H.view ? 'view' : null;
  if (!role) { Utilities.sleep(800); return out_({ ok: false, err: 'pin' }); }
  const ppl = people_();
  const allowed = role === 'admin' ? ppl : role === 'full' ? ppl.filter(p => p.track && p.type === 'Full time') : role === 'temp' ? ppl.filter(p => p.track && p.type === 'Temporary') : [];
  if (r.action === 'login') return out_({ ok: true, role: role, names: allowed.map(p => p.name) });
  const me = role === 'view' ? null : allowed.find(p => p.name === r.by);
  if (role !== 'view' && !me) return out_({ ok: false, err: 'who' });
  const by = me ? me.name : 'View only', dev = str_(r.dev, 40);
  if (me) seen_({ by: me.name, tab: r.tab, away: r.away }, role, P);
  if (r.action === 'ping') return out_(Object.assign({ ok: true }, role === 'admin' ? { pres: online_(P) } : {}));
  if (r.action === 'reportKey' || r.action === 'reportKeyInfo') return rkAdmin_(r, role, P);
  if (r.action === 'load') {
    const from = isDate_(r.from) ? r.from : today_(), to = isDate_(r.to) ? r.to : from;
    const cfg = readCfg_();
    const res = { ok: true, role: role, me: me ? me.name : '', today: today_(), now: hm_(), people: ppl, projects: projects_(), cfg: { cats: cfg.cats, due: cfg.due, habits: cfg.habits },
      entries: readEntries_(from, to).map(x => { delete x.row; return x; }), plans: readPlans_(from, to) };
    const habitsOk = role === 'admin' || cfg.habits.indexOf(by) >= 0;
    if (habitsOk) res.habits = true;
    res.cfg.assign = cfg.assign; res.canAssign = role === 'admin' || cfg.assign.indexOf(by) >= 0;
    const lo = addDays_(today_(), -45);
    res.tasks = stripRow_(readJ_('Tasks', TH).filter(t => t.st !== 'deleted' && (t.st !== 'done' || t.due >= from || (t.doneAt || '') >= from)));
    res.teams = stripRow_(readJ_('Team projects', GH).filter(g => !g.deleted && (!g.closed || g.to >= lo)));
    res.comments = stripRow_(readJ_('Comments', MH).filter(c => c.t.slice(0, 10) >= lo));
    if (role === 'admin') { res.audit = readAudit_(from, to); res.cfg.off = cfg.off; }
    if (role === 'admin') res.pres = online_(P);
    return out_(res);
  }
  if (role === 'view') return out_({ ok: false, err: 'readonly' });
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const cfg = readCfg_(); const now = new Date(), t = today_(), ts = stamp_(now);
    const own = x => role === 'admin' || x.who === me.name;
    if (r.action === 'start') { // start a live timer; any running timer of this person is paused first
      const f = cleanEntry_(r.entry || {}, cfg.cats);
      readEntries_(t, t).filter(x => x.st === 'running' && x.who === me.name).forEach(x => {
        x.end = hm_(now); x.mins = mins_(x.start, x.end); x.st = 'paused'; x.updated = ts; putEntry_(x);
        audit_(by, 'Timer paused (switched task)', x.who, x.date, x.task, dev);
      });
      const e = Object.assign(f, { id: newId_(), date: t, who: me.name, div: me.div, start: hm_(now), end: '', mins: 0, st: 'running', src: 'timer', late: 0, created: ts, updated: ts, dev: dev, resume: str_(r.entry && r.entry.resume, 40), task_id: str_(r.entry && r.entry.taskId, 40) });
      putEntry_(e); audit_(by, r.entry && r.entry.urgent ? 'Urgent task started' : 'Timer started', me.name, t, (e.projName ? e.projName + ' · ' : '') + e.cat + ' · ' + e.task, dev);
      return out_({ ok: true, entry: e });
    }
    if (r.action === 'stop') { // pause or finish the running timer
      const x = findEntry_(r.id); if (!x || !own(x)) return out_({ ok: false, err: 'own' });
      if (x.st !== 'running') return out_({ ok: false, err: 'notrunning' });
      x.end = hm_(now); x.mins = mins_(x.start, x.end); x.st = r.st === 'paused' ? 'paused' : 'done'; x.updated = ts; if (r.note) x.note = str_(r.note, 300);
      putEntry_(x); audit_(by, x.st === 'done' ? 'Timer finished' : 'Timer paused', x.who, x.date, x.task + ' · ' + x.mins + ' min', dev);
      delete x.row; return out_({ ok: true, entry: x });
    }
    if (r.action === 'saveEntry') { // typed activity (new or edit)
      const f = cleanEntry_(r.entry || {}, cfg.cats);
      if (!f.start || !f.end) return out_({ ok: false, err: 'time' });
      if (f.date > t) return out_({ ok: false, err: 'future' });
      let e;
      if (r.entry.id) {
        e = findEntry_(r.entry.id); if (!e || !own(e)) return out_({ ok: false, err: 'own' });
        const before = [e.date, e.start, e.end, e.projName, e.cat, e.task, e.st].join(' | ');
        Object.assign(e, f, { updated: ts, edits: (e.edits || 0) + 1 });
        putEntry_(e); audit_(by, 'Activity edited', e.who, e.date, 'Before: ' + before + '  →  After: ' + [e.date, e.start, e.end, e.projName, e.cat, e.task, e.st].join(' | '), dev);
      } else {
        const who = role === 'admin' && r.entry.who ? ppl.find(p => p.name === r.entry.who) : me; if (!who) return out_({ ok: false, err: 'who' });
        const late = Math.max(0, dayDiff_(f.date, t));
        e = Object.assign(f, { id: newId_(), who: who.name, div: who.div, src: 'typed', late: late, created: ts, updated: ts, dev: dev });
        putEntry_(e); audit_(by, late ? 'Activity added next day' : 'Activity added', e.who, e.date, e.start + '–' + e.end + ' · ' + (e.projName ? e.projName + ' · ' : '') + e.cat + ' · ' + e.task, dev);
      }
      delete e.row; return out_({ ok: true, entry: e });
    }
    if (r.action === 'delEntry') {
      const e = findEntry_(r.id); if (!e || !own(e)) return out_({ ok: false, err: 'own' });
      e.st = 'deleted'; e.updated = ts; putEntry_(e);
      audit_(by, 'Activity deleted', e.who, e.date, e.start + '–' + e.end + ' · ' + e.task, dev);
      return out_({ ok: true });
    }
    if (r.action === 'savePlan') {
      const date = isDate_(r.date) ? r.date : t; if (date < t) return out_({ ok: false, err: 'past' });
      const items = (r.items || []).slice(0, 15).map(x => ({ proj: str_(x.proj, 20), projName: str_(x.projName, 80), cat: cfg.cats.indexOf(x.cat) >= 0 ? x.cat : 'Other', task: str_(x.task, 200), est: Math.max(0, Math.min(720, Number(x.est) || 0)), moved: !!x.moved, from: isDate_(x.from) ? x.from : '' })).filter(x => x.task || x.projName);
      if (!items.length) return out_({ ok: false, err: 'empty' });
      const s = sheet_('Plans', PLH); const key = me.name + '|' + date; const v = s.getDataRange().getValues(); let row = -1, old = null;
      for (let i = 1; i < v.length; i++) if (v[i][0] === key) { row = i + 1; try { old = JSON.parse(v[i][8]); } catch (x) {} break; }
      const ontime = old ? old.ontime : (date > t || hm_(now) <= cfg.due);
      const p = { who: me.name, div: me.div, date: date, items: items, sub: old ? old.sub : ts, ontime: ontime, upd: ts, dev: dev };
      if (row > 0) s.getRange(row, 1, 1, PLH.length).setValues([planRow_(p)]); else s.appendRow(planRow_(p));
      audit_(by, old ? 'Plan updated' : (ontime ? 'Plan sent' : 'Plan sent late'), me.name, date, items.length + ' tasks', dev);
      return out_({ ok: true, plan: p });
    }
    const canAssign = role === 'admin' || cfg.assign.indexOf(me.name) >= 0;
    const scopeOk = target => role === 'admin' || (canAssign && target && target.div === me.div);
    if (r.action === 'saveTask') { // create (assigners) or edit an assigned task
      const x = r.task || {};
      const base = { title: str_(x.title, 200).trim(), note: str_(x.note, 500), proj: str_(x.proj, 20), projName: str_(x.projName, 80), cat: cfg.cats.indexOf(x.cat) >= 0 ? x.cat : '',
        due: isDate_(x.due) ? x.due : t, dueTime: isHM_(x.dueTime) ? x.dueTime : '', prio: x.prio === 'urgent' ? 'urgent' : 'normal', team: str_(x.team, 40), teamName: str_(x.teamName, 80) };
      if (!base.title) return out_({ ok: false, err: 'empty' });
      const teams = base.team ? readJ_('Team projects', GH) : []; const team = teams.find(g => g.id === base.team);
      const inTeam = n => team && ((team.members || []).indexOf(n) >= 0 || team.lead === n);
      const teamBoss = team && (role === 'admin' || team.by === me.name || team.lead === me.name);
      if (x.id) {
        const all = readJ_('Tasks', TH); const o = all.find(k => k.id === x.id); if (!o) return out_({ ok: false, err: 'bad' });
        if (!(role === 'admin' || o.by === me.name || teamBoss)) return out_({ ok: false, err: 'own' });
        Object.assign(o, base, { updated: ts }); putJ_('Tasks', TH, o, taskRow_);
        audit_(by, 'Task edited', o.to, o.due, o.title, dev); delete o.row; return out_({ ok: true, tasks: [o] });
      }
      const names = (Array.isArray(x.to) ? x.to : [x.to]).map(n => str_(n, 80)).filter(Boolean).slice(0, 40);
      if (!names.length) return out_({ ok: false, err: 'who' });
      const made = [], grp = names.length > 1 ? newId_() : '';
      for (const n of names) {
        const p = ppl.find(q => q.name === n); if (!p) return out_({ ok: false, err: 'who' });
        const allowed = n === me.name || scopeOk(p) || (teamBoss && inTeam(n)) || (canAssign && inTeam(n) && inTeam(me.name));
        if (!allowed) return out_({ ok: false, err: 'scope', who: n });
        const o = Object.assign({}, base, { id: newId_() + made.length, grp: grp, to: n, div: p.div, by: me.name, st: 'open', created: ts, updated: ts, seen: n === me.name ? ts : '' });
        putJ_('Tasks', TH, o, taskRow_); made.push(o);
        audit_(by, 'Task assigned', n, o.due, (o.teamName ? o.teamName + ' · ' : '') + o.title + (o.prio === 'urgent' ? ' (urgent)' : ''), dev);
      }
      return out_({ ok: true, tasks: made });
    }
    if (r.action === 'taskSt') { // assignee (or assigner) changes status / moves the task
      const all = readJ_('Tasks', TH); const o = all.find(k => k.id === r.id); if (!o) return out_({ ok: false, err: 'bad' });
      const boss = role === 'admin' || o.by === me.name;
      if (!(o.to === me.name || boss)) return out_({ ok: false, err: 'own' });
      const st = String(r.st || '');
      if (st === 'tomorrow') { o.due = addDays_(o.due < t ? t : o.due, 1); o.moved = (o.moved || 0) + 1; if (o.st === 'done') o.st = 'open'; audit_(by, 'Task moved to next day', o.to, o.due, o.title, dev); }
      else if (st === 'delete') { if (!boss) return out_({ ok: false, err: 'own' }); o.st = 'deleted'; audit_(by, 'Task removed', o.to, o.due, o.title, dev); }
      else if (['open', 'progress', 'done'].indexOf(st) >= 0) { o.st = st; o.doneAt = st === 'done' ? ts : ''; audit_(by, st === 'done' ? 'Task done' : st === 'progress' ? 'Task started' : 'Task reopened', o.to, o.due, o.title, dev); }
      else return out_({ ok: false, err: 'bad' });
      o.updated = ts; putJ_('Tasks', TH, o, taskRow_); delete o.row; return out_({ ok: true, task: o });
    }
    if (r.action === 'saveTeam') { // team / special project
      if (!canAssign) return out_({ ok: false, err: 'admin' });
      const x = r.team || {}; const all = readJ_('Team projects', GH);
      const members = (x.members || []).map(n => str_(n, 80)).filter(n => ppl.some(p => p.name === n)).slice(0, 40);
      const g0 = { name: str_(x.name, 80).trim(), proj: str_(x.proj, 20), projName: str_(x.projName, 80), from: isDate_(x.from) ? x.from : t, to: isDate_(x.to) ? x.to : (isDate_(x.from) ? x.from : t),
        members: members, lead: members.indexOf(x.lead) >= 0 ? x.lead : '', note: str_(x.note, 500), closed: !!x.closed };
      if (!g0.name || !members.length) return out_({ ok: false, err: 'empty' });
      if (g0.to < g0.from) g0.to = g0.from;
      let g;
      if (x.id) {
        g = all.find(k => k.id === x.id); if (!g) return out_({ ok: false, err: 'bad' });
        if (!(role === 'admin' || g.by === me.name || g.lead === me.name)) return out_({ ok: false, err: 'own' });
        if (x.deleted) { g.deleted = true; g.updated = ts; putJ_('Team projects', GH, g, teamRow_); audit_(by, 'Team project deleted', '', '', g.name, dev); return out_({ ok: true }); }
        Object.assign(g, g0, { updated: ts }); audit_(by, 'Team project updated', '', g.from, g.name + ' · ' + members.length + ' members', dev);
      } else {
        g = Object.assign(g0, { id: 'G' + newId_(), by: me.name, created: ts, updated: ts }); audit_(by, 'Team project created', '', g.from, g.name + ' · ' + members.length + ' members', dev);
      }
      putJ_('Team projects', GH, g, teamRow_); delete g.row; return out_({ ok: true, team: g });
    }
    if (r.action === 'comment') {
      const text = str_(r.text, 1000).trim(); if (!text) return out_({ ok: false, err: 'empty' });
      let to = '', title = '', refType = r.refType === 'task' ? 'task' : 'entry';
      if (refType === 'task') { const o = readJ_('Tasks', TH).find(k => k.id === r.ref); if (!o) return out_({ ok: false, err: 'bad' }); to = o.to === me.name ? o.by : o.to; title = o.title;
        if (!(o.to === me.name || o.by === me.name || role === 'admin' || scopeOk(person_(ppl, o.to)))) return out_({ ok: false, err: 'own' }); }
      else { const e = findEntry_(r.ref); if (!e) return out_({ ok: false, err: 'bad' }); title = (e.projName ? e.projName + ' · ' : '') + e.task;
        const prev = readJ_('Comments', MH).filter(c => c.ref === r.ref && c.by !== me.name).pop();
        to = e.who === me.name ? (prev ? prev.by : '') : e.who;
        if (!(e.who === me.name || role === 'admin' || scopeOk(person_(ppl, e.who)))) return out_({ ok: false, err: 'own' }); }
      const c = { id: 'C' + newId_(), t: ts, by: me.name, to: to, ref: str_(r.ref, 40), refType: refType, refTitle: str_(title, 120), text: text, seen: '' };
      putJ_('Comments', MH, c, comRow_); audit_(by, 'Comment', to, '', title + ': ' + text, dev);
      return out_({ ok: true, comment: c });
    }
    if (r.action === 'seen') { // mark my new tasks and comments as seen
      const ids = (r.ids || []).map(String); let n = 0;
      readJ_('Comments', MH).filter(c => c.to === me.name && !c.seen && ids.indexOf(c.id) >= 0).forEach(c => { c.seen = ts; putJ_('Comments', MH, c, comRow_); n++; });
      readJ_('Tasks', TH).filter(k => k.to === me.name && !k.seen && ids.indexOf(k.id) >= 0).forEach(k => { k.seen = ts; putJ_('Tasks', TH, k, taskRow_); n++; });
      return out_({ ok: true, n: n });
    }
    if (role !== 'admin') return out_({ ok: false, err: 'admin' });
    if (r.action === 'saveCfg') {
      if (Array.isArray(r.cats)) { const c = r.cats.map(x => str_(x, 40).trim()).filter(Boolean); if (c.indexOf('Other') < 0) c.push('Other'); writeCfg_('cats', c.slice(0, 60)); }
      if (isHM_(r.due)) writeCfg_('due', r.due);
      if (r.off && typeof r.off === 'object') writeCfg_('off', r.off);
      if (Array.isArray(r.habits)) writeCfg_('habits', r.habits.map(x => str_(x, 80)));
      if (Array.isArray(r.assign)) writeCfg_('assign', r.assign.map(x => str_(x, 80)));
      audit_(by, 'Settings changed', '', '', str_(r.what || '', 300), dev);
      return out_({ ok: true });
    }
    if (r.action === 'setPin') {
      const k = String(r.which || ''); if (['ADMIN', 'FULL', 'TEMP', 'VIEW'].indexOf(k) < 0) return out_({ ok: false, err: 'bad' });
      const v = String(r.newPin || ''); if (v.length < 4) return out_({ ok: false, err: 'pin' });
      const nh = hash_(v); if (Object.keys(H).some(x => x.toUpperCase() !== k && H[x] === nh)) return out_({ ok: false, err: 'same' });
      P.setProperty(k, nh); audit_(by, 'PIN changed', '', '', k + ' PIN', dev);
      return out_({ ok: true });
    }
    if (r.action === 'seed') return out_({ ok: true, n: seed_(by) });
    if (r.action === 'clear') { clear_(by); return out_({ ok: true }); }
    if (r.action === 'refresh') { CacheService.getScriptCache().removeAll(['staff', 'proj']); return out_({ ok: true }); }
    return out_({ ok: false, err: 'unknown' });
  } finally { lock.releaseLock(); }
}

const ACT_SKIP_ = ['status', 'setup', 'login', 'report'];
const ACT_READ_ = ['load', 'ping', 'seen', 'refresh', 'reportKeyInfo'];
const ACT_TAB_ = r => String(r.tab || '').slice(0, 20);
function actDesc_(r, j) {
  const w = r.what ? ': ' + String(r.what).slice(0, 200) : '';
  const L = { start: 'Started a task', stop: 'Stopped / finished a task', saveEntry: 'Logged work', delEntry: 'Deleted a work entry', savePlan: 'Sent morning plan', saveTask: 'Saved an assigned task', taskSt: 'Changed a task status', saveTeam: 'Saved a team project', comment: 'Added a comment', saveCfg: 'Changed settings', setPin: 'Changed a PIN', seed: 'Loaded demo data', clear: 'Cleared demo data', reportKey: r.off ? 'Turned off the report key' : 'Created a new report key' };
  const x = j.entry || j.task || j.team || r.entry || r.task || r.team || {};
  let name = x.task || x.title || x.text || x.name || '';
  if (r.action === 'taskSt' && r.st) name = (name ? name + ' → ' : '') + r.st;
  if (r.action === 'comment') name = String(r.text || '').slice(0, 120);
  return (L[r.action] || r.action) + (name ? ' – ' + String(name).slice(0, 120) : '') + w;
}

// ===== Activity history (same in all Vibes apps) =====
// One row per visit: who opened the app, when, how long, device, tabs used and what they changed.
// Only the admin can read it (action 'activity').
const AH_ = ['Visit ID', 'Name', 'Role', 'Date', 'Opened at', 'Last active', 'Minutes', 'Device', 'Tabs used', 'Changes', 'What changed'];
function doPost(e) {
  let r = null; try { r = JSON.parse(e.postData.contents); } catch (x) {}
  if (r && r.action === 'activity') {
    const P = PropertiesService.getScriptProperties(), a = P.getProperty('ADMIN');
    if (!a || hash_(r.pin || '') !== a) { Utilities.sleep(800); return out_({ ok: false, err: 'admin' }); }
    return out_({ ok: true, rows: actRead_(r) });
  }
  const res = doPost0_(e);
  try { if (r) act_(r, JSON.parse(res.getContent())); } catch (x) {}
  return res;
}
function actFind_(s, sid) {
  const n = s.getLastRow(); if (n < 2) return -1;
  const k = Math.min(n - 1, 400), v = s.getRange(n - k + 1, 1, k, 1).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]) === sid) return n - k + 1 + i;
  return -1;
}
function act_(r, j) {
  if (!j || !j.ok) return;
  const by = String(r.by || '').slice(0, 60), sid = String(r.sid || '').replace(/[^a-zA-Z0-9]/g, '').slice(0, 40);
  if (!by || !sid || ACT_SKIP_.indexOf(r.action) >= 0) return;
  const change = ACT_READ_.indexOf(r.action) >= 0 ? '' : actDesc_(r, j);
  const c = CacheService.getScriptCache(), key = 'a_' + sid, tz = 'Asia/Dubai', now = new Date(), t = now.getTime();
  const s = sheet_('Activity log', AH_);
  let st = null; try { st = JSON.parse(c.get(key) || 'null'); } catch (x) {}
  if (st && String(s.getRange(st.row, 1).getValue()) !== sid) st = null;
  if (!st) {
    const row = actFind_(s, sid);
    if (row > 0) {
      const v = s.getRange(row, 1, 1, AH_.length).getValues()[0];
      st = { row: row, t0: t - (Number(v[6]) || 0) * 60000, la: t, w: 0, role: String(v[2]), tabs: String(v[8] || '').split(', ').filter(String), ch: Number(v[9]) || 0, what: String(v[10] || '') };
    } else {
      const day = Utilities.formatDate(now, tz, 'yyyy-MM-dd'), hm = Utilities.formatDate(now, tz, 'HH:mm');
      s.appendRow([sid, by, '', "'" + day, "'" + hm, "'" + hm, 0, String(r.dvt || r.dev || '').slice(0, 30), '', 0, '']);
      const row2 = actFind_(s, sid);
      st = { row: row2 > 0 ? row2 : s.getLastRow(), t0: t, la: t, w: 0, role: '', tabs: [], ch: 0, what: '' };
    }
  }
  let dirty = !st.w;
  if (j.role && st.role !== j.role) { st.role = j.role; dirty = true; }
  const tab = ACT_TAB_(r);
  if (tab && st.tabs.indexOf(tab) < 0) { st.tabs.push(tab); dirty = true; }
  if (!r.away) st.la = t;
  if (change) {
    st.ch++; const line = Utilities.formatDate(now, tz, 'HH:mm') + ' ' + change;
    st.what = (st.what ? st.what + '\n' : '') + line; if (st.what.length > 45000) st.what = st.what.slice(-45000);
    dirty = true;
  }
  if (dirty || t - st.w > 120000) {
    s.getRange(st.row, 3).setValue(st.role);
    s.getRange(st.row, 6, 1, 1).setValue("'" + Utilities.formatDate(new Date(st.la), tz, 'HH:mm'));
    s.getRange(st.row, 7).setValue(Math.max(0, Math.round((st.la - st.t0) / 60000)));
    s.getRange(st.row, 9, 1, 3).setValues([[st.tabs.join(', '), st.ch, st.what]]);
    st.w = t;
  }
  c.put(key, JSON.stringify(st), 21600);
}
function actRead_(r) {
  const s = SS.getSheetByName('Activity log'); if (!s || s.getLastRow() < 2) return [];
  const n = s.getLastRow(), k = Math.min(n - 1, 30000);
  const v = s.getRange(n - k + 1, 1, k, AH_.length).getValues();
  const from = String(r.from || ''), to = String(r.to || '9999'), who = String(r.name || '');
  const out = [];
  for (let i = v.length - 1; i >= 0; i--) {
    const x = v[i], d = x[3] instanceof Date ? Utilities.formatDate(x[3], 'Asia/Dubai', 'yyyy-MM-dd') : String(x[3]);
    if (d < from || d > to || (who && String(x[1]) !== who) || !x[0]) continue;
    const hm = y => y instanceof Date ? Utilities.formatDate(y, 'Asia/Dubai', 'HH:mm') : String(y);
    out.push({ name: String(x[1]), role: String(x[2]), date: d, open: hm(x[4]), last: hm(x[5]), min: Number(x[6]) || 0, dev: String(x[7]), tabs: String(x[8]), ch: Number(x[9]) || 0, what: String(x[10]) });
    if (out.length >= 3000) break;
  }
  return out;
}
// ===== end Activity history =====
// ===== Read-only report key (same in all Vibes apps) =====
// rkReport_(r, P, dataFn): returns data only with a valid key; rkAdmin_(r, role, P): admin creates / turns off the key.
function rkReport_(r, P, dataFn) {
  const rk = P.getProperty('REPORTKEY');
  if (!rk || !r.key || hash_('report:' + String(r.key)) !== rk) { Utilities.sleep(800); return out_({ ok: false, err: 'key' }); }
  P.setProperty('REPORTLAST', Utilities.formatDate(new Date(), 'Asia/Dubai', 'yyyy-MM-dd HH:mm'));
  return out_(Object.assign({ ok: true, at: Utilities.formatDate(new Date(), 'Asia/Dubai', "yyyy-MM-dd'T'HH:mm") }, dataFn()));
}
function rkAdmin_(r, role, P) {
  if (role !== 'admin') return out_({ ok: false, err: 'admin' });
  if (r.action === 'reportKeyInfo') return out_({ ok: true, on: !!P.getProperty('REPORTKEY'), at: P.getProperty('REPORTKEYAT') || '', last: P.getProperty('REPORTLAST') || '' });
  if (r.off) { P.deleteProperty('REPORTKEY'); return out_({ ok: true, off: true }); }
  const key = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40);
  P.setProperty('REPORTKEY', hash_('report:' + key)); P.setProperty('REPORTKEYAT', Utilities.formatDate(new Date(), 'Asia/Dubai', 'yyyy-MM-dd HH:mm'));
  return out_({ ok: true, key: key });
}
// ===== end report key =====
