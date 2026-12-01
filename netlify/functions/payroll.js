// Payroll admin (payroll.html): pick a site and pay week, see everyone's hours, allowances
// and leave, chase who's outstanding, correct approved lines, download the Excel / PDF, and
// mark the week processed. One endpoint; the body says { action, ... }.
//
// Who can use it: emails in the Settings row Title "PayrollAdmins" (Value, separated by
// ; , or spaces), env PAYROLL_ADMINS, or a senior approver (env SENIOR_APPROVERS).
//
// Processed = a marker added to each Approved row's Notes ("Processed for payroll by … on …").
// Rows approved after that have no marker, so they show as new since processed. A processed
// row can't be changed here until the week is reopened. Payroll's own changes are stamped on
// the row's Notes too ("Payroll changed …"); a removed line is noted on the person's other rows.
const S = require('./supervisor');
const L = require('./leave-core');
const { buildReportData, makeXlsx, makePdf } = require('./report');
const C = require('./callout-pay');

const PROC_RE = /Processed for payroll by ([^·]+?) on (\d{4}-\d{2}-\d{2} \d{2}:\d{2})/;
const PROC_STRIP = /(\s*·\s*)?Processed for payroll by [^·]*/g;
const LOG_RE = /Payroll (?:changed|removed|added|reopened)[^·]*/gi;
const dayOf = f => String(f.EntryDate || '').slice(0, 10);
const isAllow = f => String(f.RowType || '').toLowerCase() === 'allowance' || !!f.Allowance;
const r2 = n => Math.round((Number(n) || 0) * 100) / 100;
const auth = token => ({ Authorization: 'Bearer ' + token });

// Every page of a Graph list query (SharePoint hands back at most 999 rows a time).
async function allItems(token, url, prefer) {
  const out = [];
  for (let next = url, n = 0; next && n < 60; n++) {
    const r = await fetch(next, { headers: { ...auth(token), ...(prefer ? { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' } : {}) } });
    if (!r.ok) throw new Error('graph ' + r.status + ' ' + (await r.text()).slice(0, 300));
    const j = await r.json();
    out.push(...(j.value || []));
    next = j['@odata.nextLink'];
  }
  return out;
}
// Lists read several times in one request (the overview reads them per site) are kept for 20 s.
const _memo = new Map();
function memo(key, fn) {
  const hit = _memo.get(key);
  if (hit && Date.now() - hit.at < 20000) return hit.p;
  const p = fn().catch(e => { _memo.delete(key); throw e; });
  _memo.set(key, { at: Date.now(), p });
  return p;
}
function listByName(token, name) {
  return memo('list:' + name, async () => {
    const id = await S.findListId(token, name).catch(() => null);
    return id ? allItems(token, `${S.graphBase()}/lists/${id}/items?expand=fields&$top=999`).catch(() => []) : [];
  });
}

// ---- who may use it (Settings row re-read at most once a minute) ----
let _adm = null, _admAt = 0;
async function payrollAdmins(token) {
  if (_adm && Date.now() - _admAt < 60000) return _adm;
  const split = s => String(s || '').split(/[;,\s]+/).map(x => x.trim().toLowerCase()).filter(x => x.includes('@'));
  const set = new Set(split(process.env.PAYROLL_ADMINS));
  try {
    const row = (await listByName(token, 'Settings')).map(it => it.fields || {})
      .find(f => String(f.Title || '').trim().toLowerCase() === 'payrolladmins');
    if (row) for (const e of split(row.Value)) set.add(e);
  } catch (e) { console.warn('payroll admins setting', e.message); }
  _adm = set; _admAt = Date.now();
  return set;
}
async function isAdmin(token, email) {
  const e = String(email || '').trim().toLowerCase();
  return !!e && (S.isSenior(e) || (await payrollAdmins(token)).has(e));
}

// Active sites: [{ name, id, closeDayIndex }]
async function getSites(token) {
  const WEEKDAYS = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];
  return (await listByName(token, 'Sites')).map(it => {
    const f = it.fields || {};
    const idx = WEEKDAYS.indexOf(String(f.CloseDay || '').trim().toLowerCase());
    return { name: String(f.Title || '').trim(), id: String(it.id), closeDayIndex: idx < 0 ? 0 : idx, active: f.Active !== false };
  }).filter(s => s.name && s.active).sort((a, b) => a.name.localeCompare(b.name));
}

// Timesheets rows dated lo..hi (ISO dates). Filters on EntryDate when SharePoint allows it,
// otherwise reads everything and filters here.
async function rowsBetween(token, lo, hi) {
  const from = L.isoOf(L.msOf(lo) - 86400000), to = L.isoOf(L.msOf(hi) + 86400000);
  let rows;
  try {
    rows = await allItems(token, `${S.itemsUrl()}?expand=fields&$top=999&$filter=fields/EntryDate ge '${from}T00:00:00Z' and fields/EntryDate le '${to}T23:59:59Z'`, true);
  } catch (e) {
    console.warn('payroll: date filter refused, reading all rows —', e.message);
    rows = await allItems(token, `${S.itemsUrl()}?expand=fields&$top=999`);
  }
  return rows.filter(it => { const d = dayOf(it.fields || {}); return d >= lo && d <= hi; });
}
const forSiteWeek = (rows, site, ws, we) => rows.filter(it => {
  const f = it.fields || {}; const d = dayOf(f);
  return d >= ws && d <= we && String(f.Site || '').trim() === site;
});

// The people expected to put in a timesheet at a site: Workers (staff, by home site) and
// active Contractors. Site may be text/choice or a lookup on either list.
async function expectedPeople(token, site) {
  const [sites, workers, contractors] = await Promise.all([getSites(token), listByName(token, 'Workers'), listByName(token, 'Contractors')]);
  const siteId = (sites.find(s => s.name === site) || {}).id;
  const atSite = (f, textKeys, idKeys) => {
    for (const k of textKeys) { const v = f[k]; if (typeof v === 'string' && v.trim()) return v.split(/[;,]/).map(x => x.trim().toLowerCase()).includes(site.toLowerCase()); }
    for (const k of idKeys) { const v = f[k]; const ids = Array.isArray(v) ? v : (v != null && v !== '' ? [v] : []); if (ids.length) return ids.map(String).includes(String(siteId)); }
    return false;
  };
  const out = [];
  for (const it of workers) {
    const f = it.fields || {}; const name = String(f.Title || '').trim();
    if (!name || f.Active === false || !atSite(f, ['HomeSite', 'Site'], ['HomeSiteLookupId', 'SiteLookupId'])) continue;
    out.push({ name, type: 'Staff', id: '', email: String(f.Email || '').trim() || S.emailFromName(name) });
  }
  for (const it of contractors) {
    const f = it.fields || {}; const name = String(f.Title || f.Name || '').trim();
    if (!name || f.Active === false || !atSite(f, ['Site'], ['SiteLookupId'])) continue;
    out.push({ name, type: 'Contractor', id: String(it.id), email: String(f.Email || '').trim() });
  }
  return out;
}

// Leave that touches the week at this site: [{ name, email, type, code, status, days:[{date,hours}] }]
async function leaveFor(token, site, ws, we) {
  try {
    const [{ requests }, types] = await Promise.all([memo('leave', () => L.getRequests(token)), memo('leavetypes', () => L.getLeaveTypes(token))]);
    const codeOf = t => ((types.find(x => x.title === t) || {}).code || '');
    return requests.filter(r => r.site === site && ['Pending', 'Supervisor OK', ...L.FINAL_OK].includes(r.status))
      .map(r => {
        const all = L.daysOf(r);
        const days = all.filter(d => d >= ws && d <= we).map(d => ({
          date: d, hours: r2(r.dayHours[d] != null ? r.dayHours[d] : (r.hours && all.length ? r.hours / all.length : 0)),
        }));
        return { name: r.name, email: r.email, type: r.type, code: codeOf(r.type), status: r.status, days };
      }).filter(r => r.days.length);
  } catch (e) { console.warn('payroll leave', e.message); return []; }
}

// ---- one site's week, shaped per person ----
// ---- employee lookup: everyone who can have a timesheet, and one person's history ----
// Sites list, every row (inactive too) → { id: name }
async function siteNamesById(token) {
  const out = {};
  for (const it of await listByName(token, 'Sites')) { const n = String((it.fields || {}).Title || '').trim(); if (n) out[String(it.id)] = n; }
  return out;
}
const lookupNames = (v, byId) => (Array.isArray(v) ? v : (v != null && v !== '' ? [v] : [])).map(x => byId[String(x && typeof x === 'object' ? x.LookupId : x)]).filter(Boolean);
async function allPeople(token) {
  const [byId, workers, contractors] = await Promise.all([siteNamesById(token), listByName(token, 'Workers'), listByName(token, 'Contractors')]);
  const siteOf = (f, textKeys, idKeys) => {
    for (const k of textKeys) if (typeof f[k] === 'string' && f[k].trim()) return f[k].trim();
    for (const k of idKeys) { const n = lookupNames(f[k], byId); if (n.length) return n.join(', '); }
    return '';
  };
  const out = [];
  for (const it of workers) {
    const f = it.fields || {}; const name = String(f.Title || '').trim(); if (!name) continue;
    const ch = parseFloat(f.ContractHours);
    out.push({ name, type: 'Staff', id: '', email: String(f.Email || '').trim() || S.emailFromName(name),
      site: siteOf(f, ['HomeSite', 'Site'], ['HomeSiteLookupId', 'SiteLookupId']), active: f.Active !== false, contractHours: ch > 0 ? ch : 0 });
  }
  for (const it of contractors) {
    const f = it.fields || {}; const name = String(f.Title || f.Name || '').trim(); if (!name) continue;
    out.push({ name, type: 'Contractor', id: String(it.id), email: String(f.Email || '').trim(),
      site: siteOf(f, ['Site'], ['SiteLookupId']), active: f.Active !== false, contractHours: 0 });
  }
  return out.sort((a, b) => a.name.localeCompare(b.name) || a.type.localeCompare(b.type));
}
// Is this Timesheets row the person's? By ContractorId (contractors), name, or the company email.
function rowIsPerson(f, who) {
  if (who.id && String(f.ContractorId || '').trim() === who.id) return true;
  const n = String(f.Title || '').trim().toLowerCase();
  if (n && n === who.name.toLowerCase()) return true;
  const e = S.emailFromName(f.Title);
  return !!(e && who.email && e === who.email.toLowerCase());
}
// One person's rows lo..hi, grouped by pay week, with everything the row holds.
function personWeeks(rows, leave) {
  const weeks = {};
  for (const it of rows) {
    const f = it.fields || {};
    const ws = S.payWeekOf(f) || dayOf(f);
    const w = weeks[ws] || (weeks[ws] = { weekStart: ws, weekEnd: L.isoOf(L.msOf(ws) + 6 * 86400000), lines: [], sites: new Set(), leave: [] });
    const notes = String(f.Notes || '');
    const pm = PROC_RE.exec(notes);
    if (f.Site) w.sites.add(String(f.Site).trim());
    w.lines.push({
      id: String(it.id), date: dayOf(f), site: String(f.Site || '').trim(), status: String(f.Status || 'Submitted').trim(),
      allow: isAllow(f) ? (String(f.Allowance || f.WorkOrder || '').trim() || 'Allowance') : '',
      wo: isAllow(f) ? '' : String(f.WorkOrder || '').trim(), hr: isAllow(f) ? 0 : r2(f.Hours),
      jobs: isAllow(f) ? [] : S.jobAllowancesOf(f), comment: String(f.Comment || ''),
      shiftWorked: String(f.ShiftWorked || '').trim(), rostered: String(f.RosteredShift || '').trim(),
      approvedBy: String(f.ApprovedBy || '').replace(/\s*<[^>]*>/, '').trim(), approvedDate: String(f.ApprovedDate || ''),
      rejection: String(f.RejectionReason || '').trim(), held: S.HELD_RE.test(notes),
      processed: pm ? { by: pm[1].trim(), when: pm[2] } : null,
      notes: notes.split(/\s+·\s+/).map(x => x.trim()).filter(Boolean),
      created: String(it.createdDateTime || ''), modified: String(it.lastModifiedDateTime || ''),
      batch: String(f.BatchID || '').trim(),
    });
  }
  for (const l of leave) {
    for (const d of l.days) {
      const w = Object.values(weeks).find(x => d.date >= x.weekStart && d.date <= x.weekEnd);
      if (w) { let e = w.leave.find(x => x.type === l.type && x.status === l.status); if (!e) w.leave.push(e = { type: l.type, code: l.code, status: l.status, days: [] }); e.days.push(d); }
    }
  }
  return Object.values(weeks).map(w => {
    w.lines.sort((a, b) => a.date.localeCompare(b.date) || (a.allow ? 1 : 0) - (b.allow ? 1 : 0));
    const has = st => w.lines.some(l => l.status === st);
    const ap = w.lines.filter(l => l.status === 'Approved');
    return {
      ...w, sites: [...w.sites].sort(),
      status: has('Rejected') && !has('Submitted') ? 'sentback' : w.lines.some(l => l.status === 'Submitted' && l.held) ? 'senior' : has('Submitted') ? 'waiting' : 'approved',
      total: r2(w.lines.filter(l => l.status !== 'Rejected').reduce((t, l) => t + l.hr, 0)),
      processed: { total: ap.length, done: ap.filter(l => l.processed).length },
    };
  }).sort((a, b) => b.weekStart.localeCompare(a.weekStart));
}

// ---- allowances: what kind each one is, and a person × allowance count for the week ----
// Allowances list → { title: 'daily' | 'weekly' | 'job' } (Frequency: Daily (default), Weekly, Per job)
function allowanceTypes(token) {
  return memo('allowtypes', async () => {
    const out = {};
    for (const it of await listByName(token, 'Allowances')) {
      const f = it.fields || {}; if (f.Active === false) continue;
      const t = String(f.Title || '').trim(); if (!t || out[t]) continue;
      const fr = String(f.Frequency || 'Daily').trim().toLowerCase();
      out[t] = /job/.test(fr) ? 'job' : fr === 'weekly' ? 'weekly' : 'daily';
    }
    return out;
  });
}
const KIND_ORDER = { daily: 0, job: 1, weekly: 2 };
// Approved rows → { cols:[{name,kind}], people:[{name, counts:{}, days:{}, shifts:{}}], totals:{} }.
// Daily/weekly allowances are their own rows; per-job ones (Call-out) are ticks on an hours row;
// the shift worked is counted once per day.
function allowanceSummary(rows, types) {
  const by = {}, jobNames = new Set();
  for (const it of rows) {
    const f = it.fields || {};
    const name = String(f.Title || '').trim() || 'Worker';
    const p = by[name.toLowerCase()] || (by[name.toLowerCase()] = { name, counts: {}, days: {}, shifts: {}, shiftDays: new Set() });
    const d = dayOf(f);
    const bump = k => { p.counts[k] = (p.counts[k] || 0) + 1; (p.days[k] = p.days[k] || []).push(d); };
    if (isAllow(f)) bump(String(f.Allowance || f.WorkOrder || '').trim() || 'Allowance');
    else {
      for (const j of S.jobAllowancesOf(f)) { jobNames.add(j); bump(j); }
      const sh = String(f.ShiftWorked || '').trim();
      if (sh && !p.shiftDays.has(d)) { p.shiftDays.add(d); p.shifts[sh] = (p.shifts[sh] || 0) + 1; }
    }
  }
  const people = Object.values(by).map(({ shiftDays, ...p }) => p).sort((a, b) => a.name.localeCompare(b.name));
  const names = [...new Set(people.flatMap(p => Object.keys(p.counts)))];
  const cols = names.map(n => ({ name: n, kind: types[n] || (jobNames.has(n) ? 'job' : 'daily') }))
    .sort((a, b) => KIND_ORDER[a.kind] - KIND_ORDER[b.kind] || a.name.localeCompare(b.name));
  const totals = {};
  for (const p of people) for (const [k, n] of Object.entries(p.counts)) totals[k] = (totals[k] || 0) + n;
  return { cols, people: people.filter(p => Object.keys(p.counts).length || Object.keys(p.shifts).length), totals };
}

function personKeyOf(f) { return String(f.ContractorId || f.Title || '').trim() || 'unknown'; }
function shapeWeek(site, ws, we, rows, expected, leave) {
  const people = {};
  const nameKey = n => String(n || '').trim().toLowerCase();
  const byName = {}, byEmail = {};
  // one person, however they're spelt: the same name, or the same company email
  // (staff rows carry no email, so theirs comes from the name: first-initial.surname@ael.co)
  const find = (name, email) => byName[nameKey(name)] || byEmail[String(email || S.emailFromName(name)).toLowerCase()] || null;
  const add = (key, name, email) => {
    if (!people[key]) {
      people[key] = { key, name, type: '', email: '', lines: [], leave: [], log: [] };
      byName[nameKey(name)] = people[key];
      const e = String(email || S.emailFromName(name)).toLowerCase();
      if (e && !byEmail[e]) byEmail[e] = people[key];
    }
    return people[key];
  };
  for (const it of rows) {
    const f = it.fields || {};
    const p = find(f.Title) || add(personKeyOf(f), String(f.Title || '').trim() || 'Worker');
    const notes = String(f.Notes || '');
    const pm = PROC_RE.exec(notes);
    p.lines.push({
      id: String(it.id), date: dayOf(f), status: String(f.Status || 'Submitted').trim(),
      allow: isAllow(f) ? (String(f.Allowance || f.WorkOrder || '').trim() || 'Allowance') : '',
      wo: isAllow(f) ? '' : String(f.WorkOrder || '').trim(), hr: isAllow(f) ? 0 : r2(f.Hours),
      comment: String(f.Comment || ''), jobs: isAllow(f) ? [] : S.jobAllowancesOf(f),
      shift: String(f.ShiftWorked || '').trim(), rostered: String(f.RosteredShift || '').trim(),
      held: S.HELD_RE.test(notes), processed: pm ? { by: pm[1].trim(), when: pm[2] } : null,
      approvedBy: String(f.ApprovedBy || '').trim(), rejection: String(f.RejectionReason || '').trim(),
    });
    for (const m of notes.match(LOG_RE) || []) if (!p.log.includes(m.trim())) p.log.push(m.trim());
  }
  for (const e of expected) {
    const p = find(e.name, e.email) || add(e.id || e.name, e.name, e.email);
    p.type = p.type || e.type; p.email = p.email || e.email;
  }
  for (const l of leave) {
    const p = find(l.name, l.email) || add(l.email || l.name, l.name, l.email);
    if (!p.email) p.email = l.email;
    p.leave.push({ type: l.type, code: l.code, status: l.status, days: l.days });
  }
  const list = Object.values(people).map(p => {
    const has = s => p.lines.some(l => l.status === s);
    const status = !p.lines.length ? 'missing'
      : has('Rejected') && !has('Submitted') ? 'sentback'
      : p.lines.some(l => l.status === 'Submitted' && l.held) ? 'senior'
      : has('Submitted') ? 'waiting' : 'approved';
    const ap = p.lines.filter(l => l.status === 'Approved');
    const processed = !ap.length ? 'no' : ap.every(l => l.processed) ? 'yes' : ap.some(l => l.processed) ? 'partial' : 'no';
    p.lines.sort((a, b) => a.date.localeCompare(b.date) || (a.allow ? 1 : 0) - (b.allow ? 1 : 0));
    return {
      ...p, status, processed,
      total: r2(p.lines.filter(l => l.status !== 'Rejected').reduce((s, l) => s + l.hr, 0)),
      approvedTotal: r2(ap.reduce((s, l) => s + l.hr, 0)),
      leaveHours: r2(p.leave.filter(l => L.FINAL_OK.includes(l.status)).reduce((s, l) => s + l.days.reduce((t, d) => t + d.hours, 0), 0)),
    };
  }).sort((a, b) => a.name.localeCompare(b.name));
  const ap = rows.filter(it => (it.fields || {}).Status === 'Approved');
  const stamped = ap.map(it => PROC_RE.exec(String((it.fields || {}).Notes || ''))).filter(Boolean);
  const last = stamped.sort((a, b) => b[2].localeCompare(a[2]))[0];
  const count = s => list.filter(p => p.status === s).length;
  return {
    site, weekStart: ws, weekEnd: we, people: list,
    summary: {
      people: list.length, approved: count('approved'), waiting: count('waiting') + count('senior'),
      lines: ap.length, processedLines: stamped.length,
      sentback: count('sentback'), missing: count('missing'),
      approvedHours: r2(list.reduce((s, p) => s + p.approvedTotal, 0)),
      leaveHours: r2(list.reduce((s, p) => s + p.leaveHours, 0)),
    },
    processed: {
      state: !ap.length ? 'no' : stamped.length === ap.length ? 'yes' : stamped.length ? 'partial' : 'no',
      by: last ? last[1].trim() : '', when: last ? last[2] : '', newSince: ap.length - stamped.length,
    },
  };
}

async function loadWeek(token, site, ws) {
  if (!L.validDate(ws)) throw Object.assign(new Error('Choose a week.'), { status: 400 });
  const we = L.isoOf(L.msOf(ws) + 6 * 86400000);
  const [rows, expected, leave] = await Promise.all([rowsBetween(token, ws, we), expectedPeople(token, site), leaveFor(token, site, ws, we)]);
  const mine = forSiteWeek(rows, site, ws, we);
  return { rows: mine, week: shapeWeek(site, ws, we, mine, expected, leave), leave };
}

// ---- call-out pay: public holidays per site and hourly rates, for callout-pay.js ----
async function calloutContext(token, from, to) {
  const [sites, extra, workers] = await Promise.all([listByName(token, 'Sites'), listByName(token, 'PublicHolidays'), listByName(token, 'Workers')]);
  const info = sites.map(it => ({ name: String((it.fields || {}).Title || '').trim(), holidayRegion: (it.fields || {}).HolidayRegion })).filter(x => x.name);
  const holidayOf = await C.holidayLookup(info, extra, from, to).catch(() => () => '');
  const rates = C.ratesFromWorkers(workers);
  return { holidayOf, rateOf: name => rates[String(name || '').trim().toLowerCase()] || null };
}

async function createItem(token, fields) {
  const post = body => fetch(S.itemsUrl(), { method: 'POST', headers: { ...auth(token), 'Content-Type': 'application/json' }, body: JSON.stringify({ fields: body }) });
  let r = await post(fields);
  if (!r.ok && r.status === 400) {                       // optional columns missing → keep the essentials
    const { ApprovedBy, ApprovedDate, Comment, ...rest } = fields;
    r = await post(rest);
  }
  if (!r.ok) throw new Error('graph create ' + r.status + ' ' + (await r.text()).slice(0, 300));
  return r.json();
}
const appendNote = (prev, add) => { const p = String(prev || '').trim(); return p ? p + ' · ' + add : add; };

// ---- Sites & Staff: payroll admins manage the Sites and Workers lists from the payroll page ----
// The form is built from each list's own columns (read from SharePoint), so new columns show up by themselves.
const MANAGED = { Sites: 'Sites', Staff: 'Workers' };
const SYSTEM_COLS = new Set(['ContentType', 'Attachments', 'ComplianceAssetId', 'Edit', 'LinkTitle', 'LinkTitleNoMenu', 'DocIcon', 'ItemChildCount', 'FolderChildCount', 'AppAuthor', 'AppEditor']);
const bad = msg => Object.assign(new Error(msg), { status: 400 });
async function graphJson(token, url, opts = {}) {
  const r = await fetch(url, { ...opts, headers: { ...auth(token), ...(opts.body ? { 'Content-Type': 'application/json' } : {}), ...(opts.headers || {}) } });
  if (!r.ok) throw Object.assign(new Error('SharePoint said ' + r.status + ': ' + (await r.text()).slice(0, 200)), { status: r.status === 400 ? 400 : 502 });
  return r.status === 204 ? {} : r.json();
}
async function managedList(token, key) {
  const name = MANAGED[key];
  if (!name) throw bad('Unknown list.');
  const id = await S.findListId(token, name);
  if (!id) throw bad(`The ${name} list wasn't found.`);
  const base = `${S.graphBase()}/lists/${id}`;
  const cols = ((await graphJson(token, `${base}/columns`)).value || []).filter(c => !c.hidden && !SYSTEM_COLS.has(c.name) && !String(c.name).startsWith('_')
    && (!c.readOnly || c.personOrGroup) && (c.name === 'Title' || c.columnGroup !== '_Hidden'));
  const columns = [];
  for (const c of cols) {
    const col = { name: c.name, label: c.name === 'Title' ? 'Name' : (c.displayName || c.name), required: !!c.required, help: c.description || '' };
    if (c.text) Object.assign(col, { type: 'text', multiline: !!c.text.allowMultipleLines });
    else if (c.number || c.currency) col.type = 'number';
    else if (c.boolean) col.type = 'boolean';
    else if (c.choice) Object.assign(col, { type: 'choice', choices: c.choice.choices || [], free: !!c.choice.allowTextEntry });
    else if (c.dateTime) col.type = 'date';
    else if (c.lookup && c.lookup.listId) {
      const tgt = await allItems(token, `${S.graphBase()}/lists/${c.lookup.listId}/items?expand=fields&$top=999`).catch(() => []);
      const shown = c.lookup.columnName || 'Title';
      Object.assign(col, { type: 'lookup', multi: !!c.lookup.allowMultipleValues,
        options: tgt.map(it => ({ id: String(it.id), label: String((it.fields || {})[shown] || (it.fields || {}).Title || it.id) })).sort((a, b) => a.label.localeCompare(b.label)) });
    } else if (c.personOrGroup) Object.assign(col, { type: 'person', readOnly: true });
    else continue;                                        // calculated, hyperlink, etc.: not edited here
    if (c.readOnly) col.readOnly = true;
    columns.push(col);
  }
  columns.sort((a, b) => (a.name === 'Title' ? -1 : b.name === 'Title' ? 1 : 0));
  return { id, base, name, columns };
}
const lookupIds = v => (Array.isArray(v) ? v : v != null && v !== '' ? [v] : []).map(String);
function rowOut(it, columns) {
  const f = it.fields || {}, out = { id: String(it.id) };
  for (const c of columns) {
    if (c.type === 'lookup' || c.type === 'person') out[c.name] = lookupIds(f[c.name + 'LookupId'] != null ? f[c.name + 'LookupId'] : (Array.isArray(f[c.name]) ? f[c.name].map(x => x.LookupId) : []));
    else if (c.type === 'date') out[c.name] = f[c.name] ? String(f[c.name]).slice(0, 10) : '';
    else out[c.name] = f[c.name] == null ? (c.type === 'boolean' ? false : '') : f[c.name];
    if (c.type === 'person') out[c.name + '__text'] = Array.isArray(f[c.name]) ? f[c.name].map(x => x.LookupValue || x.Email || '').filter(Boolean).join(', ') : String(f[c.name] || '');
  }
  return out;
}
// incoming values -> Graph fields, checked against the columns (unknown or read-only columns are ignored)
function fieldsIn(values, columns, isNew) {
  const out = {};
  for (const c of columns) {
    if (c.readOnly || !(c.name in values)) continue;
    const v = values[c.name];
    if (c.type === 'text') out[c.name] = String(v == null ? '' : v).trim().slice(0, c.multiline ? 4000 : 255);
    else if (c.type === 'number') { if (v === '' || v == null) out[c.name] = null; else { const n = Number(v); if (!isFinite(n)) throw bad(`${c.label} must be a number.`); out[c.name] = n; } }
    else if (c.type === 'boolean') out[c.name] = v === true || v === 'true' || v === 'Yes';
    else if (c.type === 'choice') { const t = String(v == null ? '' : v).trim(); if (t && !c.free && !c.choices.includes(t)) throw bad(`${c.label}: choose one of the options.`); out[c.name] = t || null; }
    else if (c.type === 'date') { const t = String(v || ''); if (t && !L.validDate(t)) throw bad(`${c.label}: enter a date.`); out[c.name] = t ? t + 'T00:00:00Z' : null; }
    else if (c.type === 'lookup') {
      const ids = lookupIds(v).filter(Boolean);
      if (ids.some(id => !c.options.some(o => o.id === id))) throw bad(`${c.label}: choose from the list.`);
      if (c.multi) { out[c.name + 'LookupId@odata.type'] = 'Collection(Edm.Int32)'; out[c.name + 'LookupId'] = ids.map(Number); }
      else out[c.name + 'LookupId'] = ids[0] ? Number(ids[0]) : null;
    }
  }
  for (const c of columns) {
    if (!c.required || c.readOnly || !(isNew || c.name in values)) continue;
    const k = c.type === 'lookup' ? c.name + 'LookupId' : c.name, v = out[k];
    if (v == null || v === '' || (Array.isArray(v) && !v.length)) throw bad(`${c.label} is needed.`);
  }
  return out;
}

// Change, remove and add timesheet lines. rows = the lines that may be touched; ctx = { who, when, nowIso,
// lo, hi (the dates new lines may have), tplFor(a) → the person's rows (their ids for a new line), siteFor(a, fields) → site }
async function applyEdits(token, rows, data, ctx) {
    const byId = new Map(rows.map(it => [String(it.id), it]));
    const edits = (data.edits && typeof data.edits === 'object') ? data.edits : {};
    const removed = [...new Set((Array.isArray(data.removedIds) ? data.removedIds : []).map(String))];
    const added = Array.isArray(data.added) ? data.added.slice(0, 50) : [];
    const note = String(data.note || '').trim().slice(0, 300);
    const { who, when, nowIso } = ctx;
    const tail = ` (by ${who} on ${when}${note ? ' — ' + note : ''})`;
    const editable = id => {
      const it = byId.get(String(id)); const f = (it && it.fields) || {};
      if (!it) return 'That line is no longer in this week — reload.';
      return '';
    };
    for (const id of [...Object.keys(edits), ...removed]) { const why = editable(id); if (why) return { error: why }; }
    // check every added line before writing anything
    const toAdd = [];
    for (const a of added) {
      const date = String(a.date || '');
      if (!L.validDate(date) || date < ctx.lo || date > ctx.hi) return { error: 'Pick a day in this week.' };
      // any line of theirs this week gives the person's ids (the status of that line doesn't matter)
      const mineA = ctx.tplFor(a);
      const tpl = mineA.find(it => (it.fields || {}).ContractorId) || mineA[0];
      if (!tpl) return { error: 'Lines can only be added for someone with a timesheet line this week.' };
      const t = tpl.fields || {};
      const lineSite = ctx.siteFor(a, t);
      if (!lineSite) return { error: 'Choose the site for the new line.' };
      const base = {
        Title: t.Title, ContractorId: t.ContractorId, Site: lineSite, BatchID: t.BatchID, EntryDate: date + 'T00:00:00Z',
        Status: 'Approved', ApprovedBy: who, ApprovedDate: nowIso,
      };
      let fields;
      if (a.kind === 'allowance') {
        const name = String(a.allow || '').trim().slice(0, 200);
        if (!name) return { error: 'Choose the allowance.' };
        fields = { ...base, RowType: 'Allowance', Allowance: name, Hours: 0, Notes: `Payroll added ${date} ${name}${tail}` };
      } else {
        const h = parseFloat(a.hr);
        if (isNaN(h) || h <= 0 || h > 24) return { error: 'Hours must be between 0 and 24.' };
        const wo = String(a.wo || '').trim().slice(0, 200);
        fields = { ...base, WorkOrder: wo, Hours: r2(h), Notes: `Payroll added ${date} ${wo || 'line'} ${r2(h)} h${tail}` };
      }
      Object.keys(fields).forEach(k => fields[k] == null && delete fields[k]);
      toAdd.push(fields);
    }

    let changed = 0, removedN = 0, addedN = 0;
    const removedNotes = {};                        // person key → what was removed
    for (const [id, e] of Object.entries(edits)) {
      if (removed.includes(id)) continue;
      const f = byId.get(id).fields || {};
      const upd = {}, what = [];
      if (e.hr != null && !isAllow(f)) {
        const h = parseFloat(e.hr);
        if (isNaN(h) || h < 0 || h > 24) return { error: 'Hours must be between 0 and 24.' };
        if (r2(h) !== r2(f.Hours)) { upd.Hours = r2(h); what.push(`hours ${r2(f.Hours)} → ${r2(h)}`); }
      }
      if (e.wo != null && !isAllow(f)) {
        const wo = String(e.wo).trim().slice(0, 200);
        if (wo !== String(f.WorkOrder || '').trim()) { upd.WorkOrder = wo; what.push(`work order “${String(f.WorkOrder || '').trim()}” → “${wo}”`); }
      }
      if (e.comment != null) {
        const c = String(e.comment).trim().slice(0, 255);
        if (c !== String(f.Comment || '').trim()) { upd.Comment = c; what.push('comment'); }
      }
      if (!what.length) continue;
      upd.Notes = appendNote(f.Notes, `Payroll changed ${dayOf(f)} ${what.join(', ')}${tail}`);
      try { await S.updateItem(token, id, upd); }
      catch (err) { const { Comment, ...rest } = upd; if (Comment == null) throw err; await S.updateItem(token, id, rest); }
      changed++;
    }
    for (const id of removed) {
      const f = byId.get(id).fields || {};
      await S.deleteItem(token, id); removedN++;
      const k = personKeyOf(f);
      (removedNotes[k] = removedNotes[k] || []).push(`${dayOf(f)} ${isAllow(f) ? (f.Allowance || 'allowance') : `${String(f.WorkOrder || '').trim() || 'line'} ${r2(f.Hours)} h`}`);
    }
    for (const fields of toAdd) { await createItem(token, fields); addedN++; }
    // note removals on one of the person's remaining approved rows, so there's a record
    for (const [k, items] of Object.entries(removedNotes)) {
      const keep = rows.find(it => personKeyOf(it.fields || {}) === k && !removed.includes(String(it.id)));
      if (!keep) continue;
      let notes = String((keep.fields || {}).Notes || '');
      if (edits[String(keep.id)]) {                       // its Notes were just re-saved — read them back
        const r = await fetch(`${S.itemsUrl()}/${keep.id}?expand=fields`, { headers: auth(token) });
        if (r.ok) notes = String(((await r.json()).fields || {}).Notes || '');
      }
      await S.updateItem(token, keep.id, { Notes: appendNote(notes, `Payroll removed ${items.join('; ')}${tail}`) }).catch(e => console.warn('payroll removal note', e.message));
    }
  return { changed, removed: removedN, added: addedN };
}

exports.handler = async (event) => {
  const headers = { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' };
  const reply = (code, obj) => ({ statusCode: code, headers, body: JSON.stringify(obj) });
  const user = await S.validateSupervisorToken(event.headers && (event.headers.authorization || event.headers.Authorization));
  if (!user) return reply(401, { ok: false });
  let data; try { data = JSON.parse(event.body || '{}'); } catch { return reply(400, { ok: false, error: 'bad json' }); }

  try {
    const action = String(data.action || 'me');
    if (action !== 'overview') _memo.clear();           // anything that writes reads fresh lists
    const token = await S.getAppToken();
    if (!(await isAdmin(token, user.email))) return reply(200, { ok: true, admin: false, name: user.name, email: user.email });
    const sites = await getSites(token);
    const site = String(data.site || '').trim();
    const ws = String(data.weekStart || '').trim();
    const siteOk = () => { if (!sites.some(s => s.name === site)) throw Object.assign(new Error('Choose a site.'), { status: 400 }); };
    const nowIso = new Date().toISOString();
    const when = nowIso.slice(0, 16).replace('T', ' ');
    const who = user.name || user.email;

    // ---- sign-in check + the sites, each with its recent pay weeks ----
    if (action === 'me') {
      return reply(200, {
        ok: true, admin: true, name: user.name, email: user.email,
        sites: sites.map(s => ({ name: s.name, weeks: Array.from({ length: 13 }, (_, n) => ({ ...S.weekForClose(s.closeDayIndex, n), current: n === 0 })) })),
      });
    }

    // ---- home page: every site's last completed week at a glance ----
    if (action === 'overview') {
      const back = Number(data.weeksBack) >= 0 ? Number(data.weeksBack) : 1;
      const weeks = sites.map(s => ({ s, ...S.weekForClose(s.closeDayIndex, back) }));
      if (!weeks.length) return reply(200, { ok: true, sites: [] });
      const lo = weeks.map(w => w.weekStart).sort()[0], hi = weeks.map(w => w.weekEnd).sort().pop();
      const rows = await rowsBetween(token, lo, hi);
      const out = await Promise.all(weeks.map(async w => {
        const [expected, leave] = await Promise.all([expectedPeople(token, w.s.name), leaveFor(token, w.s.name, w.weekStart, w.weekEnd)]);
        const wk = shapeWeek(w.s.name, w.weekStart, w.weekEnd, forSiteWeek(rows, w.s.name, w.weekStart, w.weekEnd), expected, leave);
        return { site: w.s.name, weekStart: w.weekStart, weekEnd: w.weekEnd, summary: wk.summary, processed: wk.processed };
      }));
      return reply(200, { ok: true, sites: out });
    }

    // ---- employee lookup: the list of people ----
    if (action === 'people') return reply(200, { ok: true, people: await allPeople(token) });

    // ---- employee lookup: one person's timesheets, past or present ----
    // { person:{ name, id?, email? }, from, to }  (ISO dates; at most a year at a time)
    if (action === 'person') {
      const q = data.person || {};
      const who = { name: String(q.name || '').trim(), id: String(q.id || '').trim(), email: String(q.email || '').trim() };
      if (!who.name) return reply(400, { ok: false, error: 'Choose a person.' });
      const to = L.validDate(data.to) ? data.to : L.isoOf(Date.now());
      let from = L.validDate(data.from) ? data.from : L.isoOf(L.msOf(to) - 83 * 86400000);
      if (L.msOf(to) - L.msOf(from) > 371 * 86400000) from = L.isoOf(L.msOf(to) - 371 * 86400000);
      if (from > to) return reply(400, { ok: false, error: 'The start date is after the end date.' });
      const [rows, people, lv] = await Promise.all([
        rowsBetween(token, L.isoOf(L.msOf(from) - 6 * 86400000), L.isoOf(L.msOf(to) + 6 * 86400000)),   // a whole pay week either side
        allPeople(token),
        memo('leave', () => L.getRequests(token)).then(r => r.requests).catch(() => []),
      ]);
      const info = people.find(p => p.name.toLowerCase() === who.name.toLowerCase() && (!who.id || p.id === who.id)) || { ...who, type: '', site: '' };
      if (!who.email) who.email = info.email || S.emailFromName(who.name);
      const mine = rows.filter(it => rowIsPerson(it.fields || {}, who));
      const types = await memo('leavetypes', () => L.getLeaveTypes(token)).catch(() => []);
      const leave = lv.filter(r => (r.name.toLowerCase() === who.name.toLowerCase() || (who.email && r.email === who.email.toLowerCase())))
        .map(r => {
          const all = L.daysOf(r);
          return { type: r.type, code: ((types.find(t => t.title === r.type) || {}).code || ''), status: r.status, start: r.start, end: r.end, note: r.note,
            days: all.map(d => ({ date: d, hours: r2(r.dayHours[d] != null ? r.dayHours[d] : (r.hours && all.length ? r.hours / all.length : 0)) })) };
        });
      const inRange = leave.filter(r => r.end >= from && r.start <= to);
      const weeks = personWeeks(mine, inRange).filter(w => w.weekEnd >= from && w.weekStart <= to);
      if (weeks.length) {
        const cx = await calloutContext(token, weeks[weeks.length - 1].weekStart, weeks[0].weekEnd);
        const rate = cx.rateOf(info.name || who.name);
        for (const w of weeks) w.callout = C.personCallouts(w.lines, { rate, holidayOf: cx.holidayOf });
      }
      return reply(200, {
        ok: true, person: { ...info, name: info.name || who.name, email: who.email }, from, to, weeks,
        leave: inRange.filter(r => r.status !== 'Cancelled'),
        totals: { hours: r2(weeks.reduce((t, w) => t + w.total, 0)), weeks: weeks.length },
      });
    }

    // ---- hours dashboard: approved hours per pay week, with overtime (hours over a
    // worker's contract hours in the week). { site:'All'|name, weeks:N (4..26) }
    if (action === 'trends') {
      const all = String(data.site || 'All').trim() === 'All' || !data.site;
      if (!all) siteOk();
      const n = Math.min(26, Math.max(4, Math.round(Number(data.weeks) || 12)));
      const chosen = all ? sites : sites.filter(s => s.name === site);
      if (!chosen.length) return reply(200, { ok: true, site: 'All', weeks: n, series: [], totals: { hours: 0, overtime: 0, people: 0 } });

      // One pay-week window per site, back = 1..n (skip the still-running current week).
      const windows = [];
      for (const s of chosen) for (let b = 1; b <= n; b++) windows.push({ site: s.name, ...S.weekForClose(s.closeDayIndex, b) });
      const lo = windows.map(w => w.weekStart).sort()[0];
      const hi = windows.map(w => w.weekEnd).sort().pop();
      const [rows, contracts] = await Promise.all([rowsBetween(token, lo, hi), S.getContractHours(token)]);

      // Bucket by pay-week (sites that share a close day line up); sum approved hours
      // per person across sites, so overtime is judged on the person's whole week.
      const buckets = new Map();
      for (const w of windows) {
        const key = w.weekStart + '|' + w.weekEnd;
        let b = buckets.get(key); if (!b) { b = { weekStart: w.weekStart, weekEnd: w.weekEnd, people: new Map() }; buckets.set(key, b); }
        for (const it of rows) {
          const f = it.fields || {}; const d = dayOf(f);
          if (d < w.weekStart || d > w.weekEnd || String(f.Site || '').trim() !== w.site) continue;
          if (f.Status !== 'Approved' || isAllow(f)) continue;
          const nm = String(f.Title || '').trim(); if (!nm) continue;
          const k = nm.toLowerCase();
          const cur = b.people.get(k) || { name: nm, hours: 0, sites: new Set() };
          cur.hours += Number(f.Hours) || 0; cur.sites.add(String(f.Site || '').trim());
          b.people.set(k, cur);
        }
      }

      const series = [...buckets.values()].sort((a, b) => a.weekStart.localeCompare(b.weekStart)).map(b => {
        let hours = 0, overtime = 0; const otPeople = [];
        for (const p of b.people.values()) {
          const c = contracts[p.name.toLowerCase()] || 0;
          const ot = c ? Math.max(0, p.hours - c) : 0;
          hours += p.hours; overtime += ot;
          if (ot > 0) otPeople.push({ name: p.name, hours: r2(p.hours), contract: c, overtime: r2(ot), sites: [...p.sites] });
        }
        otPeople.sort((a, b) => b.overtime - a.overtime);
        return {
          weekStart: b.weekStart, weekEnd: b.weekEnd,
          hours: r2(hours), overtime: r2(overtime), ordinary: r2(hours - overtime),
          headcount: b.people.size, otCount: otPeople.length, otPeople,
        };
      });

      return reply(200, {
        ok: true, site: all ? 'All' : site, weeks: n, series,
        sites: sites.map(s => s.name), contractsKnown: Object.keys(contracts).length,
        totals: {
          hours: r2(series.reduce((t, w) => t + w.hours, 0)),
          overtime: r2(series.reduce((t, w) => t + w.overtime, 0)),
          people: new Set(series.flatMap(w => w.otPeople.map(p => p.name.toLowerCase()))).size,
        },
      });
    }

    // ---- Sites & Staff lists: read (with the columns the form is built from) ----
    if (action === 'adminList') {
      const m = await managedList(token, String(data.list || ''));
      const items = await allItems(token, `${m.base}/items?expand=fields&$top=999`);
      const rows = items.map(it => rowOut(it, m.columns)).sort((a, b) => String(a.Title || '').localeCompare(String(b.Title || '')));
      return reply(200, { ok: true, list: data.list, listName: m.name, columns: m.columns, rows });
    }
    // ---- Sites & Staff lists: add a row (no id) or change one ----
    // ---- Staff list: add the "HourlyRate" number column (call-out pay needs each tech's ordinary rate) ----
    if (action === 'adminAddRateColumn') {
      const m = await managedList(token, 'Staff');
      if (m.columns.some(c => c.name === 'HourlyRate')) return reply(200, { ok: true, existed: true });
      try {
        await graphJson(token, `${m.base}/columns`, { method: 'POST', body: JSON.stringify({ name: 'HourlyRate', displayName: 'Hourly rate', description: 'Ordinary hourly rate ($), used for call-out pay', number: { decimalPlaces: 'two', minimum: 0 } }) });
      } catch (e) {
        console.warn('add HourlyRate column', e.message);
        return reply(400, { ok: false, error: 'The app isn\'t allowed to add columns. In SharePoint, add a Number column named HourlyRate to the Workers list, then fill the rates in here.' });
      }
      console.log('payroll admin', who, 'added Workers.HourlyRate column');
      return reply(200, { ok: true });
    }
    if (action === 'adminSave') {
      const m = await managedList(token, String(data.list || ''));
      const id = String(data.id || '').trim();
      const fields = fieldsIn(data.values || {}, m.columns, !id);
      if (!Object.keys(fields).length) return reply(400, { ok: false, error: 'Nothing to save.' });
      if (fields.Title != null) {                            // one row per name
        const all = await allItems(token, `${m.base}/items?expand=fields($select=Title)&$top=999`);
        if (all.some(it => String(it.id) !== id && String((it.fields || {}).Title || '').trim().toLowerCase() === String(fields.Title).toLowerCase()))
          return reply(400, { ok: false, error: `There's already a ${m.name === 'Sites' ? 'site' : 'person'} called ${fields.Title}.` });
      }
      let item;
      if (id) {
        await graphJson(token, `${m.base}/items/${encodeURIComponent(id)}/fields`, { method: 'PATCH', body: JSON.stringify(fields) });
        item = await graphJson(token, `${m.base}/items/${encodeURIComponent(id)}?expand=fields`);
      } else item = await graphJson(token, `${m.base}/items`, { method: 'POST', body: JSON.stringify({ fields }) });
      console.log('payroll admin', who, id ? 'changed' : 'added', m.name, String(item.id), Object.keys(fields).join(','));
      return reply(200, { ok: true, row: rowOut(item, m.columns) });
    }

    // ---- Employees tab: change one person's lines in one pay week (any site) ----
    // { person:{name,id,email}, weekStart, weekEnd, edits, removedIds, added:[{kind,date,site,wo,hr,allow}], note }
    if (action === 'personEdit') {
      const q = data.person || {};
      const pw = { name: String(q.name || '').trim(), id: String(q.id || '').trim(), email: String(q.email || '').trim() };
      if (!pw.name) return reply(400, { ok: false, error: 'Choose a person.' });
      const lo = String(data.weekStart || ''), hi = String(data.weekEnd || '');
      if (!L.validDate(lo) || !L.validDate(hi) || hi < lo || L.msOf(hi) - L.msOf(lo) > 13 * 86400000) return reply(400, { ok: false, error: 'Choose a week.' });
      if (!pw.email) pw.email = S.emailFromName(pw.name);
      const rows = (await rowsBetween(token, lo, hi)).filter(it => rowIsPerson(it.fields || {}, pw));
      const r = await applyEdits(token, rows, data, { who, when, nowIso, lo, hi, tplFor: () => rows,
        siteFor: (a, t) => { const s = String(a.site || t.Site || '').trim(); return sites.some(x => x.name === s) ? s : ''; } });
      return r.error ? reply(400, { ok: false, error: r.error }) : reply(200, { ok: true, ...r });
    }

    siteOk();

    // ---- one site's week ----
    if (action === 'week') {
      const [{ week }, allowanceKinds] = await Promise.all([loadWeek(token, site, ws), allowanceTypes(token).catch(() => ({}))]);
      const allowances = Object.keys(allowanceKinds).sort((a, b) => a.localeCompare(b));
      const cx = await calloutContext(token, week.weekStart, week.weekEnd);
      for (const p of week.people) p.callout = C.personCallouts(p.lines, { rate: cx.rateOf(p.name), holidayOf: cx.holidayOf, site });
      return reply(200, { ok: true, ...week, allowances, allowanceKinds });
    }

    // ---- download Excel / PDF of the approved hours (with leave) ----
    if (action === 'export') {
      const { rows, week, leave } = await loadWeek(token, site, ws);
      const approved = rows.filter(it => (it.fields || {}).Status === 'Approved');
      const rep = buildReportData(site, week.weekStart, week.weekEnd, approved);
      rep.allowSummary = allowanceSummary(approved, await allowanceTypes(token).catch(() => ({})));
      const cx = await calloutContext(token, week.weekStart, week.weekEnd);
      rep.callouts = week.people.map(p => ({ name: p.name, ...C.personCallouts(p.lines.filter(l => l.status === 'Approved'), { rate: cx.rateOf(p.name), holidayOf: cx.holidayOf, site }) }))
        .filter(p => p.items.length || p.onCall.weeks);
      rep.leave = leave.filter(l => L.FINAL_OK.includes(l.status)).flatMap(l => l.days.map(d => ({ name: l.name, date: d.date, type: l.type, code: l.code, hours: d.hours })))
        .sort((a, b) => a.name.localeCompare(b.name) || a.date.localeCompare(b.date));
      const pdf = String(data.format) === 'pdf';
      const buf = pdf ? await makePdf(rep) : await makeXlsx(rep);
      const file = `Payroll_${site}_${week.weekStart}_to_${week.weekEnd}`.replace(/[^A-Za-z0-9_.-]/g, '_') + (pdf ? '.pdf' : '.xlsx');
      return reply(200, { ok: true, file, mime: pdf ? 'application/pdf' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', data: buf.toString('base64') });
    }

    // ---- mark processed / reopen: the whole week, one person (person = key), or some lines (ids) ----
    if (action === 'process' || action === 'reopen') {
      const { rows } = await loadWeek(token, site, ws);
      const ids = Array.isArray(data.ids) ? new Set(data.ids.map(String)) : null;
      const person = data.person != null ? String(data.person) : null;
      const ap = rows.filter(it => (it.fields || {}).Status === 'Approved'
        && (!ids || ids.has(String(it.id))) && (person == null || personKeyOf(it.fields || {}) === person));
      const todo = ap.filter(it => PROC_RE.test(String((it.fields || {}).Notes || '')) === (action === 'reopen'));
      const done = [];
      for (let i = 0; i < todo.length; i += 5) {          // a few at a time: quicker, and gentle on SharePoint
        await Promise.all(todo.slice(i, i + 5).map(async it => {
          const notes = String((it.fields || {}).Notes || '');
          const next = action === 'process'
            ? appendNote(notes, `Processed for payroll by ${who} on ${when}`)
            : appendNote(notes.replace(PROC_STRIP, '').replace(/^\s*·\s*/, '').trim(), `Payroll reopened by ${who} on ${when}`);
          await S.updateItem(token, it.id, { Notes: next });
          done.push(String(it.id));
        }));
      }
      return reply(200, { ok: true, updated: done.length, ids: done, by: who, when });
    }

    // ---- send approved days back to the worker (they become Rejected, as a supervisor's send-back) ----
    // { ids:[approved line ids], reason }. The worker sees "Sent back" with the reason on those days and
    // can change them and save again; the supervisor then approves them as usual. Processed lines are
    // refused (reopen first), so nothing already paid is reopened by mistake.
    if (action === 'sendback') {
      const reason = String(data.reason || '').trim().slice(0, 255);
      if (!reason) return reply(400, { ok: false, error: 'Say why the days are sent back.' });
      const ids = [...new Set((Array.isArray(data.ids) ? data.ids : []).map(String))];
      if (!ids.length) return reply(400, { ok: false, error: 'Tick at least one day to send back.' });
      const { rows } = await loadWeek(token, site, ws);
      const byId = new Map(rows.map(it => [String(it.id), it]));
      for (const id of ids) {
        const f = (byId.get(id) || {}).fields;
        if (!f) return reply(400, { ok: false, error: 'A line is no longer in this week — reload.' });
        if (f.Status !== 'Approved') return reply(400, { ok: false, error: 'Only approved lines can be sent back here.' });
        if (PROC_RE.test(String(f.Notes || ''))) return reply(400, { ok: false, error: 'Some of those lines are marked processed — reopen them first.' });
      }
      let done = 0;
      for (let i = 0; i < ids.length; i += 5) {
        await Promise.all(ids.slice(i, i + 5).map(async id => {
          const f = byId.get(id).fields || {};
          const upd = { Status: 'Rejected', RejectionReason: reason, ApprovedBy: who, ApprovedDate: nowIso,
            Notes: appendNote(f.Notes, `Sent back after approval by ${who} on ${when} — ${reason}`) };
          try { await S.updateItem(token, id, upd); }
          catch (err) { const { RejectionReason, ApprovedBy, ApprovedDate, ...rest } = upd; await S.updateItem(token, id, rest); }   // optional columns missing
          done++;
        }));
      }
      return reply(200, { ok: true, sentBack: done });
    }

    // ---- payroll corrections to approved lines ----
    if (action === 'edit') {
      const { rows } = await loadWeek(token, site, ws);
      const r = await applyEdits(token, rows, data, { who, when, nowIso, lo: ws, hi: L.isoOf(L.msOf(ws) + 6 * 86400000),
        tplFor: a => rows.filter(it => personKeyOf(it.fields || {}) === String(a.person || '')), siteFor: () => site });
      return r.error ? reply(400, { ok: false, error: r.error }) : reply(200, { ok: true, ...r });
    }


    return reply(400, { ok: false, error: 'unknown action' });
  } catch (err) {
    console.error(err);
    return reply(err.status || 502, { ok: false, error: err.status ? err.message : 'server' });
  }
};
