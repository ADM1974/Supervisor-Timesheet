// Shared backend for the SUPERVISOR approval app.
//
// Identity: supervisors sign in with Microsoft (MSAL) in the browser; the
// browser sends their ID token, which we VERIFY here against Microsoft
// (signature, tenant, audience) — so identity can't be faked. We then read &
// update the SHARED Timesheets list using the existing APP-ONLY connection
// (same creds as the contractor + staff apps).
//
// This file is also the /supervisor ("me") endpoint, and exports helpers the
// other functions reuse — mirroring the staff app's staff.js pattern.
//
// Environment variables (Netlify):
//   TENANT_ID, CLIENT_ID, CLIENT_SECRET   - app-only creds (SharePoint read/write)
//   SP_SITE_ID, LIST_ID                   - the SharePoint site + Timesheets list
//   SUP_CLIENT_ID                         - the Supervisor sign-in app registration (token audience)

const TOKEN_URL = t => `https://login.microsoftonline.com/${t}/oauth2/v2.0/token`;

// ---- app-only token for SharePoint reads/writes (client credentials) ----
async function getAppToken() {
  const body = new URLSearchParams({
    client_id: process.env.CLIENT_ID,
    client_secret: process.env.CLIENT_SECRET,
    scope: 'https://graph.microsoft.com/.default',
    grant_type: 'client_credentials',
  });
  const r = await fetch(TOKEN_URL(process.env.TENANT_ID), { method: 'POST', body });
  if (!r.ok) throw new Error('token ' + r.status + ' ' + (await r.text()));
  return (await r.json()).access_token;
}

// ---- verify a supervisor's Microsoft ID token, return their identity ----
let _jwks;
async function validateSupervisorToken(authHeader) {
  const m = /^Bearer (.+)$/.exec(authHeader || '');
  if (!m) return null;
  const tenant = process.env.TENANT_ID;
  const { jwtVerify, createRemoteJWKSet } = await import('jose');
  if (!_jwks) _jwks = createRemoteJWKSet(new URL(`https://login.microsoftonline.com/${tenant}/discovery/v2.0/keys`));
  try {
    const { payload } = await jwtVerify(m[1], _jwks, {
      issuer: `https://login.microsoftonline.com/${tenant}/v2.0`,
      clockTolerance: 120,                                  // seconds of clock skew allowed on exp/nbf
      audience: process.env.SUP_CLIENT_ID,
    });
    const id = String(payload.oid || payload.sub || '').trim();
    if (!id) return null;
    return {
      id,                                                        // stable per-user key
      name: String(payload.name || '').trim() || 'Supervisor',
      email: String(payload.preferred_username || payload.email || '').trim(),
    };
  } catch (e) { return null; }
}

// ===== SharePoint helpers =====
const graphBase = () => `https://graph.microsoft.com/v1.0/sites/${process.env.SP_SITE_ID}`;
const itemsUrl = () => `${graphBase()}/lists/${process.env.LIST_ID}/items`;

// Find a list id by its displayName (case-insensitive). Mirrors staff.js getActiveSites.
async function findListId(token, name) {
  const r = await fetch(`${graphBase()}/lists?$select=id,displayName`, { headers: { Authorization: 'Bearer ' + token } });
  if (!r.ok) throw new Error('graph lists ' + r.status + ' ' + (await r.text()));
  const list = ((await r.json()).value || []).find(l => String(l.displayName || '').toLowerCase() === String(name).toLowerCase());
  return list ? list.id : null;
}

// TESTING ONLY: people allowed to approve their OWN timesheets and leave. Settings list
// row Title "SelfApprove", Value = email(s) separated by , ; or spaces. Blank / no row =
// nobody (the normal rule). Re-read at most once a minute.
let _self = null, _selfAt = 0;
async function mayApproveOwn(token, email) {
  const me = String(email || '').trim().toLowerCase();
  if (!me) return false;
  if (!_self || Date.now() - _selfAt > 60000) {
    let set = new Set();
    try {
      const id = await findListId(token, 'Settings');
      if (id) {
        const r = await fetch(`${graphBase()}/lists/${id}/items?expand=fields&$top=999`, { headers: { Authorization: 'Bearer ' + token } });
        if (r.ok) {
          const row = ((await r.json()).value || []).map(it => it.fields || {}).find(f => String(f.Title || '').trim().toLowerCase() === 'selfapprove');
          if (row) set = new Set(String(row.Value || '').split(/[;,\s]+/).map(x => x.trim().toLowerCase()).filter(x => x.includes('@')));
        }
      }
    } catch (e) { console.warn('self-approve setting', e.message); }
    _self = set; _selfAt = Date.now();
  }
  return _self.has(me);
}

// Turns a manager's name into the company email — format: first-initial.surname@ael.co
// (e.g. "Andrew Corner" → a.corner@ael.co). Returns '' if it can't form one.
function emailFromName(name) {
  const parts = String(name || '').trim().split(/\s+/).filter(Boolean);
  if (parts.length < 2) return '';
  const first = parts[0].replace(/[^a-z]/gi, '').charAt(0).toLowerCase();
  const last = parts[parts.length - 1].replace(/[^a-z0-9-]/gi, '').toLowerCase();
  return (first && last) ? `${first}.${last}@ael.co` : '';
}

// Senior approvers (env SENIOR_APPROVERS, ';'-separated emails) can authorise ANY
// site's timesheets — including supervisors' own, which supervisors can't self-approve.
function isSenior(email) {
  const set = new Set(String(process.env.SENIOR_APPROVERS || '').split(/[;,\n]/).map(s => s.trim().toLowerCase()).filter(Boolean));
  return set.has(String(email || '').trim().toLowerCase());
}

// True if a Timesheets row was submitted by THIS signed-in person (so they can't
// approve their own): matches the row's ContractorId to their 365 id, or the
// worker's name to their email.
function ownsRow(fields, user) {
  const f = fields || {};
  const cid = String(f.ContractorId || '').trim();
  if (cid && user && cid === String(user.id || '').trim()) return true;
  const gen = emailFromName(f.Title);
  return !!gen && gen === String((user && user.email) || '').trim().toLowerCase();
}

// The sites a person can approve for. Approvers come from the Sites list:
//   - "ManagerName" (or "Manager") + optional "ManagerEmail"  — the site's supervisors
//   - "SeniorApprover"             + optional "SeniorApproverEmail" — the site's senior approver(s)
// Each holds name(s) (';'-separated) turned into emails via the company format, or
// explicit email(s). A site matches if the signed-in email is ANY of them. Because
// nobody can approve their OWN sheet, the supervisor and senior approver cover each
// other. Returns the site NAMES (Title). (Env SENIOR_APPROVERS = optional global.)
async function getSupervisorSites(token, email) {
  const want = String(email || '').trim().toLowerCase();
  if (!want) return [];
  if (isSenior(want)) {                                   // env global approver → every active site
    const detailed = await getSitesDetailed(token);
    return Object.keys(detailed).sort((a, b) => a.localeCompare(b));
  }
  const sitesListId = await findListId(token, 'Sites');
  if (!sitesListId) throw new Error('Sites list not found');

  const r = await fetch(`${graphBase()}/lists/${sitesListId}/items?expand=fields&$top=999`, { headers: { Authorization: 'Bearer ' + token } });
  if (!r.ok) throw new Error('graph sites ' + r.status + ' ' + (await r.text()));
  const rows = (await r.json()).value || [];

  const split = s => String(s || '').split(/[;\n]/).map(x => x.trim()).filter(Boolean);
  const emailsOf = f => {
    const set = new Set();
    for (const e of split(f.ManagerEmail)) set.add(e.toLowerCase());                          // supervisor, explicit
    for (const n of split(f.Manager || f.ManagerName)) { const g = emailFromName(n); if (g) set.add(g); } // supervisor, by name
    for (const e of split(f.SeniorApproverEmail)) set.add(e.toLowerCase());                   // senior, explicit
    for (const n of split(f.SeniorApprover)) { const g = emailFromName(n); if (g) set.add(g); }           // senior, by name
    return set;
  };
  return rows.filter(it => emailsOf(it.fields || {}).has(want))
    .map(it => String((it.fields || {}).Title || '').trim())
    .filter(Boolean)
    .sort((a, b) => a.localeCompare(b));
}

// Sites whose work orders this person may manage WITHOUT being an approver: the optional
// Sites column "WorkOrderEditors" (Single line of text) holds names and/or emails,
// separated by ; , or new lines (e.g. "Vicky Malafouris" or "v.malafouris@ael.co").
// Being listed there gives no approval rights — it only opens 🛠 Manage work orders.
async function getWorkOrderEditorSites(token, email) {
  const want = String(email || '').trim().toLowerCase();
  if (!want) return [];
  const sitesListId = await findListId(token, 'Sites');
  if (!sitesListId) return [];
  const r = await fetch(`${graphBase()}/lists/${sitesListId}/items?expand=fields&$top=999`, { headers: { Authorization: 'Bearer ' + token } });
  if (!r.ok) return [];
  const out = [];
  for (const it of ((await r.json()).value || [])) {
    const f = it.fields || {};
    const name = String(f.Title || '').trim();
    if (!name || f.Active === false) continue;
    const people = String(f.WorkOrderEditors || '').split(/[;,\n]/).map(x => x.trim()).filter(Boolean);
    if (people.some(p => (p.includes('@') ? p.toLowerCase() : emailFromName(p)) === want)) out.push(name);
  }
  return out.sort((a, b) => a.localeCompare(b));
}

// All Submitted Timesheets rows whose Site is one of the supervisor's sites.
// We $filter on Status (an indexed-or-not column) using the Prefer header, then
// filter Site in code (Site is a choice; safest done locally).
async function getSubmittedForSites(token, siteNames) {
  const wanted = new Set((siteNames || []).map(s => String(s).trim()));
  if (!wanted.size) return [];
  const url = `${itemsUrl()}?expand=fields&$top=999&$filter=fields/Status eq 'Submitted'`;
  const r = await fetch(url, { headers: { Authorization: 'Bearer ' + token, Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' } });
  if (!r.ok) throw new Error('graph submitted ' + r.status + ' ' + (await r.text()));
  return ((await r.json()).value || [])
    .filter(it => wanted.has(String((it.fields || {}).Site || '').trim()));
}

async function updateItem(token, id, fields) {
  // SharePoint throttles bursts (429) and has the odd 5xx — retry those with backoff.
  for (let i = 0; ; i++) {
    let r = null;
    try {
      r = await fetch(`${itemsUrl()}/${id}/fields`, {
        method: 'PATCH',
        headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' },
        body: JSON.stringify(fields),
      });
    } catch (e) { if (i >= 3) throw e; }
    if (r && r.ok) return;
    if (r && !(r.status === 429 || r.status >= 500)) throw new Error('graph update ' + r.status + ' ' + (await r.text()));
    if (i >= 3) throw new Error('graph update ' + (r ? r.status : 'network'));
    const ra = r ? Number(r.headers.get('retry-after')) : 0;
    await new Promise(res => setTimeout(res, ra > 0 ? Math.min(ra, 10) * 1000 : 400 * 2 ** i));
  }
}

async function deleteItem(token, id) {
  const r = await fetch(`${itemsUrl()}/${id}`, { method: 'DELETE', headers: { Authorization: 'Bearer ' + token } });
  if (!r.ok && r.status !== 204) throw new Error('graph delete ' + r.status + ' ' + (await r.text()));
}

// ===== payroll-reporting helpers =====
const WEEKDAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

// Sites list → { name: { name, closeDayIndex, approverEmails:[...] } }. Used to know
// each site's pay-week close day + who to cc (its approvers' emails).
async function getSitesDetailed(token) {
  const id = await findListId(token, 'Sites');
  if (!id) throw new Error('Sites list not found');
  const r = await fetch(`${graphBase()}/lists/${id}/items?expand=fields&$top=999`, { headers: { Authorization: 'Bearer ' + token } });
  if (!r.ok) throw new Error('graph sites ' + r.status + ' ' + (await r.text()));
  const split = s => String(s || '').split(/[;\n]/).map(x => x.trim()).filter(Boolean);
  const out = {};
  for (const it of ((await r.json()).value || [])) {
    const f = it.fields || {};
    const name = String(f.Title || '').trim();
    if (!name || f.Active === false) continue;
    const emails = new Set();
    for (const e of split(f.ManagerEmail)) emails.add(e.toLowerCase());
    for (const n of split(f.Manager || f.ManagerName)) { const g = emailFromName(n); if (g) emails.add(g); }
    for (const e of split(f.SeniorApproverEmail)) emails.add(e.toLowerCase());
    for (const n of split(f.SeniorApprover)) { const g = emailFromName(n); if (g) emails.add(g); }
    const seniors = new Set();
    for (const e of split(f.SeniorApproverEmail)) seniors.add(e.toLowerCase());
    for (const n of split(f.SeniorApprover)) { const g = emailFromName(n); if (g) seniors.add(g); }
    const idx = WEEKDAYS.findIndex(d => d.toLowerCase() === String(f.CloseDay || '').trim().toLowerCase());
    out[name] = { name, closeDayIndex: idx < 0 ? 0 : idx, approverEmails: [...emails], seniorEmails: [...seniors] };
  }
  return out;
}

// Approved Timesheets rows for the given site names within [weekStart,weekEnd] (ISO dates).
async function getApprovedForSites(token, siteNames, weekStart, weekEnd) {
  const wanted = new Set((siteNames || []).map(s => String(s).trim()));
  if (!wanted.size) return [];
  const url = `${itemsUrl()}?expand=fields&$top=999&$filter=fields/Status eq 'Approved'`;
  const r = await fetch(url, { headers: { Authorization: 'Bearer ' + token, Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' } });
  if (!r.ok) throw new Error('graph approved ' + r.status + ' ' + (await r.text()));
  return ((await r.json()).value || []).filter(it => {
    const f = it.fields || {};
    if (!wanted.has(String(f.Site || '').trim())) return false;
    const ed = String(f.EntryDate || '').slice(0, 10);
    return ed >= weekStart && ed <= weekEnd;
  });
}

// A row marked "Processed for payroll by … on …" in its Notes is locked for pay and must
// never be edited again (canonical marker, matching payroll.js PROC_RE).
const PROC_RE = /Processed for payroll by ([^·]+?) on (\d{4}-\d{2}-\d{2} \d{2}:\d{2})/;
function isProcessedRow(fields) { return PROC_RE.test(String((fields || {}).Notes || '')); }

// All Approved-but-NOT-yet-processed Timesheets rows whose Site is one of the supervisor's
// sites. Mirrors getSubmittedForSites (Status filter + local Site filter) but for Approved,
// and drops rows already marked processed for payroll — those stay locked forever. Used by
// the amend flow so a supervisor can still fix an approved, not-yet-paid week in place.
// (Distinct from getApprovedForSites above, which takes a week range and is used by report.js.)
async function getApprovedUnprocessedForSites(token, siteNames) {
  const wanted = new Set((siteNames || []).map(s => String(s).trim()));
  if (!wanted.size) return [];
  const url = `${itemsUrl()}?expand=fields&$top=999&$filter=fields/Status eq 'Approved'`;
  const r = await fetch(url, { headers: { Authorization: 'Bearer ' + token, Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' } });
  if (!r.ok) throw new Error('graph approved ' + r.status + ' ' + (await r.text()));
  return ((await r.json()).value || []).filter(it => {
    const f = it.fields || {};
    return wanted.has(String(f.Site || '').trim()) && !isProcessedRow(f);
  });
}

// Today in NZ + its day-of-week (0=Sun..6=Sat).
function nzToday() {
  const s = new Intl.DateTimeFormat('en-CA', { timeZone: 'Pacific/Auckland', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
  const [y, m, d] = s.split('-').map(Number);
  return { y, m, d, dow: new Date(Date.UTC(y, m - 1, d)).getUTCDay() };
}
const _isoDay = ms => new Date(ms).toISOString().slice(0, 10);

// The 7-day pay week ENDING on closeDayIndex. weeksBack: 0 = current open week,
// 1 = the most recently completed week (what payroll pays), etc.
function weekForClose(closeDayIndex, weeksBack) {
  const { y, m, d, dow } = nzToday();
  const today = Date.UTC(y, m - 1, d);
  let end = today + ((closeDayIndex - dow + 7) % 7) * 86400000;   // this/next close day = current open week end
  end -= (weeksBack || 0) * 7 * 86400000;
  return { weekStart: _isoDay(end - 6 * 86400000), weekEnd: _isoDay(end) };
}

// Current NZ time → { dow (0=Sun), hour (0-23) }. DST-correct.
function nzNow() {
  const dtf = new Intl.DateTimeFormat('en-GB', { timeZone: 'Pacific/Auckland', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', hour12: false });
  const p = {}; for (const x of dtf.formatToParts(new Date())) p[x.type] = x.value;
  let hour = +p.hour; if (hour === 24) hour = 0;
  return { dow: new Date(Date.UTC(+p.year, +p.month - 1, +p.day)).getUTCDay(), hour };
}

// Next moment a site's payroll report is emailed: 11:00 NZ on the day after the
// site's close day. Steps UTC hours and checks NZ local time, so it's DST-correct.
function nextPayrollSend(closeDayIdx) {
  const wantDow = ((closeDayIdx + 1) % 7 + 7) % 7;
  let t = new Date(); t.setUTCMinutes(0, 0, 0); t = new Date(t.getTime() + 3600000);
  for (let i = 0; i < 24 * 14; i++) {
    const dtf = new Intl.DateTimeFormat('en-GB', { timeZone: 'Pacific/Auckland', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', hour12: false });
    const p = {}; for (const x of dtf.formatToParts(t)) p[x.type] = x.value;
    let hh = +p.hour; if (hh === 24) hh = 0;
    const dw = new Date(Date.UTC(+p.year, +p.month - 1, +p.day)).getUTCDay();
    if (hh === 11 && dw === wantDow) return t.toISOString();
    t = new Date(t.getTime() + 3600000);
  }
  return t.toISOString();
}

// ---- /supervisor endpoint: confirm sign-in and return the supervisor's name ----
// Monday-based week start (UTC ISO date) for a given EntryDate.
function weekStartOf(dateStr) {
  const d = new Date(String(dateStr).slice(0, 10) + 'T00:00:00Z');
  if (isNaN(d)) return '';
  const back = (d.getUTCDay() + 6) % 7;       // days since Monday
  d.setUTCDate(d.getUTCDate() - back);
  return d.toISOString().slice(0, 10);
}
// The pay week a row belongs to: the week start the worker's app stamps in BatchID
// ("S-2026-10-07-AB12CD" / "C-…"), so a card is exactly the week they saved, not Monday to
// Sunday (which split a Wednesday-to-Tuesday site week across two cards). Older rows
// without one fall back to Monday.
function payWeekOf(f) {
  const m = /^[SC]-(\d{4}-\d{2}-\d{2})-/.exec(String(f.BatchID || '').trim());
  return m ? m[1] : weekStartOf(String(f.EntryDate || '').slice(0, 10));
}
// One approval card = one person's pay week. ContractorId is the stable per-person key; the name if it's missing.
// Approvals are done per WEEK: a pay week can be approved from its last day (the site's close day).
// Before that the week is still running – days can be sent back, but nothing is approved, so the
// worker's days are never locked while they are still adding to them.
const todayIso = () => { const t = nzToday(); return `${t.y}-${String(t.m).padStart(2, '0')}-${String(t.d).padStart(2, '0')}`; };
// The day a row's pay week ENDS (ISO). Prefer the SITE's real close day (Sites list
// CloseDay, via a `detailed` map) applied to the row's EntryDate, so the week matches how
// the site actually pays — even when the worker app stamped the week wrong (e.g. a staff
// member who had no home site, so their app defaulted to a Sunday week). Falls back to the
// BatchID week stamp (then Monday) when the site or its close day isn't known.
function payWeekEndOf(f, detailed) {
  const site = String((f && f.Site) || '').trim();
  const info = detailed && site ? detailed[site] : null;
  const d = String((f && f.EntryDate) || '').slice(0, 10);
  if (info && typeof info.closeDayIndex === 'number' && d) {
    const base = Date.parse(d + 'T00:00:00Z');
    if (!isNaN(base)) {
      const dow = new Date(base).getUTCDay();
      return new Date(base + ((info.closeDayIndex - dow + 7) % 7) * 864e5).toISOString().slice(0, 10);
    }
  }
  const ws = payWeekOf(f);
  return ws ? new Date(Date.parse(ws + 'T00:00:00Z') + 6 * 864e5).toISOString().slice(0, 10) : '';
}
const weekRunning = (f, detailed) => { const we = payWeekEndOf(f, detailed); return !!we && todayIso() < we; };
function personWeekKey(f) {
  const person = String(f.ContractorId || f.Title || '').trim() || 'unknown';
  const date = String(f.EntryDate || '').slice(0, 10);
  return person + '|' + (payWeekOf(f) || String(f.BatchID || '').trim() || date);
}

// A line's per-job allowances (staff app column JobAllowances, e.g. "Call-out, Call-Out - Working Hours").
// Rows saved before that column existed have Callout = Yes instead; those were all taken
// during working hours, so they count as "Call-Out - Working Hours".
function jobAllowancesOf(f) {
  const jobs = String(f.JobAllowances || '').split(/[;,]/).map(x => x.trim()).filter(Boolean);
  if (!jobs.length && (f.Callout === true || /^(yes|true|1)$/i.test(String(f.Callout || '')))) jobs.push('Call-Out - Working Hours');
  return jobs;
}

// Weekly contract hours by worker name (lower case), from the Workers list's optional
// "ContractHours" number column. Workers without one aren't checked.
async function getContractHours(token) {
  const id = await findListId(token, 'Workers').catch(() => null);
  if (!id) return {};
  const r = await fetch(`${graphBase()}/lists/${id}/items?expand=fields&$top=999`, { headers: { Authorization: 'Bearer ' + token } });
  if (!r.ok) return {};
  const out = {};
  for (const it of ((await r.json()).value || [])) {
    const f = it.fields || {};
    const h = parseFloat(f.ContractHours);
    const name = String(f.Title || '').trim().toLowerCase();
    if (name && h > 0) out[name] = h;
  }
  return out;
}

// Over-contract rule: a week with more hours than the worker's contract needs a second
// OK from the site's senior approver (Sites.SeniorApprover / SeniorApproverEmail, or env
// SENIOR_APPROVERS). The supervisor's approval leaves the rows Submitted with this
// marker in Notes; the senior approver's approval then makes them Approved.
const HELD_RE = /awaiting senior approval/i;
function isSeniorFor(user, siteNames, detailed) {
  const email = String((user && user.email) || '').trim().toLowerCase();
  if (isSenior(email)) return true;
  return siteNames.length > 0 && siteNames.every(s => ((detailed[s] || {}).seniorEmails || []).includes(email));
}
// For the week(s) the ids belong to (rows = the Submitted rows they came from):
// { contract, total, overBy, held, senior }. hoursOf(row) overrides a row's hours (amend).
async function overContract(token, user, rows, ids, hoursOf) {
  const idSet = new Set(ids.map(String));
  const keys = new Set(rows.filter(it => idSet.has(String(it.id))).map(it => personWeekKey(it.fields || {})));
  const week = rows.filter(it => keys.has(personWeekKey(it.fields || {})));
  const [contracts, detailed] = await Promise.all([getContractHours(token), getSitesDetailed(token)]);
  const name = String(((week[0] || {}).fields || {}).Title || '').trim().toLowerCase();
  const contract = contracts[name] || 0;
  const total = week.reduce((s, it) => s + (hoursOf ? hoursOf(it) : (Number((it.fields || {}).Hours) || 0)), 0);
  const overBy = contract ? Math.max(0, Math.round((total - contract) * 100) / 100) : 0;
  const held = week.some(it => HELD_RE.test(String((it.fields || {}).Notes || '')));
  const sites = [...new Set(week.map(it => String((it.fields || {}).Site || '').trim()).filter(Boolean))];
  return { contract, total, overBy, held, senior: isSeniorFor(user, sites, detailed) };
}

exports.handler = async (event) => {
  const headers = { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' };
  const user = await validateSupervisorToken(event.headers && (event.headers.authorization || event.headers.Authorization));
  if (!user) return { statusCode: 401, headers, body: '{"ok":false}' };
  return { statusCode: 200, headers, body: JSON.stringify({ ok: true, name: user.name, email: user.email }) };
};

exports.getAppToken = getAppToken;
exports.validateSupervisorToken = validateSupervisorToken;
exports.findListId = findListId;
exports.getSupervisorSites = getSupervisorSites;
exports.getWorkOrderEditorSites = getWorkOrderEditorSites;
exports.getSubmittedForSites = getSubmittedForSites;
exports.updateItem = updateItem;
exports.deleteItem = deleteItem;
exports.itemsUrl = itemsUrl;
exports.graphBase = graphBase;
exports.getSitesDetailed = getSitesDetailed;
exports.getApprovedForSites = getApprovedForSites;
exports.getApprovedUnprocessedForSites = getApprovedUnprocessedForSites;
exports.isProcessedRow = isProcessedRow;
exports.nzToday = nzToday;
exports.weekForClose = weekForClose;
exports.isSenior = isSenior;
exports.ownsRow = ownsRow;
exports.emailFromName = emailFromName;
exports.nextPayrollSend = nextPayrollSend;
exports.nzNow = nzNow;
exports.weekStartOf = weekStartOf;
exports.personWeekKey = personWeekKey;
exports.payWeekEndOf = payWeekEndOf;
exports.weekRunning = weekRunning;
exports.todayIso = todayIso;
exports.payWeekOf = payWeekOf;
exports.jobAllowancesOf = jobAllowancesOf;
exports.getContractHours = getContractHours;
exports.isSeniorFor = isSeniorFor;
exports.overContract = overContract;
exports.HELD_RE = HELD_RE;
exports.mayApproveOwn = mayApproveOwn;
