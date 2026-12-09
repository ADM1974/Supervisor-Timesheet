// Returns the timesheets waiting for THIS supervisor, grouped one card per
// person's submitted week. Each group: name, site(s), week range, each day's
// work-order lines + hours, the group total, and the row ids to action.
// Weeks over the worker's contract hours carry contract / overBy, and once the supervisor
// has OK'd them, held = true until the site's senior approver approves (canSenior).
const { getAppToken, validateSupervisorToken, getSupervisorSites, getWorkOrderEditorSites, getSubmittedForSites, getApprovedUnprocessedForSites, ownsRow, getSitesDetailed, nextPayrollSend, payWeekOf, personWeekKey, jobAllowancesOf, getContractHours, isSeniorFor, HELD_RE, mayApproveOwn, weekRunning, payWeekEndOf } = require('./supervisor');

// Build the approval cards (one per person's pay week) from a set of Timesheets rows.
// Used for both the Submitted "to approve" list and the Approved "not yet paid" list.
// When approved=true the cards carry approved:true and get a key suffix so they never
// collide with a Submitted card for the same person-week on the client.
function buildGroups(rows, { user, selfOk, detailed, contracts, approved }) {
  const groups = {};
  for (const it of rows) {
    const f = it.fields || {};
    if (!selfOk && ownsRow(f, user)) continue;          // nobody approves their own timesheet (unless Settings: SelfApprove, for testing)
    const date = String(f.EntryDate || '').slice(0, 10);
    const key = personWeekKey(f);
    if (!groups[key]) {
      groups[key] = { key, name: String(f.Title || '').trim() || 'Worker', siteSet: new Set(), weekStart: payWeekOf(f), weekEnd: payWeekEndOf(f, detailed), running: weekRunning(f, detailed), ids: [], total: 0, byDate: {}, shiftByDate: {}, held: false, heldBy: '', resent: false, resentWhy: '' };
    }
    const g = groups[key];
    const hm = /Supervisor OK by ([^<·]+?)\s*(?:<[^>]*>)?\s+on [^·]*awaiting senior approval/i.exec(String(f.Notes || ''));
    if (HELD_RE.test(String(f.Notes || ''))) { g.held = true; if (hm && !g.heldBy) g.heldBy = hm[1].trim(); }
    // the worker's app marks a week re-sent after the supervisor sent it back
    const rs = /Re-sent after being sent back(?: \(“([^”]*)”\))?/.exec(String(f.Notes || ''));
    if (rs) { g.resent = true; if (rs[1] && !g.resentWhy) g.resentWhy = rs[1]; }
    g.ids.push(it.id);
    if (f.Site) g.siteSet.add(String(f.Site).trim());
    const hr = Number(f.Hours) || 0;
    g.total += hr;
    if (!g.weekStart && payWeekOf(f)) g.weekStart = payWeekOf(f);
    if (!g.byDate[date]) g.byDate[date] = [];
    const allow = (String(f.RowType || '').toLowerCase() === 'allowance' || f.Allowance)
      ? (String(f.Allowance || '').trim() || 'Allowance')
      : '';
    g.byDate[date].push({ id: it.id, wo: String(f.WorkOrder || ''), hr, allow, comment: String(f.Comment || ''), jobs: allow ? [] : jobAllowancesOf(f) });
    const sh = (g.shiftByDate[date] = g.shiftByDate[date] || { worked: '', rostered: '' });   // staff app: same on every row of the day
    if (!sh.worked && f.ShiftWorked) sh.worked = String(f.ShiftWorked).trim();
    if (!sh.rostered && f.RosteredShift) sh.rostered = String(f.RosteredShift).trim();
  }

  return Object.values(groups).map(g => {
    const total = Math.round(g.total * 100) / 100;
    const contract = contracts[g.name.toLowerCase()] || 0;
    const siteList = [...g.siteSet].sort((a, b) => a.localeCompare(b));
    return {
      key: approved ? g.key + '::approved' : g.key,
      name: g.name,
      site: siteList.join(', '),
      weekStart: g.weekStart || '',
      weekEnd: g.weekEnd || '',
      running: g.running,        // the week hasn't reached its last day: can be sent back, not approved yet
      total,
      contract,
      overBy: contract ? Math.max(0, Math.round((total - contract) * 100) / 100) : 0,
      held: g.held,
      heldBy: g.heldBy,
      resent: g.resent,
      resentWhy: g.resentWhy,
      approved: !!approved,      // true = already approved, not yet paid (amend in place; no Approve/Reject)
      canSenior: isSeniorFor(user, siteList, detailed),
      ids: g.ids,
      days: Object.keys(g.byDate).sort().map(date => ({ date, lines: g.byDate[date], shiftWorked: (g.shiftByDate[date] || {}).worked || '', rosteredShift: (g.shiftByDate[date] || {}).rostered || '' })),
    };
  }).sort((a, b) =>
    (a.name.localeCompare(b.name)) || String(a.weekStart).localeCompare(String(b.weekStart))
  );
}

exports.handler = async (event) => {
  const headers = { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' };
  const user = await validateSupervisorToken(event.headers && (event.headers.authorization || event.headers.Authorization));
  if (!user) return { statusCode: 401, headers, body: '{"ok":false}' };

  try {
    const token = await getAppToken();
    const sites = await getSupervisorSites(token, user.email);
    if (!sites.length) {
      const woSites = await getWorkOrderEditorSites(token, user.email);   // work-order editors who don't approve
      return { statusCode: 200, headers, body: JSON.stringify({ ok: true, name: user.name, sites: [], groups: [], woSites }) };
    }

    const detailed = await getSitesDetailed(token);
    let nextSend = '';
    for (const s of sites) {
      const info = detailed[s];
      if (info) { const t = nextPayrollSend(info.closeDayIndex); if (!nextSend || t < nextSend) nextSend = t; }
    }

    const [rows, apprRows, contracts, selfOk] = await Promise.all([getSubmittedForSites(token, sites), getApprovedUnprocessedForSites(token, sites), getContractHours(token), mayApproveOwn(token, user.email)]);

    // Group by person + pay week. ContractorId is the stable per-person key (name as a fallback).
    // Submitted → the "to approve" cards; Approved-but-unprocessed → the "not yet paid" cards.
    const out = buildGroups(rows, { user, selfOk, detailed, contracts, approved: false });
    const approvedGroups = buildGroups(apprRows, { user, selfOk, detailed, contracts, approved: true });

    return { statusCode: 200, headers, body: JSON.stringify({ ok: true, name: user.name, sites, groups: out, approvedGroups, nextSend }) };
  } catch (err) {
    console.error(err);
    return { statusCode: 502, headers, body: '{"ok":false,"error":"server"}' };
  }
};
