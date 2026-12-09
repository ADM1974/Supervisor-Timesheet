// Amend + approve a worker's submitted week in ONE step, so a wrong timesheet
// doesn't have to be rejected (which would hold up the pay run). The supervisor can
// change the hours / work order / comment on each line and remove lines; the result
// is saved straight to Approved, stamped as amended.
//
// Body: { ids:[...], edits:{ "<rowId>":{hr,wo,comment} }, removedIds:[...] }
// Security: same re-check as decide.js — every id must currently be a Submitted row
// for a site this supervisor manages, and not the supervisor's own sheet.
//
// Over contract (after the changes): as decide.js — a supervisor's save keeps the week
// Submitted, "awaiting senior approval"; the senior approver's save approves it.
// Approved weeks: a worker's week that is already Approved but NOT yet processed for payroll
// can also be amended in place (fix hours / work order / comment, remove a line). The week stays
// Approved — the supervisor is the approver — and a "Amended by … on …" note is appended; we do
// NOT revert it to Submitted and do NOT touch ApprovedBy/ApprovedDate. Rows already marked
// "Processed for payroll by …" are excluded (locked forever). The existing Submitted amend &
// approve flow below is unchanged.
const { getAppToken, validateSupervisorToken, getSupervisorSites, getSubmittedForSites, getApprovedUnprocessedForSites, updateItem, deleteItem, ownsRow, overContract, mayApproveOwn, weekRunning, getSitesDetailed } = require('./supervisor');

exports.handler = async (event) => {
  const headers = { 'Content-Type': 'application/json' };
  const bad = msg => ({ statusCode: 400, headers, body: JSON.stringify({ ok: false, error: msg }) });

  const user = await validateSupervisorToken(event.headers && (event.headers.authorization || event.headers.Authorization));
  if (!user) return { statusCode: 401, headers, body: '{"ok":false}' };

  let data;
  try { data = JSON.parse(event.body || '{}'); } catch { return bad('bad json'); }

  const ids = (Array.isArray(data.ids) ? data.ids : []).map(x => String(x)).filter(Boolean);
  const edits = (data.edits && typeof data.edits === 'object') ? data.edits : {};
  const removed = new Set((Array.isArray(data.removedIds) ? data.removedIds : []).map(x => String(x)));
  const supNote = String(data.note || '').trim().slice(0, 500);
  if (!ids.length) return bad('no ids');

  try {
    const token = await getAppToken();
    const sites = await getSupervisorSites(token, user.email);
    if (!sites.length) return { statusCode: 403, headers, body: JSON.stringify({ ok: false, error: 'no sites' }) };

    const [rows, apprRows] = await Promise.all([getSubmittedForSites(token, sites), getApprovedUnprocessedForSites(token, sites)]);
    const detailed = await getSitesDetailed(token);                  // site close days → the "running" week boundary
    const selfOk = await mayApproveOwn(token, user.email);           // testing switch (Settings: SelfApprove)
    const mayTouch = it => selfOk || !ownsRow(it.fields, user);      // nobody amends their own sheet (unless SelfApprove)
    const allowed = new Map(rows.filter(mayTouch).map(it => [String(it.id), it]));
    const wasApproved = new Set();                                   // ids that came from the approved-unprocessed fetch
    for (const it of apprRows) {
      const id = String(it.id);
      if (!mayTouch(it) || allowed.has(id)) continue;                // dedupe: a Submitted row wins (it still needs approving)
      allowed.set(id, it);
      wasApproved.add(id);
    }
    const targets = ids.filter(id => allowed.has(id));
    if (!targets.length) return bad('nothing to update');
    // Amend saves straight to Approved, so (like Approve) only once the pay week has reached its last day
    if (targets.some(id => weekRunning(allowed.get(id).fields || {}, detailed))) return bad('This week is still running – amend and approve it from its last day. To fix a day now, use Reject and tick that day.');

    const nowIso = new Date().toISOString();
    const when = nowIso.slice(0, 16).replace('T', ' ');
    const who = user.name ? (user.name + ' <' + user.email + '>') : user.email;
    const newHours = it => {
      const id = String(it.id);
      if (removed.has(id)) return 0;
      const h = edits[id] && edits[id].hr != null ? parseFloat(edits[id].hr) : NaN;
      return !isNaN(h) && h >= 0 && h <= 24 ? h : (Number((it.fields || {}).Hours) || 0);
    };
    // Over-contract / senior-approval logic applies ONLY to the Submitted → Approved path.
    // An already-Approved week is past its close day and has been signed off, so it never holds.
    const subTargets = targets.filter(id => !wasApproved.has(id));
    const oc = await overContract(token, user, rows, subTargets, newHours);
    const hold = oc.overBy > 0 && !oc.senior;
    if (hold && oc.held) return bad('This week is over contract and is waiting for the senior approver.');
    const heldNote = hold ? ` — ${oc.overBy} h over the ${oc.contract} h contract, awaiting senior approval` : '';
    const overNote = !hold && oc.overBy > 0 ? ` (incl. ${oc.overBy} h over the ${oc.contract} h contract)` : '';
    const r2 = n => Math.round(n * 100) / 100;
    let approved = 0, amended = 0, removedCount = 0;

    for (const id of targets) {
      const f = allowed.get(id).fields || {};
      if (removed.has(id)) {
        try { await deleteItem(token, id); removedCount++; } catch (e) { console.warn('amend delete ' + id, e.message); }
        continue;
      }
      const e = edits[id] || {};
      const prev = String(f.Notes || '').trim();

      // ---- already-Approved line: edit in place, keep it Approved, stamp "Amended by …" ----
      if (wasApproved.has(id)) {
        const upd = {};
        if (e.hr != null) { const h = parseFloat(e.hr); if (!isNaN(h) && h >= 0 && h <= 24 && r2(h) !== r2(Number(f.Hours) || 0)) upd.Hours = r2(h); }
        if (e.wo != null) { const wo = String(e.wo).trim().slice(0, 200); if (wo !== String(f.WorkOrder || '').trim()) upd.WorkOrder = wo; }
        if (e.comment != null) { const c = String(e.comment).trim().slice(0, 500); if (c !== String(f.Comment || '').trim()) upd.Comment = c; }
        if (!Object.keys(upd).length) continue;                     // nothing actually changed — leave the approved row untouched
        const stamp = 'Amended by ' + who + ' on ' + when + (supNote ? ' · ' + supNote : '');
        upd.Notes = prev ? (prev + ' · ' + stamp) : stamp;
        upd.Status = 'Approved';                                    // keep it approved; do NOT set ApprovedBy/ApprovedDate
        try {
          try { await updateItem(token, id, upd); }
          catch (err) {
            if (!(upd.Comment && upd.Comment.length > 255 && /^graph update 400\b/.test(String(err.message)))) throw err;
            await updateItem(token, id, { ...upd, Comment: upd.Comment.slice(0, 255) });
          }
        } catch (err) {
          const { Comment, ...rest } = upd;                         // optional Comment column may not exist — keep the rest
          if (Comment == null) throw err;
          console.warn('amend(approved): full update failed, retrying without Comment —', err.message);
          await updateItem(token, id, rest);
        }
        amended++;
        continue;
      }

      // ---- Submitted line: amend & approve (unchanged behavior) ----
      const changed = (e.hr != null) || (e.wo != null) || (e.comment != null);
      const stamp = (hold ? (changed ? 'Amended, Supervisor OK' : 'Supervisor OK') : (changed ? 'Amended & approved' : 'Approved'))
        + ' by ' + who + ' on ' + when + overNote + heldNote + (supNote ? ' · ' + supNote : '');
      const notes = prev ? (prev + ' · ' + stamp) : stamp;

      const full = hold ? { Notes: notes } : { Status: 'Approved', ApprovedBy: who, ApprovedDate: nowIso, Notes: notes };
      if (e.hr != null) { const h = parseFloat(e.hr); if (!isNaN(h) && h >= 0 && h <= 24) full.Hours = h; }
      if (e.wo != null) full.WorkOrder = String(e.wo).trim().slice(0, 200);
      if (e.comment != null) full.Comment = String(e.comment).trim().slice(0, 500);

      try {
        try { await updateItem(token, id, full); }
        catch (err) {
          // A Comment too long for a single-line column (255): keep the first 255 rather than lose it.
          if (!(full.Comment && full.Comment.length > 255 && /^graph update 400\b/.test(String(err.message)))) throw err;
          await updateItem(token, id, { ...full, Comment: full.Comment.slice(0, 255) });
        }
      } catch (err) {
        // Optional columns (ApprovedBy/ApprovedDate/Comment) may not exist — retry
        // keeping the essential changes (hours/work order) + status + a note.
        const minimal = hold ? { Notes: notes } : { Status: 'Approved', Notes: notes };
        if (full.Hours != null) minimal.Hours = full.Hours;
        if (full.WorkOrder != null) minimal.WorkOrder = full.WorkOrder;
        console.warn('amend: full update failed, retrying minimal —', err.message);
        await updateItem(token, id, minimal);
      }
      approved++;
    }

    return { statusCode: 200, headers, body: JSON.stringify({ ok: true, approved: hold ? 0 : approved, held: hold ? approved : 0, amended, overBy: oc.overBy, removed: removedCount }) };
  } catch (err) {
    console.error(err);
    return { statusCode: 502, headers, body: JSON.stringify({ ok: false, error: 'server' }) };
  }
};
