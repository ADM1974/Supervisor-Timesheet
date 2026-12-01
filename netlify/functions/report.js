// Payroll reporting: for a site + pay week, build a spreadsheet (.xlsx) and a PDF
// of the APPROVED hours and email them to payroll (cc the site's supervisor).
//
// This file is BOTH the manual "send now" endpoint (a signed-in supervisor posts
// { which:'last'|'current', site? }) AND exports buildAndSendForSite() for the
// scheduled job. Email goes out via Microsoft Graph sendMail using the app-only
// token — needs the app to have Mail.Send (application) granted, and these env
// vars:  SENDER_EMAIL (mailbox to send from), PAYROLL_EMAIL (recipient).
const { getAppToken, validateSupervisorToken, getSupervisorSites, getSitesDetailed, getApprovedForSites, weekForClose, jobAllowancesOf } = require('./supervisor');
const ExcelJS = require('exceljs');
const { PDFDocument, StandardFonts, rgb } = require('pdf-lib');

// { 'Call-out': 2, 'Call-Out - Working Hours': 1 } → "2 × Call-out, 1 × Call-Out - Working Hours" ('' if none).
const jobSummary = counts => Object.entries(counts || {}).sort((a, b) => a[0].localeCompare(b[0])).map(([j, n]) => `${n} × ${j}`).join(', ');

// ---- shape the approved rows into per-worker totals ----
function buildReportData(site, weekStart, weekEnd, rows) {
  const byWorker = {};
  for (const it of rows) {
    const f = it.fields || {};
    const key = String(f.ContractorId || f.Title || '').trim() || 'unknown';
    const w = byWorker[key] || (byWorker[key] = { name: String(f.Title || '').trim() || 'Worker', days: {}, total: 0, allowances: [], jobCounts: {}, approvedBy: new Set() });
    const date = String(f.EntryDate || '').slice(0, 10);
    const isAllow = String(f.RowType || '').toLowerCase() === 'allowance' || !!f.Allowance;
    if (isAllow) {
      w.allowances.push({ date, name: String(f.Allowance || 'Allowance').trim() });
    } else {
      const hr = Number(f.Hours) || 0;
      const jobs = jobAllowancesOf(f);                     // staff app: per-job allowances, e.g. Call-out
      for (const j of jobs) w.jobCounts[j] = (w.jobCounts[j] || 0) + 1;
      (w.days[date] = w.days[date] || []).push({ wo: String(f.WorkOrder || '').trim(), hr, jobs });
      w.total += hr;
    }
    const ab = String(f.ApprovedBy || '').trim();
    if (ab) w.approvedBy.add(ab);
  }
  const workers = Object.values(byWorker).map(w => ({
    name: w.name,
    total: Math.round(w.total * 100) / 100,
    jobCounts: w.jobCounts,
    days: Object.keys(w.days).sort().map(date => ({ date, lines: w.days[date] })),
    allowances: w.allowances.sort((a, b) => a.date.localeCompare(b.date)),
    approvedBy: [...w.approvedBy].join(', '),
  })).sort((a, b) => a.name.localeCompare(b.name));
  const grandTotal = Math.round(workers.reduce((s, w) => s + w.total, 0) * 100) / 100;
  const jobCounts = {};
  for (const w of workers) for (const [j, n] of Object.entries(w.jobCounts)) jobCounts[j] = (jobCounts[j] || 0) + n;
  return { site, weekStart, weekEnd, workers, grandTotal, jobCounts };
}

const KIND_LABEL = { daily: 'per shift / day', job: 'per job', weekly: 'weekly' };
// ---- spreadsheet ----
async function makeXlsx(rep) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(String(rep.site).slice(0, 28) || 'Payroll');
  ws.addRow([`Payroll — ${rep.site}`]).font = { bold: true, size: 14 };
  ws.addRow([`Pay week ${rep.weekStart} to ${rep.weekEnd} — APPROVED hours`]);
  ws.addRow([]);
  const head = ws.addRow(['Worker', 'Date', 'Work order', 'Hours', 'Per-job allowance', 'Allowance', 'Approved by']);
  head.font = { bold: true };
  for (const w of rep.workers) {
    for (const d of w.days) for (const l of d.lines) ws.addRow([w.name, d.date, l.wo, l.hr, l.jobs.join(', '), '', w.approvedBy]);
    for (const a of w.allowances) ws.addRow([w.name, a.date, '', '', '', a.name, w.approvedBy]);
    ws.addRow([`${w.name} — total`, '', '', w.total, jobSummary(w.jobCounts), '', '']).font = { bold: true };
    ws.addRow([]);
  }
  ws.addRow(['GRAND TOTAL', '', '', rep.grandTotal, jobSummary(rep.jobCounts), '', '']).font = { bold: true, size: 12 };
  ws.columns.forEach((c, i) => { c.width = i === 0 ? 24 : (i === 2 ? 26 : 16); });
  const al = rep.allowSummary;
  if (al && al.cols.length + al.people.length) {          // payroll page: allowance counts per person
    const sh = wb.addWorksheet('Allowances');
    sh.addRow([`Allowances — ${rep.site}, ${rep.weekStart} to ${rep.weekEnd} (approved)`]).font = { bold: true, size: 14 };
    sh.addRow([]);
    sh.addRow(['', '', ...al.cols.map(c => KIND_LABEL[c.kind] || '')]).font = { italic: true, color: { argb: 'FF667085' } };
    sh.addRow(['Worker', 'Shifts worked', ...al.cols.map(c => c.name)]).font = { bold: true };
    for (const p of al.people) {
      sh.addRow([p.name, Object.entries(p.shifts).map(([s, n]) => `${s} × ${n}`).join(', '), ...al.cols.map(c => p.counts[c.name] || null)]);
    }
    sh.addRow(['TOTAL', '', ...al.cols.map(c => al.totals[c.name] || 0)]).font = { bold: true };
    sh.columns.forEach((c, i) => { c.width = i === 0 ? 24 : i === 1 ? 26 : 16; });
  }
  if (rep.callouts && rep.callouts.length) {               // payroll page: call-out pay (Brisbane rules), with the working
    const cs = wb.addWorksheet('Call-out pay');
    const port = rep.callouts[0].port || '';
    cs.addRow([`Call-out pay — ${rep.site}, ${rep.weekStart} to ${rep.weekEnd} (approved, ${port} rules: ${rep.callouts[0].contract || ''})`]).font = { bold: true, size: 14 };
    cs.addRow(['Each call-out: the higher of actual hours at overtime rates (weekday 150% first 3 h then 200%, Sat 200%, Sun 250%, public holiday 300%) or 4 h at the ordinary rate. Plus the on-call fee for each week on the roster.']).font = { italic: true, color: { argb: 'FF667085' } };
    cs.addRow([]);
    cs.addRow(['Worker', 'Date', 'Day', 'Work order', 'Hours worked', 'Overtime-rate hours', 'Minimum hours', 'Paid on', 'Paid hours', 'Hourly rate', 'Amount', 'Working']).font = { bold: true };
    let grand = 0, missing = false;
    for (const p of rep.callouts) {
      for (const i of p.items) cs.addRow([p.name, i.date, i.kindName + (i.holiday ? ' (' + i.holiday + ')' : ''), i.wo, i.hours, i.overtimeHours, i.minHours,
        i.used === 'minimum' ? '4-hour minimum' : 'Actual hours', i.paidHours, p.rate, i.amount, i.steps.slice(1).join('  |  ')]);
      if (p.onCall.weeks) cs.addRow([p.name, '', 'On-call week', '', null, null, null, 'On-call fee', null, null, p.onCall.fee, `On the on-call roster: $${p.onCall.feePerWeek} a week`]);
      cs.addRow([`${p.name} — total to pay`, '', '', '', null, null, null, '', p.paidHours, p.rate, p.total, p.rate ? '' : 'No hourly rate set (Workers.HourlyRate): pay the paid hours at the ordinary rate' + (p.onCall.fee ? ` plus $${p.onCall.fee} on-call fee` : '')]).font = { bold: true };
      cs.addRow([]);
      if (p.total == null) missing = true; else grand += p.total;
    }
    cs.addRow(['TOTAL', '', '', '', null, null, null, '', null, null, Math.round(grand * 100) / 100, missing ? 'Leaves out people with no hourly rate' : '']).font = { bold: true, size: 12 };
    cs.columns.forEach((c, i) => { c.width = [24, 12, 22, 18, 10, 12, 10, 16, 10, 10, 12, 90][i] || 14; });
    for (const k of [10, 11]) cs.getColumn(k).numFmt = '$#,##0.00';
  }
  if (rep.leave && rep.leave.length) {                     // payroll page: approved leave in the week
    const lv = wb.addWorksheet('Leave');
    lv.addRow([`Leave — ${rep.site}, ${rep.weekStart} to ${rep.weekEnd}`]).font = { bold: true, size: 14 };
    lv.addRow([]);
    lv.addRow(['Worker', 'Date', 'Leave type', 'Payroll code', 'Hours']).font = { bold: true };
    for (const l of rep.leave) lv.addRow([l.name, l.date, l.type, l.code, l.hours]);
    lv.columns.forEach((c, i) => { c.width = i === 0 ? 24 : (i === 2 ? 26 : 14); });
  }
  return Buffer.from(await wb.xlsx.writeBuffer());
}

// ---- PDF (positioned text via pdf-lib; standard fonts, no external files) ----
async function makePdf(rep) {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const bold = await doc.embedFont(StandardFonts.HelveticaBold);
  const M = 42; let page = doc.addPage([595, 842]); let y = 800;
  const put = (text, f = font, size = 10, indent = 0) => {
    if (y < 48) { page = doc.addPage([595, 842]); y = 800; }
    page.drawText(String(text), { x: M + indent, y, size, font: f, color: rgb(0.12, 0.12, 0.12) });
    y -= size + 6;
  };
  put(`Payroll — ${rep.site}`, bold, 16);
  put(`Pay week ${rep.weekStart} to ${rep.weekEnd} — approved hours`, font, 10);
  y -= 6;
  for (const w of rep.workers) {
    put(`${w.name}    (${w.total} h${jobSummary(w.jobCounts) ? ', ' + jobSummary(w.jobCounts) : ''})`, bold, 12);
    for (const d of w.days) for (const l of d.lines) put(`${d.date}    ${l.wo || '-'}    ${l.hr} h${l.jobs.length ? '    [' + l.jobs.join(', ').toUpperCase() + ']' : ''}`, font, 10, 14);
    for (const a of w.allowances) put(`${a.date}    ${a.name}    [allowance]`, font, 10, 14);
    if (w.approvedBy) put(`approved by ${w.approvedBy}`, font, 8, 14);
    y -= 6;
  }
  y -= 6;
  put(`GRAND TOTAL: ${rep.grandTotal} h${jobSummary(rep.jobCounts) ? '  ·  ' + jobSummary(rep.jobCounts) : ''}`, bold, 13);
  const al = rep.allowSummary;
  if (al && al.people.length) {
    y -= 10;
    put('Allowances (approved)', bold, 12);
    for (const p of al.people) {
      const a = al.cols.filter(c => p.counts[c.name]).map(c => `${p.counts[c.name]} × ${c.name}`).join(', ');
      const s = Object.entries(p.shifts).map(([k, n]) => `${k} × ${n}`).join(', ');
      put(`${p.name}    ${a || 'no allowances'}${s ? '    shifts: ' + s : ''}`, font, 10, 14);
    }
    put(`Total: ${al.cols.map(c => `${al.totals[c.name]} × ${c.name}`).join(', ') || 'none'}`, bold, 10, 14);
  }
  if (rep.callouts && rep.callouts.length) {
    y -= 10;
    put(`Call-out pay (approved, ${rep.callouts[0].port || ''} rules)`, bold, 12);
    const $ = n => '$' + (Math.round(n * 100) / 100).toFixed(2);
    const plain = t => String(t).replace(/×/g, 'x').replace(/→/g, '->').replace(/[^\x20-\x7E]/g, '-');   // standard PDF fonts: plain ASCII
    for (const p of rep.callouts) {
      put(plain(`${p.name}    ${p.paidHours} h${p.rate ? ' x ' + $(p.rate) : ' (no hourly rate set)'}${p.onCall.fee ? '  +  on-call ' + $(p.onCall.fee) : ''}${p.total != null ? '  =  ' + $(p.total) : ''}`), bold, 10, 14);
      for (const i of p.items) {
        put(plain(`${i.date}  ${i.kindName}${i.holiday ? ' (' + i.holiday + ')' : ''}  ${i.wo || '-'}  ${i.hours} h worked  ->  ${i.paidHours} h${i.amount != null ? ' = ' + $(i.amount) : ''}`), font, 9, 28);
        for (const st of i.steps.slice(1)) put(plain(st), font, 8, 40);
      }
    }
  }
  if (rep.leave && rep.leave.length) {
    y -= 10;
    put('Leave', bold, 12);
    for (const l of rep.leave) put(`${l.name}    ${l.date}    ${l.type}${l.code ? ' (' + l.code + ')' : ''}    ${l.hours} h`, font, 10, 14);
  }
  return Buffer.from(await doc.save());
}

// ---- email via Graph sendMail (app-only; needs Mail.Send + SENDER_EMAIL/PAYROLL_EMAIL) ----
async function sendReport(token, rep, xlsxBuf, pdfBuf, ccEmails) {
  const sender = String(process.env.SENDER_EMAIL || '').trim();
  const payroll = String(process.env.PAYROLL_EMAIL || '').trim();
  if (!sender || !payroll) throw new Error('SENDER_EMAIL/PAYROLL_EMAIL not set');
  const base = `Payroll_${rep.site}_${rep.weekStart}_to_${rep.weekEnd}`.replace(/[^A-Za-z0-9_.-]/g, '_');
  const cc = [...new Set((ccEmails || []).map(e => String(e).trim().toLowerCase()).filter(Boolean).filter(e => e !== payroll.toLowerCase()))];
  const message = {
    subject: `Payroll — ${rep.site} — week ${rep.weekStart} to ${rep.weekEnd}`,
    body: { contentType: 'HTML', content: `<p>Approved hours for <b>${rep.site}</b>, pay week ${rep.weekStart} to ${rep.weekEnd}.</p><p>${rep.workers.length} worker(s) · <b>${rep.grandTotal} h</b> total${jobSummary(rep.jobCounts) ? ` · <b>${jobSummary(rep.jobCounts)}</b>` : ''}. Spreadsheet and PDF attached.</p>` },
    toRecipients: [{ emailAddress: { address: payroll } }],
    ccRecipients: cc.map(a => ({ emailAddress: { address: a } })),
    attachments: [
      { '@odata.type': '#microsoft.graph.fileAttachment', name: base + '.xlsx', contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', contentBytes: xlsxBuf.toString('base64') },
      { '@odata.type': '#microsoft.graph.fileAttachment', name: base + '.pdf', contentType: 'application/pdf', contentBytes: pdfBuf.toString('base64') },
    ],
  };
  const r = await fetch(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(sender)}/sendMail`, {
    method: 'POST', headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' },
    body: JSON.stringify({ message, saveToSentItems: true }),
  });
  if (!r.ok) throw new Error('sendMail ' + r.status + ' ' + (await r.text()));
}

// ---- one site, one week: build files + send (used by manual endpoint AND scheduler) ----
async function buildAndSendForSite(token, site, weekStart, weekEnd, ccEmails) {
  const rows = await getApprovedForSites(token, [site], weekStart, weekEnd);
  const rep = buildReportData(site, weekStart, weekEnd, rows);
  if (!rep.workers.length) return { site, sent: false, reason: 'no approved hours', weekStart, weekEnd };
  const [xlsx, pdf] = [await makeXlsx(rep), await makePdf(rep)];
  await sendReport(token, rep, xlsx, pdf, ccEmails);
  return { site, sent: true, workers: rep.workers.length, total: rep.grandTotal, weekStart, weekEnd };
}

// ---- manual endpoint: a signed-in supervisor sends their site(s)' report ----
exports.handler = async (event) => {
  const headers = { 'Content-Type': 'application/json' };
  const user = await validateSupervisorToken(event.headers && (event.headers.authorization || event.headers.Authorization));
  if (!user) return { statusCode: 401, headers, body: '{"ok":false}' };
  let data; try { data = JSON.parse(event.body || '{}'); } catch { return { statusCode: 400, headers, body: '{"ok":false,"error":"bad json"}' }; }
  try {
    const token = await getAppToken();
    const sites = await getSupervisorSites(token, user.email);
    if (!sites.length) return { statusCode: 403, headers, body: '{"ok":false,"error":"no sites"}' };
    const detailed = await getSitesDetailed(token);
    const weeksBack = String(data.which || 'last').toLowerCase() === 'current' ? 0 : 1;
    const targets = data.site ? sites.filter(s => s === data.site) : sites;
    const results = [];
    for (const site of targets) {
      const info = detailed[site] || { closeDayIndex: 0, approverEmails: [] };
      const { weekStart, weekEnd } = weekForClose(info.closeDayIndex, weeksBack);
      try { results.push(await buildAndSendForSite(token, site, weekStart, weekEnd, info.approverEmails)); }
      catch (e) { results.push({ site, sent: false, error: String((e && e.message) || e) }); }
    }
    return { statusCode: 200, headers, body: JSON.stringify({ ok: true, results }) };
  } catch (err) {
    console.error(err);
    return { statusCode: 502, headers, body: JSON.stringify({ ok: false, error: String((err && err.message) || err) }) };
  }
};

exports.buildAndSendForSite = buildAndSendForSite;
exports.buildReportData = buildReportData;
exports.makeXlsx = makeXlsx;
exports.makePdf = makePdf;
