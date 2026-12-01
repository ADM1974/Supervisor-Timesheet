// Call-out pay for the payroll page: what each call-out job is worth, with the working shown.
//
// BRISBANE ONLY for now: other ports have different allowances, so a site gets call-out pay
// worked out only when it has rules in RULES_BY_SITE (keyed by the site code at the start of
// the site name, e.g. "BNE"). Add a port by adding its rules there.
//
// BNE — employment contract cl. 10.3, 11.5 and 11.6:
//  - On-call fee: $205 for each week on the on-call roster (the weekly "On call" allowance),
//    whether or not there's a call-out.
//  - Each call-out is paid the HIGHER of
//      (a) the actual hours at overtime rates: Mon–Fri 150% for the first 3 h then 200%;
//          Saturday 200%; Sunday 250%; public holiday 300%; or
//      (b) 4 hours at the ordinary hourly rate.
// Only call-out jobs count: lines ticked "Call-out" (on call). "Call-Out - Working Hours" is
// taken while already at work, so it's paid as ordinary time and isn't worked out here.
// Each call-out line is one call-out (its own minimum). The day is the line's date.
//
// The ordinary hourly rate comes from the Workers list's number column "HourlyRate"
// (payroll fills it in on the Sites & staff tab). With no rate the pay is shown as hours at
// the ordinary rate, so payroll can still see which way it falls.
// Public holidays: date.nager.at by the site's region (Sites column HolidayRegion, or guessed
// from the site code), plus the optional SharePoint list "PublicHolidays" — the same as the
// staff app, so a day shows as a holiday here exactly when it does on the timesheet.

const RULES_BY_SITE = {
  BNE: {
    port: 'Brisbane', contract: 'employment contract cl. 10.3, 11.5, 11.6',
    onCallWeekFee: 205,
    minHours: 4,
    weekdayFirstHours: 3, weekdayFirst: 1.5, weekdayAfter: 2,
    saturday: 2, sunday: 2.5, publicHoliday: 3,
  },
};
const RULES = RULES_BY_SITE.BNE;
const siteCode = site => ((/^[A-Z]{3}(?![A-Z])/.exec(String(site || '').trim().toUpperCase()) || [])[0] || '');
const rulesFor = site => RULES_BY_SITE[siteCode(site)] || null;

const r2 = n => Math.round((Number(n) || 0) * 100) / 100;
const pct = x => Math.round(x * 100) + '%';
const money = n => '$' + r2(n).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
const hrs = n => { const v = r2(n); return (Number.isInteger(v) ? v.toFixed(1) : String(v)) + ' h'; };

// "Call-out" (on call) yes; "Call-Out - Working Hours" no.
const isCalloutJob = name => /call.?out/i.test(String(name || '')) && !/working/i.test(String(name || ''));
const isOnCallAllowance = name => /^on.?call$/i.test(String(name || '').trim());

function dayKind(date, holiday) {
  if (holiday) return 'ph';
  const wd = new Date(date + 'T00:00:00Z').getUTCDay();
  return wd === 0 ? 'sun' : wd === 6 ? 'sat' : 'weekday';
}
const KIND_NAME = { weekday: 'Weekday', sat: 'Saturday', sun: 'Sunday', ph: 'Public holiday' };

// One call-out: { date, hours, holiday?, rate? } → the pay, and the working in plain lines.
function calloutCalc({ date, hours, holiday, rate }, R = RULES) {
  const h = Math.max(0, Number(hours) || 0);
  const kind = dayKind(date, holiday);
  const parts = [];
  if (kind === 'weekday') {
    const first = Math.min(h, R.weekdayFirstHours), after = Math.max(0, h - R.weekdayFirstHours);
    if (first > 0) parts.push({ hours: first, x: R.weekdayFirst });
    if (after > 0) parts.push({ hours: after, x: R.weekdayAfter });
  } else if (h > 0) parts.push({ hours: h, x: kind === 'sat' ? R.saturday : kind === 'sun' ? R.sunday : R.publicHoliday });
  const overtimeHours = r2(parts.reduce((t, p) => t + p.hours * p.x, 0));     // in ordinary-rate hours
  const minHours = R.minHours;
  const used = overtimeHours > minHours ? 'overtime' : 'minimum';
  const paidHours = Math.max(overtimeHours, minHours);
  const rt = Number(rate) > 0 ? Number(rate) : null;
  const $ = n => (rt ? ' = ' + money(n * rt) : '');
  const ot = parts.length ? parts.map(p => `${hrs(p.hours)} × ${pct(p.x)}`).join(' + ') + ` = ${hrs(overtimeHours)}` : '0 h';
  const steps = [
    `${KIND_NAME[kind]}${holiday ? ' (' + holiday + ')' : ''} call-out, ${hrs(h)} worked${rt ? ', ordinary rate ' + money(rt) + '/h' : ''}`,
    `Actual hours at overtime rates: ${ot}${$(overtimeHours)}`,
    `Minimum: ${minHours} h × 100% = ${hrs(minHours)}${$(minHours)}`,
    `Paid the higher: ${used === 'minimum' ? 'the 4-hour minimum' : 'actual hours at overtime rates'} → ${hrs(paidHours)}${rt ? ' × ' + money(rt) + ' = ' + money(paidHours * rt) : ' at the ordinary rate'}`,
  ];
  if (used === 'minimum') {                             // when actual hours would take over
    const take = R.minHours / (kind === 'weekday' ? R.weekdayFirst : parts[0] ? parts[0].x : kind === 'sat' ? R.saturday : kind === 'sun' ? R.sunday : R.publicHoliday);
    steps.push(`(On a ${kind === 'weekday' ? 'weekday' : KIND_NAME[kind]} the actual hours only pay more after ${r2(take)} h.)`);
  }
  return {
    date, hours: r2(h), kind, kindName: KIND_NAME[kind], holiday: holiday || '', parts, overtimeHours, minHours,
    used, paidHours: r2(paidHours), rate: rt, amount: rt ? r2(paidHours * rt) : null, steps,
  };
}

// One person's lines for ONE pay week (payroll page shape: { id, date, site?, status, allow, hr, jobs, wo }) →
// { items:[call-out calc + line info], onCall:{weeks, fee}, paidHours, amount, rate, waiting }.
// holidayOf(site, date) → holiday name or ''. Sent-back lines are left out; totals count approved
// lines only (waiting ones are listed, marked, and totalled separately).
function personCallouts(lines, { rate, holidayOf, site }) {
  const rt = Number(rate) > 0 ? Number(rate) : null;
  const items = [], noRules = new Set();
  let R = null;
  for (const l of lines || []) {
    if (l.allow || l.status === 'Rejected' || !(l.jobs || []).some(isCalloutJob)) continue;
    const at = l.site || site || '', rules = rulesFor(at);
    if (!rules) { noRules.add(at || '?'); continue; }     // other ports: not worked out here
    R = R || rules;
    const c = calloutCalc({ date: l.date, hours: l.hr, holiday: holidayOf ? holidayOf(at, l.date) : '', rate: rt }, rules);
    items.push({ ...c, id: l.id, wo: l.wo || '', site: at, status: l.status, approved: l.status === 'Approved' });
  }
  items.sort((a, b) => a.date.localeCompare(b.date));
  // On call: the weekly "On call" allowance (lines are one pay week, so at most one fee).
  const ocLines = (lines || []).filter(l => l.allow && isOnCallAllowance(l.allow) && l.status !== 'Rejected' && rulesFor(l.site || site));
  R = R || (ocLines[0] && rulesFor(ocLines[0].site || site)) || rulesFor(site);
  const onCallWeeks = ocLines.some(l => l.status === 'Approved') ? 1 : 0;
  const onCallWaiting = !onCallWeeks && ocLines.length ? 1 : 0;
  const ap = items.filter(i => i.approved);
  const paidHours = r2(ap.reduce((t, i) => t + i.paidHours, 0));
  const fee = R ? r2(onCallWeeks * R.onCallWeekFee) : 0;
  return {
    items, rate: rt,
    port: R ? R.port : '', contract: R ? R.contract : '', noRules: [...noRules],
    onCall: { weeks: onCallWeeks, waiting: onCallWaiting, feePerWeek: R ? R.onCallWeekFee : 0, fee },
    paidHours, calloutAmount: rt ? r2(paidHours * rt) : null,
    total: rt ? r2(paidHours * rt + fee) : null,
    waiting: items.filter(i => !i.approved).length,
    any: items.length > 0 || ocLines.length > 0,
  };
}

// ---- hourly rates (Workers.HourlyRate; also accepts OrdinaryRate / PayRate / Rate) ----
function ratesFromWorkers(items) {
  const out = {};
  for (const it of items || []) {
    const f = it.fields || {};
    const name = String(f.Title || '').trim().toLowerCase();
    const v = [f.HourlyRate, f.OrdinaryRate, f.PayRate, f.Rate].map(Number).find(n => n > 0);
    if (name && v) out[name] = v;
  }
  return out;
}

// ---- public holidays (same rules as the staff app's holidays.js) ----
const CODE_REGION = {
  BNE: 'AU-QLD', OOL: 'AU-QLD', CNS: 'AU-QLD', TSV: 'AU-QLD',
  SYD: 'AU-NSW', WSI: 'AU-NSW', NTL: 'AU-NSW',
  MEL: 'AU-VIC', AVV: 'AU-VIC', ADL: 'AU-SA', PER: 'AU-WA', CBR: 'AU-ACT', HBA: 'AU-TAS', DRW: 'AU-NT',
  AKL: 'NZ-AUK', WLG: 'NZ-WGN', CHC: 'NZ-CAN', ZQN: 'NZ-OTA', DUD: 'NZ-OTA',
};
function regionForSite(name, setRegion) {
  const set = String(setRegion || '').trim().toUpperCase();
  if (set) return set;
  const code = (/^[A-Z]{3}\b/.exec(String(name || '').trim().toUpperCase()) || [])[0];
  return CODE_REGION[code] || '';
}
const _years = {};
function countryYear(country, year) {
  const k = country + year;
  if (!_years[k]) {
    _years[k] = fetch(`https://date.nager.at/api/v3/PublicHolidays/${year}/${country}`)
      .then(r => (r.ok ? r.json() : [])).catch(() => [])
      .then(list => { if (!Array.isArray(list) || !list.length) { delete _years[k]; return []; } return list; });
  }
  return _years[k];
}
// sites: [{ name, holidayRegion }], extra: PublicHolidays list items → holidayOf(site, date)
async function holidayLookup(siteInfo, extraItems, from, to) {
  const extra = [];
  for (const it of extraItems || []) {
    const f = it.fields || {};
    const date = String(f.HolidayDate || f.Date || '').slice(0, 10), name = String(f.Title || '').trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(date) && name) extra.push({ date, name, regions: String(f.Region || '').split(/[;,]/).map(x => x.trim().toUpperCase()).filter(Boolean) });
  }
  const bySite = {};
  const years = [...new Set([String(from).slice(0, 4), String(to).slice(0, 4)])];
  await Promise.all((siteInfo || []).map(async s => {
    const out = {}, region = regionForSite(s.name, s.holidayRegion), country = region.split('-')[0];
    if (country) {
      for (const list of await Promise.all(years.map(y => countryYear(country, y)))) {
        for (const h of list) {
          if (h.date < from || h.date > to) continue;
          if (Array.isArray(h.types) && !h.types.includes('Public')) continue;
          const here = h.global || (region.includes('-') && (h.counties || []).includes(region));
          if (here && !out[h.date]) out[h.date] = h.name || h.localName;
        }
      }
    }
    const up = String(s.name || '').trim().toUpperCase();
    for (const h of extra) {
      if (h.date < from || h.date > to) continue;
      if (!h.regions.length || h.regions.includes(region) || h.regions.includes(country) || h.regions.includes(up)) out[h.date] = out[h.date] || h.name;
    }
    bySite[String(s.name || '').trim().toLowerCase()] = out;
  }));
  return (site, date) => (bySite[String(site || '').trim().toLowerCase()] || {})[date] || '';
}

module.exports = { RULES, RULES_BY_SITE, rulesFor, calloutCalc, personCallouts, ratesFromWorkers, holidayLookup, isCalloutJob, isOnCallAllowance, regionForSite, money };
