// One definition of the service counts management asks about most: how many TSAs are open, how many have
// closed, how many close soon, and how many are past their exit date. Home, the TSA register, the governance
// pack (and later the executive summary, Teams and Finance) all use these, so the numbers always agree.
// Counts run from today (asOf), not the reporting date. The workbook holds the same rules (Today, TSA Status).
import { fmtDate, periodStart } from './util.js?v=0.17.11.20261223221716';
import { reportsStale, reportedIn } from './rollreports.js?v=0.17.11.20261223221716';

export const CLOSED = new Set(['Exited', 'Terminated']);
export const isOpen = (r) => !CLOSED.has(r.get('Status'));
const fc = (r) => Number(r.get('Forecast exit date')) || 0;

/** An expected (forecast) exit date, with the agreed one beside it when the two differ: an expected date is not an agreed one (0.17.10). */
export const exitText = (r) => { const f = fc(r), p = Number(r.get('Planned exit date')) || 0; return !f ? (p ? fmtDate(p) : '') : p && p !== f ? `${fmtDate(f)} (agreed ${fmtDate(p)})` : fmtDate(f); };
/** One sentence for every report whose figures run to expected dates; '' when every open service runs to its agreed date. */
export function expectedNote(store) {
  const list = store.records('tblTSA').filter((r) => isOpen(r) && !(Number(r.get('Actual exit date')) > 0) && fc(r) && Number(r.get('Planned exit date')) && fc(r) !== Number(r.get('Planned exit date')));
  const late = list.filter((r) => fc(r) > Number(r.get('Planned exit date'))).length, early = list.length - late;
  if (!list.length) return '';
  const bits = [late ? `${late} later` : '', early ? `${early} earlier` : ''].filter(Boolean).join(' and ');
  return `The forecast uses the date each service is expected to exit. For ${list.length} ${list.length === 1 ? 'service' : 'services'} that is not the agreed date (${bits}).`;
}

export const COUNT_RULES = {
  open: 'Open: services not yet exited or terminated.',
  closed: 'Closed: services exited or terminated.',
  soon: 'Closing in 90 days: open services with a forecast exit date within 90 days from today.',
  overdue: 'Exit overdue: open services whose forecast exit date has passed and no actual exit date is entered.'
};

/** The tests themselves, so a register filter and a tile count exactly the same rows. T = today as an Excel serial. */
export function countTests(T) {
  return {
    open: isOpen,
    closed: (r) => !isOpen(r),
    soon: (r) => isOpen(r) && fc(r) >= T && fc(r) <= T + 90,
    overdue: (r) => isOpen(r) && fc(r) > 0 && fc(r) < T && !(Number(r.get('Actual exit date')) > 0)
  };
}

export function serviceCounts(records, T) {
  const t = countTests(T), out = {};
  for (const k of Object.keys(t)) out[k] = records.filter(t[k]).length;
  out.total = records.length;
  return out;
}

/** Which way the fees go (N-R2-03). Forward services run from seller to buyer: the buyer pays for them, the seller is paid. */
export function feeSides(store) {
  const seller = store.names.Perspective === 'Seller';
  return seller ? { seller, fwd: 'TSA fees we receive', rev: 'reverse fees we pay', fwdHow: 'we receive', revHow: 'we pay', revWho: 'provided to us', revLong: 'services the other party provides to us' }
    : { seller, fwd: 'TSA fees we pay', rev: 'reverse fees we receive', fwdHow: 'we pay', revHow: 'we receive', revWho: 'we provide', revLong: 'services we provide to the other party' };
}

/** "as at 5 Oct 2026" wording for footnotes. */
export const asAtText = (T) => `Counts as at ${fmtDate(T)}.`;

/** Workstream reports in for the reporting month: a report is in when its section on the Workstream Reports sheet has a summary
 *  (the same rule as the Workstream report screen and Home on the sheet). Consolidated WS Reporting always has a RAG for every
 *  workstream, suggested from the registers when no report has come in, so it cannot be used to count reports. */
export function reportsIn(store) {
  const n = store.names, codes = (n.WRS_WS || []).map(String), sums = reportsStale(store) ? [] : n.WRS_Sum || [];   // reports still there from the period before are not this period's (XF-055)
  const back = Number(n.WR_Period) && Number(n.RD) && periodStart(n.RD) < periodStart(n.WR_Period);   // looking back at an earlier month (N-R4-01)
  const inSet = back ? reportedIn(store, Number(n.RD)) : new Set(codes.filter((c, i) => c && String(sums[i] ?? '').trim()));
  const active = store.records('tblWorkstreams').filter((r) => r.get('Active (Y/N)') === 'Y').map((r) => r.get('Code'));
  return { active, in: active.filter((c) => inSet.has(c)), waiting: active.filter((c) => !inSet.has(c)), has: (c) => inSet.has(c) };
}

/** An exit plan item is late once its planned finish has passed and it isn't complete, measured against today: one rule for Home, the
 *  exit plan and the reports (P1-075, XF-028). */
export const planLate = (r, T) => r.get('Status') !== 'Complete' && (Number(r.get('Planned finish')) || 0) > 0 && Number(r.get('Planned finish')) < T;

// Items a workstream lead updated from their report in this period, or proposed to close (brief 4.5): for the programme office to review.
export const LEAD_UPD = 'Lead updated on', LEAD_CLOSE = 'Close proposed (lead)';
export function leadUpdated(r, store) {
  return /^Y/i.test(String(r.get(LEAD_CLOSE) || '')) || (Number(r.get(LEAD_UPD)) || 0) >= periodStart(store.names.RD);
}
export function leadUpdates(store) {
  return ['tblRisks', 'tblIssues', 'tblDecisions'].flatMap((t) => (store.has(t) ? store.records(t).filter((r) => leadUpdated(r, store)) : []));
}

/** Vendor consents: one rule for Home, the workflow and the pack. A contract being replaced, or a wrong-pockets item, needs no consent. */
export const needsConsent = (r) => !['Replace', 'Wrong pockets'].includes(r.get('Action needed'));
export const consentOpen = (r) => r.get('Consent alert') === 'Outstanding' || !/^(Agreed|Not needed|Not required|Complete|Closed)/i.test(r.get('Status'));
