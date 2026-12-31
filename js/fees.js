// A service's monthly fee, month by month (Tim, 26 Dec 2026). The fee at the start is on the TSA register. When it changes, the programme
// office types the new fee on the TSA Cost Tracker's Forecast row, in the month it starts, and it carries forward to the end of the term;
// earlier months keep the fee they had. The register's "Fee changes" column (worked out by the workbook) lists them: "2026-10=3000; 2027-01=2500",
// in the reporting currency, before any extension mark-up. Everything in the panel that needs a fee asks here, for a month.
import { fromSerial, toSerial, asOf } from './util.js?v=0.17.26.20261231010405';

const num = (v) => Number(v) || 0;
export const TRACKER = 'TSA Cost Tracker', FIRST_ROW = 14, FIRST_COL = 24;   // the Forecast row of the register's first service; X = the closing month
const monthOf = (n) => { const d = fromSerial(n); return d ? toSerial(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), 1))) : 0; };
export const firstOfMonth = monthOf;

/** The fee changes typed for a service: [{m: the month it starts, fee}], in order. */
export function feeChanges(rec) {
  return String(rec.get('Fee changes') || '').split(';').map((x) => /^\s*(\d{4})-(\d\d)=([\d.,]+(?:E[-+]?\d+)?)\s*$/i.exec(x)).filter(Boolean)
    .map((m) => ({ m: toSerial(new Date(Date.UTC(+m[1], +m[2] - 1, 1))), fee: Number(m[3].replace(',', '.')) })).sort((a, b) => a.m - b.m);
}
/** The monthly fee at the start of the service, in the reporting currency. */
export const startFee = (rec) => num(rec.get('Monthly fee (reporting currency)'));
/** A function giving the monthly fee (reporting currency, before mark-ups) in force in month m. */
export function feeRule(rec, only) {   // only: which changes to count (the current plan leaves out those agreed since)
  const first = startFee(rec), list = only ? feeChanges(rec).filter(only) : feeChanges(rec);
  if (!list.length) return () => first;
  return (m) => { let f = first; for (const c of list) { if (c.m > m) break; f = c.fee; } return f; };
}
/** The fee in force today. */
export const feeNow = (store, rec) => feeRule(rec)(monthOf(asOf(store.names)));
/** One unit of the service's own currency, in the reporting currency. */
export function feeRate(store, rec) {
  const own = num(rec.get('Monthly fee (key input)')), rep = startFee(rec), ccy = String(rec.get('Fee currency') || ''), n = store.names;
  if (!ccy || ccy === n.RepCcy) return 1;
  if (own && rep) return rep / own;
  const c = store.has('tblCurrencies') ? store.records('tblCurrencies').find((r) => r.get('Code') === ccy) : null;
  return c && num(c.get('Rate')) && num(n.RepRate) ? num(c.get('Rate')) / num(n.RepRate) : 0;
}
/** The fee in force today in the service's own currency. */
export function feeNowOwn(store, rec) {
  if (!feeChanges(rec).length) return num(rec.get('Monthly fee (key input)'));
  const r = feeRate(store, rec); return r ? Math.round(feeNow(store, rec) / r * 100) / 100 : 0;
}
/** Does this Hub hold fees month by month? (Hubs from before 0.17.22 have one fee for the whole term.) */
export const hasFeeMonths = (store) => !!(store.t.tblTSA && store.t.tblTSA.idx['Fee changes'] != null);

const OUT = /^(Rejected|Withdrawn)$/;
/** The change request that records a fee change for this service and month, if there is one. */
export const requestFor = (store, id, m) => (store.has('tblChange') ? store.records('tblChange') : []).find((r) => r.get('Request type') === 'Fee change'
  && r.get('TSA ID') === id && num(r.get('New fee applies from')) && monthOf(num(r.get('New fee applies from'))) === m && !OUT.test(r.get('Status')));
/** Fee changes on the Cost Tracker with no change request, the workbook's DQ-51. */
export function unrecorded(store) {
  if (!hasFeeMonths(store) || !store.t.tblChange || store.t.tblChange.idx['New fee applies from'] == null) return [];
  return store.records('tblTSA').filter((r) => r.get('TSA ID')).flatMap((r) => feeChanges(r).filter((c) => !requestFor(store, r.get('TSA ID'), c.m)).map((c) => ({ rec: r, ...c })));
}
