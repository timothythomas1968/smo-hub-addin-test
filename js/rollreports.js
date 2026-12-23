// Moving to a new reporting period (test findings XF-055, P2-017, P2-182 and P2-190, Dec 2026). The Workstream Reports sheet holds
// one period of reports. Before a new period starts, the finished one is saved to the history (rows of values under the live rows on
// Consolidated WS Reporting, as the sheet's own note says to do by hand); the first report of the new period then clears the old ones,
// so last period's reports are never counted, or shown, as this period's.
import { fromSerial, toSerial, periodStart, isUS, fmtMonth } from './util.js?v=0.17.6.20261223130905';

export const RSHEET = 'Workstream Reports', SEC0 = 9, SECH = 35;
const T = 'tblStatus';
const KEEP = ['Workstream', 'Period', 'Scope', 'RAG', 'Summary', 'Achievements', 'Next steps', 'Path to green', 'Escalations', 'Cost commentary', 'Shared summary', 'Entered by'];
const mStart = (n) => { const d = fromSerial(n); return d ? toSerial(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), 1))) : 0; };
const num = (v) => Number(v) || 0;
const mKey = (n) => { const d = fromSerial(mStart(n)); return d ? `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}` : ''; };   // "2026-09"

/** True when the reports on the sheet belong to an earlier period than the reporting date's. */
export function reportsStale(store) {
  const p = num(store.names.WR_Period), RD = num(store.names.RD);
  return !!(p && RD && periodStart(p) < periodStart(RD));
}

/** One status row per workstream for a month: the live row while it is the reporting month, the stored one afterwards. */
export function statusFor(store, month) {
  // the live row is the month's own only while the Workstream Reports sheet does not already hold a later month's reports
  const m = mStart(month), live = m === mStart(num(store.names.RD)) && mStart(num(store.names.WR_Period)) <= m, out = new Map();
  store.records(T).filter((r) => (r.get('Scope') || 'Overall') === 'Overall' && mStart(num(r.get('Period'))) === m).forEach((r) => {
    const ws = r.get('Workstream'), was = out.get(ws);
    if (!was || (live ? r.sugg('Period') && !was.sugg('Period') : !r.sugg('Period'))) out.set(ws, r);
  });
  return [...out.values()];
}
/** Every month's status up to the reporting month, one row per workstream per month. A month that has been saved to the history is on
 *  the sheet twice while it is still the reporting month (live and stored), so counting the rows as they stand counted every
 *  workstream twice (0.17.4 re-test, 23 Dec 2026). Every report reads the status through here. */
export function statusRows(store) {
  const RD = mStart(num(store.names.RD)), per = (r) => mStart(num(r.get('Period')));
  const months = [...new Set(store.records(T).map(per))].filter((m) => m && (!RD || m <= RD)).sort((a, b) => a - b);
  return months.flatMap((m) => statusFor(store, m));
}
export const isStored = (store, month) => store.records(T).some((r) => !r.sugg('Period') && mStart(num(r.get('Period'))) === mStart(month));

/** Who had reported in an earlier month, noted when it was saved to the history. A month saved before 0.17.2 has no note: those with
 *  their own summary count. */
export function reportedIn(store, month) {
  const note = (store.src.getSetting('reports-in') || {})[mKey(month)];
  if (Array.isArray(note)) return new Set(note);
  return new Set(statusFor(store, month).filter((r) => !r.sugg('Summary') && String(r.get('Summary') || '').trim() && !/^\d+ live services?, \d+ exited\./.test(r.get('Summary'))).map((r) => String(r.get('Workstream'))));
}
async function noteReported(store, month) {
  if (mStart(num(store.names.WR_Period)) !== mStart(month)) return;   // the sheet holds another month's reports
  const codes = (store.names.WRS_WS || []).map(String), sums = store.names.WRS_Sum || [];
  const was = store.src.getSetting('reports-in') || {}, inNow = codes.filter((c, i) => c && String(sums[i] ?? '').trim());
  await store.src.setSetting('reports-in', { ...was, [mKey(month)]: inNow });
}

/** Save the reporting month's status to the history: every live row, as it reads now. A month saved again replaces its earlier copy
 *  (weekly and two-weekly programmes keep one entry a month, the latest). Returns how many workstreams were saved. */
export async function saveHistory(store) {
  await store.need([T]);
  const RP = mStart(num(store.names.RD));
  const live = store.records(T).filter((r) => r.sugg('Period') && mStart(num(r.get('Period'))) === RP);
  await noteReported(store, RP).catch(() => {});
  if (!live.length) return 0;
  const old = new Map(store.records(T).filter((r) => !r.sugg('Period') && mStart(num(r.get('Period'))) === RP).map((r) => [`${r.get('Workstream')}|${r.get('Scope') || 'Overall'}`, r.i]));
  await store.saveMany(T, live.map((r) => {
    const row = Object.fromEntries(KEEP.map((k) => [k, r.get(k)]));
    row.Period = RP;
    const i = old.get(`${row.Workstream}|${row.Scope || 'Overall'}`);
    return { i: i == null ? null : i, changes: row };
  }), { log: [{ item: `Status for ${fmtMonth(RP)}`, field: 'History', from: '', to: `${live.length} rows saved` }] });   // one line in the log: a line per cell filled it in two years
  return live.length;
}

// The formula each report cell starts with: what was pasted from the lead's file, or else the Hub's suggestion (wr_part.py, inp()).
function startFormulas(s, k) {
  const c = `INDEX(WS_Code,${k})`, red = isUS() ? 'Red' : 'Red';
  const rag = `=IF(M${s + 5}<>"",M${s + 5},IF(${c}="","",IF(COUNTIFS(TSA_WS,${c},TSA_DRAG,"${red}")+COUNTIFS(TSA_WS,${c},TSA_XRAG,"${red}")>0,"Red",IF(COUNTIFS(TSA_WS,${c},TSA_DRAG,"Amber")+COUNTIFS(TSA_WS,${c},TSA_XRAG,"Amber")+COUNTIFS(SP_WS,${c},SP_Status,"Late")>0,"Amber","Green"))))`;
  return [{ addr: `C${s + 5}`, f: rag }, { addr: `F${s + 5}`, f: `=IF(P${s + 5}<>"",P${s + 5},"")` },
    ...[6, 7, 8, 9, 10].map((o) => ({ addr: `C${s + o}`, f: `=IF(M${s + o}<>"",M${s + o},"")` }))];
}

/** Before the first report of a new period is written: keep the old period (from the sheet, if it was not saved when the date moved)
 *  and clear its reports. Does nothing when the sheet already holds this period. */
export async function startPeriod(store) {
  if (!reportsStale(store)) return false;
  const codes = (store.names.WS_Code || []).map(String), was = mStart(num(store.names.WR_Period));
  const used = codes.map((c, i) => ({ c, k: i + 1, s: SEC0 + SECH * i })).filter((x) => x.c);
  if (!used.length) return false;
  const last = used[used.length - 1].s + 32;
  if (was !== mStart(num(store.names.RD))) {   // a new month: anything not stored yet goes to the history first
    await store.need([T]);
    const have = new Set(store.records(T).filter((r) => !r.sugg('Period') && mStart(num(r.get('Period'))) === was).map((r) => String(r.get('Workstream'))));
    const g = await store.readRange(RSHEET, `B${SEC0}:I${last}`);
    const rows = used.filter((x) => !have.has(x.c) && String(g[x.s - SEC0 + 6][1] || '').trim()).map((x) => {
      const at = (o) => String(g[x.s - SEC0 + o][1] ?? '');
      return { i: null, changes: { Workstream: x.c, Period: was, Scope: 'Overall', RAG: at(5), Summary: at(6), Achievements: at(7), 'Next steps': at(8), 'Path to green': at(9), Escalations: at(10),
        'Shared summary': at(5) === 'Green' ? 'Progressing to plan.' : 'Recovery actions agreed; see path to green.' } };
    });
    if (rows.length) await store.saveMany(T, rows);
  }
  await store.clearReports(RSHEET, used.map((x) => ({ paste: `L${x.s + 5}:S${x.s + 32}`, lists: `B${x.s + 14}:I${x.s + 32}`, cells: startFormulas(x.s, x.k) })));
  await store.writeNames([['WR_Period', num(store.names.RD)]]);
  return true;
}
