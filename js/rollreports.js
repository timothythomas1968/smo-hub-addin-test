// Moving to a new reporting period (test findings XF-055, P2-017, P2-182 and P2-190, Dec 2026). The Workstream Reports sheet holds
// one period of reports. Before a new period starts, the finished one is saved to the history (rows of values under the live rows on
// Consolidated WS Reporting, as the sheet's own note says to do by hand); the first report of the new period then clears the old ones,
// so last period's reports are never counted, or shown, as this period's.
import { fromSerial, toSerial, periodStart, isUS, fmtMonth } from './util.js?v=0.17.19.20261225132510';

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

// Which month the status cards belong to (0.17.7; test finding, 23 Dec 2026: a status changed by hand in October showed as September's
// when the date went back, and then replaced September's history). The live rows on the sheet hold one month only, so:
//  - a month that is left is saved to the history, with what was typed on its cards, and its cards go back to their formulas;
//  - a month gone back to is shown as it was saved. Editing a card changes that saved row; a report brought in for it makes that
//    workstream live again;
//  - the latest month reached gets back what had been typed on its cards.
//  - a month jumped over, with nothing saved, shows nothing until somebody says they are working on it (0.17.7 re-test).
// Kept in the setting status-month: {top: the latest month reached, back: the month gone back to, touched: [codes], own: {m, cells: {code: [headings]}},
// typed: {code: [headings]} what was edited since going back, live: a month jumped over that is being worked on after all}
const SM = 'status-month';
export const LIVE = 31;   // the top rows of the table are the cards, worked out by formula, spare ones for new workstreams included: a saved month goes below them
const OWN = ['RAG', 'Summary', 'Achievements', 'Next steps', 'Path to green', 'Escalations', 'Shared summary', 'Entered by'];   // suggested by a formula until typed over
const note = (store) => store.src.getSetting(SM) || {};
/** The note and the history as they are in the workbook now: another person's panel may have moved the date since. A report brought in for a
 *  month gone back to was not marked as new, and was lost at the next move (Fable, 24 Dec 2026). */
async function freshNote(store) {
  if (store.freshSetting) await store.freshSetting(SM).catch(() => {});
  store.stale.add(T); await store.need([T]);
}
const liveRows = (store) => store.records(T).filter((r) => r.sugg('Period') && (r.get('Scope') || 'Overall') === 'Overall');
/** The reporting month is one gone back to, shown as it was saved. */
export function asSaved(store, month = num(store.names.RD)) { return note(store).back === mKey(month) && mStart(month) === mStart(num(store.names.RD)) && isStored(store, month); }

/** The reporting month is one jumped over: a later month has been reached and nothing was ever saved for it. */
export function gapMonth(store, month = num(store.names.RD)) { const n = note(store), k = mKey(month); return !!(n.top && k && k < n.top && n.live !== k) && mStart(month) === mStart(num(store.names.RD)) && !isStored(store, month); }
/** "Still working on this month?" can be offered: going back to live cards loses nothing, because no later month has been saved. */
export function canWorkOn(store) {
  const m = mStart(num(store.names.RD)); if (mStart(num(store.names.WR_Period)) > m) return false;
  return gapMonth(store) || (asSaved(store) && !store.records(T).some((r) => !r.sugg('Period') && mStart(num(r.get('Period'))) > m));
}
/** A card was edited while the month shows as it was saved: remembered, so that working on the month again keeps it. */
export async function noteTyped(store, ws, cols) {
  await freshNote(store);
  if (!asSaved(store)) return;
  const n = note(store), t = n.typed || {}, was = t[ws] || [], now = [...new Set([...was, ...cols.filter((c) => OWN.includes(c))])];
  if (now.length !== was.length) await store.src.setSetting(SM, { ...n, typed: { ...t, [ws]: now } });
}

/** One status row per workstream for a month: the live row while it is the reporting month, the stored one afterwards. */
export function statusFor(store, month) {
  const m = mStart(month), RDm = mStart(num(store.names.RD)), later = mStart(num(store.names.WR_Period)) > m, out = new Map();
  // the live row is the month's own only while the Workstream Reports sheet does not already hold a later month's reports
  const back = asSaved(store, m), touched = new Set(note(store).touched || []), stored = isStored(store, m);
  const live = (ws) => m === RDm && !later && (!back || touched.has(String(ws)));
  const gap = gapMonth(store, m);
  store.records(T).filter((r) => (r.get('Scope') || 'Overall') === 'Overall' && mStart(num(r.get('Period'))) === m).forEach((r) => {
    if (gap && r.sugg('Period')) return;
    if (later && !stored && r.sugg('Period')) return;   // an earlier month that was never saved: today's status is not its status
    const ws = r.get('Workstream'), was = out.get(ws);
    if (!was || (live(ws) ? r.sugg('Period') && !was.sugg('Period') : !r.sugg('Period'))) out.set(ws, r);
  });
  return [...out.values()];
}
/** A report has come in for the month gone back to: that workstream's card follows it again. */
export async function touchStatus(store, code) {
  await freshNote(store);
  if (gapMonth(store)) { await workOnMonth(store); return; }
  if (!asSaved(store)) return;
  const n = note(store); if (!(n.touched || []).includes(String(code))) await store.src.setSetting(SM, { ...n, touched: [...(n.touched || []), String(code)] });
}
/** What was typed on the cards of the reporting month, before it was left and since it was gone back to: {workstream: [headings]}. Each month's is
 *  kept (owns), or typing in a later month lost an earlier month's (Fable, 24 Dec 2026). */
export function typedCells(store) {
  const n = note(store), k = mKey(num(store.names.RD)), own = n.own && n.own.m === k ? n.own.cells : (n.owns || {})[k] || {}, cells = {};
  for (const ws of new Set([...Object.keys(own), ...Object.keys(n.typed || {})])) if (!(n.touched || []).includes(ws)) cells[ws] = [...new Set([...(own[ws] || []), ...((n.typed || {})[ws] || [])])];
  return cells;
}
/** "This is the month I am working on": its cards are live again, worked out from the reports and the registers, with everything that
 *  had been typed on them put back from the history (except where a report has come in since). */
export async function workOnMonth(store) {
  await freshNote(store);
  const n = note(store), k = mKey(num(store.names.RD));
  if (gapMonth(store)) { await store.src.setSetting(SM, { ...n, live: k, back: null, touched: [], typed: null }); return; }
  await putBack(store, typedCells(store));
  const { [k]: gone, ...rest } = n.owns || {};
  await store.src.setSetting(SM, { top: k, back: null, touched: [], own: null, typed: null, live: null, owns: rest });
}
/** What had been typed on the reporting month's cards goes back on them, from the history. cells: {workstream: [headings]}. Written even where the card
 *  already reads the same: on a month gone back to, the card's formula shows the saved wording, and moves on once the month is live (RX28, 25 Dec 2026). */
async function putBack(store, cells) {
  const RD = num(store.names.RD), stored = new Map(store.records(T).filter((r) => !r.sugg('Period') && mStart(num(r.get('Period'))) === mStart(RD)).map((r) => [String(r.get('Workstream')), r]));
  const list = [];
  for (const r of liveRows(store)) {
    const ws = String(r.get('Workstream')), s = stored.get(ws); if (!s) continue;
    const changes = Object.fromEntries((cells[ws] || []).map((c) => [c, s.get(c)])), cost = String(s.get('Cost commentary') ?? '');
    if (cost && cost !== String(r.get('Cost commentary') ?? '')) changes['Cost commentary'] = cost;
    if (Object.keys(changes).length) list.push({ i: r.i, changes });
  }
  if (list.length) await store.saveMany(T, list, { force: true, log: [{ item: `Cards for ${fmtMonth(RD)}`, field: 'Typed values', from: '', to: 'put back from the history' }] });
}

/** Before the reporting date moves to another month. Returns how many rows were saved to the history. */
export async function leaveMonth(store, to) {
  await store.reloadNames(); await freshNote(store);
  const R = mStart(num(store.names.RD)), V = mStart(to), n = note(store); if (!R || !V || R === V) return 0;
  const typed = liveRows(store).map((r) => ({ r, cols: OWN.filter((k) => !r.sugg(k) && String(r.get(k) ?? '') !== '') })).filter((x) => x.cols.length);
  const back = asSaved(store, R), gap = gapMonth(store, R); let kept = 0;
  if (!gap && mStart(num(store.names.WR_Period)) <= R && (back ? (n.touched || []).length : V > R || typed.length)) kept = await saveHistory(store);
  // one note for the move, written once: where it leaves from, and what the month it goes to will be
  const top = [n.top || '', mKey(R)].sort().pop(), k = mKey(V), older = k < top;
  const cellsOf = Object.fromEntries(typed.map((x) => [String(x.r.get('Workstream')), x.cols]));
  const owns = Object.fromEntries(Object.entries({ ...(n.owns || {}), ...(!back && kept && typed.length ? { [mKey(R)]: cellsOf } : {}) }).sort().slice(-6));
  await store.src.setSetting(SM, { owns, top: older ? top : k, back: older && isStored(store, V) ? k : null, touched: [], typed: null, live: null,
    own: !back && kept && typed.length && top === mKey(R) ? { m: mKey(R), cells: cellsOf } : n.own || null });
  // the cards go back to their formulas (what was typed is in the history); the internal cost note, which has no formula, is emptied
  if (kept || back) {
    const cells = liveRows(store).flatMap((r) => [...OWN.filter((c) => !r.sugg(c)), ...(String(r.get('Cost commentary') ?? '') !== '' ? ['Cost commentary'] : [])].map((c) => ({ i: r.i, h: c })));
    if (cells.length) await store.resetToFormula(T, cells, LIVE, `Cards cleared for the new month (${fmtMonth(R)} is in the history)`);
  }
  return kept;
}
/** After the reporting date has moved: the latest month gets back what had been typed on its cards. */
export async function enterMonth(store) {
  await freshNote(store);
  const k = mKey(num(store.names.RD)), n = note(store); if (!k || !(n.own && n.own.m === k) || n.back === k || k < n.top) return;
  await putBack(store, n.own.cells);
  await store.src.setSetting(SM, { ...n, own: null });
}

/** Every month's status up to the reporting month, one row per workstream per month. A month that has been saved to the history is on
 *  the sheet twice while it is still the reporting month (live and stored), so counting the rows as they stand counted every
 *  workstream twice (0.17.4 re-test, 23 Dec 2026). Every report reads the status through here. */
export function statusRows(store) {
  const RD = mStart(num(store.names.RD)), per = (r) => mStart(num(r.get('Period')));
  const months = [...new Set(store.records(T).map(per))].filter((m) => m && (!RD || m <= RD)).sort((a, b) => a - b);
  return months.flatMap((m) => statusFor(store, m));
}
/** Said plainly wherever a report shows an earlier month's status because its own month has none (0.17.8 re-test); '' otherwise. */
export function statusNote(store) {
  const RD = mStart(num(store.names.RD)), last = Math.max(0, ...statusRows(store).map((r) => mStart(num(r.get('Period')))));
  return RD && last && last < RD ? `No workstream status is saved for ${fmtMonth(RD)}. The status shown here is ${fmtMonth(last)}'s.` : '';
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
  if (mStart(num(store.names.WR_Period)) !== mStart(month)) {   // the sheet holds another month's reports: nobody has reported for this one
    // (or it is noted already), and a status typed on a card is not a report (Fable, 23 Dec 2026)
    const was = store.src.getSetting('reports-in') || {}; if (!Array.isArray(was[mKey(month)]) && !isStored(store, month)) await store.src.setSetting('reports-in', { ...was, [mKey(month)]: [] });
    return;
  }
  const codes = (store.names.WRS_WS || []).map(String), sums = store.names.WRS_Sum || [];
  const was = store.src.getSetting('reports-in') || {}, inNow = codes.filter((c, i) => c && String(sums[i] ?? '').trim());
  await store.src.setSetting('reports-in', { ...was, [mKey(month)]: inNow });
}

/** Save the reporting month's status to the history: every live row, as it reads now. A month saved again replaces its earlier copy
 *  (weekly and two-weekly programmes keep one entry a month, the latest). Returns how many workstreams were saved. */
export async function saveHistory(store) {
  await store.need([T]);
  const RP = mStart(num(store.names.RD));
  const live = statusFor(store, RP).filter((r) => r.sugg('Period'));   // in a month gone back to, only what has changed
  await noteReported(store, RP).catch(() => {});
  if (!live.length) return 0;
  const old = new Map(store.records(T).filter((r) => !r.sugg('Period') && mStart(num(r.get('Period'))) === RP).map((r) => [`${r.get('Workstream')}|${r.get('Scope') || 'Overall'}`, r.i]));
  await store.saveMany(T, live.map((r) => {
    const row = Object.fromEntries(KEEP.map((k) => [k, r.get(k)]));
    row.Period = RP;
    const i = old.get(`${row.Workstream}|${row.Scope || 'Overall'}`);
    return { i: i == null ? null : i, changes: row };
  }), { log: [{ item: `Status for ${fmtMonth(RP)}`, field: 'History', from: '', to: `${live.length} rows saved` }], below: LIVE });   // one line in the log: a line per cell filled it in two years
  return live.length;
}

/** A report written for a month the programme has since left (the date was moved meanwhile): it goes into that month's history, and onto the
 *  report sheet too while the sheet still holds that month. */
export async function fileEarlier(store, code, month, v) {
  await freshNote(store);
  const M = mStart(month), row = store.records(T).find((r) => !r.sugg('Period') && String(r.get('Workstream')) === code && (r.get('Scope') || 'Overall') === 'Overall' && mStart(num(r.get('Period'))) === M);
  if (!v.RAG) v = { ...v, RAG: row && row.get('RAG') ? row.get('RAG') : 'Green' };   // no rating picked: the one that month already had
  await store.saveMany(T, [{ i: row ? row.i : null, changes: { Workstream: code, Period: M, Scope: 'Overall', ...v, 'Shared summary': v.RAG === 'Green' ? 'Progressing to plan.' : 'Recovery actions agreed; see path to green.' } }], { below: LIVE });
  const was = store.src.getSetting('reports-in') || {}, k = mKey(M);
  if (String(v.Summary || '').trim()) await store.src.setSetting('reports-in', { ...was, [k]: [...new Set([...(Array.isArray(was[k]) ? was[k] : []), code])] });
  const n = (store.names.WS_Code || []).map(String).indexOf(code);
  if (n >= 0 && mStart(num(store.names.WR_Period)) === M) {
    const s = SEC0 + SECH * n;
    await store.writeCells(RSHEET, [{ addr: `C${s + 5}`, value: v.RAG }, ...['Summary', 'Achievements', 'Next steps', 'Path to green', 'Escalations'].map((x, i) => ({ addr: `C${s + 6 + i}`, value: v[x] || '' }))]);
  }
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
    if (rows.length) await store.saveMany(T, rows, { below: LIVE });
  }
  await store.clearReports(RSHEET, used.map((x) => ({ paste: `L${x.s + 5}:S${x.s + 32}`, lists: `B${x.s + 14}:I${x.s + 32}`, cells: startFormulas(x.s, x.k) })));
  await store.writeNames([['WR_Period', num(store.names.RD)]]);
  return true;
}
