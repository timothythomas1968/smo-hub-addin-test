// Finance figures for the panel's Finance and Executive summary screens, worked out live from the workbook
// (the same rules as the Teams Finance tab's data, design/mockup-spokes/make_data.py, without the simulated parts).
// A service is "running" in a month from its first month (service start, or closing) until it exits: the actual exit date,
// or else the date being compared (forecast exit, the current plan's planned exit, or the contract's initial end).
// Fees are the monthly fee in force each month (fees.js: a changed fee applies from its month on), in the reporting currency, with the extension mark-ups from Start Here after a service's initial
// term, as on the TSA Cost Tracker (Tim, 9 Dec 2026; before 0.13.6 the panel left them out). Months inside an approved
// extension whose mark-up the forum agreed or waived (Mark-up agreed on Change Requests) use that rate instead.
import { fromSerial, toSerial, asOf } from './util.js?v=0.17.27.20261231203608';
import { feeRule, startFee, feeNow, requestFor } from './fees.js?v=0.17.27.20261231203608';

const num = (v) => Number(v) || 0;
const mdiff = (a, b) => { const x = fromSerial(a), y = fromSerial(b); return (x.getUTCFullYear() - y.getUTCFullYear()) * 12 + x.getUTCMonth() - y.getUTCMonth(); };

/** The fee multiplier for month m (a month's first day): the contract tiers from the service's mark-up start (the sheet's
 *  DF.mult in defs3.py), or an agreed rate for the months an approved extension added. Same rule as the Cost Tracker. */
export function markupRule(store) {
  const n = store.names, pct = [1, 2, 3, 4].map((k) => num(n['MkPct' + k])), cum = [1, 2, 3].map((k) => num(n['MkCum' + k]));
  const agreed = {};
  if (store.has('tblChange')) store.records('tblChange').forEach((r) => {
    const v = r.get('Mark-up agreed (%)');
    if (r.get('Request type') !== 'Extend' || !/^(Approved|Implemented)$/.test(r.get('Status')) || v === '' || v == null) return;
    const from = num(r.get('Exit date before change')), to = num(r.get('Proposed exit date'));
    if (!from || !to) return;
    (agreed[r.get('TSA ID')] = agreed[r.get('TSA ID')] || []).push({ from, to, pct: num(v), id: r.get('CR ID') });
  });
  const eom = (m) => { const d = fromSerial(m); return toSerial(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + 1, 0))); };
  const contract = (m, mks) => {
    if (!mks || m < mks) return 1;
    const d = mdiff(m, mks);
    return 1 + (d < cum[0] ? pct[0] : d < cum[1] ? pct[1] : d < cum[2] ? pct[2] : pct[3]);
  };
  return {
    agreed,
    mult(id, m, mks) {
      const a = (agreed[id] || []).filter((x) => x.from <= eom(m) && x.to > m);
      return a.length ? 1 + a.reduce((s, x) => s + x.pct, 0) / a.length : contract(m, mks);
    },
    contract
  };
}
const mStart = (n) => { const d = fromSerial(n); return d ? toSerial(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), 1))) : 0; };
const addM = (n, k) => { const d = fromSerial(n); return toSerial(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + k, 1))); };
const yearOf = (n) => fromSerial(n).getUTCFullYear();
const qOf = (n) => { const d = fromSerial(n); return `Q${Math.floor(d.getUTCMonth() / 3) + 1} ${d.getUTCFullYear()}`; };

/** Pass-through is in use: the register is there and Start Here's Use_PT is not N (test 72). */
export const ptOn = (store) => store.has('tblPassThrough') && String(store.names.Use_PT ?? 'Y').trim().toUpperCase() !== 'N';

/** One one-off cost line at the reporting date, worked out here as on the sheet: what is spent, the forecast (the best estimate, or the spend
 *  once that is higher), and whether its Spend to month has passed with some of the estimate not spent (Tim, 23 Dec 2026). */
export function costLine(store, r) {
  const n = store.names, RD = num(n.RD), m0 = mStart(num(n.CloseDate) || RD), rate = num(r.get('Rate')) || 1, best = num(r.get('Best estimate'));
  let act = 0; for (let i = 0; i < 60 && addM(m0, i) <= RD; i++) act += num(r.get('M' + String(i + 1).padStart(2, '0')));
  const fac = Math.max(best, act), to = num(r.get('Spend to')), old = num(r.get('Forecast at completion (reporting currency)')), ours = num(r.get('Our share'));
  const buyer = r.get('Buyer share %'), part = old ? ours / old : buyer === '' || buyer == null ? 0 : n.Perspective === 'Seller' ? 1 - num(buyer) : num(buyer);
  return { r, rate, act, best, fac, share: fac * rate * part, to, ended: !!(to && mStart(to) <= mStart(RD) && num(r.get('Spend from')) <= RD && best - act >= 1), left: Math.max(0, best - act) };
}
export const endedCosts = (store) => (store.has('tblCostLines') && store.names.Use_CL !== 'N' ? store.records('tblCostLines').map((r) => costLine(store, r)).filter((x) => x.ended) : []);

/** What the money is worked out from. A screen that leaves one out is right only when another screen has already loaded it. */
export const MONEY_TABLES = ['tblTSA', 'tblChange', 'tblInvoices', 'tblWO', 'tblCostLines', 'tblPassThrough', 'tblBaselines'];
export function financeData(store) {
  // every screen that calls this must load MONEY_TABLES: Finance opened first was 12,600 too high without the agreed mark-ups (Fable, 23 Dec 2026)
  const n = store.names, T = asOf(n), RD = num(n.RD), close = num(n.CloseDate);
  const tsa = store.records('tblTSA').filter((r) => r.get('TSA ID'));
  // the current plan keeps the fees agreed when its baseline was made, so a fee changed since shows as a difference against it
  const base = currentBaseline(store), inPlan = (r) => (c) => { const cr = base && base.on ? requestFor(store, r.get('TSA ID'), c.m) : null; return !!cr && num(cr.get('Decision date')) > 0 && num(cr.get('Decision date')) <= base.on; };
  const rec = tsa.map((r) => ({
    id: r.get('TSA ID'), name: r.get('Service name'), dir: r.get('Direction') || 'Forward', status: r.get('Status'),
    fee: feeNow(store, r), feeAt: feeRule(r), planFee: feeRule(r, inPlan(r)), fee0: startFee(r), ccy: String(r.get('Fee currency') || ''), mks: num(r.get('Mark-up starts')), start: mStart(num(r.get('Service start')) || close),
    actual: num(r.get('Actual exit date')), fc: num(r.get('Forecast exit date')) || num(r.get('Planned exit date')), plan: num(r.get('Planned exit date')), contract: num(r.get('Initial end date')),
    ws: r.get('Workstream'), drag: r.get('Service delivery RAG'), xrag: r.get('Exit readiness RAG'), ptg: r.get('Path to green')
  }));
  // the months the programme runs: from the first service month to the month after the last exit (at most six years)
  const starts = rec.map((x) => x.start).filter(Boolean), ends = rec.flatMap((x) => [x.actual, x.fc, x.plan, x.contract]).filter(Boolean);
  // ... and at least to the end of the programme's span (SpanEnd: the longest the programme can run, up to five years)
  const m0 = mStart(Math.min(...(starts.length ? starts : [close || RD || T]))), m1 = mStart(Math.max(...(ends.length ? ends : [m0]), num(n.SpanEnd)));
  const months = [];
  for (let m = m0; m <= m1 && months.length < 72; m = addM(m, 1)) months.push(m);
  const running = (x, m, key) => x.start && x.start <= m && (x.actual || x[key] || 9e9) > m;
  // invoiced (actual) forward fees by service month, from the seller's invoices whichever side this Hub is on (0.17.3: a seller's
  // Hub took the buyer's invoices, the reverse services, for them): billed in the reporting currency less other charges
  // the seller sends one invoice per currency: a month is only partly invoiced while one of them is still expected (waiting: its
  // currencies), and those services stay at the forecast (they were left out: Fable, 24 Dec 2026)
  const act = {}, waiting = {};
  if (store.has('tblInvoices')) store.records('tblInvoices').forEach((r) => {
    const m = mStart(num(r.get('Service month'))), billed = num(r.get('Billed (reporting currency)'));
    if (!m || r.get('Issued by') === 'Buyer') return;
    if (!billed) { if (r.get('Status') === 'Expected') (waiting[m] = waiting[m] || new Set()).add(String(r.get('Currency') || '')); return; }
    act[m] = (act[m] || 0) + billed - num(r.get('Other charges billed'));
  });
  // work orders (approved or quoted, not rejected or cancelled) by target month
  const wo = {};
  // a cost only when the other side charges us: what we charge them (a seller's pass-through and work, usually) is income, not counted here
  const ours = n.Perspective === 'Seller' ? 'Seller' : 'Buyer';
  let theirs = 0;
  const cost = (r, col) => { if (String(r.get(col)) !== ours) return true; theirs++; return false; };
  const woList = store.has('tblWO') && n.Use_WO !== 'N' ? store.records('tblWO').filter((r) => !/^(Rejected|Cancelled|Canceled)$/.test(r.get('Status')) && cost(r, 'Providing party')).map((r) => ({
    id: r.get('WO ID'), title: r.get('Title'), status: r.get('Status'), amount: num(r.get('Approved amount')) || num(r.get('Quote')), m: mStart(num(r.get('Target completion')) || num(r.get('Approved on')) || RD || T), undated: !num(r.get('Target completion'))
  })) : [];
  // with no target completion: the month it was approved, or this month; always inside the programme's months, so the years add up to the tile
  woList.forEach((w) => { w.m = Math.min(Math.max(w.m, months[0]), months[months.length - 1]); wo[w.m] = (wo[w.m] || 0) + w.amount; });
  // pass-through expenses (P7): each charge's amount per month in the reporting currency, for the months it runs
  // (From up to, not including, To; no To: to the end of the programme's span). One-off charges fall in their From month.
  const pt = {};
  const ptList = ptOn(store) ? store.records('tblPassThrough').filter((r) => !/^(Cancelled|Canceled)$/.test(r.get('Status')) && cost(r, 'Charged by')).map((r) => ({
    id: r.get('PT ID'), charge: r.get('Charge'), cat: r.get('Category'), tsa: r.get('TSA ID'), status: r.get('Status'), freq: r.get('Frequency'),
    pm: num(r.get('Per month (reporting currency)')), pm2: r.get('New amount per month (reporting currency)') === '' || r.get('New amount per month (reporting currency)') == null ? null : num(r.get('New amount per month (reporting currency)')), from2: mStart(num(r.get('New amount from'))), from: mStart(num(r.get('From'))), to: mStart(num(r.get('To'))),
    thisY: num(r.get('This year (reporting currency)')), nextY: num(r.get('Next year (reporting currency)')), amount: num(r.get('Amount')), after: r.get('Runs after exit')
  })) : [];
  ptList.forEach((p) => {
    if (!p.from) return;
    if (p.freq === 'One-off') {
      const y = yearOf(p.from), ry = RD ? yearOf(RD) : y;
      const v = y === ry ? p.thisY : y === ry + 1 ? p.nextY : p.amount;
      pt[p.from] = (pt[p.from] || 0) + v; p.total = v; return;
    }
    let t = 0;
    for (let m = p.from, k = 0; (p.to ? m < p.to : m <= m1) && k < 72; m = addM(m, 1), k++) { const v = p.pm2 != null && p.from2 && m >= p.from2 ? p.pm2 : p.pm; pt[m] = (pt[m] || 0) + v; t += v; }   // a charge that changes part-way (30 Dec 2026)
    p.total = t;
  });
  // one-off separation costs: actual by month (M01 = the closing month) to the reporting month, then the rest of the forecast spread evenly
  const oc = {}; let ocBudget = 0, ocFac = 0, ocShare = 0, ocActual = 0;
  if (store.has('tblCostLines') && n.Use_CL !== 'N') store.records('tblCostLines').forEach((r) => {
    const rate = num(r.get('Rate')) || 1, L = costLine(store, r), fac = L.fac * L.rate;
    ocBudget += num(r.get('Budget (reporting currency)')); ocFac += fac; ocShare += L.share; ocActual += L.act * L.rate;
    let spent = 0;
    for (let i = 0; i < 60; i++) {
      const m = addM(mStart(close || m0), i);
      if (m > RD) break;
      const v = num(r.get('M' + String(i + 1).padStart(2, '0'))) * rate;
      if (v) { oc[m] = (oc[m] || 0) + v; spent += v; }
    }
    const end = mStart(num(r.get('Spend to')) || RD), fut = months.filter((m) => m > RD && m <= end), left = Math.max(0, fac - spent);
    if (!fut.length && left > 0) { const m = months.find((x) => x > RD) || months[months.length - 1]; if (m) oc[m] = (oc[m] || 0) + left; return; }   // the spend's planned end has passed: what is left is expected next month, so the years still add up to the forecast (0.17.6 re-test)
    fut.forEach((m) => { oc[m] = (oc[m] || 0) + left / fut.length; });
  });
  const MK = markupRule(store);
  let mkSaved = 0;
  const burn = months.map((m) => {
    let due = 0;   // forecast of the services whose invoice for the month is still expected
    const row = { m, fwd: { fc: 0, plan: 0, contract: 0 }, n: { fc: 0, plan: 0, contract: 0 }, rev: 0, act: act[m] ?? null, wo: wo[m] || 0, oc: oc[m] || 0, pt: pt[m] || 0 };
    rec.forEach((x) => {
      const mu = MK.mult(x.id, m, x.mks), f = x.feeAt(m) * mu;
      if (x.dir === 'Reverse') { if (running(x, m, 'fc')) row.rev += f; return; }
      for (const k of ['fc', 'plan', 'contract']) if (running(x, m, k)) { row.fwd[k] += k === 'contract' ? x.fee0 * mu : k === 'plan' ? x.planFee(m) * mu : f; row.n[k]++; }   // the original contract keeps the fee it was signed at
      if (waiting[m] && waiting[m].has(x.ccy) && running(x, m, 'fc')) due += f;
      if (running(x, m, 'fc')) mkSaved += x.feeAt(m) * (MK.contract(m, x.mks) - mu);
    });
    // what we expect to pay: the invoiced amount where the month is invoiced, else the forecast
    row.fees = row.act != null && m <= RD ? row.act + due : row.fwd.fc;
    return row;
  });
  const roll = (keyFn) => {
    const out = new Map();
    burn.forEach((b) => {
      const k = keyFn(b.m);
      const e = out.get(k) || { key: k, fc: 0, plan: 0, contract: 0, rev: 0, act: 0, fees: 0, wo: 0, oc: 0, pt: 0, hasAct: false };
      e.fc += b.fwd.fc; e.plan += b.fwd.plan; e.contract += b.fwd.contract; e.rev += b.rev; e.fees += b.fees; e.wo += b.wo; e.oc += b.oc; e.pt += b.pt;
      if (b.act != null) { e.act += b.act; e.hasAct = true; }
      out.set(k, e);
    });
    return [...out.values()];
  };
  const fwd = rec.filter((x) => x.dir !== 'Reverse');
  const nowM = mStart(T), nowRow = burn.find((b) => b.m === nowM) || burn[burn.length - 1] || { fwd: { fc: 0 }, n: { fc: 0 }, rev: 0 };
  return {
    T, RD, months, burn, years: roll(yearOf), quarters: roll(qOf), rec, wo: woList, pt: ptList, ptRate: pt[nowM] || 0, baseline: currentBaseline(store),
    oneoff: { budget: ocBudget, fac: ocFac, share: ocShare, actual: ocActual },
    runRate: nowRow.fwd.fc, liveNow: nowRow.n.fc, revRate: nowRow.rev,
    exits: {
      total: fwd.length,
      actual: fwd.filter((x) => x.actual && x.actual <= T).length,
      plan: fwd.filter((x) => x.plan && x.plan <= T).length,
      contract: fwd.filter((x) => x.contract && x.contract <= T).length
    },
    notOurs: theirs, cap: num(n.FeeCap), mkSaved, mkAgreed: MK.agreed
  };
}

/** The baseline the reports measure against (P7): the Current row on Baselines, with its decision. null when the Hub has none. */
export function currentBaseline(store) {
  if (!store.has('tblBaselines')) return null;
  const all = store.records('tblBaselines');
  const cur = all.find((r) => r.get('Status') === 'Current');
  if (!cur) return null;
  return { id: cur.get('Baseline ID'), name: cur.get('Name'), dec: cur.get('Approving decision'), on: num(cur.get('Approved on')), forum: cur.get('Approved by (forum)'),
    reason: cur.get('Reason (shown on reports)'), original: all.length > 1 && cur.i !== all[0].i };
}
