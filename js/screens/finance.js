// Finance (Tim, 0.9.5 feedback): the Teams Finance report, inside the Hub. Read only, worked out live from the registers (findata.js):
// TSA fees forecast for every year the programme runs, against the current plan or the original contract, the reverse services we
// provide, invoiced actuals, work orders and one-off separation costs. The governance pack's fees section drills into it by year.
import { h, fmtMoney, fmtMonth, fmtDate, ed, team, classLine, theTeam } from '../util.js?v=0.17.19.20261225132510';
import { feeSides, expectedNote } from '../counts.js?v=0.17.19.20261225132510';
import { COL, columns, stackColumns, meter } from '../charts.js?v=0.17.19.20261225132510';
import { financeData, ptOn, MONEY_TABLES } from '../findata.js?v=0.17.19.20261225132510';
import { mshort } from './health.js?v=0.17.19.20261225132510';
import { costEndsBanner } from '../costends.js?v=0.17.19.20261225132510';
import { publishBar } from '../comments.js?v=0.17.19.20261225132510';
import { getLayout, drawBlocks, reportBody, reportButtons, layoutName } from '../reportblocks.js?v=0.17.19.20261225132510';

const ui = { cmp: 'plan', year: null };

export default {
  tables: MONEY_TABLES,
  render(ctx) {
    const { store } = ctx;
    const n = store.names, sym = n.CcySym || '';
    if (ctx.arg && !ctx.arg.used) { ctx.arg.used = true; if (ctx.arg.year) ui.year = Number(ctx.arg.year); }
    const F = financeData(store);
    const m = (v) => fmtMoney(Math.round(v), sym), s = (v) => mshort(v, sym);
    const CMP = { plan: ['Current plan', 'planned exit dates (approved changes included)'], contract: ['Original contract', 'initial end dates in the signed TSA'] };
    const cmpLabel = CMP[ui.cmp][0];
    const pct = (a, b) => (b ? `${a >= b ? '+' : '−'}${Math.abs(Math.round((a / b - 1) * 100))}%` : '');

    // one tile per year the programme runs (Tim: "if the programme runs 2, 3 or 4 years, show each year's forecast")
    const yearTile = (y) => {
      const d = y.fc - y[ui.cmp], sel = ui.year === y.key;
      return h('button.tile', { type: 'button', class: [d > y[ui.cmp] * 0.02 ? 'amber' : null, sel ? 'sel' : null].filter(Boolean).join(' ') || null, title: `Show ${y.key} by quarter`,
        onclick: () => { ui.year = sel ? null : y.key; ctx.rerender(); } },
        h('span.tile-label', `${y.key} · TSA fees forecast`), h('span.tile-value', s(y.fc)),
        h('span.tile-sub', `${cmpLabel} ${s(y[ui.cmp])}${y[ui.cmp] ? ' · ' + pct(y.fc, y[ui.cmp]) : ''}${y.rev ? ` · reverse ${s(y.rev)}` : ''}`));
    };
    const seg = h('div.seg', { role: 'group', 'aria-label': 'Compare with' }, Object.entries(CMP).map(([k, [lab]]) =>
      h('button', { type: 'button', 'aria-pressed': String(ui.cmp === k), onclick: () => { ui.cmp = k; ctx.rerender(); } }, lab)));

    const total = (k) => F.years.reduce((a, y) => a + y[k], 0);
    const SD = feeSides(store), WO = n.Use_WO !== 'N', CL = n.Use_CL !== 'N', INV = n.Use_INV !== 'N';   // work orders switched off: no column, colour or word (P3-114)
    const PT = ptOn(store);   // pass-through switched off on Start Here: no column, no colour (test 72)
    const quarters = ui.year ? F.quarters.filter((q) => q.key.endsWith(String(ui.year))) : F.quarters;
    const stack = stackColumns(quarters.map((q) => ({ label: q.key.replace(' 20', ' ’'), parts: [
      SD.seller ? { v: q.rev, c: COL.navy, label: 'Reverse services (we pay)' } : { v: q.fees, c: COL.navy, label: (INV ? 'TSA fees (invoiced, then forecast)' : 'TSA fees (forecast)') }, ...(PT ? [{ v: q.pt, c: COL.a, label: 'Pass-through' }] : []), ...(WO ? [{ v: q.wo, c: COL.blue, label: 'Work orders' }] : []), ...(CL ? [{ v: q.oc, c: COL.soft, label: 'One-off separation costs' }] : [])] })),
    { width: Math.max(420, quarters.length * 64), height: 230, fmt: s, label: 'Expenses by quarter' });
    const byYear = columns(F.years.map((y) => ({ label: String(y.key), bars: [{ v: y[ui.cmp], c: COL.n, label: cmpLabel }, { v: y.fc, c: COL.navy, label: 'Forecast' }, ...(INV ? [{ v: y.act, c: COL.g, label: 'Invoiced' }] : [])] })),
      { width: Math.max(300, F.years.length * 120), height: 170, fmt: s, label: 'TSA fees by year' });
    const key = (items) => h('div.small.muted', { style: { display: 'flex', gap: '14px', flexWrap: 'wrap', marginTop: '6px' } },
      items.map(([c, t]) => h('span', h('span', { style: { display: 'inline-block', width: '10px', height: '10px', borderRadius: '2px', background: c, marginRight: '5px', verticalAlign: '-1px' } }), t)));

    const th = (t, right) => h('th', { style: { textAlign: right ? 'right' : 'left' } }, t);
    const td = (v, right, st) => h('td', { style: Object.assign({ textAlign: right ? 'right' : 'left' }, st || {}) }, v);
    const yearRows = F.years.map((y) => h('tr', { style: ui.year === y.key ? { background: 'var(--selected)' } : null },
      td(h('button.drill', { type: 'button', onclick: () => { ui.year = ui.year === y.key ? null : y.key; ctx.rerender(); } }, String(y.key))),
      td(m(y[ui.cmp]), true), td(m(y.fc), true), !INV ? null : td(y.hasAct ? m(y.act) : '–', true),
      td((y.fc - y[ui.cmp] >= 0 ? '+' : '−') + m(Math.abs(y.fc - y[ui.cmp])), true, { color: y.fc > y[ui.cmp] ? 'var(--r-fg)' : 'var(--g-fg)' }),
      td(m(y.rev), true), PT ? td(y.pt ? m(y.pt) : '–', true) : null, WO ? td(y.wo ? m(y.wo) : '–', true) : null, CL ? td(m(y.oc), true) : null));
    const qRows = quarters.map((q) => h('tr', td(q.key), td(m(q[ui.cmp]), true), td(m(q.fc), true), !INV ? null : td(q.hasAct ? m(q.act) : '–', true), td(m(q.rev), true), PT ? td(q.pt ? m(q.pt) : '–', true) : null, WO ? td(q.wo ? m(q.wo) : '–', true) : null, CL ? td(m(q.oc), true) : null));

    // the standard blocks (Customise this report, reportblocks.js); the keys are the sections' comment keys, as before 0.17.0
    const summaryTiles = (o) => h('div',
      o.hide.has('tile:Years') ? null : h('div.tiles', F.years.map(yearTile)),
      h('div.tiles', { style: { marginTop: '12px' } }, [
        ['tile:Monthly run-rate now', h('div.tile', h('span.tile-label', 'Monthly run-rate now'), h('span.tile-value', s(F.runRate)), h('span.tile-sub', `forward services · ${F.liveNow} running${F.revRate ? ` · reverse ${s(F.revRate)} a month` : ''}`))],
        ['tile:All TSA fees, forecast', h('div.tile', { class: F.cap && total('fc') > F.cap ? 'red' : null }, h('span.tile-label', 'All TSA fees, forecast'), h('span.tile-value', s(total('fc'))),
          F.cap ? h('span.tile-sub', `fee cap ${s(F.cap)} · ${Math.round(total('fc') / F.cap * 100)}% used`, h('br'), meter(total('fc'), F.cap, { width: 150, height: 6, label: 'Forecast against the fee cap' })) : h('span.tile-sub', 'no fee cap set'))],
        ['tile:Pass-through', F.pt.length ? h('div.tile', { class: F.pt.some((p) => p.after === 'Check') ? 'amber' : null }, h('span.tile-label', 'Pass-through'), h('span.tile-value', s(total('pt'))),
          h('span.tile-sub', `${F.pt.length} charge${F.pt.length === 1 ? '' : 's'} · ${s(F.ptRate)} in ${fmtMonth(F.T)}${F.pt.some((p) => p.after === 'Check') ? ` · ${F.pt.filter((p) => p.after === 'Check').length} run past their exit` : ''}`)) : null],
        ['tile:Work orders', n.Use_WO === 'N' ? null : h('div.tile', h('span.tile-label', 'Work orders'), h('span.tile-value', s(F.wo.reduce((a, w) => a + w.amount, 0))), h('span.tile-sub', `${F.wo.length} approved or quoted`))],
        ['tile:One-off separation costs', !CL ? null : h('div.tile', h('span.tile-label', 'One-off separation costs'), h('span.tile-value', s(F.oneoff.fac)), h('span.tile-sub', `whole programme at completion · our share ${s(F.oneoff.share)} · budget ${s(F.oneoff.budget)} · spent ${s(F.oneoff.actual)}`))]]
        .filter(([k, el]) => el && !o.hide.has(k)).map(([, el]) => el)),
      h('p.small.muted', { style: { marginTop: '8px' } }, `${cmpLabel}: ${CMP[ui.cmp][1]}.${ui.cmp === 'plan' && F.baseline && F.baseline.original ? ` Current baseline ${F.baseline.id}${F.baseline.dec ? ` (${F.baseline.dec}${F.baseline.on ? ', ' + fmtDate(F.baseline.on) : ''})` : ''}: ${F.baseline.reason || F.baseline.name}` : ''}`, /^(Expenses by quarter|By quarter)$/.test((lay.blocks.find((b) => b.on && /^(Expenses by quarter|By quarter)$/.test(b.key)) || {}).key || '') ? h('span.no-print', ' Select a year to see its quarters.') : null));
    const STD = [
      { key: 'Summary', title: 'Summary', what: 'A tile for each year, and the totals', flex: '1 1 100%',
        tiles: ['tile:Years', 'tile:Monthly run-rate now', 'tile:All TSA fees, forecast', 'tile:Pass-through', 'tile:Work orders', 'tile:One-off separation costs'], build: summaryTiles },
      { key: 'Expenses by quarter', title: 'Expenses by quarter', suffix: ui.year ? String(ui.year) : '', what: `${SD.seller ? 'Reverse services' : 'TSA fees'}, pass-through, work orders and one-off costs`, flex: '2 1 460px',
        build: () => h('div', { style: { overflowX: 'auto' } }, stack, key([[COL.navy, SD.seller ? 'Reverse services (we pay)' : (INV ? 'TSA fees (invoiced, then forecast)' : 'TSA fees (forecast)')], ...(PT ? [[COL.a, 'Pass-through']] : []), ...(WO ? [[COL.blue, 'Work orders']] : []), ...(CL ? [[COL.soft, 'One-off separation costs']] : [])]), SD.seller ? h('div.small.muted', { style: { marginTop: '4px' } }, 'The TSA fees we receive are income, so they are not in this chart: see TSA fees by year.') : null) },
      { key: 'TSA fees by year', title: 'TSA fees by year', what: 'Plan, forecast and invoiced', flex: '1 1 300px',
        build: () => h('div', { style: { overflowX: 'auto' } }, byYear, key([[COL.n, cmpLabel], [COL.navy, 'Forecast'], ...(INV ? [[COL.g, 'Invoiced']] : [])])) },
      { key: 'By year', title: 'By year', what: 'The figures for each year', flex: '1 1 100%',
        build: () => h('div', { style: { overflowX: 'auto' } }, h('table.grid', h('thead', h('tr', th('Year'), th(cmpLabel, 1), th('Forecast', 1), INV ? th('Invoiced', 1) : null, th('Forecast less ' + cmpLabel.toLowerCase(), 1), th(`Reverse (${SD.revWho})`, 1), PT ? th('Pass-through', 1) : null, WO ? th('Work orders', 1) : null, CL ? th('One-off costs', 1) : null)),
          h('tbody', yearRows),
          h('tfoot', h('tr', td(h('b', 'Total')), td(m(total(ui.cmp)), true), td(m(total('fc')), true), INV ? td(m(total('act')), true) : null, td((total('fc') - total(ui.cmp) >= 0 ? '+' : '−') + m(Math.abs(total('fc') - total(ui.cmp))), true), td(m(total('rev')), true), PT ? td(m(total('pt')), true) : null, WO ? td(m(total('wo')), true) : null, CL ? td(m(total('oc')), true) : null)))) },
      { key: 'By quarter', title: 'By quarter', suffix: ui.year ? String(ui.year) : '', what: 'The figures for each quarter', flex: '1 1 100%',
        build: () => h('div', { style: { overflowX: 'auto' } }, h('table.grid', h('thead', h('tr', th('Quarter'), th(cmpLabel, 1), th('Forecast', 1), INV ? th('Invoiced', 1) : null, th('Reverse', 1), PT ? th('Pass-through', 1) : null, WO ? th('Work orders', 1) : null, CL ? th('One-off costs', 1) : null)), h('tbody', qRows))) }];
    const PRESETS = { 'Finance committee': ['Summary', 'Expenses by quarter', 'By year', 'By quarter'], 'CFO (one page)': ['Summary', 'TSA fees by year', 'By year'] };
    const lay = getLayout(store, 'fin', STD);
    const sheet = h('div', { id: 'fin-sheet' }, h('div.pack-page.invoice-page', { style: { background: '#fff', border: '1px solid var(--line)', borderRadius: '4px', padding: '26px 30px', display: 'flex', flexDirection: 'column', gap: '16px' } },
      h('div.rb-head', { style: { borderBottom: '3px solid var(--navy)', paddingBottom: '12px' } },
        h('div.small', { style: { fontWeight: 700, letterSpacing: '1px', color: 'var(--muted)' } }, `${(n.ProgName || '').toUpperCase()} · FINANCE REPORT · ${fmtMonth(F.RD).toUpperCase()}`),
        h('div', { style: { fontSize: '20px', fontWeight: 700, color: 'var(--navy)', marginTop: '4px' } }, `TSA fees forecast ${s(total('fc'))} over the programme${F.cap ? `, ${Math.round(total('fc') / F.cap * 100)}% of the fee cap` : ''}; ${s(F.runRate)} a month now. Compared with the ${cmpLabel.toLowerCase()}.`)),
      drawBlocks(ctx, 'fin', STD, lay, { comments: 'fin-comm' }),
      h('div.rb-foot', classLine(store) ? h('div.small', { style: { fontWeight: 600, letterSpacing: '0.5px' } }, classLine(store)) : null,
        h('p.small.muted', ed(`Prepared by ${theTeam()} with TransitionSuite · figures as of ${fmtDate(F.T)} · reporting month ${fmtMonth(F.RD)}. Fees are monthly fees in the reporting currency for each month a service runs, with the extension mark-ups (or the rate a forum agreed) after the initial term, as on the TSA Cost Tracker. ${expectedNote(store)}${F.mkSaved > 0 ? ` Mark-ups waived or reduced by forums: ${m(F.mkSaved)}.` : ''}${((k) => (k ? ` ${k === 1 ? 'One work order has' : `${k} work orders have`} no target completion date, so ${k === 1 ? 'it is' : 'they are'} shown in the month approved, or the reporting month.` : ''))(F.wo.filter((w) => w.undated && w.amount).length)}${F.notOurs ? ` ${F.notOurs === 1 ? 'One pass-through charge or work order' : F.notOurs + ' pass-through charges and work orders'} we charge to the other party ${F.notOurs === 1 ? 'is' : 'are'} income, and not counted here.` : ''}`)))));
    return h('div.page',
      h('div.page-head',
        h('div', h('h1', 'Finance'), h('p.lede', `TSA fees (${SD.fwdHow}), reverse services (${SD.revHow})${[PT ? 'pass-through expenses' : '', WO ? 'work orders' : '', CL ? 'one-off separation costs' : ''].filter(Boolean).map((x, i0, all) => (i0 === all.length - 1 ? ' and ' : ', ') + x).join('')}, worked out from the registers. Read only. Today ${fmtDate(F.T)}; reporting month ${fmtMonth(F.RD)}. Layout: ${layoutName(lay)}.`)),
        h('div', { style: { display: 'flex', flexDirection: 'column', gap: '6px', alignItems: 'flex-end' } }, h('span.small', { style: { color: '#C9D6E6' } }, 'Compare the forecast with'), seg,
          h('div', { style: { display: 'flex', gap: '8px', flexWrap: 'wrap' } }, ...reportButtons(ctx, 'fin')))),
      costEndsBanner(ctx), publishBar(ctx), reportBody(ctx, 'fin', STD, lay, PRESETS, sheet, `Finance report ${fmtMonth(F.RD)}`));
  }
};
