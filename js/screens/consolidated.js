// Consolidated WS Reporting (0.10 item 5): every workstream's status for a month, side by side, with a month picker.
// The reporting month comes from the workstream reports; earlier months are the stored history and are read-only.
// The sheet behind it is Consolidated WS Reporting (tblStatus).
import { h, fmtMonth, toast, ed, fromSerial, toSerial, theTeam, askYes } from '../util.js?v=0.17.21.20261226020908';
import { buildForm } from '../form.js?v=0.17.21.20261226020908';
import { reportsIn } from '../counts.js?v=0.17.21.20261226020908';
import { statusFor, isStored, saveHistory, asSaved, workOnMonth, gapMonth, canWorkOn, noteTyped, typedCells, LIVE } from '../rollreports.js?v=0.17.21.20261226020908';

const T = 'tblStatus';
const ui = { period: null, sel: null };
const RANK = { Green: 1, Amber: 2, Red: 3 };
const mStart = (n) => { const d = fromSerial(n); return d ? toSerial(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), 1))) : 0; };

export default {
  tables: [T, 'tblWorkstreams'],
  render(ctx) {
    const { store, go } = ctx;
    const n = store.names, RP = mStart(Number(n.RD) || 0);
    const wsName = Object.fromEntries(store.records('tblWorkstreams').map((r) => [r.get('Code'), r.get('Name')]));
    const all = store.records(T).filter((r) => (r.get('Scope') || 'Overall') === 'Overall');
    const periods = [...new Set(all.map((r) => mStart(Number(r.get('Period')))).filter(Boolean))].sort((a, b) => b - a);
    if (!periods.includes(RP)) periods.unshift(RP);
    if (ui.rp !== RP) { ui.rp = RP; ui.period = RP; ui.sel = null; }   // a new reporting month opens on that month, not on the one just stored
    if (!ui.period || !periods.includes(ui.period)) ui.period = RP;
    const cur = statusFor(store, ui.period);
    const prevP = periods[periods.indexOf(ui.period) + 1];
    const prev = Object.fromEntries((prevP ? statusFor(store, prevP) : []).map((r) => [r.get('Workstream'), r.get('RAG')]));
    const past = ui.period !== RP;
    const counts = { Red: 0, Amber: 0, Green: 0 };
    cur.forEach((r) => { if (counts[r.get('RAG')] != null) counts[r.get('RAG')]++; });
    let sel = cur.find((r) => r.i === ui.sel) || null;

    const picker = h('select.search', { 'aria-label': 'Month', style: { flex: '0 0 200px' } }, periods.map((p) => h('option', { value: String(p) }, fmtMonth(p) + (p === RP ? ' (this month)' : ''))));
    picker.value = String(ui.period);
    picker.addEventListener('change', () => { ui.period = Number(picker.value); ui.sel = null; ctx.rerender(); });

    const rin = reportsIn(store);
    // Where each card's wording comes from: this month's report, the registers (no report yet), the team's own words, or the stored history
    const source = (r) => {
      const ws = r.get('Workstream');
      if (past) return `Stored for ${fmtMonth(ui.period)}`;
      if (!r.sugg('Period')) return `As saved for ${fmtMonth(RP)}`;
      if (ws === ed('Programme')) return r.sugg('Summary') ? 'Suggested from the registers' : `Written by ${theTeam()}`;
      if (!r.sugg('Summary')) return `Written by ${theTeam()} for ${fmtMonth(RP)}`;
      return rin.has(ws) ? `From the ${fmtMonth(RP)} workstream report` : `No ${fmtMonth(RP)} report yet: suggested from the registers`;
    };
    const card = (r) => {
      const ws = r.get('Workstream'), rag = r.get('RAG'), p = prev[ws];
      const waiting = !past && ws !== ed('Programme') && !rin.has(ws) && r.sugg('Summary');
      const trend = !p || !RANK[rag] ? '' : RANK[rag] > RANK[p] ? '▼ worse' : RANK[rag] < RANK[p] ? '▲ better' : 'same';
      const line = (label, v) => (v ? h('div', { style: { marginTop: '6px' } }, h('div.small', { style: { fontWeight: 700, color: 'var(--heading)' } }, label), h('div.small', { style: { whiteSpace: 'pre-wrap' } }, v)) : null);
      return h('section.card', { class: sel && sel.i === r.i ? 'sel' : null, style: { borderTop: `4px solid ${rag === 'Red' ? 'var(--r-bar)' : rag === 'Amber' ? 'var(--a-bar)' : rag === 'Green' ? 'var(--g-bar)' : 'var(--line)'}`, cursor: past ? 'default' : 'pointer' },
        onclick: past ? null : () => { ui.sel = r.i; ctx.rerender(); setTimeout(() => { const p = document.querySelector('#main .panel'); if (p && p.getBoundingClientRect().top > innerHeight - 120) p.scrollIntoView({ behavior: 'smooth', block: 'start' }); }, 150); } },
        h('div', { style: { display: 'flex', alignItems: 'center', gap: '8px' } },
          h('b', { style: { flex: '1 1 auto', color: 'var(--navy)' } }, wsName[ws] || ws),
          trend ? h('span.small', { style: { whiteSpace: 'nowrap', color: trend.startsWith('▼') ? 'var(--r-fg)' : trend.startsWith('▲') ? 'var(--g-fg)' : 'var(--muted)' } }, trend) : null,
          h('span.chip', { class: rag || '' }, rag || '–')),
        h('div.small', { style: { marginTop: '4px', color: waiting ? 'var(--a-fg)' : 'var(--muted)', fontWeight: waiting ? 700 : 400 } }, source(r)),
        line('Summary', r.get('Summary')),
        ['Amber', 'Red'].includes(rag) ? line('Path to green', r.get('Path to green')) : null,
        line('Help needed or escalations', r.get('Escalations')),
        past ? null : h('button.btn.btn-sm', { type: 'button', style: { margin: '8px 10px 0 0' }, onclick: (e) => { e.stopPropagation(); ui.sel = r.i; ctx.rerender(); setTimeout(() => { const p = document.querySelector('#main .panel'); if (p) p.scrollIntoView({ block: 'nearest', behavior: 'smooth' }); }, 150); } }, 'Edit'),
        past ? null : h('button.link-btn', { type: 'button', style: { marginTop: '8px' }, onclick: (e) => { e.stopPropagation(); go('report', { ws }); } }, 'Open the workstream report ›'));
    };

    const workOn = (label, said) => h('button.drill', { type: 'button', onclick: async (e) => { const b = e.currentTarget; b.disabled = true;
      if (!gapMonth(store)) {
        const kept = Object.entries(typedCells(store)).map(([ws, c]) => `${ws} (${c.map((x) => ed(x)).join(', ')})`);
        if (!(await askYes('Work the cards out again?', `The ${fmtMonth(RP)} cards go back to what the reports and the registers say now. ${kept.length ? `What was typed on these cards is put back: ${kept.join('; ')}.` : 'No typed wording is on record for this month.'} Any other wording saved for ${fmtMonth(RP)} is replaced.`, 'Work them out again'))) { b.disabled = false; return; }
      }
      try { await workOnMonth(store); toast(said); } catch (x) { toast('Could not do that: ' + (x.message || x), true); } ctx.rerender(); } }, label);
    const panel = !past && sel ? editPanel(ctx, sel) : null;
    return h('div.page',
      h('div.page-head',
        h('div', h('h1', 'Consolidated WS Reporting'), h('p.lede', ed('Every workstream\'s status for the month, in one place. It comes from the workstream reports; earlier months are kept as history and are read-only. To change a card\'s wording, choose Edit on it.'))),
        past || !cur.length ? null : h('button.btn', { type: 'button', title: 'Keeps this month as it reads now. Moving the reporting date on in the panel does this by itself.', onclick: async (e) => {
          const b = e.currentTarget; b.disabled = true; b.textContent = 'Saving…';
          try { const k = await saveHistory(store); toast(k ? `${fmtMonth(RP)} saved to history: ${k} rows. Save it again if anything changes.` : 'There is nothing to save for this month yet.', !k); } catch (x) { toast('Could not save the month: ' + (x.message || x), true); }
          ctx.rerender();
        } }, 'Save this month to history'),
        h('button.btn', { type: 'button', onclick: () => store.show(T, sel ? sel.i : null).catch((e) => toast(e.message, true)) }, 'Show in the worksheet')),
      h('div.filters', picker,
        h('span.chip.Red', `${counts.Red} red`), h('span.chip.Amber', `${counts.Amber} amber`), h('span.chip.Green', `${counts.Green} green`),
        past ? h('span.small.muted', `History: read-only. ${fmtMonth(RP)} is this month.`) : h('span.small.muted', [prevP ? `Trend against ${fmtMonth(prevP)}` : '', isStored(store, RP) ? `${fmtMonth(RP)} is saved in the history` : ''].filter(Boolean).join(' · '))),
      !past && rin.waiting.length ? h('div.banner.warn', `Waiting for ${rin.waiting.length} of ${rin.active.length} workstream reports for ${fmtMonth(RP)}: `,
        rin.waiting.map((c, i) => [i ? ', ' : '', h('button.drill', { type: 'button', onclick: () => go('report', { ws: c }) }, wsName[c] || c)]),
        '. Their cards show wording suggested from the registers until the report comes in.') : null,
      !past && !rin.waiting.length && rin.active.length ? h('div.banner.info', `All ${rin.active.length} workstream reports are in for ${fmtMonth(RP)}.`) : null,
      !past && asSaved(store) ? h('div.banner.info', `You have gone back to ${fmtMonth(RP)}, so the cards show what was saved for it. Editing a card changes what is saved. A workstream report saved for ${fmtMonth(RP)} updates its card. `,
        canWorkOn(store) ? workOn(`Still working on ${fmtMonth(RP)}? Work the cards out again`, `The ${fmtMonth(RP)} cards follow the reports and the registers again. What was typed on them has been put back.`) : null) : null,
      !past && gapMonth(store) ? h('div.banner.info', `Nothing was saved for ${fmtMonth(RP)}. `,
        canWorkOn(store) ? workOn(`Working on ${fmtMonth(RP)}? Show its cards`, `The ${fmtMonth(RP)} cards are worked out from the reports and the registers.`) : null) : null,
      cur.length || (!past && gapMonth(store)) ? null : h('div.banner.info', past ? 'No status was stored for this month.' : 'No workstream status for this month yet: it fills in as the workstream reports come in.'),
      h('div.row-wrap', { style: { alignItems: 'flex-start' } },
        h('div', { style: { flex: '999 1 560px', display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(280px, 1fr))', gap: '12px', minWidth: 0 } }, cur.map(card)),
        panel));
  }
};

function editPanel(ctx, r) {
  const { store } = ctx;
  const form = buildForm(store, T, r, ['RAG', { h: 'Summary', full: true }, { h: 'Path to green', full: true }, { h: 'Escalations', full: true }, { h: 'Cost commentary', full: true }, { h: 'Shared summary', full: true }, 'Entered by']);
  const save = async () => {
    const ch = form.collect();
    if (!Object.keys(ch).length) { toast('Nothing changed'); return; }
    if (ch.RAG === '' && (r.i >= LIVE || asSaved(store))) { toast(`Pick a rating: ${fmtMonth(r.get('Period'))} is saved in the history, so there is no suggestion to go back to.`, true); return; }
    // a box cleared on this month's card goes back to the Hub's suggestion, not to nothing (LX2, 24 Dec 2026). A month gone back to keeps what is typed
    const back = r.i < LIVE && !asSaved(store) ? Object.keys(ch).filter((c) => ch[c] === '' && ((store.t[T].cols || {})[c] || {}).t === 'D') : [], kept = Object.fromEntries(Object.entries(ch).filter(([c]) => !back.includes(c)));
    try {
      let k = Object.keys(kept).length ? await store.save(T, r.i, kept) : 0;
      if (back.length) { await store.resetToFormula(T, back.map((c) => ({ i: r.i, h: c })), LIVE, `${r.get('Workstream')}: back to the suggestion (${back.join(', ')})`); k += back.length; }
      await noteTyped(store, String(r.get('Workstream')), Object.keys(kept)); toast(`Saved ${k} change${k === 1 ? '' : 's'} to the workbook`); ctx.rerender(); }
    catch (e) { toast('Could not save: ' + (e.message || e), true); }
  };
  return h('aside.panel', { 'aria-label': 'Workstream status' },
    h('div.panel-head', h('span.panel-id', `${r.get('Workstream')} · ${fmtMonth(r.get('Period'))}`), h('h2.panel-title', 'Edit this month\'s status')),
    h('div.panel-body', form.el),
    h('div.panel-foot', h('button.btn.btn-primary', { type: 'button', onclick: save }, 'Save'),
      h('span.small.muted', { style: { flex: '1 1 100%' } }, 'Grey italic values come from the workstream report. Type over one to set the consolidated wording for the packs.')));
}
