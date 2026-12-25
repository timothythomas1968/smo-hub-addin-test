// Exit plan: the Plan & Gantt register drawn as a Gantt chart, grouped by service, with an edit panel.
import { h, fmtDate, fromSerial, toSerial, MONTHS, toast, ed, asOf, theTeam } from '../util.js?v=0.17.18.20261225110549';
import { buildForm } from '../form.js?v=0.17.18.20261225110549';
import { openPlanChange } from '../daterules.js?v=0.17.18.20261225110549';
import { openPlanImport } from '../planimport.js?v=0.17.18.20261225110549';
import { planLate } from '../counts.js?v=0.17.18.20261225110549';
import { openDateChange } from '../datechange.js?v=0.17.18.20261225110549';
import { PLAN_CHOICES, planChanges, reportedStatus, pendingNote } from '../leadedits.js?v=0.17.18.20261225110549';

const T = 'tblPlan';
const cap1 = (s) => s.charAt(0).toUpperCase() + s.slice(1);
const ui = { ws: '', q: '', open: null, sel: null, lateOnly: false, critOnly: false, horizon: 12, exited: false };

const plan0 = {};
export default {
  tables: [T, 'tblTSA', 'tblWorkstreams'],
  use: 'Use_SP',   // the exit plan is optional: some programmes plan in another tool (Tim, 11 Nov 2026)
  render(ctx) {
    const { store } = ctx;
    const RD = asOf(store.names);   // alerts run from today (the workbook's Today), not the reporting date
    const tsa = Object.fromEntries(store.records('tblTSA').map((r) => [r.get('TSA ID'), r]));
    const wsName = Object.fromEntries(store.records('tblWorkstreams').map((r) => [r.get('Code'), r.get('Name')]));
    const all = store.records(T);
    const lead = !!ctx.connected;   // the leads' page: read-only, except each activity's status (Tim, 14 Dec 2026)
    if (lead && !ui.wsSet) { ui.wsSet = true; ui.ws = ctx.myWs || ''; }   // own workstream first
    if (ctx.arg && !ctx.arg.used && ctx.arg.id) {   // from the Calendar or a pack: open that activity
      ctx.arg.used = true;
      const r0 = all.find((r) => r.get('Activity ID') === ctx.arg.id);
      if (r0) { ui.sel = r0.i; ui.ws = ''; ui.q = ''; ui.lateOnly = false; ui.critOnly = false; ui.open = new Set([r0.get('TSA ID') || ed('Programme')]); }
    }
    if (ctx.arg && !ctx.arg.used && (ctx.arg.late || ctx.arg.ws)) { ctx.arg.used = true; ui.ws = ctx.arg.ws || ''; ui.lateOnly = !!ctx.arg.late; ui.critOnly = false; ui.q = ''; ui.sel = null; ui.open = null; }
    const late = (r) => planLate(r, RD);
    // Predecessors (finish-to-start): a successor goes red when a predecessor now finishes after it starts (evaluation G)
    const byAct = Object.fromEntries(all.map((r) => [r.get('Activity ID'), r]));
    const predsOf = (r) => ['Predecessor 1', 'Predecessor 2'].map((c) => (r.get(c) ? byAct[r.get(c)] : null)).filter(Boolean);   // an empty link is no link (N-R2-02)
    const clash = (r) => r.get('Status') !== 'Complete' && predsOf(r).some((p) => Number(p.get('Planned finish')) > Number(r.get('Planned start')));
    const crit = (r) => /^(Y|Yes)$/i.test(String(r.get('Critical path')));
    // group by service, in plan order
    const groups = [];
    const byId = {};
    all.forEach((r) => {
      const id = r.get('TSA ID') || ed('Programme');
      if (!byId[id]) { byId[id] = { id, rows: [] }; groups.push(byId[id]); }
      byId[id].rows.push(r);
    });
    const q = ui.q.toLowerCase();
    const shown = groups.filter((g) => {
      const t = tsa[g.id];
      if (ui.ws && (t ? t.get('Workstream') : g.rows[0].get('Workstream')) !== ui.ws) return false;
      if (q && !(g.id.toLowerCase().includes(q) || String(t ? t.get('Service name') : '').toLowerCase().includes(q) || g.rows.some((r) => String(r.get('Activity')).toLowerCase().includes(q) || String(r.get('Activity ID')).toLowerCase().includes(q) || String(r.get('Owner')).toLowerCase().includes(q)))) return false;
      if (ui.lateOnly && !g.rows.some(late)) return false;
      if (ui.critOnly && !g.rows.some(crit)) return false;
      if (!ui.exited && t && ['Exited', 'Terminated'].includes(t.get('Status'))) return false;
      return true;
    }).sort((a, b) => (Number(tsa[a.id]?.get('Forecast exit date')) || 9e9) - (Number(tsa[b.id]?.get('Forecast exit date')) || 9e9));
    if (ui.open == null) ui.open = new Set(shown.filter((g) => g.rows.some(late) || (Number(tsa[g.id]?.get('Forecast exit date')) <= RD + 120 && Number(tsa[g.id]?.get('Forecast exit date')) >= RD)).slice(0, 6).map((g) => g.id));

    // time axis: from three months before the reporting date for `horizon` months
    // or, for the whole programme, from closing to the end of the span (SpanEnd) with the months grouped in quarters
    const rd = fromSerial(RD), whole = ui.horizon === 'all';
    const cl = fromSerial(Number(store.names.CloseDate) || RD), se = fromSerial(Number(store.names.SpanEnd) || 0);
    const m0 = whole ? new Date(Date.UTC(cl.getUTCFullYear(), Math.floor(cl.getUTCMonth() / 3) * 3, 1)) : new Date(Date.UTC(rd.getUTCFullYear(), rd.getUTCMonth() - 3, 1));
    const nM = whole ? Math.max(12, Math.ceil(((se ? (se.getUTCFullYear() - m0.getUTCFullYear()) * 12 + se.getUTCMonth() - m0.getUTCMonth() + 1 : 36)) / 3) * 3) : ui.horizon + 3;
    const t0 = toSerial(m0), t1 = toSerial(new Date(Date.UTC(m0.getUTCFullYear(), m0.getUTCMonth() + nM, 1)));
    const pct = (d) => Math.max(0, Math.min(100, (d - t0) / (t1 - t0) * 100));
    const LW = 300;   // label column

    const monthHead = h('div', { style: { display: 'flex', position: 'sticky', top: 0, zIndex: 2, background: 'var(--selected)', borderBottom: '1px solid var(--line)' } },
      h('div', { style: { width: LW + 'px', flex: `0 0 ${LW}px`, padding: '8px 12px', fontSize: '12px', fontWeight: 700, color: 'var(--navy)' } }, 'Service and activity'),
      h('div', { style: { flex: '1 1 auto', position: 'relative', display: 'flex' } },
        (whole ? [...Array(nM / 3).keys()].map((i) => i * 3) : [...Array(nM).keys()]).map((i) => { const d = new Date(Date.UTC(m0.getUTCFullYear(), m0.getUTCMonth() + i, 1)); if (whole) return h('div', { style: { flex: '1 1 0', fontSize: '11px', fontWeight: 600, color: 'var(--navy)', padding: '8px 0 8px 4px', borderLeft: '1px solid var(--line)' } }, `Q${d.getUTCMonth() / 3 + 1}${d.getUTCMonth() === 0 || i === 0 ? ' ' + String(d.getUTCFullYear()).slice(2) : ''}`); return h('div', { style: { flex: '1 1 0', fontSize: '11px', fontWeight: 600, color: 'var(--navy)', padding: '8px 0 8px 4px', borderLeft: '1px solid var(--line)' } }, MONTHS[d.getUTCMonth()] + (d.getUTCMonth() === 0 || i === 0 ? ' ' + String(d.getUTCFullYear()).slice(2) : '')); })));
    // Tim, 2 Nov 2026: the line shows today, not the reporting date (shown only when today is on the chart).
    const TODAY = RD;   // today (the workbook's Today)
    const todayLine = () => (TODAY < t0 || TODAY > t1 ? null : h('div', { title: `Today, ${fmtDate(TODAY)}`, style: { position: 'absolute', top: 0, bottom: 0, left: pct(TODAY) + '%', width: '2px', background: 'var(--blue)', opacity: 0.6 } }));
    const go = (p) => { Object.assign(ui, p); ctx.rerender(); };
    const esc = (e) => { if (!document.querySelector('.drawer')) { document.removeEventListener('keydown', esc); return; } if (e.key === 'Escape' && !document.querySelector('.modal-back, .mini-cal')) { const x = document.querySelector('.drawer-x'); if (x) x.click(); } };
    // back to the row that was open when the drawer closes (X1-113)
    if (ui.sel == null && plan0.last) { const act = plan0.last; plan0.last = null; setTimeout(() => { const n = document.querySelector(`.plan-row[data-act="${CSS.escape(act)}"]`); if (n && document.activeElement === document.body) n.focus({ preventScroll: true }); }, 60); }
    if (ui.sel != null) { document.removeEventListener('keydown', plan0.esc); plan0.esc = esc; document.addEventListener('keydown', esc); setTimeout(() => { const d = document.querySelector('.drawer'); if (d && (document.activeElement === document.body || document.activeElement.classList.contains('plan-row'))) { d.tabIndex = -1; d.focus({ preventScroll: true }); } }, 300); }   // the drawer takes the keyboard, and Esc closes it (X1-113)

    const rowEls = [];
    shown.forEach((g) => {
      const t = tsa[g.id];
      const isOpen = !!q || ui.open.has(g.id);   // a search opens every service it finds
      const exit = Number(t?.get('Forecast exit date')) || 0;
      const nLate = g.rows.filter(late).length;
      rowEls.push(h('div', { style: { display: 'flex', borderTop: '1px solid var(--line)', background: '#FAFBFD', cursor: 'pointer' }, onclick: () => { isOpen ? ui.open.delete(g.id) : ui.open.add(g.id); ctx.rerender(); } },
        h('div', { style: { width: LW + 'px', flex: `0 0 ${LW}px`, padding: '8px 12px', minWidth: 0 } },
          h('div', { style: { fontWeight: 700, fontSize: '13px', color: 'var(--navy)' } }, `${isOpen ? '▾' : '▸'} ${g.id}`),
          h('div.small', { style: { whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' } }, t ? t.get('Service name') : ed('Programme-wide'), nLate ? h('span', { style: { color: 'var(--r-fg)', fontWeight: 600 } }, ` · ${nLate} late`) : null)),
        h('div', { style: { flex: '1 1 auto', position: 'relative' } }, todayLine(),
          exit ? h('div', { title: `Exit ${fmtDate(exit)}`, style: { position: 'absolute', top: '50%', left: `calc(${pct(exit)}% - 7px)`, width: '12px', height: '12px', transform: 'translateY(-50%) rotate(45deg)', background: 'var(--navy)' } }) : null)));
      if (!isOpen) return;
      g.rows.filter((r) => !ui.critOnly || crit(r)).forEach((r) => {
        const s = Number(r.get('Planned start')) || 0, f = Number(r.get('Planned finish')) || s;
        const type = r.get('Type'), done = r.get('Status') === 'Complete', isLate = late(r);
        const pc = Number(r.get('% complete')) || (done ? 1 : 0);
        const ms = type === 'Milestone' || type === 'Gate' || type === 'TSA exit';
        const isClash = clash(r);
        const col = done ? 'var(--blue)' : isLate || isClash ? 'var(--r-bar)' : 'var(--g-bar)';   // Tim (evaluation G): blue for complete, green for in progress or not started, red for late
        const sel = ui.sel === r.i;
        rowEls.push(h('div.plan-row', { tabindex: '0', 'data-type': type, 'data-act': r.get('Activity ID'), 'data-preds': predsOf(r).filter((p) => !(Number(p.get('Planned finish')) > Number(r.get('Planned start')))).map((p) => p.get('Activity ID')).join(' '), 'data-clash': predsOf(r).filter((p) => Number(p.get('Planned finish')) > Number(r.get('Planned start'))).map((p) => p.get('Activity ID')).join(' '), style: { display: 'flex', borderTop: '1px solid var(--line-soft)', background: sel ? 'var(--row-pick)' : '#fff', cursor: 'pointer', boxShadow: sel ? 'inset 3px 0 0 var(--blue)' : null }, onclick: () => go({ sel: r.i }) },
          h('div', { style: { width: LW + 'px', flex: `0 0 ${LW}px`, padding: '6px 12px 6px 26px', minWidth: 0 } },
            h('div', { style: { fontSize: '12.5px', fontWeight: type === 'TSA exit' ? 700 : 500, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' } }, reportedStatus(r) === 'Delayed' ? h('span.chip.Delayed', { title: `Reported delayed${r.get('Reported by') ? ' by ' + r.get('Reported by') : ''}${r.get('Reported on') ? ' on ' + fmtDate(r.get('Reported on')) : ''}`, style: { marginRight: '6px', padding: '1px 7px', fontSize: '10px' } }, 'Delayed') : null, r.get('Activity')),
            h('div.small.muted', { style: { whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' } }, [crit(r) ? 'critical' : null, type, r.get('Owner'), f ? (ms ? fmtDate(f, true) : `${fmtDate(s, true)} – ${fmtDate(f, true)}`) : 'no dates', isClash ? 'starts before its predecessor finishes' : isLate ? 'late' : done ? 'done' : pc ? Math.floor(pc * 100) + '%' : ''].filter(Boolean).join(' · '))),
          h('div', { style: { flex: '1 1 auto', position: 'relative', minHeight: '40px' } }, todayLine(),
            !f ? null : ms
              ? h('div', { 'data-bar': 'ms', title: `${r.get('Activity')}: ${fmtDate(f)}`, style: { position: 'absolute', top: '50%', left: `calc(${pct(f)}% - 6px)`, width: '10px', height: '10px', transform: 'translateY(-50%) rotate(45deg)', background: col } })
              : h('div', { 'data-bar': 'task', title: `${r.get('Activity')}: ${fmtDate(s)} – ${fmtDate(f)}`, style: { position: 'absolute', top: '13px', height: '14px', left: pct(s) + '%', width: Math.max(0.6, pct(f) - pct(s)) + '%', background: '#E1E7EF', borderRadius: '3px', overflow: 'hidden', border: `1px solid ${col}` } },
                h('div', { style: { height: '100%', width: Math.round(pc * 100) + '%', background: col } })))));
      });
    });

    const wsSel = h('select.search', { 'aria-label': 'Workstream', style: { flex: '0 1 220px' } }, h('option', { value: '' }, 'All workstreams'),
      [...new Set(groups.map((g) => tsa[g.id]?.get('Workstream') || g.rows[0].get('Workstream')).filter(Boolean))].map((w) => h('option', { value: w }, wsName[w] || w)));
    wsSel.value = ui.ws; wsSel.addEventListener('change', () => go({ ws: wsSel.value, open: null }));
    const search = h('input.search', { id: 'plan-q', type: 'search', placeholder: 'Search services, activities, IDs or owners', value: ui.q });
    search.addEventListener('input', () => { ui.q = search.value; ui.open = null; const pos = search.selectionStart; ctx.rerender(); setTimeout(() => { const n = document.getElementById('plan-q'); if (n) { n.focus(); n.setSelectionRange(pos, pos); } }); });
    const nLateAll = all.filter(late).length, wsOf = (r) => (tsa[r.get('TSA ID')] || r).get('Workstream'), nLateWs = all.filter((r) => late(r) && (!ui.ws || wsOf(r) === ui.ws)).length;
    const selRec = all.find((r) => r.i === ui.sel); if (selRec) plan0.last = selRec.get('Activity ID');

    // Stats at the top (0.10 item 4): tasks and milestones complete, late, and clashes with predecessors
    const isMs = (r) => ['Milestone', 'Gate', 'TSA exit'].includes(r.get('Type'));
    const pctDone = (rs) => (rs.length ? Math.round(rs.filter((r) => r.get('Status') === 'Complete').length / rs.length * 100) : 0);
    const tasks = all.filter((r) => !isMs(r)), mss = all.filter(isMs), nClash = all.filter(clash).length;
    const stat = (label, value, sub, tone) => h('div.tile', { class: tone }, h('span.tile-label', label), h('span.tile-value', value), h('span.tile-sub', sub));
    const stats = h('div.tiles',
      stat('Tasks complete', pctDone(tasks) + '%', `${tasks.filter((r) => r.get('Status') === 'Complete').length} of ${tasks.length}`),
      stat('Milestones complete', pctDone(mss) + '%', `${mss.filter((r) => r.get('Status') === 'Complete').length} of ${mss.length}`),
      stat('Late', String(nLateAll), 'not finished by today', nLateAll ? 'red' : 'green'),
      stat('Predecessor clashes', String(nClash), 'start before a predecessor finishes', nClash ? 'red' : 'green'),
      stat('Critical path', String(all.filter(crit).length), 'activities flagged'));

    // The Gantt, with finish-to-start arrows drawn over it once it is laid out (0.10 item 4)
    const gantt = h('div', { style: { minWidth: '820px', position: 'relative' } }, monthHead, rowEls.length ? rowEls : h('p.muted', { style: { padding: '16px' } }, 'Nothing matches.'));
    requestAnimationFrame(() => drawArrows(gantt));

    return h('div.page',
      h('div.page-head',
        h('div', h('h1', 'Exit plan'), h('p.lede', `Every service's exit plan on one timeline. The blue line is today; diamonds are milestones and exits. Late means not finished by today (${fmtDate(RD)}). Select an activity to ${lead ? 'see it and set its status' : 'update it'}.`)),
        lead ? null : h('button.btn', { type: 'button', onclick: () => store.show(T, selRec ? selRec.i : null).catch((e) => toast(e.message, true)) }, 'Show in the worksheet'),
        lead ? null : h('button.btn', { type: 'button', onclick: () => openPlanImport(ctx, 'plan'), title: 'Bring in your own exit plan from Excel or a .csv file' }, 'Import a plan')),
      stats,
      h('div.filters', search, wsSel,
        h('button.fchip', { type: 'button', 'aria-pressed': String(ui.lateOnly), onclick: () => go({ lateOnly: !ui.lateOnly, open: null }) }, 'Late items only', h('span.n', String(nLateWs))),
        h('button.fchip', { type: 'button', 'aria-pressed': String(ui.critOnly), title: 'Only activities flagged as on the critical path', onclick: () => go({ critOnly: !ui.critOnly, open: ui.critOnly ? null : new Set(groups.filter((g) => g.rows.some(crit)).map((g) => g.id)) }) }, 'Critical path', h('span.n', String(all.filter(crit).length))),
        h('button.fchip', { type: 'button', 'aria-pressed': String(ui.exited), onclick: () => go({ exited: !ui.exited, open: null }) }, 'Include exited services'),
        [6, 12, 24].map((m) => h('button.fchip', { type: 'button', 'aria-pressed': String(ui.horizon === m), onclick: () => go({ horizon: m }) }, `${m} months`)),
        h('button.fchip', { type: 'button', 'aria-pressed': String(ui.horizon === 'all'), title: 'From closing to the end of the programme, by quarter', onclick: () => go({ horizon: 'all' }) }, 'Whole programme'),
        h('button.link-btn', { type: 'button', onclick: () => go({ open: new Set(shown.map((g) => g.id)) }) }, 'Expand all'),
        h('button.link-btn', { type: 'button', onclick: () => go({ open: new Set() }) }, 'Collapse all')),
      h('div.row-wrap',
        h('div.tbl-wrap', { style: { flex: '999 1 640px' } }, gantt)),
      // The selected activity opens in a drawer over the plan, not far below it (evaluation G); it closes on Save.
      selRec ? h('div.drawer-back', { onclick: (e) => { if (e.target.classList.contains('drawer-back')) go({ sel: null }); } }, (lead ? leadPanel : editPanel)(ctx, selRec)) : null);
  }
};

function drawArrows(box) {
  if (!box.isConnected) return;
  box.querySelector('svg.arrows')?.remove();
  const NS = 'http://www.w3.org/2000/svg', B = box.getBoundingClientRect();
  const svg = document.createElementNS(NS, 'svg');
  svg.setAttribute('class', 'arrows'); svg.setAttribute('width', B.width); svg.setAttribute('height', B.height);
  Object.assign(svg.style, { position: 'absolute', left: 0, top: 0, pointerEvents: 'none', overflow: 'visible' });
  const defs = document.createElementNS(NS, 'defs');
  for (const [id, col] of [['ah', '#5A6573'], ['ahr', '#D9534F']]) {
    const m = document.createElementNS(NS, 'marker');
    Object.entries({ id, viewBox: '0 0 8 8', refX: 7, refY: 4, markerWidth: 7, markerHeight: 7, orient: 'auto' }).forEach(([k, v]) => m.setAttribute(k, v));
    const p = document.createElementNS(NS, 'path'); p.setAttribute('d', 'M0 0 L8 4 L0 8 z'); p.setAttribute('fill', col);
    m.appendChild(p); defs.appendChild(m);
  }
  svg.appendChild(defs);
  const rows = Object.fromEntries([...box.querySelectorAll('.plan-row[data-act]')].map((r) => [r.dataset.act, r]));
  let n = 0;
  for (const row of Object.values(rows)) {
    const bar = row.querySelector('[data-bar]');
    if (!bar) continue;
    const links = [...(row.dataset.preds || '').split(' ').filter(Boolean).map((id) => [id, false]), ...(row.dataset.clash || '').split(' ').filter(Boolean).map((id) => [id, true])];
    for (const [pid, bad] of links) {
      const pr = rows[pid], pbar = pr && pr.querySelector('[data-bar]');
      if (!pbar) continue;
      const a = pbar.getBoundingClientRect(), b = bar.getBoundingClientRect();
      const x1 = a.right - B.left, y1 = a.top + a.height / 2 - B.top, x2 = b.left - B.left, y2 = b.top + b.height / 2 - B.top;
      const mid = Math.max(x1 + 6, Math.min(x2 - 6, x1 + 6));
      const path = document.createElementNS(NS, 'path');
      path.setAttribute('d', `M${x1} ${y1} H${mid} V${y2} H${x2 - 1}`);
      path.setAttribute('fill', 'none'); path.setAttribute('stroke', bad ? '#D9534F' : '#5A6573'); path.setAttribute('stroke-width', '1.2');
      path.setAttribute('marker-end', bad ? 'url(#ahr)' : 'url(#ah)'); path.setAttribute('opacity', '.8');
      svg.appendChild(path); n++;
    }
  }
  if (n) box.appendChild(svg);
}

// The leads' page: the activity read-only, and a status a lead can set (Not started, In progress with a %, Delayed, Complete).
// It goes to the Hub as a status update; Complete stamps today as the actual finish. Dates stay with the change rules.
function leadPanel(ctx, r) {
  const { store } = ctx;
  const ro = buildForm(store, T, r, [{ h: 'Activity', full: true, area: true, rows: 2 }, 'Type', 'Owner', 'Party', 'Planned start', 'Planned finish', '% complete', 'Actual start', 'Actual finish', 'Status',
    'Baseline start', 'Baseline finish', 'Slippage (days)', 'Critical path', 'Predecessor 1', 'Predecessor 2', 'Comments'].map((f) => ({ ...(typeof f === 'string' ? { h: f } : f), readonly: true })));
  const cur = reportedStatus(r) || (r.get('Status') === 'Complete' ? 'Complete' : Number(r.get('% complete')) > 0 ? 'In progress' : 'Not started');
  // A Hub from before add-in 0.14.0 has no Lead updates columns (Reported status, by, on): Delayed cannot be kept there,
  // so it is not offered, and only the columns the Hub has are sent (Tim's test, 14 Dec 2026).
  const has = (c) => !!(store.t[T] && store.t[T].idx[c] != null);
  const choices = PLAN_CHOICES.filter((o) => o !== 'Delayed' || has('Reported status'));
  const pick = h('select', { id: 'lead-status', 'aria-label': 'Status' }, choices.map((o) => h('option', { value: o }, o)));
  pick.value = choices.includes(cur) ? cur : 'Not started';
  const pctBox = h('input', { id: 'lead-pct', type: 'number', min: 0, max: 99, step: 5, placeholder: '%', style: { width: '80px' }, value: Number(r.get('% complete')) > 0 && Number(r.get('% complete')) < 1 ? Math.round(Number(r.get('% complete')) * 100) : '' });
  const pctWrap = h('label.small', { style: { display: 'flex', gap: '6px', alignItems: 'center' } }, '% complete (optional)', pctBox);
  const showPct = () => { pctWrap.style.display = ['In progress', 'Delayed'].includes(pick.value) ? 'flex' : 'none'; };
  pick.addEventListener('change', showPct); showPct();
  const send = async () => {
    const p = pctBox.value === '' || !['In progress', 'Delayed'].includes(pick.value) ? null : Number(pctBox.value) / 100;
    if (p != null && !(p >= 0 && p < 1)) { toast('Type a % from 0 to 99, or set the status to Complete', true); return; }
    try {
      const ch = planChanges(r, pick.value, p, asOf(store.names), store.src.who || '');
      if (!r.get('Reported status') && pick.value === 'Not started' && !(Number(r.get('% complete')) > 0) && !Number(r.get('Actual finish'))) { toast(`Nothing to send: ${r.get('Activity ID')} is already Not started.`); return; }   // C1-114
      Object.keys(ch).forEach((k) => { if (!has(k)) delete ch[k]; });
      if (!(await store.save(T, r.i, ch))) { toast(`Nothing to send: ${r.get('Activity ID')} is already ${pick.value}.`); return; }
      toast(`Sent: ${r.get('Activity ID')} is now ${pick.value}. ${cap1(theTeam())}'s Hub takes it in the next time the panel runs.`, false, { label: 'OK', fn: () => {} });
      ui.sel = null; ctx.rerender();
    } catch (e) { toast('Could not send: ' + (e.message || e), true); }
  };
  const last = r.get('Reported status') ? h('p.small.muted', { style: { margin: '6px 0 0' } }, `Last reported: ${r.get('Reported status')}${r.get('Reported by') ? ' by ' + r.get('Reported by') : ''}${r.get('Reported on') ? ', ' + fmtDate(r.get('Reported on')) : ''}.`) : null;
  return h('aside.panel.drawer', { 'aria-label': 'Activity details', role: 'dialog' },
    h('div.panel-head', h('button.drawer-x', { type: 'button', 'aria-label': 'Close', onclick: () => { ui.sel = null; ctx.rerender(); } }, '✕'),
      h('span.panel-id', `${r.get('Activity ID')} · ${r.get('TSA ID') || ed('Programme')}`), h('h2.panel-title', r.get('Activity'))),
    h('div.panel-body',
      pendingNote(store, T, r.get('Activity ID')),
      h('section.card', { style: { margin: '0 0 12px', padding: '12px' } },
        h('label.field-label', { for: 'lead-status' }, 'Set the status'),
        h('div', { style: { display: 'flex', gap: '10px', flexWrap: 'wrap', alignItems: 'center' } }, pick, pctWrap),
        last,
        has('Reported status') ? null : h('p.small.muted', { style: { margin: '6px 0 0' } }, `Delayed is not available yet: ${theTeam()}'s Hub needs updating to the latest version.`)),
      ro.el),
    h('div.panel-foot',
      h('button.btn.btn-primary', { type: 'button', onclick: send }, 'Send the status'),
      h('span.small.muted', { style: { flex: '1 1 100%' } }, `Your status goes to ${theTeam()}'s Hub straight away. Complete records today as the actual finish. Delayed tells ${theTeam()} you expect to miss the planned finish: to move a date, use Request a change.`)));
}

function editPanel(ctx, r) {
  const { store } = ctx;
  const exitRow = r.get('Type') === 'TSA exit';   // its dates belong to the TSA register (P3-168, XF-102)
  const form = buildForm(store, T, r, [{ h: 'Activity', full: true, area: true, rows: 2 }, exitRow ? { h: 'Type', readonly: true, note: 'The service\'s exit: this row follows the TSA register' } : 'Type', 'Owner', 'Party', ...(exitRow ? [{ h: 'Planned start', readonly: true }, { h: 'Planned finish', readonly: true, note: 'The last day of the service, the day before its exit date on the TSA register. Change it with Process a date change' }] : ['Planned start', 'Planned finish']), '% complete', 'Actual start', 'Actual finish', 'Status',
    'Baseline start', 'Baseline finish', 'Slippage (days)', 'Critical path', 'Predecessor 1', 'Predecessor 2', 'Predecessor check', 'Depends on', 'Dependency', 'Comments']);
  // A new planned date goes through the plan change rules (brief 4.8): the impact preview decides whether it needs a
  // change request. Other fields save straight away. TSA exit rows follow the TSA register (Process a date change).
  const save = async () => {
    const ch = form.collect();
    if (!Object.keys(ch).length) { toast('Nothing changed'); return; }
    // what has happened cannot be in the future, nor finish before it starts (N-R5-03)
    const today = asOf(store.names), at = (k) => Number(k in ch ? ch[k] : r.sugg(k) ? 0 : r.get(k)) || 0, af = at('Actual finish'), as = at('Actual start');
    const late = [['Actual start', as], ['Actual finish', af]].find(([k, d]) => k in ch && d > today);
    if (late) { toast(`${late[0]}: ${fmtDate(late[1])} is after today (${fmtDate(today)}). Type the date it happened${late[0] === 'Actual finish' ? ', or change Planned finish if that is what you expect' : ''}.`, true); return; }
    if (af && as && af < as && ('Actual finish' in ch || 'Actual start' in ch)) { toast(`The actual finish (${fmtDate(af)}) is before the actual start (${fmtDate(as)}). Put one of them right.`, true); return; }
    if (at('% complete') >= 1 && ('Actual finish' in ch || '% complete' in ch) && !af) { toast('A finished activity needs the date it finished. Type it, or set % complete below 100.', true); return; }
    const dates = {};
    if (r.get('Type') !== 'TSA exit') ['Planned start', 'Planned finish'].forEach((k) => { if (k in ch) { dates[k] = ch[k]; delete ch[k]; } });
    try {
      if (Object.keys(ch).length) { const n = await store.save(T, r.i, ch, { was: Object.fromEntries(Object.entries(form.was()).filter(([k]) => k in ch)) }); toast(`Saved ${n} change${n === 1 ? '' : 's'} to the workbook`); }
      if (Object.keys(dates).length) {
        const f = Number(dates['Planned finish']) || 0, s0 = Number(dates['Planned start']) || 0;
        // only the date typed changes: a new finish makes the task longer or shorter, a new start does too (P3-158, XF-101)
        const ps = Number(r.get('Planned start')) || 0, pf = Number(r.get('Planned finish')) || 0;
        const oneDay = /^(Milestone|Gate)$/.test(String(r.get('Type'))) && ps === pf;   // a milestone or gate is one date: either box moves it
        if (oneDay && s0 && f && s0 !== f) { toast(`A ${String(r.get('Type')).toLowerCase()} is one date. Type it in either box, or the same date in both.`, true); return; }
        const st0 = s0 || (oneDay ? f : ps) || 0, fin = f || (oneDay ? s0 : pf) || 0;
        if (st0 && fin && fin < st0) { toast(`The planned finish (${fmtDate(fin)}) is before the planned start (${fmtDate(st0)}). To move the whole task, change both dates.`, true); return; }
        ui.sel = null; await ctx.rerender();
        const others = Object.keys(ch).length;
        openPlanChange(ctx, r.get('Activity ID'), fin, st0, { onCancel: () => { ui.sel = r.i; ctx.rerender(); toast(`The dates were not changed.${others ? ' Your other changes are saved.' : ''}`); } });
        return;
      }
      ui.sel = null; ctx.rerender();
    } catch (e) { toast('Could not save: ' + (e.message || e), true); }
  };
  const pending = r.get('Change request') ? h('div.banner.warn', { style: { margin: '0 0 10px' } },
    `Change requested (${r.get('Change request')}): ${r.get('Proposed start') ? fmtDate(r.get('Proposed start')) + ' to ' : 'finish '}${fmtDate(r.get('Proposed finish'))}. The current dates stay until the change forum approves it.`) : null;
  return h('aside.panel.drawer', { 'aria-label': 'Activity details', role: 'dialog' },
    h('div.panel-head', h('button.drawer-x', { type: 'button', 'aria-label': 'Close', onclick: () => { ui.sel = null; ctx.rerender(); } }, '✕'),
      h('span.panel-id', `${r.get('Activity ID')} · ${r.get('TSA ID') || ed('Programme')}`), h('h2.panel-title', r.get('Activity'))),
    h('div.panel-body', pending, form.el),
    h('div.panel-foot',
      h('button.btn.btn-primary', { type: 'button', onclick: save }, 'Save'),
      exitRow ? h('button.btn', { type: 'button', onclick: () => { const svc = store.records('tblTSA').find((x) => x.get('TSA ID') === r.get('TSA ID')); if (svc) openDateChange(ctx, svc); else toast('That service is not in the TSA register.', true); } }, 'Process a date change') : null,
      h('button.btn', { type: 'button', onclick: () => store.show(T, r.i).catch((e) => toast(e.message, true)) }, 'Show row'),
      h('span.small.muted', { style: { flex: '1 1 100%' } }, 'Status is worked out from the dates and progress as you type. Entering an actual finish date sets the activity to 100% complete. A new planned date shows its knock-on first, and says whether it needs a change request.')));
}
