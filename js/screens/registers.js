// The other registers (0.10 item 2): one screen design, set up per table. A searchable list with status filters,
// and the same edit panel as the TSA register, built from the workbook's column definitions (schema.json).
// Each has a worksheet behind it, so the workbook still works without the add-in.
import { h, fmtDate, fmtMonth, fmtMoney, toast, ed, asOf, theTeam } from '../util.js?v=0.17.25.20261227052551';
import { LEAD_EDITS, pendingNote } from '../leadedits.js?v=0.17.25.20261227052551';
import { buildForm, personLabel } from '../form.js?v=0.17.25.20261227052551';
import { LIVE } from '../live.js?v=0.17.25.20261227052551';
import { openDecision, OPEN_CR } from '../datechange.js?v=0.17.25.20261227052551';
import { openFeeChange, agreedRequest } from '../feechange.js?v=0.17.25.20261227052551';
import { openReview, isNew } from '../crreview.js?v=0.17.25.20261227052551';
import { makeServicesForm } from '../crformfile.js?v=0.17.25.20261227052551';
import { openCRImport } from '../crimport.js?v=0.17.25.20261227052551';
import { openReportImport } from '../wrimport.js?v=0.17.25.20261227052551';
import * as CN from '../connected.js?v=0.17.25.20261227052551';
import { requestLines } from '../crform.js?v=0.17.25.20261227052551';
import { openRebaseline, makeCurrent, pendingMoves } from '../baselines.js?v=0.17.25.20261227052551';

/** cfg: t (table), title, lede, id (ID column), name (title column), cols [[header, label, kind]], status (column),
 *  search [headers], use (set-up answer that switches the module on), late(r, T) for the "Overdue" filter. */
export function registerScreen(cfg) {
  const ui = { q: '', f: 'all', sel: null, adding: false };
  return {
    tables: [cfg.t, ...(cfg.also || [])],
    use: cfg.use,
    render(ctx) {
      const { store } = ctx;
      const n = store.names, T = asOf(n), sym = n.CcySym || '';
      if (!store.has(cfg.t) || (cfg.use && n[cfg.use] === 'N')) {
        return h('div.page', h('div.page-head', h('div', h('h1', ed(cfg.title)), h('p.lede', ed(cfg.lede)))),
          h('div.banner.info', `This part of the Hub is not switched on for this programme, or not in this edition. ${cfg.use ? 'Switch it on in the set-up wizard.' : ''}`));
      }
      if (ctx.arg && !ctx.arg.used) { ctx.arg.used = true; if (ctx.arg.id) { ui.selId = ctx.arg.id; if (ctx.connected) { ui.wsSet = true; ui.ws = ''; }   /* the item asked for may belong to another workstream */ ui.f = 'all'; ui.q = ''; } if (ctx.arg.filter) ui.f = ctx.arg.filter; }
      const lead = !!ctx.connected;   // the leads' page: read-only, except the columns LEAD_EDITS allows (Tim, 14 Dec 2026)
      const wsOf = cfg.wsOf ? (r) => cfg.wsOf(store, r) : null;
      if (lead && wsOf && !ui.wsSet) { ui.wsSet = true; ui.ws = ctx.myWs || ''; }   // own workstream first
      const all = store.records(cfg.t).filter((r) => !ui.ws || !wsOf || wsOf(r) === ui.ws);
      const st = (r) => (cfg.status ? String(r.get(cfg.status) || '') : '');
      const statuses = cfg.status ? [...new Set(all.map(st).filter(Boolean))] : [];
      const tests = { all: ['All', () => true] };
      if (cfg.late) tests.late = ['Overdue', (r) => cfg.late(r, T)];
      statuses.forEach((s) => { tests['s:' + s] = [s, (r) => st(r) === s]; });
      if (!tests[ui.f]) ui.f = 'all';
      const q = ui.q.toLowerCase();
      const match = (r) => !q || (cfg.search || [cfg.id, cfg.name]).some((c) => String(r.get(c)).toLowerCase().includes(q)) || cfg.cols.some(([hd, , kind]) => kind === 'month' && [fmtMonth(r.get(hd)), monthLong(r.get(hd))].some((x) => x.toLowerCase().includes(q)));
      const rows = all.filter(tests[ui.f][1]).filter(match);
      if (ui.selId != null) { const f = all.find((r) => String(r.get(cfg.id)) === String(ui.selId)); if (f) ui.sel = f.i; ui.selId = null; }
      let sel = all.find((r) => r.i === ui.sel) || null;   // selected by row: an ID is only known after the workbook recalculates
      if (sel && !ui.adding && !rows.includes(sel)) sel = null;   // hidden by the filter: show the first one shown instead
      if (!sel && !ui.adding && rows.length) { sel = rows[0]; ui.sel = sel.i; }
      const rerender = () => ctx.rerender();
      let wsSel = null;
      if (lead && wsOf) {
        const wsName = store.has('tblWorkstreams') ? Object.fromEntries(store.records('tblWorkstreams').map((r) => [r.get('Code'), r.get('Name')])) : {};
        const codes = [...new Set(store.records(cfg.t).map(wsOf).filter(Boolean))].sort();
        wsSel = h('select.search', { 'aria-label': 'Workstream', style: { flex: '0 1 220px' } }, h('option', { value: '' }, 'All workstreams'), codes.map((w) => h('option', { value: w }, wsName[w] || w)));
        wsSel.value = ui.ws || '';
        wsSel.addEventListener('change', () => { ui.ws = wsSel.value; ui.sel = null; rerender(); });
      }
      const fmt = (r, [hd, , kind]) => {
        const v = r.get(hd);
        if (kind === 'date') return fmtDate(v);
        if (kind === 'month') return fmtMonth(v);
        if (kind === 'money') { const own = /invoice currency/i.test(hd) ? String(r.get('Currency') || '') : ''; return (own && own !== String(n.RepCcy || '') ? v === '' || v == null ? '' : `${fmtMoney(v, '')} ${own}` : fmtMoney(v, sym)) || '–'; }
        if (kind === 'chip') return v ? h('span.chip', { class: String(v).split(' ')[0] }, v) : '–';
        if (kind === 'person') return v ? personLabel(store, v) : '';
        return v === '' || v == null ? '' : String(v);
      };
      const search = h('input.search', { id: 'rq-' + cfg.t, type: 'search', placeholder: cfg.placeholder || 'Search', value: ui.q });
      search.addEventListener('input', () => { ui.q = search.value; const p = search.selectionStart; rerender(); setTimeout(() => { const s = document.getElementById('rq-' + cfg.t); if (s) { s.focus(); s.setSelectionRange(p, p); } }); });
      const table = h('div.tbl-wrap',
        h('table.grid',
          h('thead', h('tr', cfg.cols.map(([hd, label, kind]) => h('th', { style: kind === 'money' ? { textAlign: 'right' } : null }, label || ed(hd))))),
          h('tbody', rows.map((r) => {
            const id = r.get(cfg.id);
            const late = cfg.late && cfg.late(r, T);
            const tr = h('tr.pick', { class: sel && sel.i === r.i ? 'sel' : null, tabindex: '0', onclick: () => { ui.sel = r.i; ui.adding = false; rerender(); } },
              cfg.cols.map((c, i) => h(i === 0 ? 'td.id' : c[2] === 'money' ? 'td.num' : c[2] === 'date' || c[2] === 'month' ? 'td.nowrap' : 'td',
                i === 1 ? { style: { fontWeight: 600, minWidth: cfg.wide ? '220px' : null } } : null,
                fmt(r, c), i === 0 && late ? h('div.small', { style: { color: 'var(--r-fg)', fontWeight: 600 } }, 'overdue') : null)));
            tr.addEventListener('keydown', (e) => { if (e.key === 'Enter') tr.click(); });
            return tr;
          }))),
        rows.length ? null : h('p.muted', { style: { padding: '16px' } }, all.length ? 'Nothing matches.' : 'Nothing here yet.'));
      return h('div.page',
        h('div.page-head',
          h('div', h('h1', ed(cfg.title)), h('p.lede', ed(cfg.lede))),
          lead ? null : h('button.btn', { type: 'button', onclick: () => store.show(cfg.t, sel ? sel.i : null).catch((e) => toast(e.message, true)) }, 'Show in the worksheet'),
          cfg.head && !lead ? cfg.head(ctx) : null,
          cfg.noAdd || lead ? null : h('button.btn.btn-primary', { type: 'button', onclick: () => { ui.adding = true; ui.sel = null; rerender(); } }, `+ Add ${cfg.one || 'an item'}`)),
        cfg.banner && !lead ? cfg.banner(ctx, all, (k) => { ui.f = k; rerender(); }) : null,
        h('div.filters', search, wsSel,
          Object.entries(tests).map(([k, [label, fn]]) => h('button.fchip', { type: 'button', 'aria-pressed': String(ui.f === k), onclick: () => { ui.f = k; rerender(); } }, label, h('span.n', String(all.filter(fn).length))))),
        h('div.row-wrap', table, ui.adding ? addPanel(ctx, cfg, ui) : editPanel(ctx, cfg, ui, sel)));
    }
  };
}

function fieldsFor(store, cfg) {
  return store.schema[cfg.t].cols.filter((c) => !(c.h === cfg.id && c.t === 'C') && !(cfg.hide || []).includes(c.h)).map((c) => (c.h === cfg.name ? { h: c.h, full: true } : c.f === 'long' ? { h: c.h, full: true } : c.h)).map((f) => { const hd = f.h || f, ro = (cfg.locked || {})[hd]; return ro ? { ...(f.h ? f : { h: f }), readonly: true, note: ro } : f; });
}

export function editPanel(ctx, cfg, ui, rec) {
  const { store } = ctx;
  if (!rec) return h('aside.panel', h('div.panel-empty', 'Select an item to see it here.'));
  if (ctx.connected) return leadPanel(ctx, cfg, rec);
  const form = buildForm(store, cfg.t, rec, fieldsFor(store, cfg));
  const save = async () => {
    const ch = form.collect();
    if (!Object.keys(ch).length) { toast('Nothing changed'); return; }
    const bad = cfg.check ? cfg.check(store, (hd) => (hd in ch ? ch[hd] : rec.get(hd)), rec, ch) : ''; if (bad) { toast(bad, true); return; }
    try { const n = await store.save(cfg.t, rec.i, ch, { was: form.was() }); toast(`Saved ${n} change${n === 1 ? '' : 's'} to the workbook${cfg.t === 'tblPeople' && 'Name' in ch && !String(ch.Name).trim() ? '. This role now has no name. Items the person owned keep their name: give them a new owner' : ''}`); ctx.rerender(); }
    catch (e) { toast('Could not save: ' + (e.message || e), true); }
  };
  return h('aside.panel', { 'aria-label': 'Details' },
    h('div.panel-head', h('span.panel-id', `${rec.get(cfg.id)}${cfg.status && rec.get(cfg.status) ? ' · ' + rec.get(cfg.status) : ''}`), h('h2.panel-title', rec.get(cfg.name) || rec.get(cfg.id))),
    h('div.panel-body', cfg.intro ? cfg.intro(rec) : null, form.el),
    h('div.panel-foot',
      h('button.btn.btn-primary', { type: 'button', onclick: save }, 'Save'),
      h('button.btn', { type: 'button', onclick: () => store.show(cfg.t, rec.i).catch((e) => toast(e.message, true)) }, 'Show row'),
      cfg.remove ? h('button.btn', { type: 'button', style: { marginLeft: 'auto', color: 'var(--r-fg)' }, onclick: () => removeRecord(ctx, cfg, ui, rec) }, cfg.remove) : null,
      cfg.actions ? cfg.actions(ctx, rec) : null,
      h('span.small.muted', { style: { flex: '1 1 100%' } }, ed('Grey italic values are suggested by the Hub: type over them to set your own. Bold values are calculated.'))));
}

// The leads' page: everything read-only except the columns a lead may set (LEAD_EDITS), sent to the Hub as a status update.
function leadPanel(ctx, cfg, rec) {
  const { store } = ctx;
  const ok = (LEAD_EDITS[cfg.t] || {}).cols || [];
  const form = buildForm(store, cfg.t, rec, fieldsFor(store, cfg).map((f) => { const o = typeof f === 'string' ? { h: f } : f; return ok.includes(o.h) ? o : { ...o, readonly: true }; }));
  const send = async () => {
    const ch = form.collect();
    Object.keys(ch).forEach((k) => { if (!ok.includes(k)) delete ch[k]; });
    if (!Object.keys(ch).length) { toast('Nothing changed'); return; }
    // A consent agreed or refused today: record the response date too, unless one was typed
    if (/^(Agreed|Refused)$/.test(String(ch.Status || '')) && ok.includes('Date response received') && !rec.get('Date response received') && !('Date response received' in ch)) ch['Date response received'] = asOf(store.names);
    try { if (!(await store.save(cfg.t, rec.i, ch))) { toast('Nothing changed'); return; } toast(`Sent: ${rec.get(cfg.id)}${ch.Status ? ' is now ' + ch.Status : ' updated'}. ${theTeam().charAt(0).toUpperCase() + theTeam().slice(1)}'s Hub takes it in the next time the panel runs.`, false, { label: 'OK', fn: () => {} }); ctx.rerender(); }
    catch (e) { toast('Could not send: ' + (e.message || e), true); }
  };
  return h('aside.panel', { 'aria-label': 'Details' },
    h('div.panel-head', h('span.panel-id', `${rec.get(cfg.id)}${cfg.status && rec.get(cfg.status) ? ' · ' + rec.get(cfg.status) : ''}`), h('h2.panel-title', rec.get(cfg.name) || rec.get(cfg.id))),
    h('div.panel-body', pendingNote(store, cfg.t, rec.get(cfg.id)), form.el),
    h('div.panel-foot',
      ok.length ? h('button.btn.btn-primary', { type: 'button', onclick: send }, 'Send the update') : null,
      h('span.small.muted', { style: { flex: '1 1 100%' } }, ok.length ? `You can change ${ok.map((c) => c.toLowerCase()).join(' and ')} here: it goes to ${theTeam()}'s Hub straight away. Everything else is read-only.` : `Read-only here. Ask ${theTeam()} to change it.`)));
}

// People (Tim, 0.9.5): take someone off the register when they leave the programme or the company. Their name stays on the items they
// own until those are given to someone else, so the warning lists them first.
export const OWNED = [['tblTSA', ['Provider service owner', 'Recipient service owner'], 'service'], ['tblRisks', ['Owner'], 'risk'], ['tblIssues', ['Owner'], 'issue'],
  ['tblActions', ['Owner'], 'action'], ['tblDecisions', ['Owner'], 'decision']];
export function removeRecord(ctx, cfg, ui, rec) {
  const { store } = ctx;
  const who = String(rec.get(cfg.name) || '');
  const closed = /^(Exited|Terminated|Closed|Remove|Made|Withdrawn|Cancelled|Canceled|Complete)$/;
  const owned = OWNED.map(([t, cols, word]) => {
    const n = store.has(t) ? store.records(t).filter((r) => cols.some((c) => r.get(c) === who) && !closed.test(String(r.get('Status') || r.get('Status (adopt or remove)') || ''))).length : 0;
    return n ? `${n} open ${word}${n === 1 ? '' : 's'}` : null;
  }).filter(Boolean);
  const back = h('div.modal-back', { onclick: (e) => { if (e.target === back) back.remove(); } });
  const go = async () => {
    try { await store.clearRow(cfg.t, rec.i); back.remove(); ui.sel = null; ui.selId = null; toast(`${who || 'The person'} is off the register`); ctx.rerender(); }
    catch (e) { toast('Could not remove: ' + (e.message || e), true); }
  };
  back.appendChild(h('div.modal', { role: 'dialog', 'aria-modal': 'true', 'aria-label': 'Remove a person' },
    h('h2', `Remove ${who || 'this person'}?`),
    h('p', 'Their row on the People sheet is cleared, so they drop out of every dropdown. Nothing else is deleted.'),
    owned.length ? h('div.banner.warn', `${who} still owns ${owned.join(', ')}. Their name stays on those until you give them to someone else.`) : null,
    h('div', { style: { display: 'flex', gap: '8px', justifyContent: 'flex-end' } }, h('button.btn', { type: 'button', onclick: () => back.remove() }, 'Cancel'),
      h('button.btn.btn-primary', { type: 'button', onclick: go }, 'Remove'))));
  document.body.appendChild(back);
}

function addPanel(ctx, cfg, ui) {
  const { store } = ctx;
  const fields = fieldsFor(store, cfg).filter((f) => (store.colDef(cfg.t, f.h || f) || {}).t !== 'C' || ((LIVE[cfg.t] || {}).calc || {})[f.h || f]);
  const form = buildForm(store, cfg.t, null, fields, { defaults: cfg.defaults ? cfg.defaults(store) : {} });
  const add = async () => {
    const v = form.collect();
    const bad = cfg.check ? cfg.check(store, (hd) => v[hd] ?? '', null, v) : ''; if (bad) { toast(bad, true); return; }
    const what = ed(cfg.name).toLowerCase();
    if (!v[cfg.name] && !v[cfg.live || cfg.name]) { toast(`Type ${/^(their|our) /.test(what) ? '' : 'the '}${what} first`, true); return; }
    if (cfg.t === 'tblPeople' && !v.Role) { toast('Pick a role first: the Hub only counts people who have one', true); return; }   // STB-007
    try {
      const i = await store.add(cfg.t, v);
      const rec = store.records(cfg.t).find((r) => r.i === i);
      ui.adding = false; ui.sel = i;
      toast(`Added to the workbook${rec && rec.get(cfg.id) ? ': ' + rec.get(cfg.id) : ''}`);
      ctx.rerender();
    } catch (e) { toast('Could not add: ' + (e.message || e), true); }
  };
  return h('aside.panel', { 'aria-label': 'Add' },
    h('div.panel-head', h('span.panel-id', 'New'), h('h2.panel-title', `Add ${cfg.one || 'an item'}`)),
    h('div.panel-body', h('p.small.muted', { style: { margin: 0 } }, 'Leave a box empty to let the Hub suggest it.'), form.el),
    h('div.panel-foot',
      h('button.btn.btn-primary', { type: 'button', onclick: add }, 'Add'),
      h('button.btn', { type: 'button', onclick: () => { ui.adding = false; ctx.rerender(); } }, 'Cancel')));
}

const num = (v) => Number(v) || 0;
const monthLong = (v) => { const d = Number(v) ? new Date((Number(v) - 25569) * 864e5) : null; return d ? `${['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'][d.getUTCMonth()]} ${d.getUTCFullYear()}` : ''; };
const open = (r, c, done) => !done.includes(String(r.get(c)));

export const PEOPLE_CFG = {
  t: 'tblPeople', title: 'People', one: 'a person', id: 'Name', name: 'Name', status: 'Organisation', wide: true, remove: 'Remove from the register',
  also: ['tblTSA', 'tblRisks', 'tblIssues', 'tblActions', 'tblDecisions'],
  lede: 'Everyone on the programme: owners, leads, chairs and contacts. Search by name, workstream or role. Email and the rest are in the panel.',
  placeholder: 'Search by name, role, workstream or organisation', search: ['Name', 'Role', 'Workstream or function', 'Organisation', 'Email'],
  cols: [['Name', 'Name'], ['Role'], ['Workstream or function'], ['Organisation']]
};
export const changes = registerScreen({
  t: 'tblChange', title: 'Change requests', one: 'a change request', id: 'CR ID', name: 'Title', status: 'Status', live: 'Request type', also: ['tblTSA', 'tblPassThrough'],
  lede: 'Every change request: extensions, early exits, fees, scope, service levels, plan and date changes, disputes and their decisions. Requests from the change request form arrive as New: review each one to send it to its forum or reject it.',
  placeholder: 'Search by CR, service, title or who asked', search: ['CR ID', 'TSA ID', 'Title', 'Request type', 'Requested by', 'Item ID'],
  cols: [['CR ID'], ['Title'], ['Request type'], ['TSA ID'], ['Decision due', null, 'date'], ['Status', null, 'chip']],
  late: (r, T) => /^(Draft|Submitted|Pending|Under review)$/.test(r.get('Status')) && num(r.get('Decision due')) && num(r.get('Decision due')) < T,
  head: (ctx) => [h('button.btn', { type: 'button', title: 'The change request form file, with your services in its "Which service?" list, to send to anyone without the Hub', onclick: () => makeServicesForm(ctx.store) }, 'Form with your services'),
    h('button.btn', { type: 'button', title: 'Change request form files sent in by people without the Hub', onclick: () => openCRImport(ctx) }, 'Import change requests'),
    // requests sent from the leads' Teams tab or web page wait on SharePoint until brought in (Tim, 4 Dec 2026, test 84)
    CN.isSetUp(CN.connectConfig(ctx.store)) ? h('button.btn', { type: 'button', title: 'Change requests sent from the leads\' Teams tab or web page', onclick: () => openReportImport(ctx, null, { crOnly: true }) },
      CN.waitingCr ? `Sent in from Teams (${CN.waitingCr} waiting)` : 'Sent in from Teams') : null,
    h('button.btn.btn-primary', { type: 'button', onclick: () => ctx.go('request') }, '+ Request a change')],
  // The requester's own words once, as a card at the top; the form below holds the programme office's fields (Tim, test 35)
  hide: ['Requested by', 'Requester email', 'What should change', 'Change from', 'Change to', 'Reason for the change', "Impact (requester's view)", 'Received through'],
  intro: (rec) => {
    const fee = Number(rec.get('Fee impact (calculated, reporting currency)')) || 0, other = Number(rec.get('Other cost impact')) || 0, term = Number(rec.get('Termination fees quoted')) || 0;
    const known = rec.get('Fee impact (calculated, reporting currency)') !== '' && rec.get('Fee impact (calculated, reporting currency)') != null;   // worked out, and it is nothing
    const l = [...requestLines(rec), fee || other || term ? null : known ? 'Cost impact: none (no whole month of fees changes, and no other costs entered).' : isNew(rec) || Number(rec.get('Proposed exit date')) || /^(Fee change|Scope change)$/.test(String(rec.get('Request type'))) ? 'Cost impact: not worked out yet.' : 'Cost impact: none (no change to fees, and no other costs entered).'].filter(Boolean);
    return l.length ? h('div.card', { style: { padding: '10px 12px', background: 'var(--page)', marginBottom: '12px' } }, h('div.small', { style: { fontWeight: 700, marginBottom: '4px' } }, 'The request'), l.map((x) => h('div.small', x))) : null;
  },
  noAdd: true,   // one way in: Request a change does the checks and works out the impact as you type (Tim, test 35)
  // New requests from the change request form (P1): an amber banner, as on the Change Requests sheet
  banner: (ctx, all, pick) => { const k = all.filter(isNew).length; return k ? h('div.banner.warn', { style: { display: 'flex', gap: '10px', alignItems: 'center', flexWrap: 'wrap' } }, h('span', h('b', `${k} new change request${k === 1 ? '' : 's'} to review. `), 'Select one and choose Review: send it to its forum, or reject it.'), h('button.btn.btn-sm', { type: 'button', onclick: () => pick('s:New') }, 'Show them')) : null; },
  // New: the programme office's review. Then the forum's decision on anything waiting (exit date changes also from the TSA register)
  actions: (ctx, rec) => (isNew(rec) ? [h('button.btn', { type: 'button', style: { background: 'var(--a-bg)' }, onclick: () => openReview(ctx, rec), title: requestLines(rec).join(' ') }, 'Review')]
    : OPEN_CR.test(String(rec.get('Status'))) && String(rec.get('Request type')) !== 'Forecast change'
      ? h('button.btn', { type: 'button', onclick: () => openDecision(ctx, rec) }, 'Record decision')
      : rec.get('Request type') === 'Fee change' && rec.get('Status') === 'Approved' && ctx.store.has('tblTSA') && ctx.store.records('tblTSA').some((x) => x.get('TSA ID') === rec.get('TSA ID') && (agreedRequest(ctx.store, x.get('TSA ID')) || {}).i === rec.i)
        ? h('button.btn', { type: 'button', title: 'Approved, and the fee has not been changed yet', onclick: () => openFeeChange(ctx, ctx.store.records('tblTSA').find((x) => x.get('TSA ID') === rec.get('TSA ID')), { cr: rec }) }, 'Change the fee') : null)
});
export const invoices = registerScreen({
  t: 'tblInvoices', title: 'Invoices log', one: 'an invoice', id: 'Invoice ID', name: 'Their invoice number', status: 'Status', live: 'Service month', use: 'Use_INV',
  lede: 'Invoices received and issued, checked against the expected TSA fees. A variance outside the threshold shows Check.',
  placeholder: 'Search by invoice, number or month', search: ['Invoice ID', 'Their invoice number', 'Issued by'],
  cols: [['Invoice ID'], ['Their invoice number', 'Invoice number'], ['Issued by'], ['Service month', 'Month', 'month'], ['Total billed (invoice currency)', 'Billed', 'money'], ['Check'], ['Status']],
  late: (r, T) => !['Paid'].includes(r.get('Status')) && num(r.get('Payment due')) && num(r.get('Payment due')) < T,
  // P3-098: an invoice with no month was never listed, and repeats and negative totals were taken
  check: (store, v, rec, ch) => {
    if (!v('Their invoice number') && (!rec || 'Their invoice number' in ch)) return 'Type their invoice number first.';
    if (!num(v('Service month'))) return 'Pick the service month: without it the invoice is not listed or checked.';
    // with no date received there is no variance and no Check: an invoice 100,000 over passed without a word (Fable, 24 Dec 2026)
    if (!num(v('Date received')) && (num(ch['Total billed (invoice currency)']) || /^(Received|Checked|Approved|Disputed|Paid)$/.test(String(v('Status') || '')))) return 'Type the date received. The payment and dispute deadlines run from it, and the total is then checked against the expected fees.';
    if (num(ch['Date received']) > asOf(store.names)) return 'The date received is in the future. Type the day the invoice arrived.';
    if (ch.Status === 'Expected' && num(v('Total billed (invoice currency)')) && num(v('Date received'))) return 'This invoice has a total and a date received, so it is no longer Expected. Clear the total and the date first if it was entered by mistake.';
    const who = String(v('Issued by') || ''), no = String(v('Their invoice number') || '').trim().toLowerCase();
    const twin = no && (!rec || 'Their invoice number' in ch || 'Issued by' in ch) ? store.records('tblInvoices').find((r) => (!rec || r.i !== rec.i) && String(r.get('Their invoice number')).trim().toLowerCase() === no && (!who || String(r.get('Issued by') || '') === who)) : null;
    if (twin) return `Invoice ${v('Their invoice number')}${who ? ` from ${who}` : ''} is already in the log (${twin.get('Invoice ID')}).`;
    const neg = Object.entries(ch).find(([hd, x]) => /billed|amount|total|fees/i.test(hd) && typeof x === 'number' && x < 0);
    if (neg && !/credit/i.test(String(v('Their invoice number') || ''))) return `${neg[0]} is below zero. For a credit note, start its number with "Credit note"; otherwise type the amount as it is on the invoice.`;
    return '';
  }
});
export const obligations = registerScreen({
  t: 'tblOBL', title: 'Obligations', one: 'an obligation', id: 'OBL ID', name: 'Description', status: 'Status (adopt or remove)', use: 'Use_OBL',
  lede: 'Recurring duties and entitlements in the agreements: reports, notices, audits and meetings, with the next due date worked out.',
  placeholder: 'Search by obligation, agreement or clause', search: ['OBL ID', 'Description', 'Agreement', 'Clause', 'Owner'],
  cols: [['OBL ID'], ['Description'], ['Agreement'], ['Clause'], ['Next due date', 'Next due', 'date'], ['Owner', null, 'person']],
  late: (r, T) => r.get('Status (adopt or remove)') === 'Open' && num(r.get('Next due date')) && num(r.get('Next due date')) < T
});
export const thirdparties = registerScreen({
  t: 'tblTPC', title: 'Third parties', one: 'a contract', id: 'TPC ID', name: 'Contract', status: 'Status', use: 'Use_TPC',
  lede: 'Vendor contracts the services rely on, and the consents, assignments or replacements each one needs.',
  placeholder: 'Search by vendor, contract or service', search: ['TPC ID', 'Vendor', 'Contract', 'TSA ID', 'Owner'],
  check: (store, v) => (String(v('Vendor') || '').trim() ? '' : 'Type the vendor first. If the contract is not needed, set its status to Not needed instead.'),
  cols: [['TPC ID'], ['Vendor'], ['Contract'], ['Action needed'], ['Response due', null, 'date'], ['Status']], also: ['tblTSA', 'tblWorkstreams'],
  wsOf: (store, r) => { const t = store.records('tblTSA').find((x) => x.get('TSA ID') === r.get('TSA ID')); return t ? t.get('Workstream') : ''; },
  late: (r, T) => open(r, 'Status', ['Agreed', 'Not needed', 'Refused']) && num(r.get('Response due')) && num(r.get('Response due')) < T
});
export const datareq = registerScreen({
  t: 'tblDataReq', title: 'Data requests', one: 'a data request', id: 'DR ID', name: 'Data set requested', status: 'Status', use: 'Use_DR',
  lede: 'Data asked of the other party, with due dates and days late.',
  placeholder: 'Search by data set, purpose or service', search: ['DR ID', 'Data set requested', 'Purpose', 'TSA ID'],
  cols: [['DR ID'], ['Data set requested', 'Data set'], ['Requested from'], ['Due date', 'Due', 'date'], ['Status']],
  late: (r, T) => open(r, 'Status', ['Delivered', 'Rejected', 'Cancelled', 'Canceled']) && num(r.get('Due date')) && num(r.get('Due date')) < T
});
export const workorders = registerScreen({
  t: 'tblWO', title: 'Work orders', one: 'a work order', id: 'WO ID', name: 'Title', status: 'Status', use: 'Use_WO',
  lede: 'Extra work outside the TSA fees: quotes, approvals, invoices to date.',
  placeholder: 'Search by work order or service', search: ['WO ID', 'Title', 'Scope', 'TSA ID'],
  cols: [['WO ID'], ['Title'], ['Providing party', 'Provider'], ['Approved amount', 'Approved', 'money'], ['Target completion', 'Target', 'date'], ['Status']],
  late: (r, T) => open(r, 'Status', ['Complete', 'Rejected', 'Cancelled', 'Canceled']) && num(r.get('Target completion')) && num(r.get('Target completion')) < T
});
export const passthrough = registerScreen({
  t: 'tblPassThrough', title: 'Pass-through expenses', one: 'a charge', id: 'PT ID', name: 'Charge', status: 'Status', use: 'Use_PT', also: ['tblTSA'],
  lede: 'Costs the provider passes on at cost, outside the TSA fees: vendor licences, data centre power, print and post, audits. Finance, the packs and the executive summary add them to the fees.',
  placeholder: 'Search by charge, category or service', search: ['PT ID', 'Charge', 'Category', 'TSA ID', 'Basis or contract reference'],
  cols: [['PT ID'], ['Charge'], ['TSA ID'], ['Per month (reporting currency)', 'Per month', 'money'], ['This year (reporting currency)', 'This year', 'money'], ['To', 'Runs to', 'date'], ['Status', null, 'chip']],
  banner: (ctx, all) => { const k = all.filter((r) => r.get('Runs after exit') === 'Check'); return k.length ? h('div.banner.warn', h('b', `${k.length} charge${k.length === 1 ? ' runs' : 's run'} past ${k.length === 1 ? 'its' : 'their'} service's forecast exit: `), k.map((r) => r.get('PT ID')).join(', '), '. Move the To date to the exit, or agree with the provider why it continues.') : null; }
});
export const baselines = registerScreen({
  noAdd: true, locked: { Status: 'It becomes Current only with Make current, once its decision is Made' },   // P3-119, XF-098
  t: 'tblBaselines', title: 'Baselines', one: 'a baseline', id: 'Baseline ID', name: 'Name', status: 'Status', also: ['tblDecisions', 'tblBaseHist', 'tblTSA', 'tblPlan'],
  lede: 'The agreed plans the reports measure against. B0 is the contract as signed. A re-baseline needs a decision that is Made; nothing is overwritten.',
  placeholder: 'Search by baseline, decision or reason', search: ['Baseline ID', 'Name', 'Approving decision', 'Reason (shown on reports)'],
  cols: [['Baseline ID'], ['Name'], ['Takes effect from', 'From', 'date'], ['Approving decision', 'Decision'], ['Decision status', 'Decision is'], ['Status', null, 'chip']],
  head: (ctx) => [h('button.btn.btn-primary', { type: 'button', onclick: () => openRebaseline(ctx) }, 'Start a re-baseline')],
  banner: (ctx, all) => {
    const cur = all.find((r) => r.get('Status') === 'Current');
    if (!cur) return h('div.banner.info', 'No baseline yet. Start a re-baseline to record the contract as signed (B0) first.');
    const mv = pendingMoves(ctx.store, cur);
    return h('div.banner.info', h('b', `Reports measure against ${cur.get('Baseline ID')}: ${cur.get('Name')}`), cur.get('Approving decision') ? ` (${cur.get('Approving decision')}${Number(cur.get('Approved on')) ? ', ' + fmtDate(Number(cur.get('Approved on'))) : ''})` : '', '. ',
      `Since then: ${mv.exits.length} exit date${mv.exits.length === 1 ? '' : 's'} and ${mv.tasks.length} plan item${mv.tasks.length === 1 ? '' : 's'} differ from it, shown as variances.`);
  },
  actions: (ctx, rec) => (rec.get('Status') === 'Draft' ? h('button.btn', { type: 'button', title: 'The approving decision must be Made', onclick: () => makeCurrent(ctx, rec) }, 'Make current') : null)
});
