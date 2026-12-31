// TSA register: every service, with a details panel that edits the register row.
import { openTsaImport } from '../tsaimport.js?v=0.17.27.20261231203608';
import { h, fmtDate, fmtMoney, fromSerial, toSerial, toast, sure, ed, asOf, theTeam, fmtMonth, discardTyped } from '../util.js?v=0.17.27.20261231203608';
import { countTests, COUNT_RULES } from '../counts.js?v=0.17.27.20261231203608';
import { feeNow, feeChanges, hasFeeMonths, TRACKER, FIRST_ROW } from '../fees.js?v=0.17.27.20261231203608';
import { openFeeChange, askWhichFee, unrecordedBanner, keepBilled } from '../feechange.js?v=0.17.27.20261231203608';
import { openDateChange, openDecision, pendingFor, impactOf, logForecast, openExtension, EXTEND_HELP } from '../datechange.js?v=0.17.27.20261231203608';
import { buildForm } from '../form.js?v=0.17.27.20261231203608';

const T = 'tblTSA';
const EXITED = new Set(['Exited', 'Terminated']);
const ui = { filter: 'all', ws: '', q: '', sel: null, tab: 'Overview', adding: false, pending: {}, pendingRow: null };

document.addEventListener('ts-discard', () => { ui.pending = {}; ui.was = {}; });
const TABS = {
  Overview: ['TSA ID', { h: 'Service name', full: true }, 'Service description', 'Provider service owner', 'Recipient service owner', 'Status',
    'Service delivery RAG', 'Exit readiness RAG', { h: 'Path to green', full: true }, 'Workstream', 'Direction', 'Critical', 'Why the ID is red or amber'],
  Contract: ['Schedule ref', 'Service start', 'Initial term (months)', 'Initial end date', { h: 'Planned exit date', readonly: true }, { h: 'Forecast exit date', readonly: true, note: 'Change it on the Exit tab' },
    { sec: 'Contract terms' }, 'On-time exit notice (days)', 'Exit notice deadline', 'Qualifies for extension', 'Extension notice (days)', 'Extension notice deadline',
    'Maximum extension (months)', 'Early exit notice (days)', 'Partial exit allowed', 'Provider entity', 'Recipient entity'],
  Exit: [{ sec: 'Exit dates' }, { h: 'Planned exit date', readonly: true, note: 'Part of the agreed plan: it moves only when a date change is approved' }, 'Forecast exit date', 'Actual exit date', { sec: 'Exit plan' }, 'Exit route', 'Exit plan status', 'Exit plan approved on (date)', 'Exit type', 'Next readiness interview', 'Plan items open after exit',
    'Entanglement', 'Exit complexity', 'Move group', 'Staff transfer', 'Exit hypothesis', 'Alternative exit options', 'Dependent services', 'Exit date check'],
  Costs: ['Fee currency', 'Monthly fee (key input)', 'Monthly fee (reporting currency)', 'Charging basis', 'Inside fee cap', 'First billed month',
    'Billing stops', 'Mark-up starts', { h: 'Fee basis note', full: true }],
  Notes: [{ h: 'Service levels', full: true, area: true, rows: 3 }, 'Comments', 'Shared comments', { sec: 'Linked records' }, 'Open issues', 'Open actions', 'Open change requests', 'Latest SLA month', 'Latest SLA result', 'Months below standard']
};

export default {
  tables: [T, 'tblChange', 'tblPlan', 'tblPassThrough', 'tblInvoices'],
  render(ctx) {
    const { store, arg } = ctx;
    const lead = !!ctx.connected;   // the leads' page: read-only (Tim, 14 Dec 2026)
    if (lead && !ui.wsSet) { ui.wsSet = true; ui.ws = ctx.myWs || ''; }   // own workstream first
    const RD = Number(store.names.RD) || 0, NOW = asOf(store.names), CT = countTests(NOW);
    const sym = store.names.CcySym || '';
    if (arg && !arg.used) {
      arg.used = true;
      if (arg.filter) ui.filter = arg.filter;
      if (arg.id) { ui.sel = arg.id; ui.filter = 'all'; ui.q = ''; ui.ws = ''; }
      if (arg.ws) ui.ws = arg.ws;
      if (arg.id && arg.dateChange) {   // from the Calendar: a planned exit date dragged to a new day
        const rec0 = store.records(T, true).find((r) => r.get('TSA ID') === arg.id);
        if (rec0) setTimeout(() => openDateChange(ctx, rec0, arg.dateChange), 0);
      }
    }
    const every = store.records(T, true), notUsed = (r) => r.get('Status') === 'Not used', all = every.filter((r) => !notUsed(r));
    const live = (r) => !EXITED.has(r.get('Status')) && !notUsed(r);
    const ra = (r) => live(r) && ['Red', 'Amber'].some((c) => r.get('Service delivery RAG') === c || r.get('Exit readiness RAG') === c);
    const nextDate = all.filter(live).map((r) => Number(r.get('Forecast exit date')) || 0).filter((d) => d >= NOW).sort((a, b) => a - b)[0];
    const tests = {
      all: ['All', () => true],
      next: ['Next exit', (r) => live(r) && Number(r.get('Forecast exit date')) === nextDate],
      open: ['Open', CT.open, COUNT_RULES.open],
      soon: ['Closing in 90 days', CT.soon, COUNT_RULES.soon],
      overdue: ['Exit overdue', CT.overdue, COUNT_RULES.overdue],
      ra: ['Red or amber', ra],
      exited: ['Closed', CT.closed, COUNT_RULES.closed],
      rev: ['Reverse TSA', (r) => r.get('Direction') === 'Reverse']
    };
    const on = /^on:(\d+)$/.exec(ui.filter); if (on) tests[ui.filter] = [`Exits on ${fmtDate(Number(on[1]))}`, (r) => live(r) && Number(r.get('Forecast exit date')) === Number(on[1])];   // from a workstream's Next exit (P2-004)
    if (!tests[ui.filter] && !(ui.filter === 'unused' && every.some(notUsed))) ui.filter = 'all';
    const q = ui.q.toLowerCase();
    const match = (r) => !q || ['TSA ID', 'Service name', 'Provider service owner', 'Recipient service owner', 'Workstream'].some((c) => String(r.get(c)).toLowerCase().includes(q));
    const wsOf = (r) => String(r.get('Workstream') || '');
    const codes = (store.names.WS_Code || []).map(String), wsNames = store.names.WS_Name || [];
    const wsList = [...new Set(all.map(wsOf).filter(Boolean))].sort((a, b) => codes.indexOf(a) - codes.indexOf(b));
    if (ui.ws && !wsList.includes(ui.ws)) ui.ws = '';
    const inWs = (r) => !ui.ws || wsOf(r) === ui.ws;
    if (every.some(notUsed)) tests.unused = ['Not used', notUsed, 'Services set to Not used: left out of every count and total. Pick another status to bring one back.'];
    const rows = (ui.filter === 'unused' ? every : all).filter((tests[ui.filter] || tests.all)[1]).filter(inWs).filter(match);
    let sel = every.find((r) => r.get('TSA ID') === ui.sel) || null;
    if (sel && !rows.includes(sel)) sel = null;   // hidden by the filter: show the first one listed (XF-059, P2-004)
    if (!sel && !ui.adding && rows.length) { sel = rows[0]; ui.sel = sel.get('TSA ID'); }

    const page = h('div.page');
    const rerender = () => ctx.rerender();

    page.append(
      h('div.page-head',
        h('div', h('h1', 'TSA register'), h('p.lede', `${all.length} services under the TSA and reverse TSA. Select a service to see ${lead ? '' : 'and edit '}its details.`)),
        lead ? null : h('button.btn', { type: 'button', onclick: () => store.show(T, sel ? sel.i : null).catch((e) => toast(e.message, true)) }, 'Show in the worksheet'),
        lead ? null : h('button.btn', { type: 'button', title: EXTEND_HELP, onclick: () => openExtension(ctx) }, 'Apply an extension'),
        h('button.btn', { type: 'button', 'data-leaves': '', title: 'Ask for a change to this service: dates, fees, scope or service levels', onclick: () => ctx.go('request', { tsa: sel ? sel.get('TSA ID') : '' }) }, 'Request a change'),
        lead ? null : h('button.btn', { type: 'button', onclick: () => openTsaImport(ctx), title: "Bring in the seller's TSA schedule, or a new version of it, from Excel or a .csv file" }, 'Import the schedule'),
        lead ? null : h('button.btn.btn-primary', { type: 'button', onclick: () => { ui.adding = true; ui.sel = null; rerender(); } }, '+ Add a service')),
      unrecordedBanner(ctx),
      h('div.filters',
        h('label.sr', { for: 'reg-q' }, 'Search services'),
        (() => {
          const s = h('input.search', { id: 'reg-q', type: 'search', placeholder: 'Search by ID, name, owner or workstream', value: ui.q });
          s.addEventListener('input', () => { ui.q = s.value; const pos = s.selectionStart; rerender(); setTimeout(() => { const n = document.getElementById('reg-q'); if (n) { n.focus(); n.setSelectionRange(pos, pos); } }); });
          return s;
        })(),
        (() => {
          const s = h('select.search', { 'aria-label': 'Workstream', style: { flex: '0 1 240px' } }, h('option', { value: '' }, 'All workstreams'),
            wsList.map((c) => h('option', { value: c }, `${c} · ${wsNames[codes.indexOf(c)] || c}`)));
          s.value = ui.ws;
          s.addEventListener('change', () => { ui.ws = s.value; rerender(); });
          return s;
        })(),
        Object.entries(tests).filter(([k, [, fn]]) => k !== 'overdue' || all.some(fn)).map(([k, [label, fn, rule]]) => h('button.fchip', { type: 'button', title: rule || null, 'aria-pressed': String(ui.filter === k), onclick: () => { ui.filter = k; rerender(); } },
          label, h('span.n', String((k === 'unused' ? every : all).filter(fn).filter(inWs).length))))));

    const table = h('div.tbl-wrap',
      h('table.grid',
        // Fits a half-screen panel (evaluation G): the workstream sits under the ID, and the two RAGs share a column.
        h('thead', h('tr', ['TSA ID', 'Service', 'Forecast exit', 'Monthly fee now', 'Delivery / readiness', 'Status'].map((c, i) => h('th', { style: i === 3 ? { textAlign: 'right' } : null }, c)))),
        h('tbody', rows.map((r) => {
          const id = r.get('TSA ID');
          const tr = h('tr.pick', { class: sel && sel.i === r.i ? 'sel' : null, tabindex: '0', onclick: () => { ui.sel = id; ui.adding = false; rerender(); } },
            h('td.id', id, h('div.small.muted', { style: { fontWeight: 400 } }, r.get('Workstream'))),
            h('td', h('span', { style: { fontWeight: 600 } }, r.get('Service name')), r.get('Direction') === 'Reverse' ? h('span.small.muted', ' · reverse') : null),
            h('td.nowrap', fmtDate(r.get('Forecast exit date'))),
            h('td.num', (feeNow(store, r) || feeChanges(r).length ? fmtMoney(feeNow(store, r), sym) : '') || '–'),
            h('td', h('div', { style: { display: 'flex', flexDirection: 'column', gap: '3px', alignItems: 'flex-start' } }, ragChip(r.get('Service delivery RAG'), 'Delivery'), ragChip(r.get('Exit readiness RAG'), 'Readiness'))),
            h('td', { style: { color: 'var(--heading)' } }, r.get('Status')));
          tr.addEventListener('keydown', (e) => { if (e.key === 'Enter') tr.click(); });
          return tr;
        }))),
      rows.length ? null : h('p.muted', { style: { padding: '16px' } }, 'No services match.'));

    page.append(h('div.row-wrap', table, ui.adding ? addPanel(ctx) : detailPanel(ctx, sel)));
    return page;
  }
};

function dupName(store, name, row) {
  const k = String(name || '').trim().toLowerCase();
  return !!k && store.records(T, true).some((r) => r.i !== row && String(r.get('Service name')).trim().toLowerCase() === k);
}

function ragChip(v, what) { return v ? h('span.chip', { class: v, title: what ? `${what}: ${v}` : null }, v) : h('span.muted', '–'); }

function detailPanel(ctx, rec) {
  const { store } = ctx;
  if (!rec) return h('aside.panel', h('div.panel-empty', 'Select a service.'));
  if (ctx.connected) return leadDetail(ctx, rec);
  if (ui.pendingRow !== rec.i) { ui.pending = {}; ui.was = {}; ui.pendingRow = rec.i; }
  const form = buildForm(store, T, rec, TABS[ui.tab], { pending: ui.pending });
  const nPending = Object.keys(ui.pending).length;
  const save = async () => {
    const ch = { ...ui.pending, ...form.collect() }, was = { ...ui.was, ...form.was() };
    if (!Object.keys(ch).length) { toast('Nothing changed'); return; }
    if ('Service name' in ch && !String(ch['Service name']).trim()) { toast('A service needs a name. Type one, or choose another tab to leave it as it was.', true); return; }
    if ('TSA ID' in ch) {   // an empty or repeated ID would take the service off the register, or mix two services up (P3-014)
      const id = String(ch['TSA ID']).trim();
      if (!id) { toast('A service needs a TSA ID: without one it drops off the register. To end a service, set its status to Exited or Terminated.', true); return; }
      if (store.records(T, true).some((r) => r.i !== rec.i && String(r.get('TSA ID')).trim().toLowerCase() === id.toLowerCase())) { toast(`${id} is already used by another service.`, true); return; }
      ch['TSA ID'] = id;
    }
    if (Number(ch['Actual exit date'])) {   // P3-020, N-R4-09
      const ax = Number(ch['Actual exit date']), close = Number(store.names.CloseDate) || 0, today = asOf(store.names);
      if ((close && ax < close) && !sure(`The actual exit date (${fmtDate(ax)}) is before closing (${fmtDate(close)}). A service can only exit after it starts.`)) return;
      if ((ax > today) && !sure(`The actual exit date (${fmtDate(ax)}) is in the future. Type it once the service has exited; until then use Forecast exit date.`)) return;
    }
    if ((ch['Service name'] && dupName(store, ch['Service name'], rec.i)) && !sure(`Another service is already called "${ch['Service name']}". Give this one a different name.`)) return;
    const oldF = Number(rec.get('Forecast exit date')) || 0;
    const closed = fromSerial(Number(store.names.CloseDate) || 0), f0 = Number(ch['Forecast exit date']) || 0;
    const f1 = Number(rec.get('Service start')) || Number(store.names.CloseDate) || 0;
    if ((f0 && f1 && f0 <= f1) && !sure(`${fmtDate(f0)} is not after the service starts (${fmtDate(f1)}). Give a later exit date.`)) return;
    if ((f0 && f0 !== oldF && Number(rec.get('Actual exit date'))) && !sure(`This service exited on ${fmtDate(rec.get('Actual exit date'))}, so its forecast exit date changes nothing. If that is wrong, correct the actual exit date.`)) return;
    if (f0 && closed) {   // the fee tables hold 60 months from closing: a later date would leave money out without saying so
      const end = toSerial(new Date(Date.UTC(closed.getUTCFullYear() + 5, closed.getUTCMonth(), 1)));
      if ((f0 > end) && !sure(`The Hub's figures run for five years from closing, to ${fmtDate(end)}. Give an exit date no later than that.`)) return;
    }
    // the fee box is the fee at the start: a new fee agreed later belongs to its month, or every month already invoiced changes too (Tim, 26 Dec 2026)
    const K = 'Monthly fee (key input)', f2 = Number(ch[K]), f9 = Number(rec.get(K)) || 0, begun = (Number(rec.get('Service start')) || Number(store.names.CloseDate) || 0) <= asOf(store.names);
    if (K in ch && hasFeeMonths(store) && f9 && f2 !== f9 && begun) {
      const a = await askWhichFee(store, rec, f2); if (!a) return;
      if (a === 'fix') await keepBilled(store, rec, 0).catch(() => {});
      if (a === 'change') {
        delete ch[K]; delete ui.pending[K];
        if (Object.keys(ch).length) await store.save(T, rec.i, ch, { was });
        ui.pending = {}; ui.was = {}; discardTyped(); await ctx.rerender();
        openFeeChange(ctx, store.records(T, true).find((r) => r.i === rec.i) || rec, { fee: f2 }); return;
      }
    }
    try {
      const n = await store.save(T, rec.i, ch, { was });
      ui.pending = {}; ui.was = {};
      const newF = 'Forecast exit date' in ch ? Number(store.records(T, true).find((r) => r.i === rec.i)?.get('Forecast exit date')) || 0 : oldF;   // cleared: the suggested date is back
      if (newF && newF !== oldF) {
        await logForecast(store, rec, oldF, newF);
        ui.logged = true;
      }
      if (ch['TSA ID']) ui.sel = ch['TSA ID'];
      toast((n ? `Saved ${n} change${n === 1 ? '' : 's'} to the workbook` : 'Nothing changed') + (ui.logged ? '. The forecast move is logged in Change Requests.' : '')); ui.logged = false;
      ctx.rerender();
    } catch (e) { toast('Could not save: ' + (e.message || e), true); }
  };
  // Exit tab: the date change route, decisions waiting, and the impact of a forecast move as you type.
  let exitBox = null;
  if (ui.tab === 'Exit') {
    const planned = Number(rec.get('Planned exit date')) || 0;
    const waiting = pendingFor(store, rec.get('TSA ID'));
    const fImpact = h('div.small', { style: { color: 'var(--a-fg)' } });
    const showF = () => {
      const f = Number(form.collect()['Forecast exit date'] ?? ui.pending['Forecast exit date'] ?? rec.get('Forecast exit date')) || 0;
      const i = f && planned && f > planned ? impactOf(store, rec, planned, f) : null;
      fImpact.replaceChildren(...(i ? [h('b', 'Forecast after the planned exit. '), i.lines.join(' '), h('br'), 'Saving logs this in Change Requests. To move the planned date itself, process a date change.'] : []));
    };
    form.el.addEventListener('input', showF); form.el.addEventListener('change', showF);
    showF();
    exitBox = h('div.card', { style: { padding: '12px 14px', display: 'flex', flexDirection: 'column', gap: '8px', background: 'var(--page)' } },
      fImpact,
      h('div', { style: { display: 'flex', gap: '8px', alignItems: 'center', flexWrap: 'wrap' } },
        h('button.btn', { type: 'button', onclick: () => openDateChange(ctx, rec), title: 'Raise a change request to move the planned exit date. It moves only when the forum approves.' }, 'Process a date change'),
        h('span.small.muted', waiting.length ? `${waiting.length} waiting for a decision` : 'No date changes waiting')),
      waiting.map((cr) => h('div', { style: { display: 'flex', gap: '8px', alignItems: 'center', flexWrap: 'wrap', borderTop: '1px solid var(--line-soft)', paddingTop: '6px' } },
        h('span.chip.Amber', cr.get('Status') || 'Pending'),
        h('span.small', { style: { flex: '1 1 200px' } }, `${cr.get('CR ID')} → ${fmtDate(cr.get('Proposed exit date'))} · ${cr.get('Approval forum') || 'forum to pick'}`),
        h('button.btn.btn-sm', { type: 'button', onclick: () => openDecision(ctx, cr) }, 'Record decision'))));
  }
  if (ui.tab === 'Costs' && hasFeeMonths(store)) {   // the fee month by month (Tim, 26 Dec 2026)
    const sym = store.names.CcySym || '', list = feeChanges(rec);
    exitBox = h('div.card', { style: { padding: '12px 14px', display: 'flex', flexDirection: 'column', gap: '6px', background: 'var(--page)' } },
      h('div', h('b', `Monthly fee now: ${(feeNow(store, rec) || list.length ? fmtMoney(feeNow(store, rec), sym) : '') || '–'}`), list.length ? null : h('span.small.muted', ' (no change since the start)')),
      list.map((c) => h('div.small', `${fmtMoney(c.fee, sym)} a month from ${fmtMonth(c.m)}`)),
      h('div', { style: { display: 'flex', gap: '8px', alignItems: 'center', flexWrap: 'wrap' } }, h('button.btn', { type: 'button', onclick: () => openFeeChange(ctx, rec), title: 'A new fee has been agreed: it applies from the month you pick to the end of the term, and is recorded on Change Requests' }, 'Change the fee'),
        h('button.btn', { type: 'button', onclick: () => store.showRange(TRACKER, `G${FIRST_ROW + 2 * rec.i}:CE${FIRST_ROW + 2 * rec.i}`).catch((e) => toast(e.message, true)), title: 'Go to this service\'s Forecast row on the TSA Cost Tracker' }, 'Show its forecast row'),
        h('span.small.muted', { style: { flex: '1 1 220px' } }, 'Or type the new fee on the TSA Cost Tracker, on this service\'s Forecast row, in the month it starts.')));
  }
  return h('aside.panel', { 'aria-label': 'Service details' },
    h('div.panel-head',
      h('span.panel-id', `${rec.get('TSA ID')} · ${rec.get('Direction') === 'Reverse' ? 'Reverse TSA' : 'TSA'} · ${rec.get('Status')}`),
      h('h2.panel-title', rec.get('Service name')),
      h('div.tabs', { role: 'tablist' }, Object.keys(TABS).map((t) => h('button.tab', { type: 'button', role: 'tab', 'aria-selected': String(ui.tab === t),
        onclick: () => { Object.assign(ui.pending, form.collect()); ui.was = { ...ui.was, ...form.was() }; ui.tab = t; ctx.rerender(); } }, t)))),
    h('div.panel-body', form.el, exitBox),
    h('div.panel-foot',
      h('button.btn.btn-primary', { type: 'button', onclick: save }, 'Save'),
      h('button.btn', { type: 'button', onclick: () => store.show(T, rec.i).catch((e) => toast(e.message, true)) }, 'Show row'),
      nPending ? h('span.small', { 'data-unsaved': '1', style: { color: 'var(--link)', fontWeight: 600 } }, `${nPending} unsaved change${nPending === 1 ? '' : 's'} on other tabs`) : null,
      h('span.small.muted', { style: { flex: '1 1 100%' } }, ed('Grey italic values are suggested by the Hub: type over them to set your own. Bold values are calculated.'))));
}

// The leads' page: every tab read-only, no Save; Request a change is the way to ask for a different date, fee or scope.
function leadDetail(ctx, rec) {
  const { store } = ctx;
  const ro = (f) => ({ ...(typeof f === 'string' ? { h: f } : f), readonly: true });
  const form = buildForm(store, T, rec, TABS[ui.tab].map((f) => (f.sec ? f : ro(f))));
  return h('aside.panel', { 'aria-label': 'Service details' },
    h('div.panel-head',
      h('span.panel-id', `${rec.get('TSA ID')} · ${rec.get('Direction') === 'Reverse' ? 'Reverse TSA' : 'TSA'} · ${rec.get('Status')}`),
      h('h2.panel-title', rec.get('Service name')),
      h('div.tabs', { role: 'tablist' }, Object.keys(TABS).map((t) => h('button.tab', { type: 'button', role: 'tab', 'aria-selected': String(ui.tab === t), onclick: () => { ui.tab = t; ctx.rerender(); } }, t)))),
    h('div.panel-body', form.el),
    h('div.panel-foot',
      h('button.btn', { type: 'button', onclick: () => ctx.go('request', { tsa: rec.get('TSA ID') }) }, 'Request a change to this service'),
      h('span.small.muted', { style: { flex: '1 1 100%' } }, `Read-only here. ${theTeam().replace(/^t/, 'T')} keeps the register up to date in the Hub.`)));
}

function addPanel(ctx) {
  const { store } = ctx;
  const form = buildForm(store, T, null, ['TSA ID', 'Service name', 'Service description', 'Service start', 'Monthly fee (key input)', 'Fee currency',
    'Provider service owner', 'Recipient service owner']);
  const add = async () => {
    const v = form.collect();
    if (!v['TSA ID'] || !v['Service name']) { toast('Type at least the TSA ID and the service name', true); return; }
    if ((dupName(store, v['Service name'], null)) && !sure(`A service called "${v['Service name']}" is already in the register. Give this one a different name.`)) return;
    if (store.records(T, true).some((r) => String(r.get('TSA ID')).trim().toLowerCase() === String(v['TSA ID']).trim().toLowerCase())) { toast(`${v['TSA ID']} is already in the register.`, true); return; }
    try {
      await store.add(T, v);
      ui.adding = false; ui.sel = v['TSA ID']; ui.filter = 'all';
      toast('Service added to the register');
      ctx.rerender();
    } catch (e) { toast('Could not add: ' + (e.message || e), true); }
  };
  return h('aside.panel', { 'aria-label': 'Add a service' },
    h('div.panel-head', h('span.panel-id', 'New service'), h('h2.panel-title', 'Add a service')),
    h('div.panel-body',
      h('p.small.muted', { style: { margin: 0 } }, 'Most services come from the Library: mark them there and they appear here with their details suggested. Use this for a service that is not in the Library.'),
      form.el),
    h('div.panel-foot',
      h('button.btn.btn-primary', { type: 'button', onclick: add }, 'Add service'),
      h('button.btn', { type: 'button', onclick: () => { ui.adding = false; ctx.rerender(); } }, 'Cancel')));
}
