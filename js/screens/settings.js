// Settings stored (security review R9, Dec 2026): everything the panel keeps in the workbook, in one list, so the programme
// office can see it before sharing a copy. Two places: the visible Panel settings table on the Lists sheet, and Office's hidden
// document settings (a copy of the same, plus the logo and the switch that opens the panel with the workbook).
// "Clear before sharing" removes the hidden copies; the visible table and the logo stay unless removed here.
import { h, toast, plural } from '../util.js?v=0.17.20.20261225204230';

// what each key holds (the list in the security guide, Part B, must match)
const WHAT = {
  'office-name': 'Office name on invoices and packs', logo: 'Logo on invoices and packs', classification: 'Classification line on packs and the executive summary',
  'ri-waive': 'Interviews marked "not needed"', 'ri-others': 'Others present at interviews', 'inv-taxable': 'Which invoice lines are taxed (older Hubs)',
  'pack-sections': 'Sections chosen for each forum\'s pack', 'pack-comm': 'Pack commentary, per forum and month', 'exec-comm': 'Comments on the executive summary',
  'fin-comm': 'Comments on Finance', 'reports-in': 'Which workstreams had reported, month by month', 'report-layout-exec': 'Layouts of the executive summary', 'report-layout-fin': 'Layouts of Finance', 'meeting-moves': 'Meetings moved on the calendar', 'exec-hide': 'Parts left off the executive summary', connected: 'Connected level: tenant, app and site identifiers (not secret)',
  'connected-last': 'When the Hub was last published, and by whom', 'connected-due': 'A publish waiting for sign-in', 'connected-busy': 'A panel is publishing now', 'connected-publish': 'What is published to leads',
  'tsa-import-map': 'Column matches for importing the TSA schedule', 'model-check-last': 'When the model was last checked', 'tidy-tabs': 'Tab tidying (older Hubs)',
  'Office.AutoShowTaskpaneWithDocument': 'Opens the panel with the workbook'
};
const size = (v) => { const n = v == null ? 0 : (typeof v === 'string' ? v : JSON.stringify(v)).length; return n > 1024 ? `${Math.round(n / 1024)} KB` : `${n} characters`; };

export default {
  tables: ['tblSettings'],
  render(ctx) {
    const { store } = ctx, src = store.src;
    const t = store.t.tblSettings;
    const inTable = t ? t.rows.filter((r) => String(r.v[t.idx.Setting] ?? '') && String(r.v[t.idx.Value] ?? '') !== '').map((r) => [String(r.v[t.idx.Setting]), r.v[t.idx.Value]]) : [];
    const docGet = src.getDocSetting || src.getSetting.bind(src);
    const keys = [...new Set([...Object.keys(WHAT), ...inTable.map(([k]) => k)])];
    const hidden = keys.map((k) => [k, docGet(k)]).filter(([, v]) => v != null && v !== '');
    const row = ([k, v]) => h('tr', h('td', h('b', WHAT[k] || k), h('div.small.muted', k)), h('td.small', size(v)));
    const table = (rows) => rows.length ? h('table.data', h('thead', h('tr', h('th', 'What'), h('th', 'Size'))), h('tbody', rows.map(row))) : h('p.small.muted', 'Nothing stored here.');
    const clearable = hidden.filter(([k]) => k !== 'logo' && k !== 'Office.AutoShowTaskpaneWithDocument');
    return h('div.page',
      h('div.page-head', h('div', h('h1', 'Settings stored in this Hub'), h('p.lede', 'Everything the panel keeps in the workbook. It travels with every copy of the file, so check it before you share a copy outside the programme.'))),
      h('div.row-wrap', { style: { alignItems: 'flex-start' } },
        h('section.card', { style: { flex: '1 1 380px', minWidth: 0 } }, h('h2.cap', 'Panel settings table (Lists sheet, visible)'),
          h('p.small.muted', 'Anyone who opens the workbook can read these on the Lists sheet. To take them out of a copy, clear the Setting and Value columns of the Panel settings table there.'), table(inTable),
          t ? h('button.btn', { type: 'button', style: { marginTop: '10px' }, onclick: () => store.show('tblSettings').catch((e) => toast(e.message, true)) }, 'Show it on the sheet') : null),
        h('section.card', { style: { flex: '1 1 380px', minWidth: 0 } }, h('h2.cap', 'Hidden add-in settings'),
          h('p.small.muted', 'Kept by Office inside the file, out of sight: a copy of the table, the logo, and the switch that opens the panel.'), table(hidden),
          h('div', { style: { display: 'flex', gap: '8px', flexWrap: 'wrap', marginTop: '10px' } },
            h('button.btn', { type: 'button', disabled: !clearable.length || null, onclick: async () => {
              for (const [k] of clearable) await src.removeSetting(k);
              toast(`Cleared ${plural(clearable.length, 'hidden setting')}. The Panel settings table still holds them; the panel reads them from there.`); ctx.rerender();
            } }, 'Clear before sharing'),
            hidden.some(([k]) => k === 'Office.AutoShowTaskpaneWithDocument') ? h('button.btn', { type: 'button', title: 'The panel no longer opens by itself with this copy. Opening the panel here again switches it back on.', onclick: async () => { await src.removeSetting('Office.AutoShowTaskpaneWithDocument'); toast('This copy no longer opens the panel by itself. Save it and close it now: opening the panel in it again switches that back on.'); ctx.rerender(); } }, 'Stop opening the panel') : null,
            hidden.some(([k]) => k === 'logo') ? h('button.btn', { type: 'button', onclick: async () => { await src.removeSetting('logo'); toast('Logo removed'); ctx.rerender(); } }, 'Remove the logo') : null),
          h('p.small.muted', { style: { marginTop: '8px' } }, 'Work on a copy, never on the Hub itself. Clear before sharing removes the hidden copies. The logo and the switch that opens the panel stay unless you remove them with the buttons above; the switch is harmless to anyone without the add-in.'))));
  }
};
