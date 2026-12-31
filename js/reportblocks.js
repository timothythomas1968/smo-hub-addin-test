// Customise this report (Tim, 18 Dec 2026; mock-up https://claude.ai/artifact/CMgfDewFSMi7VvdMfknfnC). The executive summary and
// Finance are built from blocks. The screen supplies its standard blocks (std: key, title, what, flex, rows?, tiles?, build); the
// programme office switches them on or off, moves them, renames them, sets how many rows a list shows, and adds its own:
// a text box, a table from any register (filter and columns, the client's own columns included) or a picture or chart.
// A layout is kept in the Hub's panel settings ('report-layout-<report>'), so it is used every reporting period until changed,
// travels with the Hub and is published with it (Teams and the leads' page show the same report). Layouts can be named and saved,
// picked again, and copied from an earlier Hub. Pictures are kept in parts in the Panel settings table ('report-pic-<report>-<id>').
// Preview PDF shows the report as it will print, on Letter or A4, with the page breaks marked.
import { h, ed, team, fmtDate, fmtMonth, fmtMoney, fmtNum, toast, printNode, asOf, readImage, safeLogo, plural, isUS, askYes, keepPlace } from './util.js?v=0.17.26.20261231010405';
import { commentBox } from './comments.js?v=0.17.26.20261231010405';
import { open as openXlsx } from './xlsxread.js?v=0.17.26.20261231010405';

const UI = {};   // per report: {edit, openKey, saving, adding, draft, preview, paper, copying}
const ui = (rep) => (UI[rep] = UI[rep] || { edit: false, openKey: null, paper: isUS() ? 'Letter' : 'A4' });
export const PIC_KB = 300, CHUNK = 30000;

// ---------- the layout ----------
const LKEY = (rep) => 'report-layout-' + rep;
const clone = (x) => JSON.parse(JSON.stringify(x));

/** The standard layout: every standard block on, in the screen's order. */
function standard(std, hidden) {
  return std.map((s) => ({ key: s.key, on: !(hidden && hidden.has(s.key)), ...(s.tiles ? { hide: s.tiles.filter((t) => hidden && hidden.has(t)) } : {}) }));
}

/** The layout in use: {name, blocks, saved}. Standard blocks added in a later version are appended (switched on). */
export function getLayout(store, rep, std, legacyHidden) {
  const L = store.src.getSetting(LKEY(rep));
  const lay = L && Array.isArray(L.blocks) ? clone(L) : { name: 'Standard', blocks: standard(std, legacyHidden), saved: {} };
  lay.saved = lay.saved || {};
  const keys = new Set(lay.blocks.map((b) => b.key));
  std.forEach((s) => { if (!keys.has(s.key)) lay.blocks.push({ key: s.key, on: true }); });
  lay.blocks = lay.blocks.filter((b) => b.kind || std.some((s) => s.key === b.key));
  return lay;
}
const LIVE = {};   // the layout as last changed here, until the workbook has it: two quick changes build on each other
/** Runs once the mouse button is up and its click has been handled: redrawing between press and release loses the click (P2-143, XF-070). */
let down = false; const waiting = [];
document.addEventListener('pointerdown', () => { down = true; }, true);
const freed = () => { down = false; setTimeout(() => { waiting.splice(0).forEach((f) => f()); }, 0); };
document.addEventListener('pointerup', () => setTimeout(freed, 0), true); document.addEventListener('pointercancel', freed, true);
const clickDone = () => new Promise((ok) => { if (down) waiting.push(ok); else ok(); });
async function putLayout(ctx, rep, lay) {
  LIVE[rep] = lay;
  await Promise.all([ctx.store.src.setSetting(LKEY(rep), lay), clickDone(), new Promise((ok) => setTimeout(ok, 0))]);   // after the cursor has moved on (XF-070)
  if (LIVE[rep] === lay) { delete LIVE[rep]; await keepPlace(() => ctx.rerender()); }
}

// ---------- pictures, in parts of 30,000 characters (a cell holds 32,767) ----------
const PKEY = (rep, id) => `report-pic-${rep}-${id}`;
export async function savePic(store, rep, id, url) {
  const t = store.t.tblSettings, need = Math.ceil(url.length / CHUNK) + 1;
  // the settings table holds the pictures; ten rows are kept back for the panel's other settings (P2-165)
  if (t && t.rows.filter((r) => !String(r.v[t.idx.Setting] ?? '')).length < need + 10) throw new Error('There is no room left in this Hub for another picture. Remove one from a report first, or use a smaller file.');
  const parts = url.match(new RegExp(`.{1,${CHUNK}}`, 'g')) || [];
  for (let i = 0; i < parts.length; i++) await store.src.setSetting(`${PKEY(rep, id)}-${i}`, parts[i]);
  await store.src.setSetting(PKEY(rep, id), { n: parts.length });
}
export function loadPic(store, rep, id) {
  const m = store.src.getSetting(PKEY(rep, id));
  if (!m || !m.n) return null;
  let s = '';
  for (let i = 0; i < m.n; i++) { const p = store.src.getSetting(`${PKEY(rep, id)}-${i}`); if (typeof p !== 'string') return null; s += p; }
  return safeLogo(s);   // PNG or JPG data URLs only
}
async function dropPic(store, rep, id) {
  const m = store.src.getSetting(PKEY(rep, id));
  if (!m || !m.n) return;
  for (let i = 0; i < m.n; i++) await store.src.setSetting(`${PKEY(rep, id)}-${i}`, null);
  await store.src.setSetting(PKEY(rep, id), null);
}

// ---------- tables from a register ----------
const SKIP = new Set(['tblLinks', 'tblBaseHist', 'tblStatus', 'tblSettings']);
// a status that means finished in one register and not in another (P2-149, N-R1-05)
const DONE_IN = { tblREG: /^Approved( with conditions)?$/i, tblTPC: /^(Agreed|Refused)$/i, tblPassThrough: /^Ended$/i, tblInvoices: /^(Paid)$/i };
const isDone = (table, v) => { v = String(v || '').trim(); return table === 'tblInvoices' ? DONE_IN.tblInvoices.test(v) : CLOSED.test(v) || !!(DONE_IN[table] && DONE_IN[table].test(v)); };
const CLOSED = /^(Closed|Done|Complete|Completed|Remove|Removed|Cancell?ed|Canceled|Implemented|Rejected|Withdrawn|Exited|Terminated|Made|Received|Resolved|Not needed|Delivered|Paid|Not required|Superseded)$/i;
/** The registers a table block can show: the schema's, in this Hub. */
export function registers(store) {
  return Object.entries(store.schema).filter(([k]) => !SKIP.has(k)).map(([k, v]) => ({ key: k, name: ed(String(v.title || v.sheet).replace(/\s*\(.*\)\s*$/, '')) }));
}
function cols(store, table) {
  const t = store.t[table]; if (!t) return {};
  const H = t.headers.filter((x) => x && !/^Column\d+$/.test(x));
  const find = (re) => H.find((x) => re.test(x));
  // the ID, then what the item is called: the live column is often the ID itself (P2-148)
  const idc = find(/(^|\s)ID$/) || H[0], liveH = t.live != null ? t.headers[t.live] : H[1];
  const nameH = liveH !== idc && !/month|type|^Status|^Workstream|ID$/i.test(liveH) ? liveH : find(/^(Service name|Service|Title|Name|Description|Activity|Task|Charge|Contract|Data set requested|Their invoice number|Vendor|Filing or approval)$/) || liveH;
  return { H, id: idc, live: nameH, rags: H.filter((x) => /^(Rating|RAG|Overall ready)$|RAG$/.test(x)), ccy: find(/^(Fee currency|Currency)$/), status: find(/^Status \(adopt or remove\)$/) || find(/^Status$/) || find(/Status/),
    due: find(/^(Next due date|Response due|Due date|Needed by|Due|Planned finish|Forecast exit date|Deadline|Date needed)$/) || find(/Due date|Needed by/), rag: find(/^(Rating|RAG|Overall ready)$/) || find(/RAG$/),
    ws: find(/^Workstream( code)?$/) };
}
/** The choices under "Show" for a register: id → label. */
export function filtersFor(store, table) {
  const c = cols(store, table), T = asOf(store.names), out = [['all', 'All']];
  if (!c.H) return out;
  if (c.status) out.push(['open', 'Open (not closed or done)']);
  if (c.due) out.push(['overdue', 'Overdue'], ['due30', 'Due in the next 30 days']);
  if (c.rag) out.push(['red', 'Red only'], ['redamber', 'Red or amber']);
  const recs = store.records(table);
  if (c.status) [...new Set(recs.map((r) => String(r.get(c.status) || '')).filter(Boolean))].slice(0, 12).forEach((v) => out.push(['st:' + v, `Status: ${v}`]));
  if (c.ws) [...new Set(recs.map((r) => String(r.get(c.ws) || '')).filter(Boolean))].sort().slice(0, 20).forEach((v) => out.push(['ws:' + v, `Workstream: ${v}`]));
  void T;
  return out;
}
function rowsFor(store, b) {
  const c = cols(store, b.table), T = asOf(store.names);
  let rs = store.records(b.table);
  const open = (r) => !c.status || !isDone(b.table, r.get(c.status));
  const due = (r) => Number(r.get(c.due)) || 0;
  const f = b.filter || 'all';
  if (f === 'open') rs = rs.filter(open);
  else if (f === 'overdue') rs = rs.filter((r) => open(r) && due(r) && due(r) < T).sort((a, z) => due(a) - due(z));
  else if (f === 'due30') rs = rs.filter((r) => open(r) && due(r) >= T && due(r) <= T + 30).sort((a, z) => due(a) - due(z));
  else if (f === 'red') rs = rs.filter((r) => c.rags.some((x) => /Red|High|Not ready/i.test(r.get(x)) || (x === 'Overall ready' && r.get(x) === 'N')));
  else if (f === 'redamber') rs = rs.filter((r) => c.rags.some((x) => /Red|Amber|High|Medium|Not ready|Partly/i.test(r.get(x)) || (x === 'Overall ready' && r.get(x) === 'N')));
  else if (f.startsWith('st:')) rs = rs.filter((r) => String(r.get(c.status)) === f.slice(3));
  else if (f.startsWith('ws:')) rs = rs.filter((r) => String(r.get(c.ws)) === f.slice(3));
  return rs;
}
function tone(v) {
  v = String(v || '');
  if (/^(Red|High|Late|Overdue|Not ready|Refused|Rejected)$/i.test(v)) return 'Red';
  if (/^(Amber|Medium|Partly ready|Pending|Awaiting|Slipping|In progress|Due soon|New|Open|Delayed)$/i.test(v)) return 'Amber';
  if (/^(Green|Low|Ready|Agreed|Approved|Done|Complete|Completed|Closed|Implemented|Made|Exited|On plan)$/i.test(v)) return 'Green';
  return 'neutral';
}
function cell(store, table, hd, v, r, c) {
  const def = store.colDef(table, hd) || {}, sym = store.names.CcySym || '';
  if (v === '' || v == null) return '';
  // the register's own format decides; only a client's own column (no format known) is judged by its heading (N-R6-01)
  const own = !def.f;
  if ((def.f === 'month' || own && /month$/i.test(hd)) && typeof v === 'number' && v > 30000 && v < 80000) return fmtMonth(v);
  if (def.f === 'date' || own && /\bdate$|^Due$|^Needed by$|finish$|exit$/i.test(hd) && typeof v === 'number' && v > 30000 && v < 80000) return fmtDate(v);
  // an amount in the item's own currency shows that currency, not the reporting currency's sign
  if (def.f === 'money' && typeof v === 'number') { const own = r && c && c.ccy && !/reporting currency|^Expected in this slot$/i.test(hd) ? String(r.get(c.ccy) || '') : ''; return own && own !== String(store.names.RepCcy || '') ? `${fmtMoney(v, '')} ${own}` : fmtMoney(v, sym); }
  if (def.f === 'pct' && typeof v === 'number') return Math.round(v * 100) + '%';
  if (typeof v === 'number') return fmtNum(Math.round(v * 100) / 100);
  return String(v);
}
function tableBlock(ctx, b) {
  const { store } = ctx;
  if (!store.has(b.table)) {
    if (store.schema[b.table] && !ctx.connected && !UI._loading) { UI._loading = true; store.need([b.table]).then(() => { UI._loading = false; ctx.rerender(); }).catch(() => { UI._loading = false; }); }
    return { body: h('p.small.muted', store.schema[b.table] ? 'Loading…' : 'This register is not in this Hub.'), count: '' };
  }
  const c = cols(store, b.table), all = rowsFor(store, b), n = Number(b.rows) || 5, rows = all.slice(0, n);
  const show = (b.cols && b.cols.length ? b.cols : [c.id, c.live, c.status, c.due].filter(Boolean)).filter((x) => c.H.includes(x));
  const pills = new Set([c.status, c.rag, 'Readiness', 'Exit readiness'].filter(Boolean));
  const body = rows.length ? h('div', { style: { overflowX: 'auto' } }, h('table.data',
    h('thead', h('tr', show.map((x) => h('th', ed(x.replace(/ \(adopt or remove\)$/, '')))))),
    h('tbody', rows.map((r) => h('tr', show.map((x, j) => { const v = cell(store, b.table, x, r.get(x), r, c); return h('td', j === 0 ? h('b', v) : pills.has(x) && v ? h('span.chip', { class: tone(v) }, v) : v); }))))))
    : h('p.small.muted', 'Nothing to show for this choice.');
  const name = (registers(store).find((x) => x.key === b.table) || {}).name || b.table;
  const lab = (filtersFor(store, b.table).find((x) => x[0] === (b.filter || 'all')) || [0, 'All'])[1];
  return { body: h('div', body, h('p.small.muted', { style: { marginTop: '6px' } }, `From ${name} · ${lab}${all.length > rows.length ? ` · ${rows.length} of ${all.length} shown` : ''}`)), count: String(all.length) };
}

// ---------- drawing the report ----------
/** The blocks, in order, as elements in a wrapping row (two half-width blocks sit side by side). */
export function drawBlocks(ctx, rep, std, lay, opts = {}) {
  const { store } = ctx;
  const flow = h('div.rb-flow', { style: { display: 'flex', flexWrap: 'wrap', gap: '16px', alignItems: 'flex-start' } });
  lay.blocks.filter((b) => b.on).forEach((b) => {
    const s = b.kind ? null : std.find((x) => x.key === b.key);
    if (!b.kind && !s) return;
    let body, count = '';
    if (s) { const r = s.build({ rows: Number(b.rows) || s.rows, hide: new Set(b.hide || []) }); if (!r) return; body = r.body || r; count = r.count || ''; }
    else if (b.kind === 'text') body = h('p', { style: { margin: 0, whiteSpace: 'pre-wrap', overflowWrap: 'anywhere', lineHeight: 1.5 } }, b.text || '');
    else if (b.kind === 'pic') { const url = loadPic(store, rep, b.key); body = url ? h('figure', { style: { margin: 0 } }, h('img', { src: url, alt: b.caption || b.title || 'Picture', style: { display: 'block', maxWidth: '100%', maxHeight: '520px', margin: '0 auto' } }), b.caption ? h('figcaption.small.muted', { style: { textAlign: 'center', marginTop: '6px' } }, b.caption) : null) : h('p.small.muted', ctx.connected ? 'No picture.' : 'No picture yet. Open Customise this report, then Options on this block.'); }
    else if (b.kind === 'table') { const r = tableBlock(ctx, b); body = r.body; count = r.count; }
    const title = b.title || (s ? s.title : '') || '';
    const bare = s && s.bare && !b.title;
    const el = bare ? h('div.rb-block', { 'data-key': b.key, style: { flex: '1 1 100%', minWidth: 0 } }, body)
      : h('section.card.rb-block', { 'data-key': b.key, style: { flex: (s && s.flex) || (b.kind === 'pic' || b.kind === 'table' ? '1 1 100%' : '1 1 320px'), minWidth: 0 } },
        title ? h('h2.cap', { style: { overflowWrap: 'anywhere' } }, title + (count && (!s || s.count !== false) ? ` · ${count}` : '') + (s && s.suffix ? ` · ${s.suffix}` : '')) : null, body);
    if (!bare && opts.comments) { const box = commentBox(ctx, opts.comments, b.key, { label: title || (s && s.title) || 'your block', placeholder: `${team()} comment on this section (optional; printed with the report)` }); if (box) el.appendChild(box); }
    flow.appendChild(el);
  });
  return flow;
}

// ---------- the Customise panel ----------
function presetBlocks(std, keys) { return std.map((s) => ({ key: s.key, on: keys.includes(s.key) })); }

export function customisePanel(ctx, rep, std, lay, presets) {
  const { store } = ctx, u = ui(rep);
  const save = (fn) => { const L = clone(LIVE[rep] || lay), was = L.name; fn(L); if (L.name === was) L.changed = true; else L.changed = false; return putLayout(ctx, rep, L); };   // changed: altered since it was picked or saved (XF-072)
  const names = ['Standard', ...Object.keys(presets || {}), ...Object.keys(lay.saved)];
  const pick = h('select', { 'aria-label': 'Layout', style: { flex: '1 1 160px' }, onchange: (e) => {
    const v = e.target.value;
    save((L) => {
      L.name = v;
      if (L.saved[v]) L.blocks = clone(L.saved[v]);
      else if (presets && presets[v]) L.blocks = presetBlocks(std, presets[v]).concat(L.blocks.filter((b) => b.kind));
      else L.blocks = standard(std).concat(L.blocks.filter((b) => b.kind));
    });
  } }, names.map((x) => h('option', { value: x, selected: x === lay.name || null }, x)));

  const renaming = u.saving === 'rename';
  const saving = u.saving ? (() => {
    const inp = h('input', { type: 'text', placeholder: 'For example: Steering committee (short)', 'aria-label': 'Name this layout', maxlength: 60, value: renaming ? lay.name : '', style: { width: '100%' } });
    setTimeout(() => inp.focus(), 0);
    return h('div', { style: { display: 'flex', flexDirection: 'column', gap: '6px', borderTop: '1px solid var(--line)', paddingTop: '8px' } },
      h('label.small', { style: { fontWeight: 600 } }, 'Name this layout', inp),
      h('span.small.muted', 'Saved in this Hub. Anyone using the panel can pick it, and you can copy it into another Hub.'),
      h('div', { style: { display: 'flex', gap: '8px', justifyContent: 'flex-end' } },
        h('button.btn', { type: 'button', onclick: () => { u.saving = false; ctx.rerender(); } }, 'Cancel'),
        h('button.btn.btn-primary', { type: 'button', onclick: async () => {
          const nm = inp.value.trim(), old = lay.name; if (!nm) { toast('Type a name for the layout first.', true); return; }
          if (nm === 'Standard' || (presets && presets[nm])) { toast('That name is one of the layouts that come with TransitionSuite. Choose another.', true); return; }
          if (lay.saved[nm] && !(renaming && nm === old) && !(await askYes('Replace this layout?', `There is already a layout called "${nm}". Saving replaces it.`, 'Replace it'))) return;
          if (renaming) { u.saving = false; if (nm !== old) save((L) => { L.saved[nm] = L.saved[old]; delete L.saved[old]; if (L.name === old) L.name = nm; }).then(() => { const L = clone(getLayout(store, rep, std)); L.changed = !!lay.changed; return putLayout(ctx, rep, L); }).then(() => toast(`The layout is now called "${nm}".`)); else ctx.rerender(); return; }
          u.saving = false; save((L) => { L.saved[nm] = clone(L.blocks); L.name = nm; }).then(() => { const L = clone(getLayout(store, rep, std)); L.changed = false; return putLayout(ctx, rep, L); }).then(() => toast(`Saved "${nm}". It is now in the Layout list.`));
        } }, 'Save layout')));
  })() : null;

  const copying = u.copying ? copyPanel(ctx, rep, lay, u) : null;

  const list = h('ol', { style: { listStyle: 'none', margin: 0, padding: 0, display: 'flex', flexDirection: 'column', gap: '6px' } },
    lay.blocks.map((b, i) => {
      const s = b.kind ? null : std.find((x) => x.key === b.key);
      const title = b.title || (s ? s.title : '') || { text: 'Text box', table: 'Table', pic: 'Picture or chart' }[b.kind];
      const what = s ? s.what : b.kind === 'table' ? `Table from ${(registers(store).find((x) => x.key === b.table) || {}).name || b.table}` : b.kind === 'pic' ? 'Your picture or chart' : 'Your own text';
      const isOpen = u.openKey === b.key;
      const id = 'rb-' + rep + '-' + i;
      const move = (d) => save((L) => { const j = i + d; if (j < 0 || j >= L.blocks.length) return; [L.blocks[i], L.blocks[j]] = [L.blocks[j], L.blocks[i]]; });
      return h('li', { 'data-key': b.key, style: { border: '1px solid var(--line)', borderRadius: '6px', background: isOpen ? 'var(--selected)' : '#fff' } },
        h('div', { style: { display: 'flex', alignItems: 'center', gap: '6px', padding: '5px 6px' } },
          h('input.cb-plain', { type: 'checkbox', id, checked: b.on || null, onchange: (e) => save((L) => { L.blocks[i].on = e.target.checked; }) }),
          h('label', { for: id, style: { flex: 1, minWidth: 0, overflowWrap: 'anywhere', fontWeight: 600, color: b.on ? 'var(--navy)' : 'var(--muted)' } }, title, h('span.small.muted', { style: { display: 'block', fontWeight: 400 } }, what)),
          h('button.btn.btn-sm', { type: 'button', 'aria-label': 'Move up', disabled: i === 0 || null, onclick: () => move(-1) }, '↑'),
          h('button.btn.btn-sm', { type: 'button', 'aria-label': 'Move down', disabled: i === lay.blocks.length - 1 || null, onclick: () => move(1) }, '↓'),
          h('button.btn.btn-sm', { type: 'button', 'aria-expanded': String(isOpen), onclick: () => { u.openKey = isOpen ? null : b.key; keepPlace(() => ctx.rerender()); } }, 'Options')),
        isOpen ? options(ctx, rep, b, i, s, save, lay) : null);
    }));

  const add = (b) => { b.key = 'own-' + Date.now().toString(36); b.on = true; u.openKey = b.key; u.adding = false; return save((L) => { L.blocks.push(b); }); };
  const adding = u.adding ? tableForm(ctx, u, add) : null;

  return h('aside.card.rb-panel.no-print', { 'data-scroll': 'rb',  'aria-label': ed('Customise this report'), style: { flex: '1 1 360px', maxWidth: '440px', minWidth: 0, display: 'flex', flexDirection: 'column', gap: '12px', alignSelf: 'flex-start' } },
    h('div', h('h2.cap', ed('Customise this report')), h('p.small.muted', { style: { margin: '4px 0 0' } }, 'Tick what to show, move it up or down, and open Options to change it. Your layout is kept in the Hub and used every reporting period until you change it.')),
    h('div', { style: { display: 'flex', flexDirection: 'column', gap: '8px', background: 'var(--input)', border: '1px solid var(--line)', borderRadius: '6px', padding: '10px' } },
      h('div', { style: { display: 'flex', gap: '8px', alignItems: 'center', flexWrap: 'wrap' } }, h('b', 'Layout'), pick),
      u.saving || u.copying ? null : h('div', { style: { display: 'flex', gap: '8px', flexWrap: 'wrap' } },
        h('button.btn', { type: 'button', onclick: () => { u.saving = true; ctx.rerender(); } }, 'Save as…'),
        h('button.btn', { type: 'button', onclick: () => { u.copying = { found: null }; ctx.rerender(); } }, 'Copy from another Hub…'),
        lay.saved[lay.name] ? h('button.btn', { type: 'button', onclick: () => { u.saving = 'rename'; ctx.rerender(); } }, 'Rename') : null,
        lay.saved[lay.name] ? h('button.btn', { type: 'button', onclick: async () => { const nm = lay.name; if (!(await askYes('Delete this layout?', `"${nm}" is removed from this Hub. The report goes back to the standard layout, with your own blocks kept.`, 'Delete it'))) return; save((L) => { delete L.saved[nm]; L.name = 'Standard'; L.blocks = standard(std).concat(L.blocks.filter((b) => b.kind)); }).then(() => toast(`Deleted the layout "${nm}". The report is back to the standard layout, with your own blocks kept.`)); } }, 'Delete this layout') : null),
      saving, copying),
    list,
    h('div', { style: { borderTop: '1px solid var(--line)', paddingTop: '10px', display: 'flex', flexDirection: 'column', gap: '8px' } },
      h('div.small', { style: { fontWeight: 700, letterSpacing: '.8px', color: 'var(--ink-heading, #3a4250)' } }, 'ADD YOUR OWN BLOCK'),
      h('div', { style: { display: 'flex', gap: '8px', flexWrap: 'wrap' } },
        h('button.btn', { type: 'button', onclick: () => add({ kind: 'text', title: 'Message', text: '' }) }, '+ Text box'),
        h('button.btn', { type: 'button', onclick: () => { u.adding = true; u.draft = null; ctx.rerender(); } }, '+ Table from a register'),
        h('button.btn', { type: 'button', onclick: () => add({ kind: 'pic', title: 'Picture', caption: '' }) }, '+ Picture or chart')),
      adding),
    h('div', { style: { display: 'flex', gap: '8px', justifyContent: 'flex-end', flexWrap: 'wrap' } },
      h('button.btn', { type: 'button', onclick: () => save((L) => { L.name = 'Standard'; L.blocks = standard(std); }).then(() => { const L = clone(getLayout(store, rep, std)); L.changed = false; return putLayout(ctx, rep, L); }).then(() => toast('Back to the standard layout. Your own blocks were removed; saved layouts are kept.')) }, 'Reset to standard'),
      h('button.btn.btn-primary', { type: 'button', onclick: () => { u.edit = false; u.openKey = null; u.saving = false; u.adding = false; u.copying = null; ctx.rerender(); } }, 'Done')));
}

function options(ctx, rep, b, i, s, save, lay) {
  const { store } = ctx, u = ui(rep);
  const field = (label, el) => h('label.small', { style: { display: 'flex', flexDirection: 'column', gap: '3px', fontWeight: 600 } }, label, el);
  // Typing shows on the report at once and is saved when the box is left. The panel is not redrawn while the cursor only moves to
  // another box of the same block, or the next box would lose what is typed there (0.17.3).
  const typed = (mut, paint) => {
    let dirty = false;
    return {
      oninput: (e) => { const L = clone(LIVE[rep] || lay); mut(L.blocks[i], e.target.value); L.changed = true; LIVE[rep] = L; dirty = true; const el = document.querySelector(`.rb-flow .rb-block[data-key="${b.key}"]`); if (el) paint(el, e.target.value); },
      onblur: async (e) => {
        const li = e.target.closest('li'), L = LIVE[rep];
        if (dirty && L) { dirty = false; u.typed = true; await store.src.setSetting(LKEY(rep), L); }
        if (!u.typed) return;
        await clickDone(); await new Promise((ok) => setTimeout(ok, 0));
        const a = document.activeElement;
        if (li && li.isConnected && a && li.contains(a) && a.matches('input[type=text], textarea')) return;
        if (!li || !li.isConnected || LIVE[rep] !== L) return;
        u.typed = false; delete LIVE[rep]; await keepPlace(() => ctx.rerender());
      }
    };
  };
  const heading = h('input', { type: 'text', maxlength: '120', value: b.title || (s ? s.title : ''), ...typed((x, v) => { x.title = s && v.trim() === s.title ? '' : v.trim(); }, (el, v) => { const t = el.querySelector('h2.cap'), n = document.querySelector(`.rb-panel li[data-key="${b.key}"] label`); if (t) t.textContent = v; if (n && n.firstChild) n.firstChild.textContent = v || (s ? s.title : 'Text box'); }) });
  const out = [field('Heading', heading)];
  if (s && s.rows) out.push(field('How many rows', h('select', { onchange: (e) => save((L) => { L.blocks[i].rows = Number(e.target.value); }) },
    [3, 5, 10, 20].map((n) => h('option', { value: n, selected: (Number(b.rows) || s.rows) === n || null }, `Up to ${n}`)))));
  if (s && s.tiles && s.tiles.length) out.push(h('fieldset', { style: { border: 0, margin: 0, padding: 0 } }, h('legend.small', { style: { fontWeight: 600 } }, 'Tiles'),
    h('div', { style: { display: 'flex', flexWrap: 'wrap', gap: '4px 14px' } }, s.tiles.map((t) => h('label.small', { style: { display: 'inline-flex', gap: '6px', alignItems: 'center' } },
      h('input.cb-plain', { type: 'checkbox', checked: !(b.hide || []).includes(t) || null, onchange: (e) => save((L) => { const hd = new Set(L.blocks[i].hide || []); if (e.target.checked) hd.delete(t); else hd.add(t); L.blocks[i].hide = [...hd]; }) }),
      t.replace(/^tile:/, ''))))));
  if (b.kind === 'table') {
    if (!store.has(b.table)) out.push(h('p.small.muted', 'Loading the register…'));
    else {
      out.push(field('Show', h('select', { onchange: (e) => save((L) => { const t = tableTitle(store, b.table, L.blocks[i].filter); if (!L.blocks[i].title || L.blocks[i].title === t) L.blocks[i].title = tableTitle(store, b.table, e.target.value); L.blocks[i].filter = e.target.value; }) }, filtersFor(store, b.table).map(([v, l]) => h('option', { value: v, selected: (b.filter || 'all') === v || null }, l)))));
      out.push(field('How many rows', h('select', { onchange: (e) => save((L) => { L.blocks[i].rows = Number(e.target.value); }) }, [3, 5, 10, 20, 50].map((n) => h('option', { value: n, selected: (Number(b.rows) || 5) === n || null }, `Up to ${n}`)))));
      out.push(colPicker(store, b.table, b.cols || [], (next) => save((L) => { L.blocks[i].cols = next; })));
    }
  }
  if (b.kind === 'text') {
    const ta = h('textarea', { rows: 5, style: { width: '100%' }, ...typed((x, v) => { x.text = v; }, (el, v) => { const p = el.querySelector('p'); if (p) p.textContent = v; }) }); ta.value = b.text || '';
    out.push(field('Text', ta), h('span.small.muted', 'Kept with the layout, so it shows every period until you change it. For a comment on this period only, use the comment box under a section.'));
  }
  if (b.kind === 'pic') {
    const take = async (file) => {
      try { const url = await readImage(file, { maxKB: PIC_KB, what: 'picture' }); await savePic(store, rep, b.key, url); toast('Picture added.'); ctx.rerender(); }
      catch (e) { toast(e.message || String(e), true); }
    };
    const paste = h('div.small', { tabindex: 0, role: 'button', 'aria-label': 'Paste a picture here', style: { border: '2px dashed var(--line-strong, #aab8c9)', borderRadius: '6px', padding: '12px', textAlign: 'center', background: '#fff', cursor: 'text' } },
      'Click here, then paste (Ctrl+V, or Cmd+V on a Mac) a chart copied from Excel or PowerPoint');
    paste.addEventListener('paste', (e) => {
      const it = [...((e.clipboardData && e.clipboardData.items) || [])].find((x) => /^image\/(png|jpeg)$/.test(x.type));
      if (!it) { toast('There is no picture to paste. Copy a chart or picture first.', true); return; }
      e.preventDefault(); take(it.getAsFile());
    });
    out.push(field(`Picture or chart (PNG or JPG, up to ${PIC_KB} KB)`, h('input', { type: 'file', accept: 'image/png,image/jpeg', onchange: (e) => take(e.target.files[0]) })), paste,
      field('Caption', h('input', { type: 'text', value: b.caption || '', ...typed((x, v) => { x.caption = v; }, (el, v) => { const c = el.querySelector('figcaption'); if (c) c.textContent = v; }) })));
  }
  if (b.kind) out.push(h('button.btn', { type: 'button', style: { alignSelf: 'flex-start', color: 'var(--r-fg)' }, onclick: async () => {
    if (b.kind === 'pic') await dropPic(store, rep, b.key);
    save((L) => { L.blocks.splice(i, 1); });
  } }, 'Remove this block'));
  return h('div', { style: { borderTop: '1px solid var(--line-soft, #eceff3)', padding: '10px 10px 12px', display: 'flex', flexDirection: 'column', gap: '10px' } }, ...out);
}

function colPicker(store, table, chosen, onChange) {
  const c = cols(store, table), schemaCols = new Set(((store.schema[table] || {}).cols || []).map((x) => x.h));
  const cur = chosen.length ? chosen : [c.id, c.live, c.status, c.due].filter(Boolean);
  return h('fieldset', { style: { border: 0, margin: 0, padding: 0 } }, h('legend.small', { style: { fontWeight: 600, marginBottom: '4px' } }, 'Columns'),
    h('div', { style: { display: 'flex', flexWrap: 'wrap', gap: '2px 14px', maxHeight: '220px', overflowY: 'auto' } }, c.H.map((x) => h('label.small', { style: { display: 'inline-flex', gap: '6px', alignItems: 'center', minHeight: '28px' } },
      h('input.cb-plain', { type: 'checkbox', checked: cur.includes(x) || null, onchange: (e) => onChange(c.H.filter((y) => (y === x ? e.target.checked : cur.includes(y)))) }),
      ed(x) + (schemaCols.has(x) ? '' : ' (your column)')))));
}

/** A table block's own title: the register and what is shown. It follows Show until someone types a heading (P2-149). */
function tableTitle(store, table, filter) {
  const reg = (registers(store).find((r) => r.key === table) || {}).name || '', lab = (filtersFor(store, table).find((x) => x[0] === (filter || 'all')) || [0, ''])[1];
  return !filter || filter === 'all' ? reg : `${reg}: ${lab.replace(/^(Status|Workstream): /, '')}`;
}

function tableForm(ctx, u, add) {
  const { store } = ctx, regs = registers(store);
  const d = u.draft || (u.draft = { table: regs.some((r) => r.key === 'tblTPC') ? 'tblTPC' : regs[0].key, filter: 'open', cols: [] });
  if (!store.has(d.table)) { store.need([d.table]).then(() => ctx.rerender()).catch(() => {}); return h('p.small.muted', 'Loading the register…'); }
  if (!d.cols.length) { const c = cols(store, d.table); d.cols = [c.id, c.live, c.status, c.due].filter(Boolean); }   // start from the usual columns
  const fl = filtersFor(store, d.table); if (!fl.some((x) => x[0] === d.filter)) d.filter = 'all';
  return h('div.rb-addform', { style: { border: '1px solid var(--line-strong, #aab8c9)', borderRadius: '6px', background: 'var(--input)', padding: '10px', display: 'flex', flexDirection: 'column', gap: '8px' } },
    h('label.small', { style: { display: 'flex', flexDirection: 'column', gap: '3px', fontWeight: 600 } }, 'Register',
      h('select', { onchange: (e) => { u.draft = { table: e.target.value, filter: 'open', cols: [] }; ctx.rerender(); } }, regs.map((r) => h('option', { value: r.key, selected: r.key === d.table || null }, r.name)))),
    h('label.small', { style: { display: 'flex', flexDirection: 'column', gap: '3px', fontWeight: 600 } }, 'Show',
      h('select', { onchange: (e) => { d.filter = e.target.value; } }, fl.map(([v, l]) => h('option', { value: v, selected: v === d.filter || null }, l)))),
    colPicker(store, d.table, d.cols, (next) => { d.cols = next; ctx.rerender(); }),
    h('span.small.muted', 'Columns marked "your column" are ones added to this Hub, to the right of the table.'),
    h('div', { style: { display: 'flex', gap: '8px', justifyContent: 'flex-end' } },
      h('button.btn', { type: 'button', onclick: () => { u.adding = false; ctx.rerender(); } }, 'Cancel'),
      h('button.btn.btn-primary', { type: 'button', onclick: () => {
        add({ kind: 'table', table: d.table, filter: d.filter, cols: d.cols.slice(), rows: 5, title: tableTitle(store, d.table, d.filter) });
      } }, 'Add block')));
}

/** Copy from another Hub: read the earlier Hub's Panel settings and offer its layouts for this report. */
function copyPanel(ctx, rep, lay, u) {
  const { store } = ctx;
  const file = h('input', { type: 'file', accept: '.xlsx', 'aria-label': 'Choose a Hub file' });
  file.onchange = async () => {
    try { u.copying = { found: await layoutsFromHub(file.files[0], rep), file: file.files[0].name }; }
    catch (e) { toast('That file could not be read: ' + (e.message || e), true); u.copying = { found: null }; }
    ctx.rerender();
  };
  const f = u.copying.found;
  const take = async (nm, blocks, pics) => {
    let name = nm; while (lay.saved[name] || name === 'Standard') name += ' (copy)';
    for (const [id, url] of Object.entries(pics)) if (blocks.some((b) => b.key === id)) await savePic(store, rep, id, url);
    const L = clone(lay); L.saved[name] = blocks; L.name = name; L.blocks = clone(blocks);
    u.copying = null; await putLayout(ctx, rep, L); toast(`Copied "${name}" into this Hub.`);
  };
  return h('div', { style: { display: 'flex', flexDirection: 'column', gap: '6px', borderTop: '1px solid var(--line)', paddingTop: '8px' } },
    h('label.small', { style: { fontWeight: 600, display: 'flex', flexDirection: 'column', gap: '4px' } }, 'An earlier Hub file', file),
    f ? (Object.keys(f.layouts).length ? Object.entries(f.layouts).map(([nm, blocks]) => h('div', { style: { display: 'flex', gap: '8px', alignItems: 'center' } },
      h('span', { style: { flex: 1 } }, nm, h('span.small.muted', ` · ${plural(blocks.filter((b) => b.on).length, 'block')}`)), h('button.btn.btn-sm', { type: 'button', onclick: () => take(nm, blocks, f.pics) }, 'Copy')))
      : h('p.small.muted', 'That Hub has no layouts for this report.')) : h('span.small.muted', 'Its saved layouts for this report are listed here to copy. Nothing in that file is changed.'),
    h('div', { style: { display: 'flex', justifyContent: 'flex-end' } }, h('button.btn', { type: 'button', onclick: () => { u.copying = null; ctx.rerender(); } }, 'Close')));
}

/** The layouts for one report kept in an earlier Hub file (Lists › Panel settings): {layouts: {name: blocks}, pics: {id: url}}. */
export async function layoutsFromHub(file, rep) {
  const book = await openXlsx(file);
  const out = { layouts: {}, pics: {} };
  const where = ['Built by the Hub', 'Lists'].find((x) => book.sheets.includes(x));   // the panel's settings: on Lists before 0.17.26
  if (!where) return out;
  const g = await book.grid(where), val = {};
  for (const [addr, v] of Object.entries(g)) {
    if (typeof v !== 'string' || !/^report-(layout|pic)-/.test(v)) continue;
    const m = /^([A-Z]+)(\d+)$/.exec(addr); if (!m) continue;
    let n = 0; for (const ch of m[1]) n = n * 26 + ch.charCodeAt(0) - 64;
    let col = ''; for (let x = n + 1; x > 0; x = Math.floor((x - 1) / 26)) col = String.fromCharCode(65 + ((x - 1) % 26)) + col;
    try { val[v] = JSON.parse(g[col + m[2]]); } catch (e) { /* not a setting */ }
  }
  const L = val[LKEY(rep)];
  if (L && Array.isArray(L.blocks)) {
    out.layouts[`Current layout${file && file.name ? ' in ' + file.name.replace(/\.xlsx$/i, '') : ''}`] = L.blocks;
    Object.entries(L.saved || {}).forEach(([k, b]) => { out.layouts[k] = b; });
  }
  Object.keys(val).forEach((k) => {
    const m = new RegExp(`^report-pic-${rep}-(own-[a-z0-9]+)$`).exec(k);
    if (!m || !val[k] || !val[k].n) return;
    let s = ''; for (let i = 0; i < val[k].n; i++) s += val[`${k}-${i}`] || '';
    if (safeLogo(s)) out.pics[m[1]] = s;
  });
  return out;
}

// ---------- Preview PDF ----------
const PAPER = { Letter: { w: 816, h: 1056 }, A4: { w: 794, h: 1123 } };
const MARGIN = 53;   // 14 mm, as #print-root's padding

/** The report as it will print: a page of the paper's width, with the page breaks marked. */
export function previewPage(ctx, rep, sheet, title) {
  const u = ui(rep), P = PAPER[u.paper] || PAPER.Letter;
  const paper = h('div.rb-paper', { style: { width: `${P.w}px`, margin: '0 auto', background: '#fff', boxShadow: '0 1px 3px rgba(0,0,0,.18)', padding: `${MARGIN}px`, boxSizing: 'border-box', position: 'relative' } }, sheet);
  sheet.querySelectorAll('textarea').forEach((t) => { const v = t.value.trim(); if (!v) t.remove(); else { const d = h('div.print-comment', { style: { marginTop: '8px', fontSize: '12px', fontStyle: 'italic', whiteSpace: 'pre-wrap' } }, v); t.replaceWith(d); } });
  sheet.querySelectorAll('.no-print').forEach((e) => e.remove());
  // page breaks: measured once the page is on screen (blocks are never split)
  // laid out at the paper's own width and scaled down to fit a narrow panel, so the pages are the pages that print (XF-075)
  requestAnimationFrame(() => { const lost = fitTables(paper); fitPaper(paper, P.w); fewestPages(paper, P.h - 2 * MARGIN, P.w); markBreaks(paper, P.h - 2 * MARGIN, P.w); if (lost.length) { const w = paper.parentNode.querySelector('.rb-lost'); if (w) { w.hidden = false; w.textContent = `Too wide for the page even at the smallest size, so its right-hand columns are cut off: ${lost.join('; ')}. Take out some columns (Customise this report, Options).`; } } });
  const bar = h('div.card.no-print', { style: { display: 'flex', flexWrap: 'wrap', gap: '10px', alignItems: 'center', marginBottom: '12px' } },
    h('button.btn', { type: 'button', onclick: () => { u.preview = false; ctx.rerender(); } }, '← Back to the report'),
    h('b', { style: { flex: '1 1 200px', color: 'var(--navy)' } }, `PDF preview: ${title}`),
    h('label.small', { style: { display: 'inline-flex', gap: '6px', alignItems: 'center', fontWeight: 600 } }, 'Paper',
      h('select', { onchange: (e) => { u.paper = e.target.value; ctx.rerender(); } }, Object.keys(PAPER).map((k) => h('option', { value: k, selected: k === u.paper || null }, k)))),
    h('span.small.muted.rb-pages', ''),
    h('button.btn.btn-primary', { type: 'button', onclick: () => printNode(sheet, title, { paper: u.paper }) }, 'Save as PDF'));
  return h('div.rb-preview', { style: { background: 'var(--page)', padding: '4px 0 24px' } }, bar, h('div.banner.warn.rb-lost.no-print', { hidden: true, style: { marginBottom: '10px' } }), paper);
}
/** Tables wider than the page are set smaller until they fit, down to 60% (P2-169, XF-066). Returns the titles of any that still don't. */
const SMALLEST = 0.6;
function fitTables(paper) {
  const lost = [];
  paper.querySelectorAll('table').forEach((t) => {
    const box = t.parentElement; t.style.zoom = '';
    let z = 1;
    for (let i = 0; i < 4 && t.scrollWidth * z > box.clientWidth + 1 && z > SMALLEST; i++) { z = Math.max(SMALLEST, Math.floor(box.clientWidth / t.scrollWidth * 100) / 100 - i * 0.03); t.style.zoom = String(z); }
    if (z < 1) box.style.overflowX = 'visible';
    if (box.scrollWidth > box.clientWidth + 2) { const b = t.closest('.rb-block'), hd = b && b.querySelector('h2'); lost.push(hd ? hd.textContent : 'a table'); }
  });
  return lost;
}
function fitPaper(paper, w) {
  const room = paper.parentNode ? paper.parentNode.clientWidth : w;
  paper.style.zoom = room && room < w ? String(Math.max(0.3, Math.floor(room / w * 1000) / 1000)) : '';
}
/** A report is meant to be short: its blocks are set a little smaller (never under 75%) when that saves a page (P2-109). */
function fewestPages(paper, usable, w) {
  const flow = paper.querySelector('.rb-flow'); if (!flow) return;
  let best = null;
  for (const z of [1, 0.9, 0.82, 0.75]) {
    flow.style.zoom = z === 1 ? '' : String(z);
    const n = markBreaks(paper, usable, w); paper.querySelectorAll('.rb-break').forEach((x) => x.remove());
    if (!best || n < best.n) best = { n, z };
  }
  flow.style.zoom = best.z === 1 ? '' : String(best.z);
}
function markBreaks(paper, usable, w) {
  if (!paper.isConnected) return 0;
  const z = paper.getBoundingClientRect().width / w || 1, rect = (el) => { const r = el.getBoundingClientRect(); return { top: r.top / z, bottom: r.bottom / z }; };
  const top0 = rect(paper).top + MARGIN;
  const items = [...paper.querySelectorAll('.rb-head, .rb-block, .rb-foot')];
  let pageEnd = usable, page = 1;
  for (const el of items) {
    const r = rect(el), top = r.top - top0, bottom = r.bottom - top0;
    if (bottom > pageEnd && top > pageEnd - usable + 4) {
      page += 1;
      const mk = h('div.rb-break', { style: { flex: '1 1 100%', margin: '4px 0', borderTop: '2px dashed var(--line-strong, #aab8c9)', paddingTop: '2px', fontSize: '11px', color: 'var(--muted)', textAlign: 'right' } }, `Page ${page}`);
      el.parentNode.insertBefore(mk, el);
      pageEnd = (rect(el).top - top0) + usable;
    }
    // a block taller than the page runs on over the next ones (P2-169)
    const over = rect(el).bottom - top0 - pageEnd;
    if (over > 1) { const more = Math.ceil(over / usable); page += more; pageEnd += more * usable; }
  }
  const lab = paper.parentNode && paper.parentNode.querySelector('.rb-pages'); if (lab) lab.textContent = plural(page, 'page');
  return page;
}

/** The Customise and Preview PDF buttons for a report's page head. */
export function reportButtons(ctx, rep) {
  const u = ui(rep);
  return [
    h('button.btn', { type: 'button', onclick: () => { u.preview = true; ctx.rerender(); } }, 'Preview PDF'),
    ctx.connected || u.edit ? null : h('button.btn.btn-primary', { type: 'button', onclick: () => { u.edit = true; ctx.rerender(); } }, ed('Customise this report'))];
}
export const reportUI = ui;
/** The layout's name for the page head: says when it has been altered since. */
export const layoutName = (lay) => lay.name + (lay.changed ? ', changed' : '');

/** Put a report page together: the panel beside the report while customising, or the PDF preview. */
export function reportBody(ctx, rep, std, lay, presets, sheet, title) {
  const u = ui(rep);
  if (u.preview) return previewPage(ctx, rep, sheet, title);
  if (u.edit && !ctx.connected) return h('div', { style: { display: 'flex', flexWrap: 'wrap', gap: '20px', alignItems: 'flex-start' } },
    customisePanel(ctx, rep, std, lay, presets), h('div', { style: { flex: '999 1 520px', minWidth: 0 } }, sheet));
  return sheet;
}
