// TransitionSuite add-in shell (repository and code names keep the old smo-hub names): header, navigation, routing.
import { LEVEL, ADDIN_ID } from './siteconfig.js?v=0.17.24.20261227030947';
import { markAutoOpen } from './autoopen.js?v=0.17.24.20261227030947';
import { h, toast, markPlace, unsaved, askUnsaved, fmtDate, fmtMonth, setEdition, ed, realToday, installSelectFix, installGuards, keepSplash, endSplash } from './util.js?v=0.17.24.20261227030947';
import { ExcelSource, PreviewSource, Store } from './data.js?v=0.17.24.20261227030947';
import { openRDDialog } from './rd.js?v=0.17.24.20261227030947';
import home from './screens/home.js?v=0.17.24.20261227030947';
import register from './screens/register.js?v=0.17.24.20261227030947';
import raid from './screens/raid.js?v=0.17.24.20261227030947';
import dates from './screens/dates.js?v=0.17.24.20261227030947';
import interview from './screens/interview.js?v=0.17.24.20261227030947';
import report from './screens/report.js?v=0.17.24.20261227030947';
import invoice from './screens/invoice.js?v=0.17.24.20261227030947';
import pack from './screens/pack.js?v=0.17.24.20261227030947';
import plan from './screens/plan.js?v=0.17.24.20261227030947';
import setup from './screens/setup.js?v=0.17.24.20261227030947';
import contents from './screens/contents.js?v=0.17.24.20261227030947';
import { TRACKER } from './fees.js?v=0.17.24.20261227030947';
import { feeOver } from './feechange.js?v=0.17.24.20261227030947';
import { tidyTabs } from './tabs.js?v=0.17.24.20261227030947';
import { openHelp } from './help.js?v=0.17.24.20261227030947';
import { inWindow, canOpenWindow, openFullWindow, windowOpen, notifyWindow, closeFullWindow, RelaySource, onTokenRequest } from './window.js?v=0.17.24.20261227030947';
import { day1, f100 } from './screens/checklist.js?v=0.17.24.20261227030947';
import consolidated from './screens/consolidated.js?v=0.17.24.20261227030947';
import finance from './screens/finance.js?v=0.17.24.20261227030947';
import execSummary from './screens/exec.js?v=0.17.24.20261227030947';
import people from './screens/people.js?v=0.17.24.20261227030947';
import request from './screens/request.js?v=0.17.24.20261227030947';
import changelog from './screens/changelog.js?v=0.17.24.20261227030947';
import settings from './screens/settings.js?v=0.17.24.20261227030947';
import connect from './screens/connect.js?v=0.17.24.20261227030947';
import dq from './screens/dq.js?v=0.17.24.20261227030947';
import { changes, invoices, obligations, thirdparties, datareq, workorders, passthrough, baselines } from './screens/registers.js?v=0.17.24.20261227030947';

export const VERSION = '0.17.24';

// The menu (0.10 item 2): the monthly routine, then the registers grouped together, then the plans.
const NAV = [
  { group: 'Every month', items: [
    ['home', 'Home', home], ['dates', 'Calendar', dates],
    ['report', 'Workstream report', report], ['consolidated', 'Consolidated reporting', consolidated],
    ['request', 'Request a change', request],
    ['interview', 'Readiness interviews', interview],
    ['invoice', 'Our invoice', invoice],
    ['pack', 'Governance pack', pack]] },
  { group: 'Reports', items: [
    ['exec', 'Executive summary', execSummary], ['finance', 'Finance', finance], ['dq', 'Data quality', dq], ['connect', 'Connected level', connect]] },
  { group: 'Registers', items: [
    ['register', 'TSA register', register], ['people', 'People', people],
    ['changes', 'Change requests', changes], ['invoices', 'Invoices log', invoices],
    ['raid', 'RAID and actions', raid], ['obligations', 'Obligations', obligations],
    ['thirdparties', 'Third parties', thirdparties], ['datareq', 'Data requests', datareq],
    ['workorders', 'Work orders', workorders], ['passthrough', 'Pass-through', passthrough], ['baselines', 'Baselines', baselines], ['changelog', 'Change log', changelog]] },
  { group: 'Plans', items: [
    ['plan', 'Exit plan', plan],
    ['day1', 'Day 1 plan', day1],
    ['f100', 'First 100 days', f100]] },
  { group: 'Set-up', items: [['contents', 'Contents (every sheet)', contents], ['setup', 'Set-up wizard', setup], ['settings', 'Settings stored', settings]] }
];
if (LEVEL < 3) for (const g of NAV) g.items = g.items.filter(([k]) => k !== 'connect');   // a Levels 1-2 build: no Connected level
const SCREENS = Object.fromEntries(NAV.flatMap((g) => g.items.map(([k, label, mod]) => [k, { k, label, mod }])));

const state = { screen: 'home', arg: null, store: null };

function go(k, arg) {
  if (!SCREENS[k]) return;
  state.screen = k; state.arg = arg ?? null;
  try { localStorage.setItem('smohub.screen', k); } catch (e) { /* storage unavailable */ }
  closeNav();
  render();
  document.querySelector('.main').scrollTop = 0;
  window.scrollTo(0, 0);
}

// Collapsible menu groups (Tim, 17 Nov 2026): Every month open by default, the rest folded; the group holding
// the current screen is always open. Each user's choice is remembered in this browser only.
const FOLD_KEY = 'smohub.navFolded';
function foldedGroups() {
  try { const v = localStorage.getItem(FOLD_KEY); if (v) return new Set(JSON.parse(v)); } catch (e) { return new Set(); }
  return new Set(NAV.map((g) => g.group).filter((g) => g !== 'Every month'));
}
function saveFolded(set) { try { localStorage.setItem(FOLD_KEY, JSON.stringify([...set])); } catch (e) { /* storage unavailable */ } }
function toggleGroup(group) {
  const set = foldedGroups(), sec = document.querySelector(`.nav-sec[data-group="${group}"]`);
  const holdsCurrent = sec && sec.querySelector('.nav-item[aria-current="page"]');
  if (set.has(group)) set.delete(group); else if (!holdsCurrent) set.add(group);
  saveFolded(set); applyFolds();
}
function applyFolds() {
  const set = foldedGroups();
  document.querySelectorAll('.nav-sec').forEach((sec) => {
    const open = !set.has(sec.dataset.group) || !!sec.querySelector('.nav-item[aria-current="page"]');
    sec.classList.toggle('folded', !open);
    sec.querySelector('.nav-group').setAttribute('aria-expanded', String(open));
  });
}

const menuKey = () => JSON.stringify(Object.entries(state.store.names).filter(([k]) => /^Use_|^Mod_|^Perspective$/.test(k)));
function closeNav() { document.querySelector('.nav')?.classList.remove('open'); }

function shell() {
  const s = state.store, n = s.names;
  state.menuKey = menuKey();
  const side = n.Perspective === 'Seller' ? `${n.SellerName || 'Seller'} (seller)` : `${n.BuyerName || 'Buyer'} (buyer)`;
  const preview = s.src.kind === 'preview';
  const nav = h('nav.nav', { 'aria-label': 'Hub sections' },
    NAV.filter((g) => g.items.some(([, , mod]) => !(mod.use && state.store && state.store.names[mod.use] === 'N'))).map((g) => {
      const items = g.items.filter(([, , mod]) => !(mod.use && state.store && state.store.names[mod.use] === 'N'));
      const id = `nav-g-${g.group.replace(/\W+/g, '-').toLowerCase()}`;
      return h('div.nav-sec', { 'data-group': g.group },
        h('button.nav-group', { type: 'button', 'aria-expanded': 'true', 'aria-controls': id, onclick: () => toggleGroup(g.group) },
          h('span', g.group.toUpperCase()), h('span.nav-chev', { 'aria-hidden': 'true' }, '▾')),
        h('div.nav-items', { id },
          items.map(([k, label, mod]) => h('button.nav-item', { type: 'button', 'data-k': k, onclick: () => go(k) }, label, mod.placeholder ? h('span.nav-soon', 'SOON') : null))));
    }),
    h('div.nav-foot',
      h('button.btn.btn-sm', { type: 'button', 'data-leaves': '', onclick: refresh }, 'Refresh from the workbook'),
      h('span', 'Everything is saved in', h('br'), h('b', s.file)),
      h('span', `Add-in ${VERSION}`)));
  const app = h('div.app',
    h('header.top',
      h('button.icon-btn.menu-btn', { type: 'button', 'aria-label': 'Menu', onclick: () => document.querySelector('.nav').classList.toggle('open') }, '☰ Menu'),
      h('div.brand',
        h('div.brand-mark', svgMark()),
        h('div.brand-text', h('span.brand-name', h('b', 'Transition'), h('span.brand-suite', 'Suite'), h('span.brand-by', client(n) ? `for ${client(n)}` : 'by Whisper Consulting')), h('span.brand-sub', `${n.ProgName || ed('Separation programme')} · ${side}`))),
      h('div.top-right',
        h('span.top-label', 'Reporting to'), h('button.top-date', { type: 'button', title: 'Change the reporting date', 'aria-label': `Reporting to ${fmtDate(n.RD) || 'not set'}. Change the reporting date`, onclick: changeRD }, fmtDate(n.RD) || 'not set'),
        Number(n.Today) > 0 && Math.floor(Number(n.Today)) !== realToday() ? h('span.top-label', { title: 'This workbook fixes today at this date, so the demo tells the same story whatever the real date is. Overdue and due-soon alerts measure against it.' }, `Today: ${fmtDate(n.Today)} (demo)`) : null,
        preview ? h('span.pill-top.pill-preview', 'BROWSER PREVIEW') : null,
        inWindow ? h('span.pill-top.pill-preview', { id: 'win-timing', title: 'How long the last screen took to read from the workbook through the panel (full window trial).' }, 'FULL WINDOW (TRIAL)') : null,
        inWindow ? h('button.top-date', { type: 'button', onclick: () => s.src.close() }, 'Back to the panel') : null,
        h('button.top-date', { type: 'button', id: 'help-btn', title: 'Search for how to do something, and where it is in the Hub', onclick: () => openHelp({ go, store: state.store, screen: state.screen, inExcel: state.inExcel }) }, '? Help'),
        state.inExcel && canOpenWindow() ? h('button.top-date', { type: 'button', title: 'Open TransitionSuite in a large window. Keep this panel open: the window works through it.', onclick: fullWindow }, '⤢ Full window') : null)),
    inWindow ? null : widthHint(),
    h('div.body', nav, h('div.scrim', { onclick: closeNav }), h('main.main', { id: 'main' })));
  app.prepend(h('a.skip-link', { href: '#main', onclick: (e) => { e.preventDefault(); const t = document.querySelector('#main h1'); if (t) { t.tabIndex = -1; t.focus(); } } }, 'Skip to the screen'));
  document.body.replaceChildren(app, ...document.querySelectorAll('body > .toast'));   // a message just shown stays (a part switched off redraws everything)
}

// When someone edits a sheet directly, re-read the workbook so the panel never shows old values.
// The panel's own writes are ignored (they re-read already), and a half-filled form is never wiped.
let watchTimer = null;
function watchWorkbook() {
  const seen = () => feeState().then((x) => { feeSeen = x; }).catch(() => {});
  setTimeout(seen, 3000); document.addEventListener('ts-fees', () => setTimeout(seen, 500));
  document.addEventListener('input', (e) => { if (e.target.closest && e.target.closest('#main')) state.mainTyped = true; }, true);
  try {
    Excel.run(async (ctx) => {
      const tracker = ctx.workbook.worksheets.getItemOrNullObject(TRACKER).load('id'), reg = ctx.workbook.worksheets.getItemOrNullObject('TSA Register').load('id');
      ctx.workbook.worksheets.onChanged.add(async (e) => {
        if (e && e.triggerSource === 'ThisLocalAddin') return;   // our own save, however late Excel tells us (RX28, 25 Dec 2026)
        if (Date.now() - (state.store.lastWrite || 0) < 3000) return;
        if (e && e.source !== 'Remote' && [tracker, reg].some((w) => !w.isNullObject && e.worksheetId === w.id)) feeTyped();   // a new fee typed on the Cost Tracker, or over the one on the register
        clearTimeout(watchTimer);
        watchTimer = setTimeout(async () => {
          if (Date.now() - (state.store.lastWrite || 0) < 3000) return;
          if (windowOpen()) { notifyWindow({ t: 'changed' }); return; }   // the full window is in use: it decides
          onWorkbookChanged();
        }, 1200);
      });
      await ctx.sync();
    }).catch(() => { /* older Excel: Refresh still works */ });
  } catch (e) { /* not supported */ }
}

// A fee typed on the TSA Cost Tracker while the panel is open (Tim, 26 Dec 2026): the change log says who changed it, from what and to what. The
// screens then offer the change request that records it (unrecordedBanner). What was there before is read when the panel opens and after each change.
let feeSeen = null, feeTimer = null;
async function feeState() {
  const S = state.store.schema.tblTSA; if (!S || !state.store.src.readColumn) return null;
  await state.store.need(['tblTSA']); const T = state.store.t.tblTSA; if (!T || T.idx['Fee changes'] == null) return null;
  const [id, name, chg, fee] = await Promise.all(['TSA ID', 'Service name', 'Fee changes', 'Monthly fee (key input)'].map((x) => state.store.src.readColumn('tblTSA', T.idx[x])));
  return id.map((x, i) => ({ id: String(x || ''), name: String(name[i] || ''), chg: String(chg[i] || ''), fee: Number(fee[i]) || 0 }));
}
function feeTyped() {
  clearTimeout(feeTimer);
  feeTimer = setTimeout(async () => {
    try {
      const now = await feeState(), was = feeSeen; if (!now) return; feeSeen = now; if (!was) return;
      const list = (x) => Object.fromEntries(String(x || '').split('; ').filter(Boolean).map((y) => y.split('=')));
      const lines = now.flatMap((r, i) => { const w = was[i] || {}; if (!r.id || w.id !== r.id || w.chg === r.chg) return []; const a = list(w.chg), b = list(r.chg);
        return [...new Set([...Object.keys(a), ...Object.keys(b)])].filter((k) => a[k] !== b[k]).map((k) => { const [y, m] = k.split('-'); return { where: TRACKER, item: `${r.id}: ${r.name}`, field: `Monthly fee from ${fmtMonth(Date.UTC(+y, +m - 1, 1) / 864e5 + 25569)}`, from: a[k] || 'the earlier fee', to: `${b[k] || 'the earlier fee again'} (typed on the sheet)` }; }); });
      // typed over on the register: months already invoiced have changed with it. The screens ask which it was (typedOverBanner); the change itself stays
      now.forEach((r, i) => { const w = was[i] || {}; if (!r.id || w.id !== r.id || !w.fee || w.fee === r.fee) return;
        lines.push({ where: 'TSA Register', item: `${r.id}: ${r.name}`, field: 'Monthly fee (key input)', from: String(w.fee), to: `${r.fee || 'empty'} (typed on the sheet)` }); feeOver(state.store, r.id, w.fee, r.fee); });
      if (lines.length) { state.store.lastWrite = Date.now(); await state.store.queue(() => state.store.writeLog(lines)); state.store.lastWrite = Date.now(); if (!unsaved().length && !document.querySelector('.modal-back')) { await state.store.refresh(); await render(); } }
    } catch (e) { /* the change itself is safe in the workbook */ }
  }, 1500);
}

async function onWorkbookChanged() {
  if (Date.now() - (state.store.lastWrite || 0) < 3000) return;   // our own save (in the full window the panel tells us about it too)
  // Screens with their own sheet forms keep what is being typed: they only get a reminder.
  // Our invoice re-reads unless one of its boxes has been typed in (Tim, test 75: a charge taxed on the sheet didn't show).
  const typed = !!state.mainTyped;
  const ownForms = ['report', 'interview', 'setup'].includes(state.screen) || (state.screen === 'invoice' && typed);
  const editing = ownForms || unsaved().length || document.querySelector('.field.dirty, .modal-back');
  if (editing) {   // a line that stays until the screen is redrawn: a message at the foot had gone by the time it was looked for (Fable, 24 Dec 2026)
    const main = document.getElementById('main');
    if (main && !main.querySelector('.wb-changed')) main.prepend(h('div.banner.warn.wb-changed', { role: 'status', style: { margin: '10px 16px 0' } }, 'The workbook has changed since this screen was opened. When you have saved your edits, choose Refresh from the workbook to see the changes.'));
    return;
  }
  try { await state.store.refresh(); await render(); } catch (e) { /* the next change or Refresh will try again */ }
}

async function changeRD() {
  if (unsaved().length) {   // a new reporting date redraws every screen (N-R5-02, XF-056)
    if (!(await askUnsaved('Changing the reporting date redraws this screen, and what you typed here is lost.'))) return;
  }
  openRDDialog(state.store, () => render());
}

// Office does not let an add-in set the panel's width, so suggest widening it while it is narrow.
function widthHint() {
  let off = false;
  try { off = localStorage.getItem('smohub.wideHint') === 'off'; } catch (e) { /* storage unavailable */ }
  if (off) return null;
  const el = h('div.hint-wide', { role: 'note' },
    h('span', h('b', 'Tip: '), 'drag the left edge of this panel to make it wider. TransitionSuite works best at half the screen or more.'),
    h('button.link-btn', { type: 'button', onclick: () => { el.remove(); try { localStorage.setItem('smohub.wideHint', 'off'); } catch (e) { /* ignore */ } } }, 'Hide'));
  const fit = () => { el.style.display = window.innerWidth < 900 ? '' : 'none'; };
  fit(); window.addEventListener('resize', fit);
  return el;
}

// The TransitionSuite mark (design/brand/transitionsuite-mark.svg): one square cleanly split in two, in its white tile.
function svgMark() {
  const ns = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(ns, 'svg');
  svg.setAttribute('width', '20'); svg.setAttribute('height', '20'); svg.setAttribute('viewBox', '0 0 48 48'); svg.setAttribute('aria-hidden', 'true');
  for (const [d, fill] of [['M8 6 H25 L17 42 H8 A2 2 0 0 1 6 40 V8 A2 2 0 0 1 8 6 Z', '#003A70'], ['M31 6 H40 A2 2 0 0 1 42 8 V40 A2 2 0 0 1 40 42 H23 Z', '#007BFF']]) {
    const p = document.createElementNS(ns, 'path'); p.setAttribute('d', d); p.setAttribute('fill', fill); svg.appendChild(p);
  }
  return svg;
}

let renderSeq = 0;
// The title bar follows the workbook: the reporting date and names can change on any screen.
function updateTop() {
  const n = state.store.names, el = document.querySelector('.top-date');
  if (el) { el.textContent = fmtDate(n.RD) || 'not set'; el.setAttribute('aria-label', `Reporting to ${el.textContent}. Change the reporting date`); }
  const side = n.Perspective === 'Seller' ? `${n.SellerName || 'Seller'} (seller)` : `${n.BuyerName || 'Buyer'} (buyer)`;
  const sub = document.querySelector('.brand-sub');
  if (sub) sub.textContent = `${n.ProgName || ed('Separation programme')} · ${side}`;
}

async function render() {
  markPlace();   // before anything on the page is replaced
  state.mainTyped = false;
  const sc = SCREENS[state.screen];
  updateTop();
  document.querySelectorAll('.nav-item').forEach((b) => (b.dataset.k === sc.k ? b.setAttribute('aria-current', 'page') : b.removeAttribute('aria-current')));
  applyFolds();
  const main = document.getElementById('main');
  const seq = ++renderSeq;
  const tables = sc.mod.tables || [];
  // a screen chosen while a save is still running waits for it, and says so; if Excel stays silent, it says what to do (0.17.5 re-test)
  const saving = !!state.store.saving;
  if (saving || tables.some((t) => !state.store.has(t) || state.store.stale.has(t))) {
    const box = loading(saving ? 'Finishing your save, then opening this screen…' : 'Reading the workbook…');
    main.replaceChildren(box);
    setTimeout(() => { if (box.isConnected) box.append(h('p.small.muted', { style: { flex: '1 1 100%', margin: '8px 0 0' } }, 'Excel is taking longer than usual. You can wait. If nothing changes after another minute, close this panel and open it again from the Home tab: what has already been saved is in the workbook.')); }, 30000);
  }
  try {
    // an edit saved as its box was left (People) is finished before the next screen reads (C1-026)
    await new Promise((ok) => setTimeout(ok, 0)); while (state.store.saving && seq === renderSeq) await state.store._q;   // the last save in the queue, not only the one running now
    if (seq !== renderSeq) return;
    await state.store.need(tables);
    if (seq !== renderSeq) return;
    // a part switched on or off, or a new side, changes the menu and the title bar straight away (P1-124, P1-125, XF-026)
    if (state.menuKey !== menuKey()) { shell(); return render(); }
    const ctx = { store: state.store, go, arg: state.arg, rerender: render, updateTop, changeRD, preview: state.store.src.kind === 'preview' };
    updateTop();
    const off = sc.mod.use && state.store.names[sc.mod.use] === 'N';
    main.replaceChildren(off ? h('div.page', h('div.page-head', h('h1', sc.label)), h('div.banner.info', 'This part of the Hub is not switched on for this programme. Switch it on in the set-up wizard, under Which parts you use.')) : sc.mod.render(ctx));
    // after choosing a menu item, the keyboard goes on from the new screen (X1-113)
    if (document.activeElement && document.activeElement.classList.contains('nav-item') && document.activeElement.matches(':focus-visible')) { const t = main.querySelector('h1'); if (t) { t.tabIndex = -1; t.focus({ preventScroll: true }); } }
    if (inWindow) showTiming(sc.label);
  } catch (e) {
    console.error(e);
    main.replaceChildren(h('div.banner.warn', `Could not read the workbook: ${e.message || e}`));
  }
}

// Full window trial: how long each screen took, and how many trips to the workbook through the panel
const T0 = performance.now(); let firstShown = false, callsAt = 0;
function showTiming(label) {
  const src = state.store.src, calls = src.calls || [], now = performance.now();
  const recent = calls.slice(callsAt); callsAt = calls.length;
  const sec = (ms) => (ms / 1000).toFixed(1) + ' s';
  const txt = !firstShown ? `Opened in ${sec(now - T0)}` : recent.length ? `${label}: ${sec(recent.reduce((a, c) => a + c.total, 0))}, ${recent.length} reads` : `${label}: no reads needed`;
  firstShown = true;
  const el = document.getElementById('win-timing'); if (el) el.textContent = 'FULL WINDOW (TRIAL) · ' + txt;
}

// The panel opens the full window and steps aside: it shows a note, and relays the window's reads and writes until it closes.
const ALREADY_OPEN = 'The full window is already open. It may be hidden behind Excel: look for it on the taskbar (Windows) or in the Window menu (Mac). To start it again, close it first.';
function fullWindow() {
  if (windowOpen()) { toast(ALREADY_OPEN, true); return; }   // Tim, 2 Dec: Office's own message didn't say what was wrong
  // the full window publishes and reads Teams submissions with the panel's sign-in (it cannot open a sign-in window itself)
  onTokenRequest(async () => {
    const C = await import('./connected.js?v=0.17.24.20261227030947');
    const g = await C.graphClient(C.connectConfig(state.store));
    if (!(await g.trySilent()) || !g.token) throw new Error('The panel could not sign in to Microsoft 365 by itself. Choose Back to the panel and press Publish now there: it opens the sign-in window if one is needed.');
    return g.token;
  });
  openFullWindow(state.store.src, {
    onOpen: () => {
      document.getElementById('main').replaceChildren(h('div.page',
        h('div.page-head', h('div', h('h1', 'Open in the full window'),
          h('p.lede', 'TransitionSuite is open in a large window. Keep this panel open while you use it: the window reads and writes the workbook through this panel.'))),
        h('button.btn', { type: 'button', onclick: () => { closeFullWindow(); backFromWindow(); } }, 'Close the full window')));
    },
    onClosed: backFromWindow,
    onError: (e) => toast(e && e.code === 12007
      ? 'Another TransitionSuite window is already open (the full window, or a sign-in window). It may be hidden behind Excel: close it, then try again.'
      : 'The full window could not open: ' + ((e && e.message) || e), true)
  });
}
async function backFromWindow() { try { await state.store.refresh(); shell(); await render(); } catch (e) { /* Refresh still works */ } }

async function refresh() {
  try { await state.store.refresh(); shell(); await render(); toast('Refreshed from the workbook'); }
  catch (e) { toast('Refresh failed: ' + (e.message || e), true); }
}

function loading(msg) { return h('div.loading', h('div.spinner'), msg); }

/** The client a Hub is licensed to (a client build: --licensee), shown as "TransitionSuite for …"; not the demo or an unnamed copy. */
function client(n) {
  const l = String((n && n.TS_Licensee) || '').trim();
  return l && l !== '-' && !/^demo|^not licensed/i.test(l) ? l : '';
}

async function start(inExcel) {
  keepSplash();
  document.body.replaceChildren(loading('Opening TransitionSuite…'));
  // a permission pop-up elsewhere on the screen holds everything up without a word (early check, 22 Dec 2026)
  const slow = setTimeout(() => { const l = document.querySelector('.loading'); if (l && /Opening TransitionSuite/.test(l.textContent)) l.append(h('p.small.muted', { style: { marginTop: '10px' } }, 'Still opening. A large Hub can take a minute. If it goes on, look for a pop-up behind Excel asking for permission, and answer it.')); }, 20000);
  void slow;
  try {
    const schema = await (await fetch('data/schema.json?v=0.17.24.20261227030947')).json();
    let src;
    if (inWindow) { src = new RelaySource(); await src.connect(); }
    else if (inExcel) src = new ExcelSource();
    else {
      // Preview only: ?edition=US shows the US demo (US spelling and dates, in dollars).
      const us = /^us$/i.test(new URLSearchParams(location.search).get('edition') || '');
      const res = await fetch(us ? 'data/demo-data-US.json' : 'data/demo-data.json');
      if (!res.ok) throw new Error('TransitionSuite runs inside Excel. Open your TransitionSuite Hub workbook in Excel and choose TransitionSuite on the Home tab.');
      src = new PreviewSource(await res.json());
      await src.removeSetting('status-month');   // the demo's own data starts again on a reload, so its month notes must too
    }
    const store = new Store(src, schema);
    await store.init();
    if (inExcel && !store.names.ProgName && !store.names.RD) throw new Error('This workbook does not look like a TransitionSuite Hub. Open the Hub workbook, then open TransitionSuite again.');
    setEdition(store.names.Edition);
    if (inExcel && !inWindow) {
      // Open this panel automatically whenever this workbook is opened (the flag is saved inside the workbook).
      try {
        // Not when the Hub belongs to another copy of the add-in, for example this is the test copy (STB-008).
        if (markAutoOpen(Office.context.document.settings, store.names, ADDIN_ID)) setTimeout(() => toast('This Hub has its own copy of the TransitionSuite add-in, and this panel is a different copy. Help, About TransitionSuite shows where this one runs from. To use the Hub\'s own, close this panel and choose the other TransitionSuite button on the Home tab.'), 1500);
      } catch (e) { /* not supported: ignore */ }
    }
    state.store = store;
    if (!inExcel) { window.__store = store; window.__changed = onWorkbookChanged; }   // the browser preview only: lets the tests look inside the demo snapshot
    state.inExcel = inExcel && !inWindow;
    if (state.inExcel) {
      watchWorkbook(); tidyTabs(store).catch((e) => console.warn('tidy tabs', e));
      if (!inWindow) setTimeout(() => import('./modelcheck.js?v=0.17.24.20261227030947').then((M) => M.weeklyCheck(store)).catch((e) => console.warn('model check', e)), 8000);   // once a week, quietly
      if (!inWindow) {
        // Connected level: publish if the Hub changed since the last publish, and count what leads have sent (Tim, 4 and 14 Dec 2026)
        import('./connected.js?v=0.17.24.20261227030947').then(async (C) => {
          if (!C.autoOn(C.connectConfig(store))) return;
          const r = await C.autoPublishOnOpen(store);
          if (r.published || r.skipped === 'sign-in') toast(C.autoLine(r), r.skipped === 'sign-in');
          await C.countWaiting(store);
          if (state.screen === 'home') render();
          // every 5 minutes while the panel is open: publish if anything changed (Tim, 14 Dec 2026). Waits for a pause:
          // not while a form is being typed in or a dialog is open, nor within 30 seconds of a key press.
          let lastKey = 0; document.addEventListener('input', () => { lastKey = Date.now(); }, true);
          setInterval(async () => {
            if (Date.now() - lastKey < 30000 || unsaved().length || document.querySelector('.field.dirty, .modal-back') || state.mainTyped) return;
            if (!C.autoOn(C.connectConfig(store))) return;
            try {
              await store.refresh();   // what was typed straight into the sheets
              const res = await C.autoCheck(store, 'the Hub changed');
              if (res.published) { console.info('published: the Hub changed'); if (state.screen === 'connect') render(); }
            } catch (e) { console.warn('scheduled publish', e); }
          }, C.CHECK_MINUTES * 60000);
        }).catch((e) => console.warn('automatic publish', e));
      }
    }
    if (inWindow) src.onEvent = (msg) => { if (msg.t === 'changed') onWorkbookChanged(); };
    installGuards();
    installSelectFix(new URLSearchParams(location.search).get('pick') === '1');   // Windows Excel; ?pick=1 tries it in a browser
    try { const k = localStorage.getItem('smohub.screen'); if (SCREENS[k]) state.screen = k; } catch (e) { /* ignore */ }
    // Until the required set-up questions are answered, the panel opens on the set-up wizard (Tim, 6 Nov 2026)
    if (Number(store.names.QReq) && (Number(store.names.QDone) || 0) < Number(store.names.QReq)) state.screen = 'setup';
    shell();
    await render();
    endSplash();
  } catch (e) {
    endSplash();
    console.error(e);
    document.body.replaceChildren(h('div', { style: { padding: '24px' } }, h('h1', 'TransitionSuite'), h('p.banner.warn', e.message || String(e))));
  }
}

if (window.Office && Office.onReady) {
  Office.onReady((info) => start(info && info.host === Office.HostType.Excel));
} else {
  start(false);
}
