// The Connected level, the programme office's side (build waves P8). From the panel the programme office:
//  - publishes a snapshot of the Hub to the programme's SharePoint site ("TransitionSuite published"), which the leads' Teams tab
//    and web page read after they sign in;
//  - takes in what leads send from there ("TransitionSuite submissions"): workstream reports go into the workstream's paste area
//    on Workstream Reports (as Import reports does), change requests into Change Requests as New (as the panel's own form does).
// The Graph calls go only to the programme's site (Sites.Selected), through graph.js; nothing is sent anywhere else, and the
// web host never sees the data. The site's address and the app registration's IDs are kept in the panel's settings.
import { writeBlock, otherMonth, addedLine, addRaidItem } from './wrimport.js?v=0.17.26.20261231010405';
import { LEAD_EDITS, validEdit } from './leadedits.js?v=0.17.26.20261231010405';
import { askYes, toast, isoToSerial, ed } from './util.js?v=0.17.26.20261231010405';
import { SITE_DEFAULTS } from './siteconfig.js?v=0.17.26.20261231010405';
import { open as openXlsx } from './xlsxread.js?v=0.17.26.20261231010405';
import { inWindow, panelToken } from './window.js?v=0.17.26.20261231010405';

if (typeof document !== 'undefined') document.addEventListener('ts-signin-wait', () => toast('Waiting for you to sign in to Microsoft 365. If Excel asks to display a new window, choose Allow. Then look for the sign-in window: it may be behind this one. If it shows an error, close it, and give the message to your IT team.', true));
export const PUBLISHED = 'TransitionSuite published', SUBMISSIONS = 'TransitionSuite submissions';
const KEY = 'connected';
const SHEET = 'Workstream Reports';

/** {tenant, client, site, auto}: kept in the panel's settings (the Panel settings table), so they travel with the Hub. Anything not saved in
 *  the Hub comes from the client's add-in build (siteconfig.js), so a new version of the Hub starts connected. */
export function connectConfig(store) {
  const c = store.src.getSetting(KEY), own = c && typeof c === 'object' ? c : {}, out = { ...own };
  if (own.off) return { off: true, auto: false };   // disconnected on purpose: the add-in's own values must not connect it again (Fable, 24 Dec 2026)
  ['tenant', 'client', 'site'].forEach((k) => { if (!out[k] && SITE_DEFAULTS[k]) out[k] = SITE_DEFAULTS[k]; });
  return out;
}
/** Which of tenant, client and site come from the add-in build rather than the Hub. */
export function fromInstall(store) {
  const c = store.src.getSetting(KEY) || {};
  if (c.off) return [];
  return ['tenant', 'client', 'site'].filter((k) => !c[k] && SITE_DEFAULTS[k]);
}
/** The three settings from a leads' web page address (connected.html?tenant=…&client=…&site=…), or null. */
export function fromLeadsAddress(text) {
  const m = /connected\.html\?(\S+)/i.exec(String(text || ''));
  if (!m) return null;
  const q = new URLSearchParams(m[1]), v = { tenant: q.get('tenant') || '', client: q.get('client') || '', site: q.get('site') || '' };
  return v.tenant || v.client || v.site ? v : null;
}
/** The connection settings kept in an earlier Hub file (a File from a file picker): its Panel settings table on Lists, or, in a Hub from
 *  before add-in 0.12.4, the panel's document settings inside the file. Returns {tenant, client, site, auto?} or null. */
export async function settingsFromHub(file) {
  const book = await openXlsx(file);
  for (const where of ['Built by the Hub', 'Lists'].filter((x) => book.sheets.includes(x))) {
    const g = await book.grid(where);
    for (const [addr, v] of Object.entries(g)) {
      if (v !== KEY) continue;
      const m = /^([A-Z]+)(\d+)$/.exec(addr);
      if (!m) continue;
      let n = 0; for (const ch of m[1]) n = n * 26 + ch.charCodeAt(0) - 64;
      let col = ''; for (let x = n + 1; x > 0; x = Math.floor((x - 1) / 26)) col = String.fromCharCode(65 + ((x - 1) % 26)) + col;
      const raw = g[col + m[2]];
      try { const c = JSON.parse(raw); if (c && (c.tenant || c.client || c.site)) return c; } catch (e) { /* not this cell */ }
    }
  }
  for (const name of book.files.filter((n) => /^xl\/webextensions\/webextension\d*\.xml$/i.test(n))) {
    const doc = new DOMParser().parseFromString(await book.text(name), 'application/xml');
    const p = Array.from(doc.getElementsByTagNameNS('*', 'property')).find((x) => x.getAttribute('name') === KEY);
    if (!p) continue;
    try { let c = JSON.parse(p.getAttribute('value')); if (typeof c === 'string') c = JSON.parse(c); if (c && (c.tenant || c.client || c.site)) return c; } catch (e) { /* unreadable */ }
  }
  return null;
}
/** A SharePoint site's own address from whatever was pasted: https://…/sites/Name or …/teams/Name, without the page after it. '' if it isn't one (XF-002). */
export function siteAddress(text) {
  const m = /^(https:\/\/[^/?#\s]+\.sharepoint\.(?:com|us|cn|de))\/(sites|teams)\/([^/?#\s]+)/i.exec(String(text || '').trim());
  return m ? `${m[1]}/${m[2].toLowerCase()}/${m[3]}` : '';
}
export async function saveConnectConfig(store, cfg) { await store.src.setSetting(KEY, cfg); }
/** The address of the leads' web page for these settings ('' until the Connected level is set up). With a workstream code,
 *  the page opens on that workstream (ws=): the link for one lead (Tim, 14 Dec 2026). */
export function leadsPage(store, code) {
  const cfg = connectConfig(store);
  if (!(cfg.tenant && cfg.client && cfg.site)) return '';
  const u = new URL('connected.html', location.href);
  u.search = new URLSearchParams({ tenant: cfg.tenant, client: cfg.client, site: cfg.site, ...(code ? { ws: code } : {}) });
  return u.href;
}
/** The active workstreams with their lead on our side and the lead's email (People): [{code, name, lead, email}]. */
export function wsLeads(store) {
  const side = store.names.Perspective === 'Seller' ? 'Seller lead' : 'Buyer lead';
  const mail = store.has('tblPeople') ? Object.fromEntries(store.records('tblPeople').map((r) => [r.get('Name'), r.get('Email')])) : {};
  return store.records('tblWorkstreams').filter((r) => r.get('Code') && r.get('Active (Y/N)') !== 'N')
    .map((r) => ({ code: String(r.get('Code')), name: String(r.get('Name') || r.get('Code')), lead: String(r.get(side) || ''), email: String(mail[r.get(side)] || '') }));
}
/** The email that sends one lead their own link: [subject, body]. */
export function linkEmail(store, w) {
  const prog = store.names.ProgName || ed('the separation programme');
  return [`Your TransitionSuite page for ${w.name}`,
    ed(`Hello${w.lead ? ' ' + w.lead.split(' ')[0] : ''},\n\nThis is your page for ${prog}. It opens on ${w.name}: your workstream report, your exit plan, Day 1 and First 100 days tasks, the TSA register, RAID and third-party consents. You can set the status of your plan items and consents there, send your report and ask for changes.\n\n`)
    + leadsPage(store, w.code) + ed(`\n\nSign in with your work account. If TransitionSuite is in Teams, the tab shows the same page.\n\nThank you.`)];
}
/** How a lead sends a report, for the emails that ask for one (Tim, 8 Dec 2026): at the Connected level the leads' own page
 *  (Teams tab or web page); otherwise the report file. Never a link to the Hub workbook: leads do not work in the Hub, and a
 *  link to it opens whichever sheet it was last saved on. */
export function howToReport(store, code) {
  const page = leadsPage(store, code);
  if (page) return `open the TransitionSuite tab in Teams, or this page in your browser, choose My workstream report${code ? ` (${code})` : ''}, and send your report from there:\n${page}`;
  return 'fill in your workstream report file and send it back by email. Ask if you need a fresh copy of the file';
}

let client = null, clientKey = '';
/** The Graph client for these settings (graph.js is loaded as a plain script: window.GraphClient). */
export async function graphClient(cfg) {
  if (window.__graphStandIn) return window.__graphStandIn;   // tests: a stand-in with the same methods
  // Microsoft's sign-in library and our Graph helper are loaded only when the Connected level is used
  const load = (src) => new Promise((ok, no) => { const el = document.createElement('script'); el.src = src; el.onload = ok; el.onerror = () => no(new Error('could not load ' + src)); document.head.append(el); });
  if (!window.msal) await load('vendor/msal-browser.min.js').catch(() => {});
  if (!window.GraphClient) await load('js/graph.js');
  if (!window.GraphClient) throw new Error('the Microsoft 365 connection could not be loaded');
  const k = [cfg.tenant, cfg.client, cfg.site].join('|');
  if (!client || clientKey !== k) { client = window.GraphClient.create({ tenant: cfg.tenant, client: cfg.client, site: cfg.site, base: location.href, tokenFrom: inWindow ? panelToken : undefined }); clientKey = k; await client.start(); }
  return client;
}

/** Who the panel is signed in as, if it has signed in yet ('' otherwise). */
export function signedInAs() { const g = window.__graphStandIn || client; try { return (g && g.account) || ''; } catch (e) { return ''; } }
/** Sign in as someone else (Tim, 14 Dec 2026): Microsoft's account picker, instead of the account Excel or the browser remembers. */
export async function switchAccount(store) {
  const g = await graphClient(connectConfig(store));
  if (!g.switchAccount) throw new Error('signing in as someone else is not available here');
  await g.switchAccount();
  return g.account || '';
}

/** The Hub as one snapshot, in the same shape as the demo snapshot (data/demo-data.json), so the leads' page runs the same screens. */
/** What the programme office publishes (security review R4, Dec 2026). Finance is left out unless switched on (Tim, 16 Dec 2026);
 *  people's contact details and RAID are in unless switched off. Never published: the change log, the panel's own settings
 *  (except the comments the leads' page shows) and the stakeholder notes on People, which no lead screen uses. */
export const PUBLISH_PARTS = [
  ['finance', 'Finance', 'TSA fees, mark-ups, invoices, one-off costs, pass-through and work order costs, and the Finance and money parts of the executive summary', false],
  ['contacts', "People's contact details", 'Email addresses and phone numbers on Who\'s who', true],
  ['raid', 'Risks, issues and decisions', 'The RAID log and Decisions needed', true]];
export function publishParts(store) {
  const saved = store.src.getSetting('connected-publish') || {};
  return Object.fromEntries(PUBLISH_PARTS.map(([k, , , on]) => [k, saved[k] == null ? on : !!saved[k]]));
}
const MONEY_TABLES = ['tblInvoices', 'tblPassThrough', 'tblCostLines', 'tblBaselines', 'tblBaseHist'];
const MONEY_NAMES = /^(FeeCap|FEE_|MkPct|MkCum|InvC[23]|TPC_OurTotal|ConsentCap)/;
const CONTACT_COLS = ['Email', 'Phone'];
const NOTE_COLS = ['Influence', 'Interest', 'Quadrant', 'Needs and concerns', 'Engagement owner', 'Contact frequency', 'Next contact'];
const RAID_TABLES = ['tblRisks', 'tblIssues', 'tblDecisions', 'tblAssumpDep', 'tblActions'];
const SETTINGS_SHOWN = ['status-month', 'exec-comm', 'fin-comm', 'exec-hide', 'office-name', 'classification'];

/** The Hub as one snapshot, in the same shape as the demo snapshot (data/demo-data.json), so the leads' page runs the same screens. */
export async function buildSnapshot(store) {
  // the registers (schema.json) and the Lists tables the screens read (workstreams, forums, currencies and the like);
  // not the service library, the plan templates or the change log
  const LISTS = ['tblWorkstreams', 'tblForums', 'tblCurrencies', 'tblEntities', 'tblReqTypes', 'tblRoles', 'tblSettings', 'tblMeetingMoves',
    'tblAgreements', 'tblCountries', 'tblDateRules', 'tblRoutes', 'tblRegulators'];
  const parts = publishParts(store), withheld = Object.fromEntries(Object.entries(parts).filter(([, on]) => !on).map(([k]) => [k, true]));
  const skip = new Set([...(withheld.finance ? MONEY_TABLES : []), ...(withheld.raid ? RAID_TABLES : [])]);
  const names = [...Object.keys(store.schema), ...LISTS].filter((n) => !skip.has(n));
  for (const n of names) { try { await store.need([n]); } catch (e) { /* a Hub without that table */ } }
  const tables = {};
  for (const n of names) {
    const t = store.t[n];
    if (!t) continue;
    // columns blanked before publishing: money (when Finance is off), contact details (when switched off), stakeholder notes (always)
    const fmt = Object.fromEntries(((store.schema[n] || {}).cols || []).map((c) => [c.h, c.f]));
    const blank = new Set(t.headers.map((hd, j) => [hd, j]).filter(([hd]) =>
      (withheld.finance && (fmt[hd] === 'money' || /fee|mark-up|cost|invoice|amount|budget/i.test(hd) && !/date|ID$/i.test(hd)))
      || (n === 'tblPeople' && (NOTE_COLS.includes(hd) || (withheld.contacts && CONTACT_COLS.includes(hd))))).map(([, j]) => j));
    let rows = t.rows.filter((r) => r.v.some((x) => x !== '' && x != null));
    if (n === 'tblSettings') {
      const shown = SETTINGS_SHOWN.filter((k) => !(withheld.finance && k === 'fin-comm'));
      // report layouts and their pictures (reportblocks.js), so Teams shows each report as the programme office laid it out;
      // not the Finance report's when Finance is not published
      const report = (k) => /^report-(layout|pic)-/.test(k) && !(withheld.finance && /^report-(layout|pic)-fin\b/.test(k));
      rows = rows.filter((r) => { const k = String(r.v[t.idx.Setting] ?? ''); return shown.includes(k) || report(k); });
    }
    tables[n] = { sheet: t.sheet, headers: t.headers, size: t.rows.length,
      rows: rows.map((r) => ({ i: r.i, v: blank.size ? r.v.map((x, j) => (blank.has(j) ? '' : x)) : r.v, f: r.f.map((x) => (x ? '1' : '0')).join('') })) };
  }
  // the workstream report sections (B:I), so a lead's page can start from what is already on the sheet
  const cells = {};
  try {
    const k = Math.max((store.names.WS_Code || []).length, 1), last = 9 + 35 * k;
    const v = await store.readRange(SHEET, `B9:I${last}`);
    const c = cells[SHEET] = {};
    v.forEach((row, i) => row.forEach((x, j) => { if (x !== '' && x != null) c['BCDEFGHI'[j] + (9 + i)] = x; }));
  } catch (e) { /* a Hub without the sheet */ }
  const nm = withheld.finance ? Object.fromEntries(Object.entries(store.names).filter(([k]) => !MONEY_NAMES.test(k))) : store.names;
  return { file: store.file || '', published: new Date().toISOString(), names: nm, tables, cells, withheld };
}

/** A fingerprint of what a snapshot holds, to tell whether the Hub changed since the last publish. Leaves out the time of
 *  publishing, the change log and the panel's own publishing notes (writing them must not count as a change). */
export function snapHash(snap) {
  const skip = /^(connected-|model-check)/;
  const tables = Object.assign({}, snap.tables);
  delete tables.tblChangeLog;
  if (tables.tblSettings) { const t = tables.tblSettings, k = t.headers.indexOf('Setting'); tables.tblSettings = Object.assign({}, t, { rows: t.rows.filter((r) => !skip.test(String(r.v[k] ?? ''))) }); }
  const names = Object.assign({}, snap.names); delete names.L_People;   // the People names again (tblPeople holds them)
  const text = JSON.stringify([names, tables, snap.cells]);
  let h = 0x811c9dc5;
  for (let i = 0; i < text.length; i++) { h ^= text.charCodeAt(i); h = Math.imul(h, 0x01000193) >>> 0; }
  return h.toString(16) + ':' + text.length;
}

/** Only one file is the programme's live Hub. A copy (for testing, a back-up, last month's) carries the same settings, and would have published
 *  itself over what the leads see (Fable, 24 Dec 2026). So the Hub remembers the file it was last published from, and a file with another
 *  address, or one never published by hand, waits until someone presses Publish now there. */
// The file's name and its folder only: the same file is a web address in one Excel and a synced folder's path in another.
export const fileKey = () => { try { return decodeURIComponent(String(Office.context.document.url || '')).split(/[?#]/)[0].split(/[\\/]+/).filter(Boolean).slice(-2).join('/').trim().toLowerCase(); } catch (e) { return ''; } };
const leaf = (k) => String(k || '').split('/').pop();
export function liveHub(store) {
  const l = store.src.getSetting('connected-live'), here = fileKey();
  if (here) return !!(l && l.file === here);
  if (store.src.kind === 'preview') return true;
  return !!(l && l.file && (!store.file || leaf(l.file) === String(store.file).toLowerCase()));   // the full window knows the file's name only
}
/** Why this file does not publish by itself, or ''. */
export function notLive(store) {
  if (liveHub(store)) return '';
  const l = store.src.getSetting('connected-live'), here = fileKey();
  return l && l.file ? `This looks like a copy. The Hub was last published from "${leaf(l.file)}"${leaf(l.file) === leaf(here) ? ` in the folder "${l.file.split('/')[0]}"` : ''}, so this file does not publish by itself.`
    : 'Nothing has been published from this file yet, so it does not publish by itself. Choose Publish now once, and it does from then on.';
}
/** Before publishing by hand from a file that is not the live Hub. */
export async function okToPublish(store) {
  const l = store.src.getSetting('connected-live');
  if (liveHub(store) || !(l && l.file)) return true;
  return askYes('Publish from this copy?', `${notLive(store)} If you publish, leads see this file's figures instead, and this file becomes the live Hub. Do that only if you have moved or renamed the Hub.`, 'Publish from this file', 'Cancel', true);
}

export async function publish(store, ready) {
  const cfg = connectConfig(store);
  const g = await graphClient(cfg);
  const snap = ready || await buildSnapshot(store);
  let r;
  try { r = await g.publishSnapshot(snap, PUBLISHED); }
  catch (e) {
    // 403: signed in, but this account may not add items to the published list (Tim's test, 14 Dec 2026): say who it is
    const who = g.account || '';
    if (e.status === 403) throw Object.assign(new Error(`${who ? who + ' is' : 'The account signed in is'} not allowed to add to the "${PUBLISHED}" list (403). Publish as an owner of the programme site (choose Sign in as someone else); leads can only read that list.`), { status: 403, account: who });
    throw e;
  }
  await store.src.setSetting('connected-last', { at: r.stamp || snap.published, parts: r.parts, chars: r.chars, by: g.account || '', hash: snapHash(snap) });
  if (!liveHub(store) && fileKey()) await store.src.setSetting('connected-live', { file: fileKey(), at: new Date().toISOString(), by: g.account || '' });
  // the change log records every publish and what went into it (security review R8, Dec 2026)
  const left = PUBLISH_PARTS.filter(([k]) => snap.withheld && snap.withheld[k]).map(([, l]) => l);
  await store.writeLog([{ where: 'Connected level', item: 'Published to SharePoint', field: g.account || '', from: '', to: left.length ? 'Left out: ' + left.join(', ') : 'Everything publishable' }]).catch(() => {});
  if (publishDue(store)) await store.src.setSetting('connected-due', null);
  return r;
}

// ---- Automatic publishing (Tim, 4 Dec 2026). Nothing of ours runs in the cloud, so the panel publishes by itself while it is
// open: when the reporting date changes, after reports or requests are taken in, and on opening the Hub and every 5 minutes
// whenever the Hub has changed since the last publish (autoCheck). It never opens a sign-in window: when it can't sign in silently, it leaves a
// "publish due" note that Home and the Connected level screen show, and Publish now does the rest.
/** Hover help for automatic publishing (Tim, 9 Dec 2026), on the Connected level screen and beside Publish to Teams. */
export const AUTO_HELP = 'Automatic publishing: while the panel is open, it publishes the Hub for Teams and the leads\' web page by itself, with no button to press. '
  + 'It publishes when you open the Hub and every 5 minutes while the panel is open, whenever something has changed since the last publish (nothing is sent when nothing has changed); '
  + 'when you set a new reporting date; after you bring in reports and change requests; and about 20 seconds after you stop typing a comment on the executive summary or Finance. '
  + 'It only works while the Hub is open with the panel, and never opens a sign-in window: '
  + 'if you need to sign in, it waits and shows "A publish is due" here and on Home. Turn it off to publish only with Publish now.';
export const isSetUp = (cfg) => !!(cfg && cfg.tenant && cfg.client && cfg.site);
export const autoOn = (cfg) => isSetUp(cfg) && cfg.auto !== false;
export function lastPublished(store) { const l = store.src.getSetting('connected-last'); return l && l.at ? l : null; }
export function publishDue(store) { const d = store.src.getSetting('connected-due'); return d && d.at ? d : null; }
/** Days since the last publish (null if never). */
export function publishAge(store) { const l = lastPublished(store); return l ? Math.floor((Date.now() - new Date(l.at).getTime()) / 864e5) : null; }

let autoBusy = null, autoAgain = null;
/** Publish without asking, if the Connected level is set up and sign-in needs no window. Returns {published} or {skipped}. */
export async function autoPublish(store, reason, ready) {
  const cfg = connectConfig(store);
  if (!autoOn(cfg)) return { skipped: 'not set up' };
  if (!liveHub(store)) return { skipped: 'not the live Hub' };
  if (autoBusy) { autoAgain = reason; return autoBusy; }   // one at a time; one more afterwards if something changed meanwhile
  autoBusy = (async () => {
    try {
      const g = await graphClient(cfg);
      if (g.trySilent && !(await g.trySilent())) {
        await store.src.setSetting('connected-due', { at: new Date().toISOString(), reason });
        return { skipped: 'sign-in' };
      }
      const r = await publish(store, ready);
      if (publishDue(store)) await store.src.setSetting('connected-due', null);
      return { published: r, reason };
    } catch (e) {
      await store.src.setSetting('connected-due', { at: new Date().toISOString(), reason, error: String(e.message || e) }).catch(() => {});
      return { skipped: 'error', error: e };
    }
  })();
  try { return await autoBusy; } finally {
    autoBusy = null;
    if (autoAgain) { const again = autoAgain; autoAgain = null; autoPublish(store, again); }
  }
}
/** Publish if the Hub has changed since the last publish (Tim, 14 Dec 2026): on opening the Hub, and every 5 minutes while
 *  the panel is open. It reads every table, compares the fingerprint with the last publish's, and sends nothing when they
 *  match. Never opens a sign-in window: where it can't sign in by itself (Excel on the web until someone publishes once in
 *  the session) it leaves one "publish due" note and tries again at the next check. */
export const CHECK_MINUTES = 5;
export async function autoCheck(store, reason) {
  const cfg = connectConfig(store);
  if (!autoOn(cfg)) return { skipped: 'not set up' };
  if (!liveHub(store)) return { skipped: 'not the live Hub' };
  if (autoBusy) return { skipped: 'busy' };
  try {
    const g = await graphClient(cfg);
    if (g.trySilent && !(await g.trySilent())) {
      if (!publishDue(store)) await store.src.setSetting('connected-due', { at: new Date().toISOString(), reason });
      return { skipped: 'sign-in' };
    }
  } catch (e) { return { skipped: 'error', error: e }; }
  const snap = await buildSnapshot(store);
  // another panel may have published since this one read the settings: look at the workbook itself (0.17.1)
  const now = store.freshSetting ? await store.freshSetting('connected-last') : undefined, last = now === undefined ? lastPublished(store) : now;
  if (last && last.hash && last.hash === snapHash(snap)) return { skipped: 'unchanged' };
  if (store.freshSetting) {
    const b = await store.freshSetting('connected-busy');
    if (b && b.by !== ME && Date.now() - new Date(b.at).getTime() < CLAIM_MS) return { skipped: 'another panel is publishing' };
    await store.src.setSetting('connected-busy', { at: new Date().toISOString(), by: ME });
    const c = await store.freshSetting('connected-busy');
    if (c && c.by !== ME) return { skipped: 'another panel is publishing' };
  }
  try { return await autoPublish(store, reason, snap); } finally { if (store.freshSetting) await store.src.setSetting('connected-busy', null).catch(() => {}); }
}
/** On opening the Hub: publish if anything changed since the last publish (or there never was one). */
export async function autoPublishOnOpen(store) { return autoCheck(store, 'opened the Hub'); }
/** Submissions waiting to be taken in, as last counted (null until counted). Counted on opening the Hub and by Check for submissions. */
export let waiting = null, waitingCr = null;
export async function countWaiting(store) {
  const cfg = connectConfig(store);
  if (!isSetUp(cfg)) return null;
  try {
    const g = await graphClient(cfg); if (g.trySilent && !(await g.trySilent())) return waiting;
    const subs = await inbox(store);
    if (subs.some((x) => x.kind === 'status')) await applyStatusUpdates(store, subs);
  } catch (e) { /* leave as it was */ }
  return waiting;
}

// ---------- status updates from the leads' page (Tim, 14 Dec 2026): applied straight in, logged under the lead's name
/** Apply one lead's status update to the Hub. Checks it again: the table, the columns and the values a lead may set (leadedits.js). */
export async function takeInStatus(store, sub) {
  const b = sub.body || {}, E = LEAD_EDITS[b.table];
  if (!E) throw new Error('not something leads may change');
  await store.need([b.table]);
  const rec = store.records(b.table).find((r) => String(r.get(E.id)) === String(b.id));
  if (!rec) throw new Error(`${b.id || 'the item'} is no longer in the Hub`);
  const ch = {};
  for (const [k, v] of Object.entries(b.changes || {})) {
    if (!validEdit(store, b.table, k, v)) throw new Error(`"${k}" cannot be set to "${v}" from the leads' page`);
    if (store.t[b.table].idx[k] != null) ch[k] = v;
  }
  store.logAs = `${sub.by || 'A lead'} (leads' page)`;
  try { await store.save(b.table, rec.i, ch); } finally { store.logAs = null; }
  return `${b.id} ${b.item || ''}`.trim();
}
/** Every status update waiting on the submissions list, oldest first: applied, then marked taken in (or declined, with the reason).
 *  Returns {applied: [lines], refused: [lines]}; publishes again when something changed, so the leads see it. */
export async function applyStatusUpdates(store, subs) {
  const list = (subs || await inbox(store)).filter((x) => x.kind === 'status').sort((a, c) => String(a.on).localeCompare(String(c.on)));
  if (!list.length) return { applied: [], refused: [] };
  // the time it was taken in (to the minute), so the leads' page knows whether the publish it reads came after it
  const g = await graphClient(connectConfig(store)), day = new Date().toISOString().slice(0, 10), stamp = new Date().toISOString().slice(0, 16) + 'Z';
  const applied = [], refused = [];
  for (const sub of list) {
    try {
      if (sub.error) throw new Error(sub.error);
      await claim(g, sub);
      applied.push(await takeInStatus(store, sub));
      await g.listUpdate(SUBMISSIONS, sub.id, { Status: 'Taken in ' + stamp });
      await logSub(store, sub, 'Taken in');
    } catch (e) {
      if (e.elsewhere) continue;   // another panel has it
      refused.push(`${sub.title}: ${e.message || e}`);
      await g.listUpdate(SUBMISSIONS, sub.id, { Status: `Declined ${day}: ${String(e.message || e).slice(0, 200)}` }).catch(() => {});
      await logSub(store, sub, 'Declined: ' + String(e.message || e).slice(0, 200));
    }
  }
  if (applied.length) autoPublish(store, 'status updates from leads');
  return { applied, refused };
}
/** A line saying what happened, for a quiet toast. */
export function autoLine(res) {
  if (res && res.published) return `Published to the programme's SharePoint site (${res.reason}). Teams and the web page show it now.`;
  if (res && res.skipped === 'sign-in') return 'Not published to SharePoint: sign-in is needed. Use Publish now on Reports › Connected level.';
  if (res && res.skipped === 'error') return 'Not published to SharePoint: ' + (res.error && res.error.message || res.error);
  return '';
}

/** Submissions not yet taken in, newest first: [{id, title, by, on, kind, body, error}]. */
/** What leads have sent. quiet: return null rather than open a sign-in window. */
export async function inbox(store, { quiet } = {}) {
  const g = await graphClient(connectConfig(store));
  if (quiet && g.trySilent && !(await g.trySilent())) return null;
  const items = await g.listItems(SUBMISSIONS, '', 'Title,Payload,Status');
  const open = items.filter((f) => { const st = String(f.Status || ''), c = claimOf(st); return !/^Taken in|^Declined/.test(st) && !(c && c.by !== ME && Date.now() - c.at < CLAIM_MS); });
  const kindOf = (f) => { try { return JSON.parse(f.Payload || '').kind; } catch (e) { return ''; } };
  waiting = open.filter((f) => kindOf(f) !== 'status').length;   // status updates are applied by themselves (applyStatusUpdates)
  waitingCr = open.filter((f) => { try { return JSON.parse(f.Payload || '').kind === 'cr'; } catch (e) { return false; } }).length;
  return open.map((f) => {
    let body = null, error = '';
    try { body = JSON.parse(f.Payload || ''); } catch (e) { error = 'the submission could not be read'; }
    return { id: f._id, title: f.Title, by: (body && body.by) || f._by || '', on: (body && body.at) || f._on || '', kind: body && body.kind, body, error };
  }).sort((a, b) => String(b.on).localeCompare(String(a.on)));
}

// ---- one panel at a time (0.17.1): several of the programme office may have the Hub open, each with its own panel
const ME = Math.random().toString(36).slice(2, 10);
const CLAIM_MS = 3 * 60000;
const claimOf = (st) => { const m = /^Being taken in (\S+) (\S+)/.exec(String(st || '')); return m ? { at: new Date(m[1]).getTime(), by: m[2] } : null; };
/** Mark a submission as being taken in by this panel. Throws if another panel has it, or has already dealt with it. */
async function claim(g, sub) {
  const read = async () => { const x = g.listItem ? await g.listItem(SUBMISSIONS, sub.id) : (await g.listItems(SUBMISSIONS, '', 'Title,Payload,Status')).find((f) => String(f._id) === String(sub.id)); return String((x && x.Status) || ''); };
  const other = (st) => { const c = claimOf(st); return /^Taken in|^Declined/.test(st) || (c && c.by !== ME && Date.now() - c.at < CLAIM_MS); };
  const gone = () => Object.assign(new Error('someone else has just taken this one in'), { elsewhere: true });
  if (other(await read())) throw gone();
  await g.listUpdate(SUBMISSIONS, sub.id, { Status: `Being taken in ${new Date().toISOString()} ${ME}` });
  const c = claimOf(await read());
  if (!c || c.by !== ME) throw gone();   // two asked at once: the list kept the other's mark
}
const release = (g, sub) => g.listUpdate(SUBMISSIONS, sub.id, { Status: '' }).catch(() => {});

/** Take one submission into the Hub, then mark it taken in on the list. Returns a line for the toast. */
export async function takeIn(store, sub) {
  if (sub.error || !sub.body) throw new Error(sub.error || 'empty submission');
  const g = await graphClient(connectConfig(store));
  await claim(g, sub);
  try { return await takeInClaimed(store, sub, g); } catch (e) { await release(g, sub); throw e; }
}
async function takeInClaimed(store, sub, g) {
  let line;
  let added = null;
  if (sub.kind === 'report') {
    const om = otherMonth(store, Number(sub.body.month) || Number((sub.body.block || [[]])[0][2]) || 0);
    if (om) throw new Error(`the ${sub.body.code} report is for ${om}, not the reporting month. Change the reporting month first, then import it`);
    added = (await writeBlock(store, sub.body.code, sub.body.block)).added;
    const al = addedLine(added);
    line = `${sub.body.code} report${al ? ' (' + al + ')' : ''}`;
  } else if (sub.kind === 'cr') {
    await store.need(['tblChange']);
    const rec = Object.assign({}, sub.body.record, { Status: 'New' });
    // the date it was sent in (the lead's page works out "today" from the published snapshot, which can be days old)
    if (sub.on && /^\d{4}-\d{2}-\d{2}/.test(String(sub.on))) rec['Raised on'] = isoToSerial(String(sub.on).slice(0, 10));
    if (store.t.tblChange.idx['Received through'] != null) rec['Received through'] = 'Teams or web page';
    const key = (r) => [r['Requested by'], r['What should change'], r['Raised on']].map((x) => String(x || '').trim().toLowerCase()).join('|');
    const dup = store.records('tblChange').some((r) => key({ 'Requested by': r.get('Requested by'), 'What should change': r.get('What should change'), 'Raised on': r.get('Raised on') }) === key(rec));
    if (!dup) await store.add('tblChange', Object.fromEntries(Object.entries(rec).filter(([k]) => store.t.tblChange.idx[k] != null && !(store.t.tblChange.cols[k] && store.t.tblChange.cols[k].t === 'C'))));
    line = dup ? 'a change request already in Change Requests' : `change request from ${sub.by || 'a lead'}`;
  } else if (sub.kind === 'raid') {
    added = await addRaidItem(store, sub.body.type, sub.body.code, sub.body.item || {});
    line = addedLine(added) ? `${sub.body.type === 'risk' ? 'risk' : 'issue'} from ${sub.by || 'a lead'} (${addedLine(added)})` : `a ${sub.body.type === 'risk' ? 'risk' : 'issue'} already in RAID`;
  } else if (sub.kind === 'status') {
    line = 'status update: ' + await takeInStatus(store, sub);
  } else throw new Error('a kind of submission this version does not know');
  await g.listUpdate(SUBMISSIONS, sub.id, { Status: 'Taken in ' + new Date().toISOString().slice(0, 16) + 'Z' });   // to the minute (see applyStatusUpdates)
  await logSub(store, sub, 'Taken in');
  if (waiting) waiting--;
  if (sub.kind === 'cr' && waitingCr) waitingCr--;
  return { line, added };
}

export async function decline(store, sub) {
  const g = await graphClient(connectConfig(store));
  await g.listUpdate(SUBMISSIONS, sub.id, { Status: 'Declined ' + new Date().toISOString().slice(0, 10) });
  await logSub(store, sub, 'Declined');
}
/** One change log line for a submission taken in or declined (security review R8): what it was, who sent it, when. */
function logSub(store, sub, what) {
  return store.writeLog([{ where: 'Connected level', item: String(sub.title || sub.kind || 'Submission').slice(0, 200), field: `sent by ${sub.by || 'a lead'}${sub.on ? ' on ' + String(sub.on).slice(0, 16).replace('T', ' ') : ''}`, from: '', to: what }]).catch(() => {});
}
