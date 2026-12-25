// TransitionSuite outside Excel (the Connected level; build waves P8): a Teams tab or web page for leads and executives.
// connected.html?tenant=&client=&site=&view=home|mine|report|calendar|raise|request|decisions|exec|finance|plan|day1|f100|register|raid|thirdparties|people&ws=CUS
//   (&source=preview: the demo, no sign-in; &me=<name>: whom the demo signs in as)
// It reads the snapshot the Hub publishes to the programme's SharePoint site and runs the panel's own screens on it
// (GraphSource in data.js). Leads send their workstream report, change requests and
// status updates (plan items, consents: leadedits.js) back as items on the submissions list; nothing is written to the Hub
// from here, and nothing is kept on the web host. The plans, the TSA register, RAID and third parties open on the lead's
// own workstream, with "All workstreams" beside it (Tim, 14 Dec 2026).
import { SITE_DEFAULTS } from './siteconfig.js?v=0.17.15.20261225000500';
import { revealPanel, h, toast, markPlace, fmtDate, setEdition, ed, team, theTeam, localSerial, isoToSerial, installGuards, keepSplash, endSplash } from './util.js?v=0.17.15.20261225000500';
import { GraphSource, Store } from './data.js?v=0.17.15.20261225000500';
import myreport from './screens/myreport.js?v=0.17.15.20261225000500';
import request from './screens/request.js?v=0.17.15.20261225000500';
import execSummary from './screens/exec.js?v=0.17.15.20261225000500';
import finance from './screens/finance.js?v=0.17.15.20261225000500';
import plan from './screens/plan.js?v=0.17.15.20261225000500';
import register from './screens/register.js?v=0.17.15.20261225000500';
import raid from './screens/raid.js?v=0.17.15.20261225000500';
import { day1, f100 } from './screens/checklist.js?v=0.17.15.20261225000500';
import { thirdparties } from './screens/registers.js?v=0.17.15.20261225000500';
import { mhome, mine, agenda, raise, decisions, people } from './screens/mobile.js?v=0.17.15.20261225000500';
import { PUBLISHED, fromLeadsAddress } from './connected.js?v=0.17.15.20261225000500';
import { pendingText } from './leadedits.js?v=0.17.15.20261225000500';
import { requestLines } from './crform.js?v=0.17.15.20261225000500';

// The views, in the order of the row of buttons. On a phone-width screen the row becomes a bar at the foot of the screen with
// Home, My items, Report and TSAs (the TSA register), and More for the rest (Tim, 14 Dec 2026: personal devices). Which layout shows
// depends only on the width of the screen (CSS), not on what the device is: a tablet held upright, or a narrow
// window on a computer, gets the phone bar too.
const VIEWS = { home: ['Home', mhome], mine: ['My items', mine], report: ['My workstream report', myreport], calendar: ['Calendar', agenda],
  raise: ['Raise a risk or issue', raise], request: ['Request a change', request],
  decisions: ['Decisions needed', decisions], exec: ['Executive summary', execSummary], finance: ['Finance', finance],
  plan: ['Exit plan', plan], day1: ['Day 1 plan', day1], f100: ['First 100 days', f100],
  register: ['TSA register', register], raid: ['RAID', raid], thirdparties: ['Third parties', thirdparties], people: ["Who's who", people] };
const BAR = [['home', 'Home', '⌂'], ['mine', 'My items', '✓'], ['report', 'Report', '✎'], ['register', 'TSAs', '▤']];   // Tim, 14 Dec 2026: TSAs, not Calendar
// panel screens a card or link may name, and the leads' page view that shows the same thing
const ALIAS = { dates: 'calendar', changes: 'request', people: 'people' };
const q = new URLSearchParams(location.search);
const KEY = 'transitionsuite.connected';
let cfg = {};
try { cfg = JSON.parse(localStorage.getItem(KEY) || '{}') || {}; } catch (e) { cfg = {}; }
// a client's own build knows its site: the plain address works too, not only the full link (install, 24 Dec 2026)
['tenant', 'client', 'site'].forEach((k) => { if (!cfg[k] && SITE_DEFAULTS[k]) cfg[k] = SITE_DEFAULTS[k]; });
['tenant', 'client', 'site'].forEach((k) => { if (q.get(k)) cfg[k] = q.get(k); });
try { localStorage.setItem(KEY, JSON.stringify(cfg)); } catch (e) { /* storage blocked */ }
const state = { view: VIEWS[q.get('view')] ? q.get('view') : 'home', store: null, arg: null, more: false };

const page = (...kids) => {
  document.body.replaceChildren(h('main', { style: { padding: '24px max(16px, env(safe-area-inset-left, 0px))', maxWidth: '720px', margin: '0 auto' } }, h('h1', 'TransitionSuite'), ...kids));
  if (!(kids.length === 1 && kids[0].classList && kids[0].classList.contains('loading'))) endSplash();   // something to read or click: the splash goes
};
const say = (text) => page(h('div.loading', h('div.spinner'), text));

async function client() {
  if (window.__graphStandIn) return window.__graphStandIn;   // tests: stand-in Microsoft services
  if (q.get('source') === 'preview') {
    const SK = 'transitionsuite.preview-sent';
    let kept = []; try { kept = JSON.parse(sessionStorage.getItem(SK) || '[]'); } catch (e) { kept = []; }
    return { sent: kept, async listAdd(list, title, payload) { this.sent.push({ list, title, payload }); window.__sent = this.sent; try { sessionStorage.setItem(SK, JSON.stringify(this.sent)); } catch (e) { /* blocked */ } return { id: String(this.sent.length) }; },
      async listItems() { return this.sent.map((x, i) => ({ _id: String(i + 1), Title: x.title, Payload: x.payload, Status: '' })); },
      async readSnapshot() { const r = await fetch(/^us$/i.test(q.get('edition') || '') ? 'data/demo-data-US.json' : 'data/demo-data.json'); return r.json(); },
      async call() { return { displayName: q.get('me') || 'Demo lead' }; } };
  }
  if (!cfg.tenant || !cfg.client || !cfg.site) throw Object.assign(new Error('settings'), { settings: true });
  const g = window.GraphClient.create({ tenant: cfg.tenant, client: cfg.client, site: cfg.site, base: location.href });
  await g.start();
  return g;
}

// The site settings: asked for the first time, and changed later from "Change the site settings" (Tim's Teams test, 14 Dec 2026:
// a wrong site was kept on the device with no way back). Pasting the leads' web page address into any box fills all three.
function askSettings(why) {
  const fill = (v) => ['tenant', 'client', 'site'].forEach((k) => { if (v[k]) document.getElementById('c-' + k).value = v[k]; });
  const box = (k, label) => h('div.field', h('label.field-label', { for: 'c-' + k }, label), h('input', { id: 'c-' + k, type: 'text', value: cfg[k] || '',
    oninput: (e) => { const v = fromLeadsAddress(e.target.value); if (v) { fill(v); toast('Filled in from the web page address'); } } }));
  page(h('section.card', h('h2', 'Connect to the programme site'),
    why ? h('div.banner.warn', { style: { margin: '0 0 10px' } }, why) : null,
    h('p.small.muted', `${theTeam().charAt(0).toUpperCase() + theTeam().slice(1)} sends you a link with these filled in: paste the whole link into any box and all three fill in. ${theTeam().charAt(0).toUpperCase() + theTeam().slice(1)} finds it on the panel's Connected level screen, under The leads' web page. They are kept on this device only, and none of them is secret.`),
    box('tenant', 'Tenant ID'), box('client', 'Application (client) ID'), box('site', 'SharePoint site address'),
    h('button.btn.btn-primary', { type: 'button', onclick: () => {
      ['tenant', 'client', 'site'].forEach((k) => { const raw = document.getElementById('c-' + k).value.trim(); const v = fromLeadsAddress(raw); cfg[k] = v ? v[k] : raw; });
      try { localStorage.setItem(KEY, JSON.stringify(cfg)); } catch (e) { /* storage blocked */ }
      start();
    } }, 'Connect')));
}

installGuards();
async function start() {
  keepSplash();
  say('Opening TransitionSuite…');
  try {
    const schema = await (await fetch('data/schema.json?v=0.17.15.20261225000500')).json();
    const g = await client();
    // A browser blocks a sign-in pop-up that a page opens by itself: in a web page, sign in from a button click.
    if (g.host && g.host.kind === 'web' && !g.signedIn) {
      await new Promise((ok) => page(h('section.card', h('p', 'Sign in with your work account to see the programme.'),
        h('button.btn.btn-primary', { type: 'button', onclick: async () => { try { await g.signIn(); g.signedIn = true; ok(); } catch (e) { toast('Could not sign in: ' + (e.message || e), true); } } }, 'Sign in with Microsoft 365'),
        q.get('source') === 'preview' ? null : h('button.link-btn', { type: 'button', style: { marginLeft: '12px' }, onclick: () => askSettings() }, 'Change the site settings'))));
    }
    say('Reading the programme…');
    const snap = await g.readSnapshot(PUBLISHED);
    let who = '';
    try { who = (await g.call('/me')).displayName || ''; } catch (e) { /* the name only labels what is sent */ }
    const src = new GraphSource(snap, g, who);
    await src.loadPending();   // what this person sent that the published Hub does not show yet (Tim, 14 Dec 2026)
    const store = new Store(src, schema);
    await store.init();
    setEdition(store.names.Edition);
    state.store = store;
    render();
  } catch (e) {
    if (e.settings) return askSettings();
    console.error(e);
    page(h('div.banner.warn', /nothing published/.test(e.message || '') ? 'The programme has not been published yet. Ask the programme office to publish it from the TransitionSuite panel (Connected level).' : 'Could not open the programme: ' + (e.message || e)),
      h('div', { style: { display: 'flex', gap: '8px', flexWrap: 'wrap' } },
        h('button.btn', { type: 'button', onclick: start }, 'Try again'),
        q.get('source') === 'preview' ? null : h('button.btn', { type: 'button', id: 'change-site', onclick: () => askSettings('Check the three values below: the site address in particular. ' + (e.message || '')) }, 'Change the site settings')));
  }
}

function go(k, arg) {
  if (k && typeof k === 'object') { arg = k.arg; k = k.k; }
  if (k === 'changes' && arg && arg.id) { showRequest(arg.id); return; }   // an existing request, read-only (XF-018)
  if (ALIAS[k]) k = ALIAS[k];
  state.more = false;
  if (!VIEWS[k]) { toast('That part is in the Hub itself. Ask ' + theTeam() + '.'); return; }
  if (k === 'report' && state.view !== 'report') myreport.startAgain();   // opens on the lead's own workstream, not the last one looked at
  if (state.view !== k) { try { history.pushState({ v: k }, ''); } catch (e) { /* not in this frame */ } }
  state.view = k; state.arg = arg || null; render(); window.scrollTo(0, 0);
  if (arg && arg.id) setTimeout(revealPanel, 350);   // on a phone the item opens under a long list: bring it into view
}
// Back goes to the view before, not out of TransitionSuite (XF-017)
window.addEventListener('popstate', (e) => { if (!state.store) return; const v = (e.state && e.state.v) || 'home'; if (VIEWS[v]) { state.view = v; state.arg = null; state.more = false; render(); } });

function dialog(title, ...body) {
  const back = h('div.modal-back', { onclick: (e) => { if (e.target === back) back.remove(); } }, h('div.modal', { role: 'dialog', 'aria-modal': 'true', 'aria-label': title }, h('h2', title), ...body,
    h('div', { style: { display: 'flex', justifyContent: 'flex-end', marginTop: '12px' } }, h('button.btn.btn-primary', { type: 'button', onclick: () => back.remove() }, 'Close'))));
  document.body.appendChild(back); back.querySelector('button').focus();
}
async function showRequest(id) {
  const s = state.store; await s.need(['tblChange']).catch(() => {});
  const r = s.has('tblChange') ? s.records('tblChange').find((x) => String(x.get('CR ID')) === String(id)) : null;
  if (!r) { toast(`${id} is not in what was published.`, true); return; }
  dialog(`${id}: ${r.get('Title') || r.get('Request type')}`, h('p', h('b', 'Status: '), String(r.get('Status') || '–')), ...requestLines(r).map((x) => h('p.small', x)), r.get('Impact summary') ? h('p.small', r.get('Impact summary')) : null,
    h('p.small.muted', `Read-only here. ${theTeam().charAt(0).toUpperCase() + theTeam().slice(1)} keeps change requests in the Hub.`));
}
// Help for leads and executives (XF-016, XF-119): what this page does, in its own words
function help() {
  const T = theTeam().charAt(0).toUpperCase() + theTeam().slice(1), li = (b, t) => h('li', { style: { margin: '6px 0' } }, h('b', b + ' '), t);
  dialog('Help', h('ul', { style: { paddingLeft: '18px', margin: 0 } },
    li('Send your report.', `My workstream report: pick the overall RAG, write the summary, then Send to ${theTeam()}. Send it again if something changes; the latest one is used.`),
    li('Raise a risk or issue.', 'Raise a risk or issue: a short title and the workstream are enough.'),
    li('Ask for a change.', 'Request a change: dates, fees, scope or service levels. It goes to the right forum for a decision.'),
    li('Update a plan task or a consent.', 'Exit plan, Day 1 plan, First 100 days or Third parties: open the item, pick its status, then send.'),
    li('When others see it.', `${T} publishes the Hub to this page; the date is at the top right. What you send shows for everyone after the next publish.`),
    li('Something looks wrong or missing.', `Ask ${theTeam()}: they keep the Hub.`)));
}

// Microsoft 365 may write a name with other capitals or a space at the end.
const sameName = (a, b) => !!String(b || '').trim() && String(a || '').trim().toLowerCase() === String(b).trim().toLowerCase();

// The lead's own workstream: from the link (ws=), else the workstream the signed-in person leads on People.
function myWs(s) {
  if (state.myWs !== undefined) return state.myWs;
  const codes = (s.names.WS_Code || []).map(String);
  const mine = s.has('tblPeople') ? s.records('tblPeople').find((p) => sameName(p.get('Name'), s.src.who) && /lead/i.test(p.get('Role'))) : null;
  state.myWs = (q.get('ws') && codes.includes(q.get('ws')) ? q.get('ws') : mine ? String(mine.get('Workstream code') || '') : '') || '';
  if (!codes.includes(state.myWs)) state.myWs = '';   // the programme office has no workstream of its own: it sees them all (C1-082)
  return state.myWs;
}

// The programme office (Tim, 14 Dec 2026): the Hub owner, the team's lead, or anyone on People in the programme
// (Workstream code or function "Programme"). They get the whole Home; everyone else, a Home of their own things only.
// Leads can still open the programme-wide views themselves; they are just not put in front of them.
function isOffice(s) {
  if (state.office !== undefined) return state.office;
  const norm = (v) => String(v || '').trim().toLowerCase(), who = norm(s.src.who), prog = ['programme', 'program'];
  const p = who && s.has('tblPeople') ? s.records('tblPeople').find((r) => norm(r.get('Name')) === who) : null;
  state.office = !!who && (norm(s.names.HubOwner) === who || !!p && (prog.includes(norm(p.get('Workstream code'))) || prog.includes(norm(p.get('Workstream or function'))) || norm(p.get('Role')) === norm(`${team()} lead`)));
  return state.office;
}

// Updates this person sent that the published Hub does not show yet: a refresh shows the old status otherwise (Tim, 14 Dec 2026)
function pendingBanner(s, mod) {
  const tabs = new Set(mod.tables || []);
  const list = (s.src.pending || []).filter((p) => tabs.has(p.table));
  if (!list.length) return null;
  // a day-only stamp is that day (not midnight UTC, which is the day before in the Americas)
  const day = (v) => fmtDate(typeof v === 'number' ? v : /^\d{4}-\d{2}-\d{2}$/.test(String(v)) ? isoToSerial(String(v)) : localSerial(new Date(v)));
  const bad = list.filter((p) => p.state === 'declined'), ok = list.filter((p) => p.state !== 'declined');
  return h('div', { id: 'pending-updates' },
    ok.length ? h('div.banner.warn', { style: { margin: '0 0 12px' } }, h('b', `Your updates not yet in the published Hub (${ok.length}). `),
      'They show here already. Everyone else sees them once ' + theTeam() + '\'s Hub has taken them in and published again.',
      h('ul', { style: { margin: '6px 0 0', paddingLeft: '18px' } }, ok.map((p) => h('li', pendingText(p, theTeam(), day))))) : null,
    bad.length ? h('div.banner.err', { style: { margin: '0 0 12px' } }, h('b', 'Not taken in: '),
      h('ul', { style: { margin: '6px 0 0', paddingLeft: '18px' } }, bad.map((p) => h('li', pendingText(p, theTeam(), day))))) : null);
}

async function render() {
  markPlace();
  if (VIEWS[state.view][1].use && state.store.names[VIEWS[state.view][1].use] === 'N') state.view = 'home';   // a part switched off in set-up
  const s = state.store, n = s.names, [label, mod] = VIEWS[state.view];
  const shown = Object.entries(VIEWS).filter(([, [, m]]) => !(m.use && n[m.use] === 'N'));
  const main = h('main.main', { id: 'main' }, h('div.loading', h('div.spinner'), 'Reading…'));
  const keep = [...document.querySelectorAll('body > .toast')];   // a confirmation shown just before this redraw stays (Tim's test, 14 Dec 2026)
  const modals = [...document.querySelectorAll('body > .modal-back')];
  document.body.replaceChildren(...keep, ...modals, h('div.app.app-connected',
    h('header.top', h('div.brand', h('div.brand-text', h('span.brand-name', h('b', 'Transition'), h('span.brand-suite', 'Suite')), h('span.brand-sub', `${n.ProgName || ed('Separation programme')}`))),
      h('div.top-right', h('span.top-label', 'Published'), h('span.top-date', s.src.snap.published ? fmtDate(localSerial(new Date(s.src.snap.published))) : 'not dated'),
        s.src.who ? h('span.top-label', s.src.who) : null,
        h('button.btn.btn-sm', { type: 'button', id: 'lead-help', onclick: help }, '? Help'),
        q.get('source') === 'preview' ? null : h('button.btn.btn-sm', { type: 'button', id: 'change-site', title: 'The tenant ID, application ID and site this page reads', onclick: () => askSettings() }, 'Site settings'))),
    h('nav.lp-chips', { 'aria-label': 'Views', style: { display: 'flex', gap: '6px', flexWrap: 'wrap', padding: '10px max(16px, env(safe-area-inset-left, 0px))' } },
      shown.map(([k, [l]]) => h('button.fchip', { type: 'button', 'data-k': k, 'aria-pressed': String(k === state.view), onclick: () => go(k) }, l))),
    main,
    // the phone bar (shown by CSS on narrow screens only) and its More sheet
    h('nav.m-tabbar', { 'aria-label': 'Main views' },
      BAR.map(([k, l, ic]) => h('button.m-tab', { type: 'button', 'data-k': k, 'aria-pressed': String(k === state.view && !state.more), onclick: () => go(k) }, h('span.m-tab-ic', { 'aria-hidden': 'true' }, ic), l)),
      h('button.m-tab', { type: 'button', id: 'm-more', 'aria-expanded': String(state.more), 'aria-pressed': String(state.more || !BAR.some(([k]) => k === state.view)), onclick: () => { state.more = !state.more; render(); } }, h('span.m-tab-ic', { 'aria-hidden': 'true' }, '☰'), 'More')),
    state.more ? h('div.m-sheet-back', { onclick: (e) => { if (e.target.classList.contains('m-sheet-back')) { state.more = false; render(); } } },
      h('div.m-sheet', { role: 'dialog', 'aria-label': 'All views' },
        h('h2.m-h', 'Everything on this page'),
        h('div.m-sheet-list', shown.filter(([k]) => !BAR.some(([b]) => b === k)).map(([k, [l]]) => h('button.m-row', { type: 'button', 'data-k': k, onclick: () => go(k) }, h('span.m-row-title', l)))),
        q.get('source') === 'preview' ? null : h('button.btn', { type: 'button', onclick: () => askSettings() }, 'Site settings'))) : null));
  try {
    await s.need([...new Set([...(mod.tables || []), 'tblPeople'])]);
    const ctx = { store: s, go, arg: state.arg, rerender: render, changeRD: () => toast(`The reporting date is set by ${theTeam()} in the Hub.`), preview: false, connected: true, myWs: myWs(s), office: isOffice(s) };
    const held = (s.src.snap && s.src.snap.withheld) || {};
    const notShared = (state.view === 'finance' && held.finance) || (['raid', 'decisions'].includes(state.view) && held.raid);
    main.replaceChildren(...[pendingBanner(s, mod)].filter(Boolean), notShared
      ? h('div.card', { style: { margin: '16px', maxWidth: '640px' } }, h('h2.cap', label), h('p', `${theTeam()} hasn't published this part of the Hub to this page. Ask them if you need it.`))
      : mod.render(ctx));
    endSplash();
    document.title = `${label} · TransitionSuite`;
  } catch (e) { endSplash(); console.error(e); main.replaceChildren(h('div.banner.warn', 'Could not show this: ' + (e.message || e))); }
}

start();
