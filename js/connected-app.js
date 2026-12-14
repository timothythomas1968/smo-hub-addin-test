// TransitionSuite outside Excel (the Connected level; build waves P8): a Teams tab or web page for leads and executives.
// connected.html?tenant=&client=&site=&view=report|request|plan|day1|f100|register|raid|thirdparties|exec|finance&ws=CUS   (&source=preview: the demo, no sign-in)
// It reads the snapshot the Hub publishes to the programme's SharePoint site and runs the panel's own screens on it
// (GraphSource in data.js). Leads send their workstream report, change requests and
// status updates (plan items, consents: leadedits.js) back as items on the submissions list; nothing is written to the Hub
// from here, and nothing is kept on the web host. The plans, the TSA register, RAID and third parties open on the lead's
// own workstream, with "All workstreams" beside it (Tim, 14 Dec 2026).
import { h, toast, fmtDate, setEdition, ed, theTeam, localSerial, keepSplash, endSplash } from './util.js?v=0.14.10.20261214190902';
import { GraphSource, Store } from './data.js?v=0.14.10.20261214190902';
import myreport from './screens/myreport.js?v=0.14.10.20261214190902';
import request from './screens/request.js?v=0.14.10.20261214190902';
import execSummary from './screens/exec.js?v=0.14.10.20261214190902';
import finance from './screens/finance.js?v=0.14.10.20261214190902';
import plan from './screens/plan.js?v=0.14.10.20261214190902';
import register from './screens/register.js?v=0.14.10.20261214190902';
import raid from './screens/raid.js?v=0.14.10.20261214190902';
import { day1, f100 } from './screens/checklist.js?v=0.14.10.20261214190902';
import { thirdparties } from './screens/registers.js?v=0.14.10.20261214190902';
import { PUBLISHED, fromLeadsAddress } from './connected.js?v=0.14.10.20261214190902';
import { pendingText } from './leadedits.js?v=0.14.10.20261214190902';

const VIEWS = { report: ['My workstream report', myreport], request: ['Request a change', request],
  plan: ['Exit plan', plan], day1: ['Day 1 plan', day1], f100: ['First 100 days', f100],
  register: ['TSA register', register], raid: ['RAID', raid], thirdparties: ['Third parties', thirdparties],
  exec: ['Executive summary', execSummary], finance: ['Finance', finance] };
const q = new URLSearchParams(location.search);
const KEY = 'transitionsuite.connected';
let cfg = {};
try { cfg = JSON.parse(localStorage.getItem(KEY) || '{}') || {}; } catch (e) { cfg = {}; }
['tenant', 'client', 'site'].forEach((k) => { if (q.get(k)) cfg[k] = q.get(k); });
try { localStorage.setItem(KEY, JSON.stringify(cfg)); } catch (e) { /* storage blocked */ }
const state = { view: VIEWS[q.get('view')] ? q.get('view') : 'report', store: null, arg: null };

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
      async call() { return { displayName: 'Demo lead' }; } };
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
    h('p.small.muted', `Your ${theTeam()} sends you a link with these filled in: paste the whole link into any box and all three fill in. ${theTeam().charAt(0).toUpperCase() + theTeam().slice(1)} finds it on the panel's Connected level screen, under The leads' web page. They are kept on this device only, and none of them is secret.`),
    box('tenant', 'Tenant ID'), box('client', 'Application (client) ID'), box('site', 'SharePoint site address'),
    h('button.btn.btn-primary', { type: 'button', onclick: () => {
      ['tenant', 'client', 'site'].forEach((k) => { const raw = document.getElementById('c-' + k).value.trim(); const v = fromLeadsAddress(raw); cfg[k] = v ? v[k] : raw; });
      try { localStorage.setItem(KEY, JSON.stringify(cfg)); } catch (e) { /* storage blocked */ }
      start();
    } }, 'Connect')));
}

async function start() {
  keepSplash();
  say('Opening TransitionSuite…');
  try {
    const schema = await (await fetch('data/schema.json?v=0.14.10.20261214190902')).json();
    const g = await client();
    // A browser blocks a sign-in pop-up that a page opens by itself: in a web page, sign in from a button click.
    if (g.host && g.host.kind === 'web' && !g.signedIn) {
      await new Promise((ok) => page(h('section.card', h('p', 'Sign in with your work account to see the programme.'),
        h('button.btn.btn-primary', { type: 'button', onclick: async () => { try { await g.signIn(); g.signedIn = true; ok(); } catch (e) { toast('Could not sign in: ' + (e.message || e), true); } } }, 'Sign in with Microsoft 365'))));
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
  if (!VIEWS[k]) { toast('That part is in the Hub itself. Ask ' + theTeam() + '.'); return; }
  state.view = k; state.arg = arg || null; render();
}

// The lead's own workstream: from the link (ws=), else the workstream the signed-in person leads on People.
function myWs(s) {
  if (state.myWs !== undefined) return state.myWs;
  const codes = (s.names.WS_Code || []).map(String);
  const mine = s.has('tblPeople') ? s.records('tblPeople').find((p) => p.get('Name') === s.src.who && /lead/i.test(p.get('Role'))) : null;
  state.myWs = (q.get('ws') && codes.includes(q.get('ws')) ? q.get('ws') : mine ? String(mine.get('Workstream code') || '') : '') || '';
  return state.myWs;
}

// Updates this person sent that the published Hub does not show yet: a refresh shows the old status otherwise (Tim, 14 Dec 2026)
function pendingBanner(s, mod) {
  const tabs = new Set(mod.tables || []);
  const list = (s.src.pending || []).filter((p) => tabs.has(p.table));
  if (!list.length) return null;
  const day = (v) => fmtDate(typeof v === 'number' ? v : localSerial(new Date(v)));
  const bad = list.filter((p) => p.state === 'declined'), ok = list.filter((p) => p.state !== 'declined');
  return h('div', { id: 'pending-updates' },
    ok.length ? h('div.banner.warn', { style: { margin: '0 0 12px' } }, h('b', `Your updates not yet in the published Hub (${ok.length}). `),
      'They show here already. Everyone else sees them once ' + theTeam() + '\'s Hub has taken them in and published again.',
      h('ul', { style: { margin: '6px 0 0', paddingLeft: '18px' } }, ok.map((p) => h('li', pendingText(p, theTeam(), day))))) : null,
    bad.length ? h('div.banner.err', { style: { margin: '0 0 12px' } }, h('b', 'Not taken in: '),
      h('ul', { style: { margin: '6px 0 0', paddingLeft: '18px' } }, bad.map((p) => h('li', pendingText(p, theTeam(), day))))) : null);
}

async function render() {
  if (VIEWS[state.view][1].use && state.store.names[VIEWS[state.view][1].use] === 'N') state.view = 'report';   // a part switched off in set-up
  const s = state.store, n = s.names, [label, mod] = VIEWS[state.view];
  const main = h('main.main', { id: 'main' }, h('div.loading', h('div.spinner'), 'Reading…'));
  const keep = [...document.querySelectorAll('body > .toast')];   // a confirmation shown just before this redraw stays (Tim's test, 14 Dec 2026)
  document.body.replaceChildren(...keep, h('div.app.app-connected',
    h('header.top', h('div.brand', h('div.brand-text', h('span.brand-name', h('b', 'Transition'), h('span.brand-suite', 'Suite')), h('span.brand-sub', `${n.ProgName || ed('Separation programme')}`))),
      h('div.top-right', h('span.top-label', 'Published'), h('span.top-date', s.src.snap.published ? fmtDate(localSerial(new Date(s.src.snap.published))) : 'not dated'),
        s.src.who ? h('span.top-label', s.src.who) : null,
        q.get('source') === 'preview' ? null : h('button.btn.btn-sm', { type: 'button', id: 'change-site', title: 'The tenant ID, application ID and site this page reads', onclick: () => askSettings() }, 'Site settings'))),
    h('nav', { 'aria-label': 'Views', style: { display: 'flex', gap: '6px', flexWrap: 'wrap', padding: '10px max(16px, env(safe-area-inset-left, 0px))' } },
      Object.entries(VIEWS).filter(([, [, m]]) => !(m.use && n[m.use] === 'N')).map(([k, [l]]) => h('button.fchip', { type: 'button', 'data-k': k, 'aria-pressed': String(k === state.view), onclick: () => go(k) }, l))),
    main));
  try {
    await s.need([...new Set([...(mod.tables || []), 'tblPeople'])]);
    const ctx = { store: s, go, arg: state.arg, rerender: render, changeRD: () => toast(`The reporting date is set by ${theTeam()} in the Hub.`), preview: false, connected: true, myWs: myWs(s) };
    main.replaceChildren(...[pendingBanner(s, mod)].filter(Boolean), mod.render(ctx));
    endSplash();
    document.title = `${label} · TransitionSuite`;
  } catch (e) { endSplash(); console.error(e); main.replaceChildren(h('div.banner.warn', 'Could not show this: ' + (e.message || e))); }
}

start();
