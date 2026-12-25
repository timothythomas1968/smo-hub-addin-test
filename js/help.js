// Help (Tim, 3 Dec 2026): a Help button in the title bar of every screen. Type what you want to do ("process a date
// change") and it lists the places in the Hub that cover it: how-to steps, panel screens, sheets and sections of the guides,
// each with a button to go there. The index is src/data/help.json, built by tools/make_help.py. Nothing leaves the
// computer: the index comes with the add-in's own files and the search runs here.
import { h, ed, toast, unsaved, askUnsaved } from './util.js?v=0.17.15.20261225000500';
import { modelCheckBox } from './modelcheck.js?v=0.17.15.20261225000500';
import { VERSION } from './app.js?v=0.17.15.20261225000500';

let INDEX = null;
async function index() {
  if (!INDEX) {
    const res = await fetch('data/help.json?v=0.17.15.20261225000500');
    if (!res.ok) throw new Error('the help index is missing from the add-in\'s files');
    INDEX = (await res.json()).items.map((x) => ({ ...x, hay: norm(`${x.title} ${x.kw || ''} ${x.text.slice(0, 400)} ${x.sheet || ''} ${x.screenLabel || ''}`), t: norm(x.title) }));
  }
  return INDEX;
}

const STOP = new Set(['a', 'an', 'the', 'to', 'of', 'in', 'on', 'for', 'and', 'or', 'how', 'do', 'i', 'can', 'my', 'is', 'what', 'where', 'with', 'it', 'me', 'we']);
const norm = (s) => String(s || '').toLowerCase().replace(/ - /g, ' ').replace(/\badd-in(s?)\b/g, 'addin$1').replace(/[’']/g, '').replace(/[^a-z0-9]+/g, ' ').trim();
const stem = (w) => (w.length > 4 ? w.replace(/ies$/, 'y').replace(/(ing|ed)$/, '').replace(/([sxz]|ch|sh)es$/, '$1').replace(/s$/, '').replace(/e$/, '') : w.replace(/s$/, ''));
const KIND_RANK = { 'How to': 3, Screen: 2, Sheet: 1, Guide: 0 };

/** The entries that match the words typed, best first. */
export function search(items, q) {
  const words = norm(q).split(' ').filter((w) => w && !STOP.has(w));
  if (!words.length) return [];
  const phrase = words.join(' ');
  return items.map((x) => {
    let score = 0, hits = 0;
    for (const w of words) {
      const s = stem(w);
      const inT = x.t.split(' ').some((tw) => stem(tw) === s || tw.startsWith(w));
      const inH = inT || x.hay.split(' ').some((hw) => stem(hw) === s || (w.length > 3 && hw.startsWith(w)));
      if (inT) score += 3; if (inH) { score += 1; hits++; }
    }
    if (!hits) return null;
    if (hits === words.length) score += 4;              // every word found
    const tw = x.t.split(' ').filter((w) => !STOP.has(w)).join(' ');
    if (tw === phrase) score += 10;                      // the title, word for word
    else if (tw.includes(phrase)) score += 6;            // the words as typed, in the title
    else if (x.hay.includes(phrase)) score += 3;
    return { x, score: score + KIND_RANK[x.kind] * 1.5, sure: score >= words.length * 2 };
  }).filter(Boolean).sort((a, b) => b.score - a.score).filter((r, i, all) => r.sure || (!all.some((y) => y.sure) && i < 4)).slice(0, 12).map((r) => r.x);   // no sure match: the best few, rather than nothing (X1-062)
}

/** Open Help over the current screen. ctx: { go(screenKey), store, screen (the key shown now), inExcel }. */
/** About TransitionSuite (Tim, 4 Dec 2026): who made it, the versions, and whose copy it is (the Hub's very hidden About sheet). */
function about(ctx) {
  const n = (ctx.store && ctx.store.names) || {};
  const lic = String(n.TS_Licensee || '').trim();
  const row = (k, v) => (v ? h('div', { style: { display: 'flex', gap: '8px' } }, h('span.muted', { style: { minWidth: '110px' } }, k), h('span', v)) : null);
  return h('details', { style: { marginTop: '14px', borderTop: '1px solid var(--line)', paddingTop: '10px' } },
    h('summary.small', { style: { cursor: 'pointer', color: 'var(--navy)', fontWeight: 600 } }, 'About TransitionSuite'),
    h('div.small', { style: { display: 'flex', flexDirection: 'column', gap: '4px', marginTop: '8px' } },
      row('Made by', 'Whisper Consulting LLC'),
      row('Panel', 'Version ' + VERSION),
      row('Runs from', location.host + location.pathname.replace(/[^/]*$/, '')),   // which copy of the add-in this is: a test copy can carry the same version (STB-008)
      row('Workbook', n.TS_Version ? `Version ${n.TS_Version}${n.TS_Build ? ' · build ' + n.TS_Build : ''}` : 'A Hub from before the build stamp'),
      row(lic.startsWith('Demo') ? 'Copy' : 'Licensed to', lic && lic !== '-' ? lic : ''),
      h('div.muted', { style: { marginTop: '6px' } }, ed('You may add your own columns to the right of a table (under "Your columns") and your own sheets after ▸ YOUR SHEETS, and change dropdown lists, formatting and input cells. Changing TransitionSuite\'s own formulas, headings, columns or rows is not covered by support until it is put back.')),
      modelCheckBox(ctx.store, ctx.inExcel),
      h('div.muted', { style: { marginTop: '6px' } }, ed('© 2026 Whisper Consulting LLC. All rights reserved. TransitionSuite is licensed, not sold: use it for the licensed programme as your licence agreement allows.'))));
}

export async function openHelp(ctx) {
  document.querySelector('.modal-back')?.remove();
  let items = [];
  try { items = await index(); } catch (e) { toast('Help could not open: ' + e.message, true); return; }
  // the list takes the room left over, so About and the version stay in view on a short screen (Tim, 14 Dec 2026)
  const list = h('div', { role: 'list', style: { display: 'flex', flexDirection: 'column', gap: '8px', marginTop: '12px', flex: '1 1 auto', minHeight: '120px', overflowY: 'auto' } });
  const box = h('input', { type: 'search', placeholder: ed('What do you want to do? For example: process a date change'), 'aria-label': 'Search help', style: { width: '100%', fontSize: '15px', padding: '8px 10px' } });
  const from = document.activeElement, close = () => { back.remove(); if (from && from.isConnected) from.focus(); };
  const goScreen = async (k) => {
    if (unsaved().length) {   // Help opens over a form: what is typed there is asked about first (XF-025)
      if (!(await askUnsaved('If you go on, what you typed on this screen is lost.'))) { close(); return; }
    }
    close(); ctx.go(k);
  };
  const goSheet = (sheet) => { close(); ctx.store.showRange(ed(sheet), 'A1').then(() => toast(`${ed(sheet)} is open in the workbook.`)).catch((e) => toast(e.message, true)); };
  // a long guide step shows its start, with the rest one click away (X1-067)
  const textOf = (x) => {
    const long = x.text.length > 420, st = { style: { margin: '4px 0 6px' } };
    if (!long) return h('div.small', st, ed(x.text));
    const el = h('div.small', st, ed(x.text.slice(0, 400).replace(/\s+\S*$/, '')) + '… ', h('button.link-btn', { type: 'button', onclick: () => el.replaceChildren(ed(x.text)) }, 'Show the whole step'));
    return el;
  };
  const card = (x) => h('div.card', { role: 'listitem', style: { padding: '10px 12px' } },
    h('div', { style: { display: 'flex', gap: '8px', alignItems: 'baseline', flexWrap: 'wrap' } },
      h('span.pill', { style: { fontSize: '10px', fontWeight: 700, letterSpacing: '.5px', background: 'var(--selected)', color: 'var(--navy)', borderRadius: '999px', padding: '2px 8px' } }, x.kind.toUpperCase()),
      h('b', ed(x.title))),
    textOf(x),
    h('div', { style: { display: 'flex', gap: '8px', flexWrap: 'wrap' } },
      x.screen ? h('button.btn', { type: 'button', onclick: () => goScreen(x.screen) }, `Open ${ed(x.screenLabel || x.title)} ▸`) : null,
      x.sheet && ctx.inExcel ? h('button.btn', { type: 'button', onclick: () => goSheet(x.sheet) }, `Go to the ${ed(x.sheet)} sheet ▸`) : null,
      x.sheet && !ctx.inExcel ? h('span.small.muted', `Sheet: ${ed(x.sheet)}`) : null,
      x.guide ? h('span.small.muted', `In the guide "${ed(x.guide)}"`) : null));
  const here = () => items.filter((x) => x.kind === 'How to' && x.screen === ctx.screen);
  const show = () => {
    const q = box.value.trim();
    const res = q ? search(items, q) : here();
    list.replaceChildren(...[
      q ? null : h('div.small.muted', res.length ? 'On this screen:' : 'Type a few words about what you want to do.'),
      ...(res.length ? res.map(card) : q ? [h('p.small', 'Nothing found. Try other words, for example "exit date", "invoice" or "report".')] : [])].filter(Boolean));
  };
  let t = null;
  box.addEventListener('input', () => { clearTimeout(t); t = setTimeout(show, 120); });
  const back = h('div.modal-back', { style: { padding: '16px' }, onclick: (e) => { if (e.target === back) close(); } },
    h('div.modal', { role: 'dialog', 'aria-modal': 'true', 'aria-label': 'Help', style: { maxWidth: '720px', width: '100%', maxHeight: 'calc(100vh - 32px)', overflowY: 'auto' } },
      h('div', { style: { display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '8px' } },
        h('h2', { style: { margin: 0 } }, 'Help'), h('button.btn', { type: 'button', onclick: close }, 'Close')),
      h('p.small.muted', 'Search the Hub: how to do something, the panel screens, the sheets and the guides.'),
      box, list, about(ctx)));
  back.addEventListener('keydown', (e) => { if (e.key === 'Escape') close(); });
  document.body.appendChild(back);
  show(); box.focus();
}
