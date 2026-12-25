// The programme office's comments under report sections, and publishing them (Tim, 8 Dec 2026).
// Used by the executive summary ('exec-comm') and Finance ('fin-comm'). A comment is kept in the Hub's panel settings, per
// reporting date and section. In Excel it is a box under the section; in Teams and on the leads' web page (ctx.connected) it
// is read-only text, as last published. With the Connected level set up, the screen also has a Publish button, and when
// automatic publishing is on, a typed comment publishes by itself a short while after the typing stops.
import { h, toast, ed, team } from './util.js?v=0.17.19.20261225132510';
import * as C from './connected.js?v=0.17.19.20261225132510';

export const PUBLISH_DELAY = 20000;   // ms after the last keystroke
let pubTimer = null;

/** The comments kept under `key` for the reporting date `rd`: {section: text}. */
export function commentsFor(store, key, rd) { const all = store.src.getSetting(key) || {}; return all[String(rd)] || {}; }

/** A comment for one section: a box in Excel, read-only text in Teams and on the web page (null when there is none). */
export function commentBox(ctx, key, section, opts = {}) {
  const { store } = ctx, rd = String(store.names.RD);
  const text = commentsFor(store, key, rd)[section] || '';
  if (ctx.connected) {
    return text ? h('p.small.sec-comm', { style: { marginTop: '8px', borderLeft: '3px solid var(--navy)', paddingLeft: '8px', whiteSpace: 'pre-wrap' } },
      h('b', `${team()} comment: `), text) : null;
  }
  const box = h(`textarea.${opts.cls || 'sec-comm'}`, { rows: 2, 'aria-label': `${team()} comment: ${opts.label || section}`,
    placeholder: ed(opts.placeholder || `${team()} comment: the "so what" for this section (optional)`), style: { width: '100%', marginTop: '8px', fontSize: '12px' } });
  box.value = text;
  let t = null;
  const keep = async () => {
      const all = store.src.getSetting(key) || {};
      all[rd] = { ...(all[rd] || {}), [section]: box.value };
      await store.src.setSetting(key, all);
      commentTyped(store);
  };
  // saved half a second after typing stops, or at once on leaving the box, so Preview PDF always has it (P2-168)
  box.addEventListener('input', () => { clearTimeout(t); t = setTimeout(() => { t = null; keep(); }, 500); });
  box.addEventListener('blur', () => { if (t) { clearTimeout(t); t = null; keep(); } });
  return box;
}

/** After a comment is saved: publish a short while later when automatic publishing is on. */
export function commentTyped(store) {
  if (!C.autoOn(C.connectConfig(store))) return;
  clearTimeout(pubTimer);
  pubTimer = setTimeout(() => { pubTimer = null; C.autoPublish(store, 'a comment was typed').then((r) => { if (r && r.published) toast('Comments published to Teams and the web page.'); }); }, window.__publishDelay || PUBLISH_DELAY);   // the tests shorten the wait
}

/** The Publish button and when it was last published: only in the Hub (not in Teams) and only when the Connected level is set up. */
export function publishBar(ctx) {
  const { store } = ctx;
  if (ctx.connected || !C.isSetUp(C.connectConfig(store))) return null;
  const last = C.lastPublished(store), due = C.publishDue(store);
  const when = last ? new Date(last.at) : null;
  const note = when && !isNaN(when) ? `Last published ${when.toLocaleDateString()} at ${String(when.getHours()).padStart(2, '0')}:${String(when.getMinutes()).padStart(2, '0')}.` : 'Not published yet.';
  const btn = h('button.btn.btn-sm.publish-now', { type: 'button', title: 'Publish the Hub, with these comments, for Teams and the leads\' web page' }, 'Publish to Teams');
  btn.addEventListener('click', async () => {
    clearTimeout(pubTimer); pubTimer = null;
    if (!(await C.okToPublish(store))) return;
    btn.disabled = true; btn.textContent = 'Publishing…';
    try { const r = await C.publish(store); toast(`Published (${r.parts} part${r.parts === 1 ? '' : 's'}). Teams and the web page show it now.`); }
    catch (e) { toast('Could not publish: ' + (e.message || e), true); }
    ctx.rerender();
  });
  return h('div.publish-bar.no-print', { style: { display: 'flex', gap: '10px', alignItems: 'center', flexWrap: 'wrap', margin: '0 0 12px' } }, btn,
    h('span.small.muted', { title: C.AUTO_HELP }, note + (due ? ' A publish is due.' : '') + (C.autoOn(C.connectConfig(store)) ? ' Comments publish by themselves shortly after you type them.' : ' Automatic publishing is off.')));
}
