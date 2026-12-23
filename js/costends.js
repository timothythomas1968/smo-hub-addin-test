// One-off cost lines whose Spend to month has passed with some of the estimate not spent (Tim, 23 Dec 2026). The forecast keeps the
// unspent amount until the programme office says what happened, so the figures are never quietly too low. This says so and does it.
import { h, toast, fmtMoney, fmtMonth, dateBox, isoToSerial, dateProblem, fromSerial, toSerial, plural, ed } from './util.js?v=0.17.9.20261223183246';
import { endedCosts } from './findata.js?v=0.17.9.20261223183246';

const T = 'tblCostLines';
const first = (s) => { const d = fromSerial(s); return toSerial(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), 1))); };
const sum = (list) => list.reduce((a, x) => a + x.left * x.rate, 0);

/** The banner on Finance and Home; null when there is nothing to settle, or for a lead. */
export function costEndsBanner(ctx) {
  const list = ctx.connected ? [] : endedCosts(ctx.store); if (!list.length) return null;
  const sym = ctx.store.names.CcySym || '';
  return h('div.banner.warn', { style: { marginBottom: '12px' } }, h('span', { style: { flex: '1 1 320px' } }, `${plural(list.length, 'one-off cost line')} ${list.length === 1 ? 'has' : 'have'} passed the end of ${list.length === 1 ? 'its' : 'their'} spend period with ${fmtMoney(Math.round(sum(list)), sym)} not spent. The forecast still includes it.`),
    h('button.btn.btn-sm', { type: 'button', onclick: () => openCostEnds(ctx) }, 'Say what happened'));
}

export function openCostEnds(ctx) {
  const { store } = ctx, RD = Number(store.names.RD) || 0;
  document.querySelector('.modal-back')?.remove();
  const box = h('div', { style: { maxHeight: '60vh', overflowY: 'auto', padding: '0 3px' } });
  const back = h('div.modal-back', h('div.modal', { role: 'dialog', 'aria-modal': 'true', 'aria-label': 'Cost lines past the end of spending', style: { maxWidth: '640px' } },
    h('h2', 'Cost lines past the end of spending'),
    h('p', 'These lines have reached their last month of spend, and less has been spent than estimated. The forecast keeps the difference until you say what happened to it. Choose one answer for each line.'),
    h('ul', { style: { margin: '0 0 10px 18px', padding: 0 } },
      h('li', h('b', 'Still spending'), ': give the new last month. The rest is spread over the months to come.'),
      h('li', h('b', 'Finished'), ': the forecast becomes what was spent.'),
      h('li', h('b', 'Costs missing'), ': type them in their month on the sheet. This list then clears by itself.')),
    box, h('div', { style: { display: 'flex', justifyContent: 'flex-end', marginTop: '12px' } }, h('button.btn', { type: 'button', 'data-close': '', onclick: () => close() }, 'Close'))));
  let changed = false;
  const close = () => { back.remove(); if (changed) ctx.rerender(); };
  back.addEventListener('keydown', (e) => { if (e.key === 'Escape') close(); });
  const save = async (x, ch, said, btn) => {
    btn.disabled = true;
    try { await store.save(T, x.r.i, ch); changed = true; toast(said); draw(); } catch (e) { btn.disabled = false; toast('Could not save: ' + (e.message || e), true); }
  };
  const draw = () => {
    const list = endedCosts(store);
    box.replaceChildren(...(list.length ? list.map((x) => {
      const ccy = x.r.get('Currency') || '', m = (v) => `${ccy} ${Math.round(v).toLocaleString('en-GB')}`, name = x.r.get('Description');
      const date = dateBox('', { 'aria-label': `New last month of spend for ${name}` });
      const later = h('button.btn.btn-sm', { type: 'button', onclick: () => {
        if (date.bad) { toast(dateProblem(date.typed), true); return; }
        const v = isoToSerial(date.value);
        if (!v || first(v) <= first(RD)) { toast(`Pick a month after ${fmtMonth(RD)}`, true); return; }
        save(x, { 'Spend to': first(v) }, `${name}: spending now runs to ${fmtMonth(v)}`, later);
      } }, 'Still spending: move Spend to');
      const done = h('button.btn.btn-sm', { type: 'button', onclick: () => save(x, { 'Best estimate': x.act }, `${name}: finished at ${m(x.act)}`, done) }, `Finished at ${m(x.act)}`);
      return h('div', { 'data-line': x.r.get('Cost line ID') || '', style: { borderTop: '1px solid var(--line-soft)', padding: '10px 0' } },
        h('div', h('b', name), h('span.small.muted', ` · ${x.r.get('Workstream') || ''}`)),
        h('div.small', `Estimate ${m(x.best)} · spent ${m(x.act)} · not spent ${m(x.left)} · Spend to was ${fmtMonth(x.to)}`),
        h('div', { style: { display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center', marginTop: '6px' } }, h('span.small', 'New last month'), date, later, done,
          h('button.link-btn', { type: 'button', onclick: () => { close(); store.show(T, x.r.i).catch((e) => toast(e.message, true)); } }, 'Costs missing: open the sheet ›')));
    }) : [h('p', { style: { fontWeight: 600 } }, 'Nothing left to settle. The forecast is up to date.')]));
  };
  draw(); document.body.appendChild(back); (box.querySelector('input') || back.querySelector('[data-close]')).focus();
}
