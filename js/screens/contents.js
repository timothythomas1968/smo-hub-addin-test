// Contents: every sheet in the Hub, opened from here, with what the tab colours mean (Tim, 8 Dec 2026: every tab shows).
import { h, toast, ed } from '../util.js?v=0.17.13.20261224174059';
import { GROUPS, isOff, TAB_COLOURS } from '../tabs.js?v=0.17.13.20261224174059';

export default {
  tables: [],
  render(ctx) {
    const { store } = ctx;
    const open = (sheet) => store.showRange(ed(sheet), 'A1').then(() => toast(`${ed(sheet)} is open in the workbook.`)).catch((e) => toast(e.message, true));
    const key = (c, text) => h('span.small', { style: { display: 'inline-flex', gap: '6px', alignItems: 'center' } }, h('span', { style: { width: '22px', height: '6px', borderRadius: '2px', background: c, display: 'inline-block' } }), text);
    return h('div.page',
      h('div.page-head', h('div', h('h1', 'Contents'),
        h('p.lede', 'Every sheet in the Hub. Select one to open it in the workbook.'))),
      h('section.card', { style: { display: 'flex', gap: '8px 22px', alignItems: 'center', flexWrap: 'wrap' } },
        h('b', 'Tab colours'), key(TAB_COLOURS.main, 'Navy: used in every reporting cycle'), key(TAB_COLOURS.more, 'Blue: registers and logs, used when needed'), key(TAB_COLOURS.setup, 'Grey: set-up, rarely needed')),
      GROUPS.map(([g, items]) => h('section.card',
        h('h2.cap', g),
        h('div', items.map(([sheet, what]) => {
          const off = isOff(store, sheet);
          return h('div', { style: { display: 'flex', gap: '12px', alignItems: 'baseline', padding: '7px 0', borderTop: '1px solid var(--line-soft)' } },
            h('button.drill', { type: 'button', style: { minWidth: '210px', textAlign: 'left' }, onclick: () => open(sheet) }, ed(sheet)),
            h('span.small', { style: { color: off ? 'var(--muted)' : null, flex: '1 1 auto' } }, ed(what)),
            off ? h('span.chip', 'Not in use') : null);
        })))));
  }
};
