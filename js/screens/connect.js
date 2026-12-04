// Connected level (build waves P8), the programme office's screen: connect to the programme's SharePoint site, publish the
// Hub for the leads' Teams tab and web page, and take in what they send. Nothing here is needed at Levels 1 and 2.
import { h, toast, plural, theTeam } from '../util.js?v=0.13.1.20261204200242';
import { connectConfig, saveConnectConfig, publish, inbox, publishDue } from '../connected.js?v=0.13.1.20261204200242';
import { openReportImport } from '../wrimport.js?v=0.13.1.20261204200242';

const ui = { subs: null, loading: false, error: '', busy: false };

const pageAddress = (cfg) => {
  const u = new URL('connected.html', location.href);
  u.search = new URLSearchParams({ tenant: cfg.tenant || '', client: cfg.client || '', site: cfg.site || '' });
  return u.href;
};

export default {
  tables: ['tblChange', 'tblWorkstreams'],
  render(ctx) {
    const { store } = ctx;
    const cfg = connectConfig(store);
    const ready = !!(cfg.tenant && cfg.client && cfg.site);
    const last = store.src.getSetting('connected-last');
    const box = (k, label, ph) => h('div.field', h('label.field-label', { for: 'cn-' + k }, label), h('input', { id: 'cn-' + k, type: 'text', value: cfg[k] || '', placeholder: ph }));

    const save = async () => {
      const v = Object.fromEntries(['tenant', 'client', 'site'].map((k) => [k, document.getElementById('cn-' + k).value.trim()]));
      if (v.site && !/^https:\/\/[^/]+\.sharepoint\.com\/sites\//i.test(v.site)) { toast('The site address looks like https://yourcompany.sharepoint.com/sites/YourProgramme', true); return; }
      await saveConnectConfig(store, v); ui.subs = null; toast('Saved'); ctx.rerender();
    };
    const doPublish = async (btn) => {
      btn.disabled = true; btn.textContent = 'Publishing…';
      try { const r = await publish(store); toast(`Published: ${plural(r.parts, 'part')}${r.removed ? `, ${r.removed} older removed` : ''}. Leads see it the next time they open their tab.`); }
      catch (e) { toast('Could not publish: ' + (e.message || e), true); }
      ctx.rerender();
    };
    const check = async () => {
      ui.loading = true; ui.error = ''; ctx.rerender();
      try { ui.subs = await inbox(store); } catch (e) { ui.error = e.message || String(e); ui.subs = null; }
      ui.loading = false; ctx.rerender();
    };
    // One button (Tim, 4 Dec 2026): Import reports lists what leads sent (and report files), and brings in what you tick.
    const subsCard = () => {
      if (!ready) return h('p.small.muted', 'Connect to the site first.');
      if (ui.loading) return h('div.loading', h('div.spinner'), 'Reading the submissions…');
      const subs = ui.subs || [];
      const nRep = subs.filter((s) => s.kind === 'report').length, nCr = subs.filter((s) => s.kind === 'cr').length;
      return h('div', { style: { display: 'flex', flexDirection: 'column', gap: '8px' } },
        ui.error ? h('div.banner.warn', 'Could not read the submissions: ' + ui.error) : null,
        ui.subs ? h('p.small', subs.length ? `Waiting: ${[nRep && plural(nRep, 'report'), nCr && plural(nCr, 'change request')].filter(Boolean).join(' and ')}.` : 'Nothing waiting just now.') : null,
        h('div', h('button.btn.btn-primary', { type: 'button', onclick: () => openReportImport(ctx, () => { ui.subs = null; }) }, 'Import reports')));
    };
    if (ready && !ui.subs && !ui.loading && !ui.error) setTimeout(check, 0);

    return h('div.page',
      h('div.page-head', h('div', h('h1', 'Connected level'),
        h('p.lede', `For programmes on Microsoft 365 with Teams. ${theTeam()} publishes the Hub to the programme's SharePoint site; leads open their Teams tab or the web page to see the executive summary and Finance, send their workstream report and request changes. What they send waits here until you take it in.`))),
      h('div', { style: { display: 'flex', gap: '16px', flexWrap: 'wrap', alignItems: 'flex-start' } },
        h('section.card', { style: { flex: '1 1 320px', minWidth: 0 } }, h('h2.cap', '1. The programme site'),
          h('p.small.muted', 'Client IT sets these up once (docs/CONNECTED-SETUP.md): an app registration with Sites.Selected, the site, and the two lists. None of them is secret.'),
          box('tenant', 'Tenant ID', 'e.g. 1b2c3d4e-…'), box('client', 'Application (client) ID', 'e.g. 9f8e7d6c-…'), box('site', 'SharePoint site address', 'https://yourcompany.sharepoint.com/sites/Programme'),
          h('button.btn.btn-primary', { type: 'button', onclick: save }, 'Save'),
          ready ? h('div.small', { style: { marginTop: '10px' } }, h('b', 'The leads\' web page: '), h('span', { style: { wordBreak: 'break-all', userSelect: 'all' } }, pageAddress(cfg)),
            h('div.small.muted', 'Send it to the leads, or add the Teams app (tools/build_teams.py), which opens the same page in a tab.')) : null),
        h('section.card', { style: { flex: '1 1 320px', minWidth: 0 } }, h('h2.cap', '2. Publish the Hub'),
          h('p.small.muted', 'Leads see the Hub as it was when you last published. With automatic publishing on, the panel publishes by itself when you set a new reporting date, after you take in reports and requests, and when you open the Hub if the last publish is more than a day old. Publish now publishes straight away.'),
          h('label.small', { style: { display: 'flex', gap: '8px', alignItems: 'center', margin: '6px 0' } },
            h('input.cb-plain', { type: 'checkbox', checked: cfg.auto !== false || null, onchange: async (e) => { await saveConnectConfig(store, Object.assign({}, cfg, { auto: e.target.checked })); toast(e.target.checked ? 'Automatic publishing on' : 'Automatic publishing off: use Publish now'); ctx.rerender(); } }),
            'Publish automatically'),
          publishDue(store) ? h('p.small', { style: { color: 'var(--amber-ink, #7A4A00)' } }, `A publish is due (${publishDue(store).reason}) but needed you to sign in${publishDue(store).error ? ` (${publishDue(store).error})` : ''}. Choose Publish now.`) : null,
          last && last.at ? h('p.small', `Last published ${String(last.at).slice(0, 16).replace('T', ' ')} (${plural(last.parts || 1, 'part')}).`) : h('p.small', 'Not published yet.'),
          h('button.btn.btn-primary', { type: 'button', disabled: !ready, onclick: (e) => doPublish(e.currentTarget) }, 'Publish now')),
        h('section.card', { style: { flex: '2 1 420px', minWidth: 0 } }, h('h2.cap', '3. What leads have sent'),
          h('p.small.muted', 'Import reports shows what leads sent and brings in what you tick: reports go into their workstream\'s section on Workstream Reports (their new risks, issues and decisions into RAID as New), change requests into Change Requests as New. The same button on Workstream Reports does the same, and takes report files too.'),
          subsCard())));
  }
};
