// Connected level (build waves P8), the programme office's screen: connect to the programme's SharePoint site, publish the
// Hub for the leads' Teams tab and web page, and take in what they send. Nothing here is needed at Levels 1 and 2.
import { h, toast, plural, theTeam, fmtDate, localSerial, ed, askYes } from '../util.js?v=0.17.21.20261226020908';
import { okToPublish, notLive, connectConfig, saveConnectConfig, publish, inbox, applyStatusUpdates, publishDue, leadsPage, wsLeads, linkEmail, AUTO_HELP, signedInAs, switchAccount, fromInstall, fromLeadsAddress, siteAddress, settingsFromHub, PUBLISH_PARTS, publishParts } from '../connected.js?v=0.17.21.20261226020908';
import { openReportImport } from '../wrimport.js?v=0.17.21.20261226020908';

const ui = { subs: null, loading: false, error: '', busy: false, checked: 0 };
// a time where the reader is, not in UTC
const when = (iso) => { const d = new Date(iso); return isNaN(d) ? String(iso) : `${fmtDate(localSerial(d))} at ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`; };


// An address shown in a box, and a function that copies it (the clipboard can be blocked in the panel: then select it).
function linkBox(url, tag = 'span.lp-url') {
  const link = h(tag, { style: { wordBreak: 'break-all', userSelect: 'all', display: 'block', background: 'var(--input)', border: '1px solid var(--line)', borderRadius: '6px', padding: '6px 8px', margin: '6px 0' } }, url);
  const copy = async () => {
    try { await navigator.clipboard.writeText(url); toast('Link copied'); return; } catch (e) { /* select and copy instead */ }
    const r = document.createRange(); r.selectNodeContents(link); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
    try { toast(document.execCommand('copy') ? 'Link copied' : 'Link selected: press Ctrl+C (Cmd+C on a Mac) to copy it'); } catch (e) { toast('Link selected: press Ctrl+C (Cmd+C on a Mac) to copy it'); }
  };
  return [link, copy];
}

// The link for one workstream (Tim, 14 Dec 2026): pick the workstream, and its own link shows, with Copy and Email it.
// The page then opens on that workstream. In Teams there is no link: the tab finds the workstream from People, by name.
function wsLink(ctx) {
  const { store } = ctx;
  const list = wsLeads(store);
  if (!list.length) return null;
  const out = h('div', { style: { marginTop: '8px' } });
  const pick = h('select', { id: 'ws-link', 'aria-label': 'Workstream for the link' }, h('option', { value: '' }, 'Choose a workstream…'),
    list.map((w) => h('option', { value: w.code }, `${w.name} (${w.code})`)));
  const show = () => {
    const w = list.find((x) => x.code === pick.value);
    if (!w) { out.replaceChildren(); return; }
    const url = leadsPage(store, w.code);
    const [subj, body] = linkEmail(store, w);
    const [link, copy] = linkBox(url, 'span.ws-url');
    out.replaceChildren(link,
      h('div', { style: { display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center' } },
        h('button.btn.btn-sm', { type: 'button', onclick: copy }, 'Copy'),
        h('a.btn.btn-sm', { href: `mailto:${encodeURIComponent(w.email)}?subject=${encodeURIComponent(subj)}&body=${encodeURIComponent(body)}`, target: '_blank', rel: 'noopener', style: { textDecoration: 'none' } }, 'Email it'),
        h('span.small.muted', w.lead ? `To ${w.lead}${w.email ? '' : ' (no email on People yet: add it, or type it in the email)'}` : 'No lead named for this workstream yet')));
  };
  pick.addEventListener('change', show);
  return h('div', { style: { marginTop: '12px', paddingTop: '10px', borderTop: '1px solid var(--line-soft)' } },
    h('label.field-label', { for: 'ws-link' }, 'A link for one workstream'),
    h('div.small.muted', { style: { margin: '0 0 6px' } }, 'The page opens on that workstream. Choose one to see its link.'),
    pick, out,
    h('div.small.muted', { style: { marginTop: '8px' } }, 'In Teams there is no link: the tab opens on the workstream the person leads on People, so their name there must match their Microsoft 365 name exactly.'));
}

export default {
  tables: ['tblChange', 'tblWorkstreams', 'tblPeople'],
  render(ctx) {
    const { store } = ctx;
    const cfg = connectConfig(store);
    const ready = !!(cfg.tenant && cfg.client && cfg.site);
    const last = store.src.getSetting('connected-last');
    const inst = fromInstall(store);
    // where each comes from (Tim, 9 Dec 2026); pasting the leads' web page address from an earlier Hub into any box fills all three
    const fill = (v) => ['tenant', 'client', 'site'].forEach((k) => { if (v[k]) document.getElementById('cn-' + k).value = v[k]; });
    const box = (k, label, ph, where) => h('div.field', h('label.field-label', { for: 'cn-' + k }, label),
      h('input', { id: 'cn-' + k, type: 'text', value: cfg[k] || '', placeholder: ph,
        oninput: (e) => { const v = fromLeadsAddress(e.target.value); if (v) { fill(v); toast('Filled in from the leads\' web page address'); } } }),
      h('div.small.muted', { style: { marginTop: '2px' } }, inst.includes(k) ? 'Set when your copy of the add-in was installed. ' : '', where));
    const fromFile = () => {
      const inp = h('input', { type: 'file', accept: '.xlsx', style: { display: 'none' } });
      inp.onchange = async () => {
        const f = inp.files && inp.files[0]; if (!f) return;
        try {
          const v = await settingsFromHub(f);
          if (!v) { toast(`No Connected level settings in ${f.name}. Type them in, or paste the leads' web page address.`, true); return; }
          await saveConnectConfig(store, Object.assign({}, cfg.off ? {} : cfg, { tenant: v.tenant || cfg.tenant || '', client: v.client || cfg.client || '', site: v.site || cfg.site || '' }, v.auto === false ? { auto: false } : {}));
          ui.subs = null; toast(`Copied from ${f.name} and saved`); ctx.rerender();
        } catch (e) { toast('Could not read that file: ' + (e.message || e), true); }
        finally { inp.remove(); }
      };
      document.body.appendChild(inp); inp.click();
    };

    const save = async () => {
      const v = Object.fromEntries(['tenant', 'client', 'site'].map((k) => [k, document.getElementById('cn-' + k).value.trim()]));
      const typedSite = v.site.replace(/[?#].*$/, '').replace(/\/+$/, ''); let sub = false;
      if (v.site) { const s = siteAddress(v.site); sub = !!s && /\/(sites|teams)\/[^/]+\/(?!SitePages|Shared%20Documents|Shared Documents|Lists|_layouts|Forms)[^/]+/i.test(typedSite); if (!s) { toast('The site address looks like https://yourcompany.sharepoint.com/sites/YourProject (or /teams/YourProject)', true); return; } v.site = s; }
      const GUID = /^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;
      if (!v.tenant && !v.client && !v.site) {   // all three cleared: the way to disconnect (XF-010)
        if (!cfg.tenant && !cfg.client && !cfg.site) { toast('Fill in the three boxes first', true); return; }
        if (!(await askYes('Disconnect this Hub?', 'The three boxes are empty. This Hub stops publishing, and leads keep seeing the last published copy. You can fill the boxes in again at any time.', 'Disconnect'))) { ctx.rerender(); return; }
        await saveConnectConfig(store, { off: true, auto: false }); ui.subs = null; toast('Disconnected'); ctx.rerender(); return;
      }
      for (const [k, l] of [['tenant', 'Tenant ID'], ['client', 'Application (client) ID']]) if (v[k] && !GUID.test(v[k])) { toast(`The ${l} is 32 letters and numbers in five groups, like 1b2c3d4e-0000-0000-0000-000000000000. Copy it again from the Entra admin center.`, true); return; }
      const gaps = [['tenant', 'Tenant ID'], ['client', 'Application (client) ID'], ['site', 'SharePoint site address']].filter(([k]) => !v[k]).map(([, l]) => l);
      if (gaps.length) { toast(`Still empty: ${gaps.join(' and ')}. All three are needed.`, true); return; }
      if (v.tenant.toLowerCase() === v.client.toLowerCase()) { toast('The Tenant ID and the Application (client) ID are the same. They are two different numbers: check which one is in the wrong box.', true); return; }
      if (sub) toast(`Saved. The address was cut back to the site, ${v.site}: TransitionSuite publishes to a site, not a sub-site or a page. If your lists are on a sub-site, ask your IT to put them on the site itself.`);
      await saveConnectConfig(store, Object.assign({}, v, cfg.auto === false ? { auto: false } : {})); ui.subs = null; if (!sub) toast('Saved'); ctx.rerender();
    };
    const doPublish = async (btn) => {
      if (!(await okToPublish(store))) return;
      btn.disabled = true; btn.textContent = 'Publishing…';
      ui.pubErr = '';
      try { const r = await publish(store); toast(`Published: ${plural(r.parts, 'part')}${r.removed ? `, ${r.removed} older removed` : ''}. Leads see it the next time they open their tab.`); }
      catch (e) { ui.pubErr = String(e.message || e); toast('Could not publish: ' + ui.pubErr, true); }
      ctx.rerender();
    };
    // Sign in as someone else (Tim, 14 Dec 2026): the panel signs in by itself with the account Excel or the browser
    // remembers, which may be a lead's after trying the leads' page; this shows Microsoft's account picker instead.
    const doSwitch = async (e) => {
      e.preventDefault();
      try { const who = await switchAccount(store); ui.pubErr = ''; toast(who ? `Signed in as ${who}.` : 'Signed in.'); }
      catch (err) { toast('Could not sign in: ' + (err.message || err), true); }
      ctx.rerender();
    };
    const whoLine = () => {
      const who = signedInAs();
      return h('p.small', who ? `Signed in as ${who}. ` : 'The panel signs in by itself with the account Excel or your browser is signed in with. ',
        h('a', { href: '#', id: 'switch-account', title: 'Choose which Microsoft 365 account the panel uses. Publish as an owner of the programme site.', onclick: doSwitch }, 'Sign in as someone else'));
    };
    // read by itself only where the panel is already signed in, or can sign in without a window: a sign-in window opens only from a button (XF-001)
    const check = async () => {
      ui.loading = true; ui.error = ''; ctx.rerender();
      try {
        ui.subs = await inbox(store, { quiet: true });
        if (!ui.subs) { ui.checked = Date.now(); ui.loading = false; ui.needSignIn = true; ctx.rerender(); return; }
        ui.needSignIn = false;
        if (ui.subs.some((x) => x.kind === 'status')) {   // leads' status updates go straight in (Tim, 14 Dec 2026)
          const r = await applyStatusUpdates(store, ui.subs);
          ui.applied = r.applied.length; ui.refused = r.refused;
          ui.subs = ui.subs.filter((x) => x.kind !== 'status');
        }
      } catch (e) { ui.error = e.message || String(e); ui.subs = null; }
      ui.checked = Date.now();
      ui.loading = false; ctx.rerender();
    };
    // What is waiting is read again whenever this screen is drawn more than 15 seconds after the last check (Tim, 8 Dec 2026: the screen kept saying
    // "Nothing waiting" from a check made before a request was sent). The button opens the list to choose what to bring in.
    const subsCard = () => {
      if (!ready) return h('p.small.muted', 'Connect to the site first.');
      if (ui.loading) return h('div.loading', h('div.spinner'), 'Checking what leads have sent…');
      const subs = ui.subs || [];
      const nRep = subs.filter((s) => s.kind === 'report').length, nCr = subs.filter((s) => s.kind === 'cr').length;
      const nRisk = subs.filter((s) => s.kind === 'raid' && s.body && s.body.type === 'risk').length, nIss = subs.filter((s) => s.kind === 'raid' && !(s.body && s.body.type === 'risk')).length;
      const nOther = subs.length - nRep - nCr - nRisk - nIss;
      const at = ui.checked ? when(new Date(ui.checked).toISOString()) : '';
      return h('div', { style: { display: 'flex', flexDirection: 'column', gap: '8px' } },
        ui.needSignIn && !ui.error ? h('p.small', 'Not checked yet: the panel needs you to sign in. Choose Check for new submissions or Publish now.') : null,
        ui.error ? h('div.banner.warn', `Could not check what leads have sent (${ui.error}). Choose Check for new submissions: it asks you to sign in if that is needed.`) : null,
        ui.subs ? h('p.small', subs.length ? h('b', `Waiting: ${[nRep && plural(nRep, 'report'), nCr && plural(nCr, 'change request'), nRisk && plural(nRisk, 'risk'), nIss && plural(nIss, 'issue'), nOther && plural(nOther, 'other submission')].filter(Boolean).join(', ')}.`) : 'Nothing was waiting', ` when last checked (${at}).`) : null,
        ui.applied ? h('p.small', `${plural(ui.applied, 'status update')} from leads applied to the plans and third parties (logged on the Change log under each lead's name).`) : null,
        ui.refused && ui.refused.length ? h('div.banner.warn', { style: { margin: 0 } }, `${plural(ui.refused.length, 'status update')} refused: ${ui.refused.join('; ')}`) : null,
        h('div', h('button.btn.btn-primary', { type: 'button', onclick: () => openReportImport(ctx, () => { ui.subs = null; ui.checked = 0; }) }, 'Check for new submissions')));
    };
    const stale = !ui.checked || Date.now() - ui.checked > 15000;
    if (ready && stale && !ui.loading) setTimeout(check, 0);

    return h('div.page',
      h('div.page-head', h('div', h('h1', 'Connected level'),
        h('p.lede', `For programmes on Microsoft 365 with Teams. ${theTeam().charAt(0).toUpperCase() + theTeam().slice(1)} publishes the Hub to the programme's SharePoint site; leads open their Teams tab or the web page to see the executive summary (and Finance, if you publish it), send their workstream report and request changes. What they send waits here until you bring it in.`))),
      // four tiles (Tim, 14 Dec 2026): the site, the leads' web page and links, publishing, and what leads have sent
      h('div', { style: { display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(min(440px, 100%), 1fr))', gap: '16px', alignItems: 'start' } },
        h('section.card', { id: 'tile-site', 'data-form': '1', style: { minWidth: 0 } }, h('h2.cap', '1. The programme site'),
          h('p.small.muted', 'Client IT sets these up once (the steps are in your installation guide): an app registration with Sites.Selected, the site, and the two lists. None of them is secret, and they don\'t change from one version of the Hub to the next.'),
          h('div.banner.info', { style: { margin: '8px 0' } }, h('b', 'New version of the Hub? '), 'Copy them from the one you used before, or paste the leads\' web page address from it into any box below.',
            h('div', { style: { marginTop: '6px' } }, h('button.btn.btn-sm', { type: 'button', onclick: fromFile }, 'Copy from an earlier Hub…'))),
          box('tenant', 'Tenant ID', 'e.g. 1b2c3d4e-…', 'Microsoft Entra admin center › Overview: Tenant ID. It is also the Directory (tenant) ID on the app registration\'s Overview.'),
          box('client', 'Application (client) ID', 'e.g. 9f8e7d6c-…', 'Microsoft Entra admin center › App registrations › the TransitionSuite app (for example "TransitionSuite Connected") › Overview: Application (client) ID.'),
          box('site', 'SharePoint site address', 'https://yourcompany.sharepoint.com/sites/YourProject', ed('Open the programme\'s SharePoint site and copy the address up to the site\'s name, e.g.') + ' https://yourcompany.sharepoint.com/sites/YourProject.'),
          h('button.btn.btn-primary', { type: 'button', onclick: save }, 'Save')),
        h('section.card', { id: 'tile-leads', style: { minWidth: 0 } }, h('h2.cap', '2. The leads\' web page'),
          ready ? (() => {
            const [link, copy] = linkBox(leadsPage(store));
            return h('div',
              h('p.small.muted', { style: { margin: 0 } }, 'Leads open this page in a browser to send their report, request changes and update their plans. Or ask your IT team to add the TransitionSuite Teams app, which opens the same page in a tab.'),
              h('div.field-label', { style: { marginTop: '10px' } }, 'The link for everyone'),
              link,
              h('div', h('button.btn.btn-sm', { type: 'button', onclick: copy }, 'Copy')),
              wsLink(ctx));
          })() : h('p.small.muted', 'Fill in and save the programme site first: the address is made from it.')),
        h('section.card', { id: 'tile-publish', style: { minWidth: 0 } }, h('h2.cap', '3. Publish the Hub'),
          h('p.small.muted', { style: { margin: '0 0 6px' } }, 'Leads see the Hub as it was when you last published.'),
          h('div.banner.info', { style: { margin: '0 0 6px' } },
            h('strong', !ready ? 'Not connected yet. ' : cfg.auto !== false && !notLive(store) ? 'Published every 5 minutes. ' : 'Automatic publishing is off. '),
            'With Publish automatically ticked, the Hub is published every 5 minutes for as long as the panel stays open, whenever something has changed since the last publish (nothing is sent when nothing has changed). Keep the panel open: when the Hub is closed, or open without the panel, nothing is published.'),
          h('p.small.muted', { style: { margin: '0 0 6px' } }, 'It also publishes when you open the Hub, when you set a new reporting date, after you bring in reports and requests, and shortly after you type a comment on the executive summary or Finance. It never opens a sign-in window: if you need to sign in, it waits and says a publish is due. In Excel on the web, choose Publish now once each time you open the Hub. Publish now always publishes straight away.'),
          // hover help on the switch (Tim, 9 Dec 2026): what it does, and when
          h('label.small', { title: AUTO_HELP, style: { display: 'flex', gap: '8px', alignItems: 'center', margin: '6px 0' } },
            h('input.cb-plain', { type: 'checkbox', checked: cfg.auto !== false || null, onchange: async (e) => { await saveConnectConfig(store, Object.assign({}, cfg, { auto: e.target.checked })); toast(e.target.checked ? 'Automatic publishing on' : 'Automatic publishing off: use Publish now'); ctx.rerender(); } }),
            'Publish automatically', h('span.help-dot', { role: 'button', tabindex: '0', onkeydown: (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); e.currentTarget.click(); } }, onclick: (e) => { e.preventDefault(); e.stopPropagation(); const b = document.getElementById('auto-help'); if (b) b.hidden = !b.hidden; },   // it explains; it never changes the tick (XF-012)
              title: AUTO_HELP, 'aria-label': AUTO_HELP, style: { display: 'inline-flex', width: '16px', height: '16px', borderRadius: '50%', background: 'var(--line)', color: 'var(--ink-heading)', fontSize: '11px', fontWeight: 700, alignItems: 'center', justifyContent: 'center', cursor: 'help' } }, '?')),
          h('div.banner.info.small', { id: 'auto-help', hidden: true, style: { margin: '0 0 6px' } }, AUTO_HELP),   // under the switch, so it covers nothing (N-R1-04)
          // what goes into the published copy (security review R4, Dec 2026): Finance off unless switched on
          h('fieldset', { style: { border: '1px solid var(--line)', borderRadius: '6px', padding: '8px 10px', margin: '8px 0' } },
            h('legend.small', { style: { fontWeight: 600, padding: '0 4px' } }, 'What leads and executives can see'),
            ...PUBLISH_PARTS.map(([k, label, what]) => h('label.small', { title: what, style: { display: 'flex', gap: '8px', alignItems: 'flex-start', margin: '4px 0' } },
              h('input.cb-plain', { type: 'checkbox', 'data-part': k, checked: publishParts(store)[k] || null, onchange: async (e) => {
                const now = Object.assign({}, publishParts(store), { [k]: e.target.checked });
                await store.src.setSetting('connected-publish', now);
                toast(`${label} ${e.target.checked ? 'will be' : 'won\'t be'} published. It takes effect at the next publish.`);
              } }),
              h('span', h('b', label), h('span.muted', ` · ${what}`)))),
            h('p.small.muted', { style: { margin: '4px 0 0' } }, "The change log, the panel's own settings and the stakeholder notes on People are never published.")),
          ready && notLive(store) ? h('div.banner.warn', { id: 'not-live', style: { margin: '0 0 8px' } }, notLive(store)) : null,
          publishDue(store) && !notLive(store) ? h('p.small', { style: { color: 'var(--amber-ink, #7A4A00)' } }, `A publish is due (${publishDue(store).reason}) but needed you to sign in${publishDue(store).error ? ` (${publishDue(store).error})` : ''}. Choose Publish now.`) : null,
          last && last.at ? h('p.small', `Last published ${when(last.at)} (${plural(last.parts || 1, 'part')})${last.by ? ' by ' + last.by : ''}.`) : h('p.small', 'Not published yet.'),
          ui.pubErr ? h('div.banner.warn', { style: { margin: '0 0 8px' } }, 'Could not publish: ' + ui.pubErr) : null,
          h('button.btn.btn-primary', { type: 'button', disabled: !ready, onclick: (e) => doPublish(e.currentTarget) }, 'Publish now'),
          ready ? whoLine() : null),
        h('section.card', { id: 'tile-subs', style: { minWidth: 0 } }, h('h2.cap', '4. New submissions from leads'),
          h('p.small.muted', 'Leads send workstream reports, change requests and status updates. Status updates on plan items and third-party consents go straight in (logged under the lead\'s name). Check for new submissions lists the rest and brings in what you tick: reports go into their workstream\'s section on Workstream Reports (their new risks, issues and decisions into RAID as New), risks and issues raised on a phone into RAID as New, change requests into Change Requests as New. Import reports on Workstream Reports does the same, and takes report files too.'),
          subsCard())));
  }
};
