// Microsoft Graph for TransitionSuite (the Connected level; brought in from the connection proof, proof/src/graph.js). Libraries: only Microsoft's own, bundled with our files (Tim's named exceptions):
// MSAL (msal-browser) for silent sign-in, and the Teams library inside Teams.
// Sign-in order: 1) silent, through Nested App Authentication (reuses the Office or Teams sign-in);
// 2) a sign-in window: an Office dialog in Excel, the Teams sign-in window in Teams, a pop-up in a browser
//    (our own authorisation code + PKCE in auth.html, no library).
// window.GraphClient.create(cfg) -> { host, method, start(), signIn(), call(), siteId(), json(), put(), list helpers }
// Connected-level data is kept in SharePoint lists (sensitivity labels never encrypt list items):
//   "TransitionSuite published"   the snapshot the Hub publishes, split into parts (Title, Payload)
//   "TransitionSuite submissions" one item per report, risk or date request (Title, Payload)
(function () {
  'use strict';
  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const SCOPES = ['User.Read', 'Sites.Selected'];
  const PART = 40000;   // characters per list item (a multi-line text column holds far more; this keeps items small)

  async function detectHost() {
    if (window.Office && Office.context && Office.context.diagnostics) {
      const d = Office.context.diagnostics;
      return { kind: 'office', name: `Excel add-in (${d.platform} ${d.version})`, naa: Office.context.requirements.isSetSupported('NestedAppAuth', '1.1') };
    }
    if (window.microsoftTeams) {
      try {
        await Promise.race([microsoftTeams.app.initialize(), new Promise((_, no) => setTimeout(() => no(new Error('not in Teams')), 1500))]);
        const c = await microsoftTeams.app.getContext();
        return { kind: 'teams', name: `Teams tab (${c.app.host.clientType})`, naa: !!(microsoftTeams.nestedAppAuth && microsoftTeams.nestedAppAuth.isNAAChannelRecommended && microsoftTeams.nestedAppAuth.isNAAChannelRecommended()) };
      } catch (e) { /* not in Teams */ }
    }
    return { kind: 'web', name: 'Web page', naa: false };
  }

  function create(cfg) {
    let tok = null, site = null, host = { kind: 'web', name: 'Web page', naa: false }, pca = null;
    const state = { method: '', silentError: '' };
    // pick: true asks Microsoft to show the account picker (Sign in as someone else) instead of reusing the remembered account
    const authUrl = (pick) => { const u = new URL('auth.html', cfg.base || location.href); u.search = new URLSearchParams(Object.assign({ tenant: cfg.tenant, client: cfg.client, teams: host.kind === 'teams' ? '1' : '0' }, pick ? { prompt: 'select_account' } : {})); return u.href; };

    async function silent() {
      // The full window (an Office dialog) cannot sign in itself: it borrows the panel's sign-in (Tim, 15 Dec 2026)
      if (cfg.tokenFrom) {
        try { const t = await cfg.tokenFrom(); tok = { access: t.access, until: t.until }; state.method = 'through the panel'; return true; }
        catch (e) { state.silentError = String(e && e.message || e); return false; }
      }
      // after Sign in as someone else, never fall back silently to the account Office or Teams is signed in with
      if (!host.naa || !window.msal || cfg.signin === 'window' || state.picked) return false;
      try {
        if (!pca) pca = await msal.createNestablePublicClientApplication({ auth: { clientId: cfg.client, authority: 'https://login.microsoftonline.com/' + cfg.tenant } });
        let r;
        try { r = await pca.acquireTokenSilent({ scopes: SCOPES }); }
        catch (e1) {
          // Excel on the web never signs in this way: the second try only asks Microsoft for an address that isn't registered, and uses up the click
          if (window.Office && Office.context && Office.context.diagnostics && Office.context.diagnostics.platform === 'OfficeOnline') throw e1;
          // Excel on the web gives MSAL no account to start from (no_account_error). Ask Office who is signed in,
          // then try again by that name, still without a window.
          let hint = '';
          try { if (window.Office && Office.auth && Office.auth.getAuthContext) hint = (await Office.auth.getAuthContext()).userPrincipalName || ''; } catch (e) { /* not offered */ }
          // Capped at 4 s: in a browser this second try can hang until MSAL's own timeout.
          const capped = (p) => Promise.race([p, new Promise((_, no) => setTimeout(() => no(Object.assign(new Error('no answer in 4 s'), { errorCode: 'timed_out' })), 4000))]);
          try { r = await capped(pca.ssoSilent(Object.assign({ scopes: SCOPES }, hint ? { loginHint: hint } : {}))); state.silentVia = hint ? 'by name' : 'second try'; }
          catch (e2) { throw Object.assign(e2, { first: String(e1 && (e1.errorCode || e1.message) || e1) }); }
        }
        tok = { access: r.accessToken, until: (r.expiresOn ? r.expiresOn.getTime() : Date.now() + 3000e3) - 120e3 };
        state.method = 'silent (Nested App Authentication' + (state.silentVia ? ', ' + state.silentVia : '') + ')';
        return true;
      } catch (e) { state.silentError = (e && e.first ? e.first + ', then ' : '') + String(e && (e.errorCode || e.message) || e); return false; }
    }
    // Excel on the web opens the dialog as a browser window, which the browser only allows straight after a click.
    // If the click is used up (a slow silent try came first), let Office ask "Allow" first: that click opens it.
    const needsPrompt = () => { try { return Office.context.diagnostics.platform === 'OfficeOnline' && !!navigator.userActivation && !navigator.userActivation.isActive; } catch (e) { return false; } };
    async function windowSignIn(pick) {
      const tell = setTimeout(() => { if (typeof document !== 'undefined') document.dispatchEvent(new CustomEvent('ts-signin-wait')); }, host.kind === 'office' && needsPrompt() ? 1500 : 20000);
      const text = await (new Promise((ok, no) => {
        if (host.kind === 'teams') {
          state.method = 'Teams sign-in window';
          return microsoftTeams.authentication.authenticate({ url: authUrl(pick), width: 480, height: 640 }).then(ok, (e) => no(new Error('Teams sign-in window: ' + String(e && e.message || e))));
        }
        if (host.kind === 'office') {
          state.method = 'Office dialog';
          // Excel for Mac (Tim, 15 Dec 2026): no displayDialogAsync where Excel offers no dialog, e.g. inside the full window
          if (!(Office.context.ui && typeof Office.context.ui.displayDialogAsync === 'function')) {
            const why = state.silentError && !/[?&]mode=window\b/.test(location.search) ? ` (Signing in by itself did not work either: ${state.silentError}.)` : '';
            return no(new Error((/[?&]mode=window\b/.test(location.search)
              ? (state.silentError || 'The sign-in window cannot open from the full window. Choose Back to the panel, then Publish now there.')
              : 'Excel did not offer a sign-in window here. Close the panel and open it again, then choose Publish now.') + why));
          }
          return Office.context.ui.displayDialogAsync(authUrl(pick), { height: 60, width: 30, promptBeforeOpen: needsPrompt() }, (res) => {
            if (res.status !== Office.AsyncResultStatus.Succeeded) return no(new Error(`Office dialog could not open (${res.error.code}: ${res.error.message})${state.silentError ? '. Silent sign-in had failed first: ' + state.silentError : ''}`));
            const d = res.value;
            d.addEventHandler(Office.EventType.DialogMessageReceived, (a) => { d.close(); ok(a.message); });
            d.addEventHandler(Office.EventType.DialogEventReceived, (a) => no(new Error(a.error === 12006 ? 'the sign-in window was closed' : 'Office dialog event ' + a.error)));
          });
        }
        state.method = 'browser pop-up';
        const w = window.open(authUrl(pick), 'smohub-auth', 'width=480,height=640');
        if (!w) return no(new Error('the pop-up was blocked: allow pop-ups for this site'));
        const on = (ev) => { if (ev.origin !== location.origin) return; clearInterval(watch); removeEventListener('message', on); w.close(); ok(ev.data); };
        addEventListener('message', on);
        // closed without signing in: say so, rather than wait for ever (XF-001, C1-031)
        const watch = setInterval(() => { if (!w.closed) return; clearInterval(watch); setTimeout(() => { removeEventListener('message', on); no(new Error('the sign-in window was closed')); }, 500); }, 500);
      })).finally(() => clearTimeout(tell));
      const m = JSON.parse(text);
      if (!m.ok) throw new Error(m.error);
      tok = { access: m.access_token, until: Date.now() + (m.expires_in - 120) * 1000 };
    }
    async function signIn() { if (!(await silent())) await windowSignIn(); }
    /** Sign in as someone else (Tim, 14 Dec 2026): forget the token and show Microsoft's account picker. */
    async function switchAccount() {
      const before = tok; tok = null;
      try { await windowSignIn(true); state.picked = true; } catch (e) { tok = before; throw e; }
    }
    async function call(path, opts = {}) {
      if (!tok || Date.now() > tok.until) await signIn();
      const r = await fetch(path.startsWith('http') ? path : GRAPH + path, Object.assign({}, opts, { headers: Object.assign({ Authorization: 'Bearer ' + tok.access }, opts.headers || {}) }));
      const type = r.headers.get('content-type') || '';
      const body = type.includes('json') ? await r.json() : await r.text();
      if (!r.ok) { const e = new Error(`${r.status} ${body && body.error ? body.error.code + ': ' + body.error.message : ''}`.trim()); e.status = r.status; throw e; }
      return body;
    }
    const enc = (p) => p.split('/').map(encodeURIComponent).join('/');
    async function siteId() { if (!site) { const u = new URL(cfg.site); site = await call(`/sites/${u.hostname}:${u.pathname.replace(/\/$/, '')}`); } return site.id; }
    const inFolder = (p) => enc((cfg.folder ? cfg.folder + '/' : '') + p);
    const lists = {};
    async function listId(name) {
      if (lists[name]) return lists[name];
      const r = await call(`/sites/${await siteId()}/lists?$select=id,displayName&$filter=displayName eq '${name.replace(/'/g, "''")}'`);
      if (!r.value || !r.value[0]) {
        if (name.startsWith('TransitionSuite ')) { const old = 'SMO Hub ' + name.slice(16); try { return (lists[name] = await listId(old)); } catch (e) { /* neither */ } }   // lists made before the rename
        // say what the site does have, so a wrong site or missing set-up is plain (Tim, 9 Dec 2026)
        let have = [];
        try { const all = await call(`/sites/${await siteId()}/lists?$select=displayName,list&$top=100`); have = (all.value || []).filter((l) => !(l.list && l.list.hidden)).map((l) => l.displayName); } catch (e2) { /* keep the short message */ }
        const e = new Error(`there is no list called "${name}" on the site. Signing in and finding the site worked, so the IDs are right; the site still needs the two TransitionSuite lists, which client IT creates with tools/connected/setup-lists.ps1 (docs/CONNECTED-SETUP.md)${have.length ? `. Lists on this site now: ${have.join(', ')}` : ''}`); e.status = 404; throw e;
      }
      return (lists[name] = r.value[0].id);
    }
    async function listItems(name, filterTitlePrefix, fieldNames = 'Title,Payload') {
      const id = await listId(name);
      let url = `/sites/${await siteId()}/lists/${id}/items?$expand=fields($select=${fieldNames})&$top=200`, out = [];
      while (url) { const r = await call(url); out = out.concat(r.value || []); url = r['@odata.nextLink'] || null; }
      return out.map((x) => Object.assign({ _id: x.id, _by: x.createdBy && x.createdBy.user ? x.createdBy.user.displayName || '' : '', _on: x.createdDateTime || '' }, x.fields))
        .filter((f) => !filterTitlePrefix || String(f.Title).startsWith(filterTitlePrefix));
    }
    async function listUpdate(name, itemId, fields) {
      const id = await listId(name);
      return call(`/sites/${await siteId()}/lists/${id}/items/${itemId}/fields`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(fields) });
    }
    async function listItem(name, itemId) {
      const r = await call(`/sites/${await siteId()}/lists/${await listId(name)}/items/${itemId}?$expand=fields($select=Title,Status)`);
      return Object.assign({ _id: itemId }, r.fields);
    }
    async function listDelete(name, itemId) {
      const id = await listId(name);
      return call(`/sites/${await siteId()}/lists/${id}/items/${itemId}`, { method: 'DELETE' });
    }
    async function listAdd(name, title, payload) {
      const id = await listId(name);
      return call(`/sites/${await siteId()}/lists/${id}/items`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ fields: { Title: title, Payload: payload } }) });
    }
    return {
      /** The permissions inside the token we hold (read from the token itself, here; nothing is sent). */
      get scopes() { try { const b = tok.access.split('.')[1].replace(/-/g, '+').replace(/_/g, '/'); const j = JSON.parse(atob(b + '='.repeat((4 - b.length % 4) % 4))); return String(j.scp || (j.roles || []).join(' ')); } catch (e) { return ''; } },
      /** Who the token belongs to (read from the token itself, here; nothing is sent). */
      get account() { try { const b = tok.access.split('.')[1].replace(/-/g, '+').replace(/_/g, '/'); const j = JSON.parse(atob(b + '='.repeat((4 - b.length % 4) % 4))); return String(j.upn || j.preferred_username || j.unique_name || j.name || ''); } catch (e) { return ''; } },
      get host() { return host; }, get method() { return state.method; }, get silentError() { return state.silentError; },
      async start() { host = await detectHost(); return host; },
      signIn, switchAccount, call, siteId,
      /** Signed in, or able to sign in without a window (for automatic publishing, which must never pop one up). */
      get token() { return tok && Date.now() < tok.until ? { access: tok.access, until: tok.until } : null; },
      async trySilent() { if (tok && Date.now() < tok.until) return true; return silent(); }, listId, listItems, listItem, listAdd, listUpdate, listDelete,
      async json(path) { const sid = await siteId(); const t = await call(`/sites/${sid}/drive/root:/${inFolder(path)}:/content`); return typeof t === 'string' ? JSON.parse(t) : t; },
      async put(path, obj) { const sid = await siteId(); return call(`/sites/${sid}/drive/root:/${inFolder(path)}:/content`, { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(obj, null, 2) }); },
      /** The Hub publishes a snapshot as numbered parts of one JSON text. */
      async publishSnapshot(obj, list = 'TransitionSuite published') {
        const text = JSON.stringify(obj), stamp = new Date().toISOString(), n = Math.ceil(text.length / PART);
        await siteId();   // signs in first: a closed sign-in window ends here, not in a second one (C1-031, N-R1-03)
        const old = await listItems(list, 'snapshot ').catch(() => []);
        for (let i = 0; i < n; i++) await listAdd(list, `snapshot ${stamp} part ${String(i + 1).padStart(3, '0')} of ${String(n).padStart(3, '0')}`, text.slice(i * PART, (i + 1) * PART));
        // keep only the newest snapshot: older parts are deleted once the new one is complete
        let removed = 0;
        for (const f of old) { try { await listDelete(list, f._id); removed++; } catch (e) { /* left for next time */ } }
        return { parts: n, chars: text.length, stamp, removed };
      },
      async readSnapshot(list = 'TransitionSuite published') {
        const items = await listItems(list, 'snapshot ');
        if (!items.length) throw new Error(`nothing published yet in "${list}"`);
        // the newest complete one: a panel may be part-way through publishing the next (0.17.1)
        const stamps = [...new Set(items.map((f) => f.Title.split(' ')[1]))].sort().reverse();
        const sets = stamps.map((st) => items.filter((f) => f.Title.split(' ')[1] === st).sort((x, y) => x.Title.localeCompare(y.Title)));
        const parts = sets.find((p) => p.length === Number(p[0].Title.split(' of ')[1]));
        if (!parts) throw new Error(`the latest snapshot is incomplete (${sets[0].length} of ${Number(sets[0][0].Title.split(' of ')[1])} parts)`);
        return JSON.parse(parts.map((f) => f.Payload).join(''));
      }
    };
  }
  window.GraphClient = { create, detectHost, SCOPES };
})();
