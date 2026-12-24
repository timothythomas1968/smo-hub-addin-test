// The leads' page on personal devices (Tim, 14 Dec 2026): screens that suit a phone, read from the published Hub.
// Home (for the programme office: reports in and the health cards; for everyone else: their own things only), My items, an agenda Calendar, Raise a risk or issue, Decisions needed
// and Who's who. (Services was dropped for the TSA register, Tim, 14 Dec 2026.) They run on the leads' page only (Teams tab or web page, phone,
// tablet or computer); the layout follows the screen's width, not the device. Nothing here writes to the Hub: a raised
// risk or issue is sent as a submission, which the panel brings into RAID as New (Import reports).
import { h, toast, fmtDate, ed, theTeam, asOf, dateBox, isoToSerial, fieldBox } from '../util.js?v=0.17.14.20261224203216';
import { reportsIn } from '../counts.js?v=0.17.14.20261224203216';
import { healthCheck, HEALTH_TABLES } from './health.js?v=0.17.14.20261224203216';
import { events, TYPES } from './dates.js?v=0.17.14.20261224203216';
import { reportedStatus } from '../leadedits.js?v=0.17.14.20261224203216';
import { sentReports } from './myreport.js?v=0.17.14.20261224203216';

const num = (v) => Number(v) || 0;
const norm = (s) => String(s || '').trim().toLowerCase();
const recs = (store, t) => (store.has(t) ? store.records(t) : []);
const wsName = (store, code) => { const r = recs(store, 'tblWorkstreams').find((x) => String(x.get('Code')) === String(code)); return r ? r.get('Name') : code; };

/** The person this page is for: their name (as signed in) and their workstream (from the link or People). */
function me(ctx) { return { who: ctx.store.src.who || '', ws: ctx.myWs || '' }; }
const isMine = (name, who) => !!who && norm(name) === norm(who);

// A plain list row: what, the detail below it, a date on the right (red when late), and a tap to open it.
function row({ title, sub, when, late, tag, open }) {
  return h(open ? 'button.m-row' : 'div.m-row', open ? { type: 'button', onclick: open } : null,
    h('span.m-row-main', h('span.m-row-title', title), sub ? h('span.m-row-sub', sub) : null),
    h('span.m-row-side', tag ? h('span.m-tag', { class: tag.tone || null }, tag.text) : null, when ? h('span.m-when', { class: late ? 'late' : null }, when) : null));
}
const group = (title, kids, empty) => h('section.m-group', h('h2.m-h', title), kids.length ? h('div.m-list', kids) : h('p.small.muted', empty || 'Nothing here.'));
const head = (title, lede) => h('div.m-head', h('h1', title), lede ? h('p.small.muted', lede) : null);
function seg(options, value, on) {
  return h('div.m-seg', { role: 'group' }, options.map(([k, l]) => h('button.fchip', { type: 'button', 'aria-pressed': String(k === value), onclick: () => on(k) }, l)));
}

// ---------- Home. The programme office sees reports in and the health cards; everyone else sees only their own
// things (their report, their items, the dates, their workstream's decisions). Tim, 14 Dec 2026: other workstreams'
// reports, set-up gaps and service failures are not put in front of leads; they can still look under More.
export const mhome = {
  tables: [...new Set([...HEALTH_TABLES, 'tblWorkstreams', 'tblDecisions', 'tblIssues', 'tblRisks', 'tblForums'])],
  render(ctx) {
    const { store, go } = ctx, n = store.names, T = asOf(n), { who, ws } = me(ctx), office = !!ctx.office;
    const ri = reportsIn(store);
    const mine = myItems(store, who, ws).filter((x) => x.mine);
    const late = mine.filter((x) => x.late).length;
    const decs = office || !ws ? openDecisions(store) : openDecisions(store).filter((r) => String(r.get('Workstream')) === String(ws) || isMine(r.get('Owner'), who));
    const lead = ws && ri.active.includes(ws), sr = (store.src.reportsSent || {})[ws], sentIt = !!(sr && (!sr.month || Math.abs(sr.month - num(n.RD)) < 25)) || !!sentReports[ws];
    const tiles = [
      office ? ['Reports in', `${ri.in.length} of ${ri.active.length}`, ri.waiting.length ? 'Waiting: ' + ri.waiting.join(', ') : 'All in', () => go('report')]
        : lead ? ['My report', ri.has(ws) ? 'In the Hub' : sentIt ? 'Sent' : 'Not yet', sentIt && !ri.has(ws) ? `waiting for ${theTeam()} to take it in` : wsName(store, ws), () => go('report'), ri.has(ws) || sentIt ? null : 'red'] : null,
      ['My items', String(mine.length), late ? `${late} overdue` : 'None overdue', () => go('mine'), late ? 'red' : null],
      ['Next 7 days', String(events(store).filter((e) => e.d >= T && e.d < T + 7).length), 'dates in the calendar', () => go('calendar')],
      ['Decisions needed', String(decs.length), office || !ws ? 'waiting on a forum' : 'for your workstream', () => go('decisions')]
    ].filter(Boolean);
    let cards = null;
    if (office) { try { cards = healthCheck(ctx); } catch (e) { cards = h('p.small.muted', 'The health check could not be worked out from what was published.'); } }
    return h('div.page.m-page',
      head(`Hello${who ? ', ' + who.split(' ')[0] : ''}`, `${n.ProgName || ed('Separation programme')} · reporting month ${n.RD ? fmtDate(num(n.RD)).replace(/^\d+ /, '') : 'not set'} · today ${fmtDate(T)}`),
      h('div.m-tiles', tiles.map(([t, big, sub, open, tone]) => h('button.m-tile', { type: 'button', onclick: open, class: tone || null }, h('span.m-tile-t', t), h('b', big), h('span.m-tile-s', sub)))),
      h('div.m-actions',
        office ? null : h('button.btn.btn-primary', { type: 'button', onclick: () => go('report') }, 'Send my report'),
        h('button.btn', { type: 'button', onclick: () => go('raise') }, 'Raise a risk or issue'),
        h('button.btn', { type: 'button', onclick: () => go('request') }, 'Request a change')),
      cards);
  }
};

// ---------- My items: everything the signed-in person owns (or their workstream's), overdue first
function myItems(store, who, ws) {
  const T = asOf(store.names), out = [];
  const add = (r, o) => out.push(Object.assign({ mine: isMine(o.owner, who), inWs: !!ws && String(o.ws || '') === String(ws), late: num(o.due) > 0 && num(o.due) < T }, o));
  recs(store, 'tblActions').filter((r) => r.get('Status') === 'Open').forEach((r) => add(r, { kind: 'Action', id: r.get('AC ID'), title: r.get('Action'), owner: r.get('Owner'), due: r.get('Due date'), open: ['raid', { tab: 'AC', id: r.get('AC ID') }] }));
  recs(store, 'tblDecisions').filter((r) => ['Open', 'New'].includes(r.get('Status'))).forEach((r) => add(r, { kind: 'Decision', id: r.get('Decision ID'), title: r.get('Decision needed'), owner: r.get('Owner'), ws: r.get('Workstream'), due: r.get('Needed by'), open: ['raid', { tab: 'DEC', id: r.get('Decision ID') }] }));
  recs(store, 'tblIssues').filter((r) => !['Closed', 'Remove'].includes(r.get('Status'))).forEach((r) => add(r, { kind: 'Issue', id: r.get('Issue ID'), title: r.get('Issue'), owner: r.get('Owner'), ws: r.get('Workstream'), due: r.get('Due date'), open: ['raid', { tab: 'ISS', id: r.get('Issue ID') }] }));
  recs(store, 'tblRisks').filter((r) => ['Open', 'New'].includes(r.get('Status (adopt or remove)'))).forEach((r) => add(r, { kind: 'Risk', id: r.get('Risk ID'), title: r.get('Risk'), owner: r.get('Owner'), ws: r.get('Workstream'), due: r.get('Review by'), tag: r.get('Rating'), open: ['raid', { tab: 'RSK', id: r.get('Risk ID') }] }));
  if (store.names.Use_SP !== 'N') recs(store, 'tblPlan').filter((r) => r.get('Activity') && r.get('Status') !== 'Complete' && r.get('Type') !== 'TSA exit').forEach((r) => add(r, { kind: ['Milestone', 'Gate'].includes(r.get('Type')) ? 'Milestone' : 'Plan task', id: r.get('Activity ID'), title: r.get('Activity'), owner: r.get('Owner'), ws: r.get('Workstream'), due: r.get('Planned finish'), tag: reportedStatus(r) || r.get('Status'), open: ['plan', { id: r.get('Activity ID') }] }));
  if (store.names.Use_D1 !== 'N') recs(store, 'tblDay1').filter((r) => r.get('Task') && !/^(Complete|Not required)$/.test(r.get('Status'))).forEach((r) => add(r, { kind: 'Day 1 task', id: r.get('D1 ID'), title: r.get('Task'), owner: r.get('Owner'), ws: r.get('Workstream'), due: r.get('Due date'), tag: r.get('Status'), open: ['day1', { id: r.get('D1 ID') }] }));
  if (store.names.Use_F100 !== 'N') recs(store, 'tblFirst100').filter((r) => r.get('Task') && !/^(Complete|Not required|Suggested|Remove)$/.test(r.get('Status'))).forEach((r) => add(r, { kind: 'First 100 days', id: r.get('ID'), title: r.get('Task'), owner: r.get('Owner'), ws: r.get('Workstream'), due: r.get('Due date'), tag: r.get('Status'), open: ['f100', { id: r.get('ID') }] }));
  recs(store, 'tblTPC').filter((r) => !['Agreed', 'Not needed', 'Refused'].includes(r.get('Status'))).forEach((r) => add(r, { kind: 'Consent', id: r.get('TPC ID'), title: `${r.get('Vendor')}: ${r.get('Contract')}`, owner: r.get('Owner'), due: r.get('Response due'), tag: r.get('Status'), open: ['thirdparties', { id: r.get('TPC ID') }] }));
  recs(store, 'tblOBL').filter((r) => r.get('Status (adopt or remove)') === 'Open').forEach((r) => add(r, { kind: 'Obligation', id: r.get('OBL ID'), title: r.get('Description') || r.get('Obligation or entitlement'), owner: r.get('Owner'), due: r.get('Next due date') }));
  return out.sort((a, b) => (b.late - a.late) || ((num(a.due) || 9e9) - (num(b.due) || 9e9)));
}
const uiMine = { show: null };
export const mine = {
  tables: ['tblActions', 'tblDecisions', 'tblIssues', 'tblRisks', 'tblPlan', 'tblDay1', 'tblFirst100', 'tblTPC', 'tblOBL', 'tblWorkstreams'],
  render(ctx) {
    const { store, go } = ctx, { who, ws } = me(ctx);
    const all = myItems(store, who, ws);
    const mineN = all.filter((x) => x.mine).length;
    if (!uiMine.show) uiMine.show = mineN || !ws ? 'mine' : 'ws';
    const list = all.filter((x) => (uiMine.show === 'mine' ? x.mine : x.inWs));
    const T = asOf(store.names);
    const rows = list.map((x) => row({ title: x.title, sub: `${x.kind} · ${x.id}${uiMine.show === 'ws' && x.owner ? ' · ' + x.owner : ''}`,
      when: num(x.due) ? (x.late ? 'Due ' : '') + fmtDate(num(x.due), true) : '', late: x.late,
      tag: x.tag ? { text: ed(String(x.tag)), tone: /red|high|late|delayed/i.test(x.tag) ? 'red' : /amber|medium|progress|watch/i.test(x.tag) ? 'amber' : /green|low|on track/i.test(x.tag) ? 'green' : null } : null,
      open: x.open ? () => go(x.open[0], x.open[1]) : null }));
    const late = list.filter((x) => x.late), soon = list.filter((x) => !x.late && num(x.due) && num(x.due) <= T + 14);
    const later = list.filter((x) => !late.includes(x) && !soon.includes(x));
    const pick = (xs) => rows.filter((_, i) => xs.includes(list[i]));
    return h('div.page.m-page',
      head('My items', who ? `What ${uiMine.show === 'mine' ? who + ' owns' : wsName(store, ws) + ' owns'}, still open. Tap one to see it, and to update its status where you can.` : 'Sign in to see the items you own.'),
      seg([['mine', `Mine (${mineN})`], ...(ws ? [['ws', `My workstream (${all.filter((x) => x.inWs).length})`]] : [])], uiMine.show, (k) => { uiMine.show = k; ctx.rerender(); }),
      !list.length ? h('p.small.muted', uiMine.show === 'mine' ? `Nothing open is owned by ${who || 'you'} in the published Hub. ${ws ? 'Try My workstream.' : ''}` : 'Nothing open for this workstream.') : null,
      late.length ? group(`Overdue (${late.length})`, pick(late)) : null,
      soon.length ? group(`Due in the next two weeks (${soon.length})`, pick(soon)) : null,
      later.length ? group(`Later (${later.length})`, pick(later)) : null);
  }
};

// ---------- Calendar as an agenda: from today, a week at a time, with "Add to my calendar"
const uiCal = { weeks: 4, mineOnly: false };
function icsOne(e) {
  const d = (s) => { const x = new Date(Date.UTC(1899, 11, 30) + s * 864e5); return x.toISOString().slice(0, 10).replace(/-/g, ''); };
  const esc = (s) => String(s || '').replace(/[\\,;]/g, (c) => '\\' + c).replace(/\n/g, ' ');
  const text = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Whisper Consulting//TransitionSuite//EN', 'BEGIN:VEVENT',
    `UID:ts-${e.type}-${e.d}-${Math.random().toString(36).slice(2, 8)}`, 'DTSTAMP:' + new Date().toISOString().replace(/[-:]/g, '').slice(0, 15) + 'Z',
    `DTSTART;VALUE=DATE:${d(e.d)}`, `SUMMARY:${esc(e.title)}`, `DESCRIPTION:${esc(e.sub)}`, 'TRANSP:TRANSPARENT', 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
  try {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([text], { type: 'text/calendar' }));
    a.download = 'TransitionSuite date.ics';
    document.body.appendChild(a); a.click(); a.remove();
    toast('Downloaded: open it to add the date to your calendar.');
  } catch (err) { toast('Download is not available here', true); }
}
export const agenda = {
  tables: ['tblTSA', 'tblForums', 'tblOBL', 'tblDecisions', 'tblIssues', 'tblActions', 'tblAssumpDep', 'tblDataReq', 'tblWO', 'tblREG', 'tblTPC', 'tblPlan', 'tblChange', 'tblDay1', 'tblFirst100'],
  render(ctx) {
    const { store, go } = ctx, { who } = me(ctx), T = asOf(store.names);
    const until = T + 7 * uiCal.weeks;
    let ev = events(store).filter((e) => e.d >= T && e.d < until && e.type !== 'task');
    if (uiCal.mineOnly) ev = ev.filter((e) => isMine(e.owner || (e.rec && (e.rec.get('Owner') || e.rec.get('Recipient service owner'))), who));
    ev.sort((a, b) => a.d - b.d);
    const weekOf = (d) => T + 7 * Math.floor((d - T) / 7);
    const weeks = [...new Set(ev.map((e) => weekOf(e.d)))];
    return h('div.page.m-page',
      head('Calendar', `The Hub's dates from today (${fmtDate(T)}). Tap ＋ to add one to your own calendar.`),
      h('div.m-seg', seg([[4, 'Next 4 weeks'], [13, 'Next 3 months']], uiCal.weeks, (k) => { uiCal.weeks = k; ctx.rerender(); }),
        who ? h('label.m-check', h('input.cb-plain', { type: 'checkbox', checked: uiCal.mineOnly || null, onchange: (e) => { uiCal.mineOnly = e.target.checked; ctx.rerender(); } }), ' Only mine') : null),
      !ev.length ? h('p.small.muted', 'No dates in this period.') : null,
      weeks.map((w) => group(w === T ? 'This week' : w === T + 7 ? 'Next week' : `Week of ${fmtDate(w)}`,
        ev.filter((e) => weekOf(e.d) === w).map((e) => h('div.m-cal',
          h('span.m-cal-day', h('b', fmtDate(e.d, true)), h('span', ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'][new Date(Date.UTC(1899, 11, 30) + e.d * 864e5).getUTCDay()])),
          h(e.open ? 'button.m-cal-what' : 'span.m-cal-what', e.open ? { type: 'button', onclick: () => go(e.open.k, e.open.arg) } : null,
            h('span.m-tag', { style: { background: TYPES[e.type][1], color: TYPES[e.type][2] } }, TYPES[e.type][0].replace(/s$/, '')), h('span.m-row-title', e.title), e.sub ? h('span.m-row-sub', e.sub) : null),
          h('button.m-add', { type: 'button', title: 'Add to my calendar', 'aria-label': 'Add to my calendar: ' + e.title, onclick: () => icsOne(e) }, '＋'))))));
  }
};

// ---------- Decisions needed, by forum
function openDecisions(store) { return recs(store, 'tblDecisions').filter((r) => ['Open', 'New'].includes(r.get('Status'))); }
const uiDec = { show: null };
export const decisions = {
  tables: ['tblDecisions', 'tblForums', 'tblWorkstreams'],
  render(ctx) {
    const { store, go } = ctx, T = asOf(store.names), { who, ws } = me(ctx);
    const scoped = !ctx.office && !!ws;
    if (!uiDec.show) uiDec.show = scoped ? 'ws' : 'all';
    const list = openDecisions(store).filter((r) => uiDec.show === 'all' || String(r.get('Workstream')) === String(ws) || isMine(r.get('Owner'), who)).sort((a, b) => (num(a.get('Needed by')) || 9e9) - (num(b.get('Needed by')) || 9e9));
    const forums = [...new Set(list.map((r) => r.get('Decided by') || ''))].sort((a, b) => (a ? 0 : 1) - (b ? 0 : 1) || a.localeCompare(b));
    return h('div.page.m-page',
      head('Decisions needed', 'Decisions waiting on a forum, soonest first. Read only: decisions are recorded in the Hub.'),
      scoped ? seg([['ws', 'My workstream'], ['all', 'All workstreams']], uiDec.show, (k) => { uiDec.show = k; ctx.rerender(); }) : null,
      !list.length ? h('p.small.muted', 'No decisions are waiting.') : null,
      forums.map((f) => group(f || 'No forum named yet', list.filter((r) => (r.get('Decided by') || '') === f).map((r) => row({
        title: r.get('Decision needed'), sub: [r.get('Decision ID'), r.get('Workstream') && wsName(store, r.get('Workstream')), r.get('Owner')].filter(Boolean).join(' · '),
        when: num(r.get('Needed by')) ? fmtDate(num(r.get('Needed by')), true) : '', late: num(r.get('Needed by')) > 0 && num(r.get('Needed by')) < T,
        tag: r.get('Status') === 'New' ? { text: 'New', tone: 'amber' } : null,
        open: () => go('raid', { tab: 'DEC', id: r.get('Decision ID') }) })))));
  }
};

// ---------- Who's who: People, tap to email or call
const uiPpl = { q: '' };
export const people = {
  tables: ['tblPeople', 'tblWorkstreams'],
  render(ctx) {
    const { store } = ctx;
    const words = norm(uiPpl.q).split(/\s+/).filter(Boolean);
    const all = recs(store, 'tblPeople').filter((p) => p.get('Name'));
    const list = all.filter((p) => { const t = norm([p.get('Name'), p.get('Role'), p.get('Organisation'), p.get('Workstream or function'), p.get('Workstream code')].join(' ')); return words.every((w) => t.includes(w)); });
    const search = h('input.m-search', { type: 'search', placeholder: 'Find someone: name, role or workstream', 'aria-label': 'Find someone', value: uiPpl.q,
      oninput: (e) => { uiPpl.q = e.target.value; ctx.rerender(); requestAnimationFrame(() => { const s = document.querySelector('.m-search'); if (s) s.focus(); }); } });
    return h('div.page.m-page',
      head("Who's who", 'The people on the programme. Read only: ' + theTeam() + ' keeps this list in the Hub.'),
      search,
      h('div.m-list', list.map((p) => {
        const email = String(p.get('Email') || '').trim(), phone = String(p.get('Phone') || '').trim();
        return h('div.m-row',
          h('span.m-row-main', h('span.m-row-title', p.get('Name')), h('span.m-row-sub', [p.get('Role'), p.get('Organisation'), p.get('Workstream code') && wsName(store, p.get('Workstream code'))].filter(Boolean).join(' · '))),
          h('span.m-row-side',
            email && /^[^\s@]+@[^\s@]+$/.test(email) ? h('a.btn.btn-sm', { href: 'mailto:' + email, 'aria-label': 'Email ' + p.get('Name') }, 'Email') : null,
            phone ? h('a.btn.btn-sm', { href: 'tel:' + phone.replace(/[^\d+]/g, ''), 'aria-label': 'Call ' + p.get('Name') }, 'Call') : null));
      })),
      !list.length ? h('p.small.muted', 'No one matches.') : null);
  }
};

// ---------- Raise a risk or issue: sent to the programme office, who brings it into RAID as New
const uiRaise = { kind: 'risk', f: {}, sent: null };
export const raise = {
  tables: ['tblWorkstreams', 'tblTSA', 'tblPeople', 'tblRisks', 'tblIssues'],
  render(ctx) {
    const { store } = ctx, { who, ws } = me(ctx), F = uiRaise.f;
    if (F.ws == null) F.ws = ws || '';
    if (F.Owner == null) F.Owner = who || '';
    if (uiRaise.sent) {
      return h('div.page.m-page', head('Sent'),
        /[?&]source=preview/.test(location.search) ? h('div.banner.warn', 'This is the demo: nothing was sent to a Hub. Open your programme\'s own link, or the TransitionSuite app in Teams, to raise a real one.')
          : h('div.banner.info', `Your ${uiRaise.sent.kind} "${uiRaise.sent.title}" is with ${theTeam()}. They bring it in with Check for new submissions (Connected level) or Import reports, and it goes into RAID as New. It shows here after their next publish.`),
        h('div.m-actions',
          h('button.btn.btn-primary', { type: 'button', onclick: () => { uiRaise.sent = null; uiRaise.f = {}; ctx.go('home'); } }, 'Back to Home'),
          h('button.btn', { type: 'button', onclick: () => { uiRaise.sent = null; uiRaise.f = {}; ctx.rerender(); } }, 'Raise another')));
    }
    const codes = recs(store, 'tblWorkstreams').filter((r) => r.get('Code') && r.get('Active (Y/N)') !== 'N');
    const txt = (k, label, rows) => fieldBox(label, h(rows ? 'textarea' : 'input', Object.assign({ oninput: (e) => { F[k] = e.target.value; } }, rows ? { rows } : { type: 'text', value: F[k] || '' }), rows ? (F[k] || '') : null));
    const sel = (k, label, opts) => fieldBox(label, h('select', { onchange: (e) => { F[k] = e.target.value; if (k === 'ws') { const s = recs(store, 'tblTSA').find((r) => r.get('TSA ID') === F.TSA); if (s && F.ws && String(s.get('Workstream')) !== String(F.ws)) F.TSA = ''; ctx.rerender(); } } }, h('option', { value: '' }, '–'), opts.map(([v, l]) => h('option', { value: v, selected: String(F[k] || '') === String(v) || null }, l))));
    const d = dateBox(num(F.Due) || '', {}); d.addEventListener('change', () => { F.Due = isoToSerial(d.value) || ''; });
    const scale = [1, 2, 3, 4, 5].map((x) => [String(x), String(x)]);
    const risk = uiRaise.kind === 'risk';
    const send = async (btn) => {
      const title = String(F.Title || '').trim();
      if (!title) { toast(`Give the ${risk ? 'risk' : 'issue'} a short title`, true); return; }
      if (!F.ws) { toast('Pick the workstream', true); return; }
      btn.disabled = true;
      try {
        await store.src.submit('raid', `${risk ? 'risk' : 'issue'} ${F.ws}: ${title}`.slice(0, 240), { type: risk ? 'risk' : 'iss', code: F.ws,
          item: { Title: title, Desc: F.Desc || '', TSA: F.TSA || '', L: risk ? num(F.L) || '' : '', I: risk ? num(F.I) || '' : '', Pri: risk ? '' : F.Pri || '', Due: risk ? '' : num(F.Due) || '', Owner: F.Owner || '', Resp: F.Resp || '' } });
        uiRaise.sent = { kind: risk ? 'risk' : 'issue', title };
        ctx.rerender();
      } catch (e) { btn.disabled = false; toast('Could not send: ' + (e.message || e), true); }
    };
    return h('div.page.m-page',
      head('Raise a risk or issue', `It goes to ${theTeam()}, who brings it into the RAID log as New.`),
      seg([['risk', 'Risk (might happen)'], ['iss', 'Issue (happening now)']], uiRaise.kind, (k) => { uiRaise.kind = k; ctx.rerender(); }),
      h('div.m-form',
        txt('Title', risk ? 'Risk (a short title)' : 'Issue (a short title)'),
        txt('Desc', 'What is it, and what could it affect?', 3),
        sel('ws', 'Workstream', codes.map((r) => [r.get('Code'), `${r.get('Code')} ${r.get('Name')}`])),
        sel('TSA', 'Service (optional)', recs(store, 'tblTSA').filter((r) => r.get('TSA ID') && (!F.ws || String(r.get('Workstream')) === String(F.ws))).map((r) => [r.get('TSA ID'), `${r.get('TSA ID')} ${r.get('Service name')}`])),
        risk ? h('div.m-two', sel('L', 'Likelihood (1 rare, 5 almost certain)', scale), sel('I', 'Impact (1 minor, 5 severe)', scale))
          : h('div.m-two', sel('Pri', 'Priority', ['High', 'Medium', 'Low'].map((x) => [x, x])), fieldBox('Due date', d)),
        txt('Owner', 'Owner'),
        txt('Resp', risk ? 'Mitigation / response (optional)' : 'What is being done (optional)', 2),
        h('button.btn.btn-primary', { type: 'button', onclick: (e) => send(e.currentTarget) }, `Send to ${theTeam()}`)));
  }
};

