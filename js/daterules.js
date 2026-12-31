// Moving dates on the Calendar (Tim, 17 Nov 2026; brief 4.4) and exit plan change control (brief 4.8).
// Who may move each kind of date comes from the Hub's "Date change rules" table (Library; names DCR_Key and DCR_Rule):
//   Fixed            cannot be moved on the calendar; the pop-up says where the date comes from
//   Owner            the item's owner, or the programme office (the panel moves it after a confirmation, with Undo)
//   Programme office the programme office (the same)
//   Rules            the exit plan change rules: the impact preview, then a logged forecast change or a change request
//   CR               a Pending change request; the date moves only when the request is approved
// Keep RULES in step with DATE_RULES in workbook/builder/lib3.py (the defaults, for workbooks that predate the table).
import { h, toast, sure, fmtDate, ed, asOf, dateBox, isoToSerial, plural } from './util.js?v=0.17.26.20261231010405';
import { planNodes, knockOn, assess, withDates } from './planimpact.js?v=0.17.26.20261231010405';

export const RULES = {   // key: [calendar item, where the date comes from, default rule, note]
  deal: ['Closing and long-stop dates', 'Deal set-up (Start Here)', 'Fixed', 'A deal amendment, outside the Hub.'],
  exit: ['TSA planned exit date', 'TSA register', 'CR', 'Through Process a date change, with the fee impact.'],
  notice: ['Exit and extension notice deadlines, extension reminders', 'Worked out from the exit date and the notice periods (set-up)', 'Fixed', 'They follow the exit date. Changing a notice period in set-up needs a change request.'],
  forum: ['Governance meeting', 'Forums (Lists) and Meetings', 'Programme office', 'A moved meeting shows on its new date on the Meetings sheet.'],
  report: ['Workstream report due date', 'The reporting period', 'Programme office', ''],
  interview: ['Readiness interview', 'Readiness interviews', 'Programme office', ''],
  milestone: ['Exit plan milestone', 'Exit plan', 'Rules', 'The exit plan change rules decide whether it needs a change request.'],
  task: ['Exit plan task', 'Exit plan', 'Rules', 'The exit plan change rules decide whether it needs a change request.'],
  day1: ['Day 1 plan task', 'Day 1 plan', 'Programme office', 'A change request if it slips past closing.'],
  f100: ['First 100 days task', 'First 100 days', 'Programme office', 'A change request if it slips past the end of the first 100 days.'],
  action: ['Action due date', 'Actions', 'Owner', 'The owner and the programme office can move it.'],
  issue: ['Issue due date', 'Issues', 'Owner', 'The owner and the programme office can move it.'],
  decision: ['Decision needed by', 'Decisions', 'Programme office', ''],
  obl: ['Contractual obligation due', 'Obligations', 'Programme office', 'Agree the new date with the other party first. No change request.'],
  reg: ['Regulatory filing or approval date', 'Regulatory', 'Programme office', 'A change request if it delays closing or an exit.'],
  tpc: ['Third-party consent date', 'Third parties', 'Programme office', 'A change request if it delays an exit.'],
  dr: ['Data request due date', 'Data requests', 'Programme office', ''],
  wo: ['Work order date', 'Work orders', 'Programme office', 'Check any cost change with the provider. No change request.'],
  invoice: ['Invoice date', 'The billing terms (set-up: the invoice day)', 'Fixed', 'Change the invoice day in set-up.']
};
const WORDS = ['Fixed', 'Owner', 'Programme office', 'Rules', 'CR'];

/** The rule for a kind of date: one of WORDS (UK spelling), from the workbook's table or the default. */
export function ruleFor(store, key) {
  const n = store.names, keys = n.DCR_Key, rules = n.DCR_Rule;
  if (Array.isArray(keys) && Array.isArray(rules)) {
    const i = keys.findIndex((k) => String(k).trim() === key);
    if (i >= 0) {
      const v = String(rules[i] || '').trim();
      const w = WORDS.find((x) => x.toLowerCase() === v.toLowerCase() || ed(x, true).toLowerCase() === v.toLowerCase());
      if (w) return w;
    }
  }
  return RULES[key] ? RULES[key][2] : 'Fixed';
}
export const ruleText = (rule) => ed({
  Fixed: 'Fixed: it cannot be moved on the calendar.', Owner: 'The owner and the programme office can move it.',
  'Programme office': 'The programme office can move it.', Rules: 'The exit plan change rules decide whether it needs a change request.',
  CR: 'Moving it raises a change request; the date moves when the request is approved.' }[rule] || '');

// How each kind of item's date is written. offset: the sheet keeps days from closing rather than a date.
export const TARGETS = {
  action: { t: 'tblActions', id: 'AC ID', col: 'Due date' },
  issue: { t: 'tblIssues', id: 'Issue ID', col: 'Due date' },
  decision: { t: 'tblDecisions', id: 'Decision ID', col: 'Needed by' },
  dr: { t: 'tblDataReq', id: 'DR ID', col: 'Due date' },
  wo: { t: 'tblWO', id: 'WO ID', col: 'Target completion' },
  reg: { t: 'tblREG', id: 'REG ID', col: 'Due date' },
  tpc: { t: 'tblTPC', id: 'TPC ID', col: 'Response due' },
  obl: { t: 'tblOBL', id: 'OBL ID', col: 'Fixed date', also: { 'Rule type': 'Fixed date' } },
  day1: { t: 'tblDay1', id: 'D1 ID', col: 'Days from Day 1', offset: true },
  f100: { t: 'tblFirst100', id: 'ID', col: 'Due on day', offset: true }
};
const num = (v) => Number(v) || 0;
const close = (store) => num(store.names.CloseDate);

/** Write a new date for a calendar item. ev: {key, row, forum, orig}. Returns a function that puts it back. */
export async function applyDate(store, ev, date) {
  if (ev.key === 'forum') {
    const before = meetingEntry(store, ev.forum, ev.orig);
    await setMeetingMove(store, ev.forum, ev.orig, date);
    const sh = calendarMoves(store).find((m) => m.meeting && m.ref === ev.forum && m.from === ev.orig), extra = sh ? sh.to - sh.from : 0;
    return () => setMeetingMove(store, ev.forum, ev.orig, (before ? before.to : ev.orig) + extra);
  }
  const tg = TARGETS[ev.key];
  if (!tg) throw new Error('This date cannot be moved here.');
  await store.need([tg.t]);
  const rec = store.records(tg.t).find((r) => r.i === ev.row);
  const old = rec ? rec.get(tg.col) : '';
  const oldAlso = Object.fromEntries(Object.keys(tg.also || {}).map((k) => [k, rec ? rec.get(k) : '']));
  const value = tg.offset ? date - close(store) : date;
  await store.save(tg.t, ev.row, { ...(tg.also || {}), [tg.col]: value }, { force: true });
  return () => store.save(tg.t, ev.row, { ...oldAlso, [tg.col]: old }, { force: true });
}

// Forum meetings come from each forum's first meeting and frequency, so a moved meeting is kept in Meeting moves (Lists):
// the Governance dates list, the worksheet Calendar and the panel all use the moved date.
export function meetingMoves(store) {
  // where the meeting falls: Meeting moves (Lists) plus any move typed with Move a date on the Calendar sheet (Level 1; Tim, 9 Dec 2026),
  // which the Governance dates list adds on top
  const mv = listMoves(store), sh = calendarMoves(store).filter((m) => m.meeting);
  const out = mv.map((m) => { const s = sh.find((x) => x.ref === m.forum && x.from === m.from); return !s ? m : store.names.MTG_Typed === 'Y' ? { ...m, to: s.to } : { ...m, to: m.to + s.to - s.from }; });
  sh.forEach((s) => { if (!mv.some((m) => m.forum === s.ref && m.from === s.from)) out.push({ i: -1, forum: s.ref, from: s.from, to: s.to, sheet: true }); });
  return out;
}
function listMoves(store) {
  const n = store.names, f = n.MV_Forum || [], a = n.MV_From || [], b = n.MV_To || [];
  return f.map((x, i) => ({ i, forum: String(x || ''), from: num(a[i]), to: num(b[i]) })).filter((m) => m.forum && m.from && m.to);
}
/** Dates moved with Move a date on the Calendar sheet (names MD_*): {type, ref, from, to, meeting, pending}. A row whose date has since been
 *  changed on its own sheet has no From date (the Calendar shows Done) and is left out. */
export function calendarMoves(store) {
  const n = store.names, t = n.MD_Type, r = n.MD_Ref || [], a = n.MD_From || [], b = n.MD_New || [], p = n.MD_Pend || [];
  if (!Array.isArray(t)) return [];
  return t.map((x, i) => ({ type: String(x || ''), ref: String(r[i] || ''), from: num(a[i]), to: num(b[i]), meeting: String(x || '') === ed('Forum meeting'), pending: num(p[i]) === 1 }))
    .filter((m) => m.type && m.ref && m.from && m.to);
}
function meetingEntry(store, forum, from) { return listMoves(store).find((m) => m.forum === forum && m.from === from) || null; }
async function setMeetingMove(store, forum, from, to) {
  // a move typed on the Calendar sheet (Move a date) still adds its days in the Governance dates list, so the Meeting moves entry allows for it
  const sh = calendarMoves(store).find((m) => m.meeting && m.ref === forum && m.from === from);
  if (sh && store.names.MTG_Typed === 'Y') throw new Error('This meeting\'s new date was typed on the Meetings sheet: change it there.');
  if (sh) to -= sh.to - sh.from;
  if (!Array.isArray(store.names.MV_Forum)) throw new Error('This workbook has no Meeting moves table (it comes with workbook v0.11). Change the forum\'s first meeting on the Lists sheet instead.');
  const e = meetingEntry(store, forum, from);
  const back = to === from;
  const i = e ? e.i : (store.names.MV_Forum || []).findIndex((x) => !x);
  if (i < 0) { if (back) return; throw new Error('Meeting moves is full (40 rows). Clear some old ones in Meeting moves, on the Built by the Hub sheet.'); }
  // one readable line in the change log, not three with internal names (XF-036, P1-103)
  const quiet = { quiet: true }, was = e ? e.to : from;
  const log = () => store.writeLog([{ where: 'Calendar', item: `${forum}, meeting of ${fmtDate(from)}`, field: 'Moved to', from: fmtDate(was), to: fmtDate(to) }]).catch(() => {});
  if (back) { await store.writeNameItem('MV_To', i, '', quiet); await store.writeNameItem('MV_From', i, '', quiet); await store.writeNameItem('MV_Forum', i, '', quiet); await log(); return; }
  if (!e) { await store.writeNameItem('MV_Forum', i, forum, quiet); await store.writeNameItem('MV_From', i, from, quiet); }
  await store.writeNameItem('MV_To', i, to, quiet); await log();
}

/** A move that the rule allows directly can still need a change request: Day 1 past closing, a regulatory date past closing
 *  (a condition to closing), a consent past its service's exit. Returns the reason, or ''. */
export function conditionalCR(store, ev, date) {
  const c = close(store);
  if (ev.key === 'day1' && c && date > c) return `It slips past closing (${fmtDate(c)}).`;
  if (ev.key === 'f100' && c && date > c + 100) return `It slips past the end of the first 100 days (${fmtDate(c + 100)}).`;
  if (ev.key === 'reg' && c && date > c && ev.rec && /^Y/i.test(String(ev.rec.get('Condition to closing')))) return `It is a condition to closing and would delay closing (${fmtDate(c)}).`;
  if ((ev.key === 'reg' || ev.key === 'tpc') && ev.rec && ev.rec.get('TSA ID')) {
    const t = store.records('tblTSA').find((r) => r.get('TSA ID') === ev.rec.get('TSA ID'));
    const exit = t ? num(t.get('Planned exit date')) || num(t.get('Forecast exit date')) : 0;
    if (exit && date > exit) return `It would delay the exit of ${ev.rec.get('TSA ID')} (${fmtDate(exit)}).`;
  }
  return '';
}

function modal(title, body, actions, wide) {
  document.querySelector('.modal-back.mv')?.remove();
  const back = h('div.modal-back.mv', { onclick: (e) => { if (e.target === back) back.remove(); } },
    h('div.modal', { role: 'dialog', 'aria-modal': 'true', 'aria-label': title, style: { maxWidth: wide ? '680px' : '520px', width: wide ? 'min(680px, 100%)' : null } }, h('h2', title), body,
      h('div', { style: { display: 'flex', gap: '8px', justifyContent: 'flex-end', marginTop: '12px', flexWrap: 'wrap' } }, actions)));
  back.addEventListener('keydown', (e) => { if (e.key === 'Escape') back.remove(); });
  document.body.appendChild(back);
  setTimeout(() => back.querySelector('button.btn-primary, textarea, input')?.focus(), 0);
  return back;
}

/** Move a calendar item to `date`, by its rule. ev: an event from the Calendar ({key, title, d, row, rec, forum, orig, plan, open}). */
export function moveItem(ctx, ev, date) {
  const { store } = ctx;
  if (!date || date === ev.d) return;
  const rule = ruleFor(store, ev.key);
  if (ev.key === 'exit') { ctx.go('register', { id: ev.rec && ev.rec.get('TSA ID'), dateChange: date }); return; }
  if (rule === 'Fixed') { toast(ed(`${ev.title}: this date is fixed. It comes from ${RULES[ev.key] ? RULES[ev.key][1] : 'the registers'}.`), true); return; }
  if (ev.key === 'interview') { toast('Change interview dates on the Readiness interviews screen.', false, { label: 'Open it', fn: () => ctx.go('interview', { id: ev.rec && ev.rec.get('TSA ID') }) }); return; }
  if (rule === 'Rules' || ev.plan) { openPlanChange(ctx, ev.plan, date); return; }
  const why = conditionalCR(store, ev, date);
  if (rule === 'CR' || why) { openDateCR(ctx, ev, date, why); return; }
  const back = modal(`Move ${ev.short || ev.title}?`,
    h('div', h('p', { style: { margin: 0 } }, `From ${fmtDate(ev.d)} to ${fmtDate(date)}.`),
      h('p.small.muted', { style: { margin: '6px 0 0' } }, `${ruleText(rule)}${ev.owner && rule === 'Owner' ? ` Owner: ${ev.owner}.` : ''}`)),
    [h('button.btn', { type: 'button', onclick: () => back.remove() }, 'Cancel'),
      h('button.btn.btn-primary', { type: 'button', onclick: async (e) => {
        e.currentTarget.disabled = true;
        try {
          const undo = await applyDate(store, ev, date);
          back.remove(); await ctx.rerender();
          toast(`Moved to ${fmtDate(date)}.`, false, { label: 'Undo', fn: async () => { try { await undo(); await ctx.rerender(); toast('Moved back.'); } catch (x) { toast('Could not undo: ' + (x.message || x), true); } } });
        } catch (x) { back.remove(); toast('Could not move it: ' + (x.message || x), true); }
      } }, 'Move it')]);
}

/** CR: raise a Pending "Date change" request; the date moves when it is approved (openDecision in datechange.js). */
function openDateCR(ctx, ev, date, why) {
  const { store } = ctx;
  const reason = h('textarea', { rows: 3, placeholder: 'Why the date needs to change, and who asked' });
  const go = h('button.btn.btn-primary', { type: 'button' }, 'Raise the change request');
  go.addEventListener('click', async () => {
    if ((!reason.value.trim()) && !sure('Say why the date needs to change')) return;
    go.disabled = true;
    try {
      await store.need(['tblChange']);
      await store.add('tblChange', {
        'Request type': 'Date change', 'TSA ID': ev.rec && ev.rec.get('TSA ID') ? ev.rec.get('TSA ID') : '',
        Title: `Move ${ev.short || ev.title} to ${fmtDate(date)}`, 'Raised on': asOf(store.names), 'Proposed exit date': date,
        'Item ID': itemRef(ev), 'Impact summary': `${reason.value.trim()} Moves ${ev.short || ev.title} from ${fmtDate(ev.d)} to ${fmtDate(date)}.${why ? ' ' + why : ''}`,
        Status: 'Pending'
      });
      back.remove();
      toast('Change request raised. The date moves when it is approved (Change requests › Record decision).');
      ctx.rerender();
    } catch (x) { go.disabled = false; toast('Could not raise it: ' + (x.message || x), true); }
  });
  const back = modal('This move needs a change request',
    h('div', { style: { display: 'flex', flexDirection: 'column', gap: '10px' } },
      h('p', { style: { margin: 0 } }, `${ev.short || ev.title}: from ${fmtDate(ev.d)} to ${fmtDate(date)}.`),
      h('div.banner.warn', { style: { margin: 0 } }, ed(why || `${RULES[ev.key] ? RULES[ev.key][0] : 'This date'}: ${RULES[ev.key] && RULES[ev.key][3] ? RULES[ev.key][3] + ' ' : ''}A change request is needed.`)),
      h('p.small.muted', { style: { margin: 0 } }, 'It goes into Change Requests as Pending and on the change forum\'s agenda. The date stays as it is until the request is approved.'),
      h('div.field', h('label.field-label', 'Reason'), reason)),
    [h('button.btn', { type: 'button', onclick: () => back.remove() }, 'Cancel'), go]);
}

// The item a Date change request moves, as text in its Item ID: the item's ID, or the meeting and its usual date.
function itemRef(ev) {
  if (ev.key === 'forum') return `Meeting: ${ev.forum} (${ev.orig})`;
  const tg = TARGETS[ev.key];
  return tg && ev.rec ? String(ev.rec.get(tg.id) || '') : '';
}
/** Approved Date change: apply it. Returns a sentence for the toast. */
export async function applyApprovedDate(store, cr) {
  const ref = String(cr.get('Item ID') || ''), date = num(cr.get('Proposed exit date'));
  if (!ref || !date) return '';
  const m = /^Meeting: (.+) \((\d+)\)$/.exec(ref);
  if (m) { await setMeetingMove(store, m[1], Number(m[2]), date); return `${m[1]} now meets on ${fmtDate(date)}.`; }
  for (const [key, tg] of Object.entries(TARGETS)) {
    await store.need([tg.t]).catch(() => {});
    if (!store.has(tg.t)) continue;
    const rec = store.records(tg.t).find((r) => String(r.get(tg.id)) === ref);
    if (rec) { await applyDate(store, { key, row: rec.i }, date); return `${ref} now falls on ${fmtDate(date)}.`; }
  }
  return '';
}

// ---------------------------------------------------------------- exit plan changes (brief 4.8)
/** The impact preview for moving plan item `id` to finish on `finish` (and start on `start`, if given). */
export function openPlanChange(ctx, id, finish, start, opts = {}) {
  const { store } = ctx;
  const cr = opts.cr || null;   // a New request from the change request form (P1) under review: it becomes the Plan change, or is closed
  const nodes = planNodes(store.records('tblPlan'));
  const me = nodes.get(id);
  if (!me) { toast('That plan item was not found.', true); return; }
  if (me.type === 'TSA exit') { ctx.go('register', { id: me.tsa, dateChange: finish }); return; }
  const moves = knockOn(nodes, id, start || 0, finish);
  if (!moves.size) { if (cr) toast('That is already the planned finish: nothing to move.', true); return; }
  const a = assess(nodes, moves, id, store.records('tblTSA'), store.names);
  const d = (t) => withDates(t, fmtDate);
  const reason = h('textarea', { rows: 3, placeholder: 'Why the date needs to change' });
  if (cr) reason.value = [cr.get('Requested by') ? `Asked by ${cr.get('Requested by')}.` : '', cr.get('Reason for the change') || ''].filter(Boolean).join(' ');
  const groups = Object.entries(a.byWs).map(([ws, list]) => h('div', { style: { marginTop: '6px' } },
    h('b.small', `${ws}${ws === me.ws ? '' : ' (another workstream)'}`),
    h('ul.small', { style: { margin: '2px 0 0', paddingLeft: '18px' } }, list.map((x) => h('li', `${x.id} ${x.n.name}: ${x.from.f === x.to.f ? `starts ${fmtDate(x.from.s)} → ${fmtDate(x.to.s)}` : `${fmtDate(x.from.f)} → ${fmtDate(x.to.f)}`}`)))));
  const tsaList = a.tsa.length ? h('div.small', { style: { marginTop: '8px' } }, h('b', 'TSA services affected'),
    h('ul', { style: { margin: '2px 0 0', paddingLeft: '18px' } }, a.tsa.map((t) => h('li', { style: t.over ? { color: 'var(--r-fg)', fontWeight: 600 } : null },
      `${t.id} ${t.name}: exit ${fmtDate(t.exit)}, ${t.margin == null ? '' : t.margin >= 0 ? `${plural(t.margin, 'day')} to spare` : `${plural(-t.margin, 'day')} late`}`)))) : null;
  const verdict = a.needsCR
    ? h('div.banner.warn', { style: { margin: '10px 0 0' } }, h('b', 'Needs a change request: '), d(a.reasons[0]), a.reasons.length > 1 ? h('ul.small', { style: { margin: '4px 0 0', paddingLeft: '18px' } }, a.reasons.slice(1).map((r) => h('li', d(r)))) : null)
    : h('div.banner.info', { style: { margin: '10px 0 0' } }, h('b', 'No change request needed. '), `The new dates are saved${moves.size > 1 ? ', with the items downstream,' : ''} and logged as a forecast change.`);
  const warn = a.warnings.length ? h('div.banner.warn', { style: { margin: '10px 0 0' } }, a.warnings.map((w) => h('div', d(w)))) : null;
  const go = h('button.btn.btn-primary', { type: 'button' }, a.needsCR ? 'Raise the change request' : 'Save the new dates');
  const agreed = h('input', { type: 'checkbox', id: 'pc-agreed' });   // agreed already: the dates move now, with the record made (Tim, 30 Dec 2026)
  agreed.addEventListener('change', () => { go.textContent = agreed.checked ? 'Move the dates now' : 'Raise the change request'; });
  go.addEventListener('click', async () => {
    if ((a.needsCR && !reason.value.trim()) && !sure('Say why the date needs to change')) return;
    go.disabled = true;
    try {
      const msg = a.needsCR && !agreed.checked ? await raisePlanCR(store, nodes, moves, id, a, reason.value.trim(), cr) : await applyPlanMoves(store, nodes, moves, id, reason.value.trim(), cr, agreed.checked);
      back.remove(); await ctx.rerender(); toast(msg);
    } catch (x) { go.disabled = false; toast('Could not save: ' + (x.message || x), true); }
  });
  const back = modal(`Move ${id}: ${me.name}`,
    h('div', { style: { display: 'flex', flexDirection: 'column' } },
      h('p.small.muted', { style: { margin: 0 } }, `${moves.get(id).to.s !== me.start ? `Start from ${fmtDate(me.start)} to ${fmtDate(moves.get(id).to.s)}. ` : me.start ? `Start stays ${fmtDate(me.start)}. ` : ''}${moves.get(id).to.f !== me.finish ? `Finish from ${fmtDate(me.finish)} to ${fmtDate(moves.get(id).to.f)}. ` : `Finish stays ${fmtDate(me.finish)}. `}${moves.size > 1 ? `${plural(moves.size - 1, 'item')} downstream move${moves.size === 2 ? 's' : ''} with it.` : moves.get(id).to.f < me.finish ? 'Nothing downstream moves: items that were moved later before stay where they are.' : 'Nothing downstream moves.'}`),
      groups, tsaList, a.critEnd ? h('div.small', { style: { marginTop: '6px' } }, `The critical path now ends ${fmtDate(a.critEnd.to)} (was ${fmtDate(a.critEnd.from)}).`) : null,
      cr ? h('p.small', { style: { margin: '8px 0 0' } }, `Reviewing ${cr.get('CR ID') || 'a new request'}${cr.get('Requested by') ? ` from ${cr.get('Requested by')}` : ''}.`) : null,
      verdict, a.needsCR ? h('div', { style: { display: 'flex', gap: '8px', alignItems: 'center', marginTop: '8px' } }, agreed, h('label', { for: 'pc-agreed' }, 'It is already agreed: move the dates now')) : null, warn,
      h('div.field', { style: { marginTop: '10px' } }, h('label.field-label', a.needsCR ? 'Reason (for the change forum)' : 'Reason (optional)'), reason)),
    [h('button.btn', { type: 'button', onclick: () => { back.remove(); if (opts.onCancel) opts.onCancel(); } }, 'Cancel'), go], true);
  // Escape or a click outside is the same answer as Cancel, with the same message
  const cancel = back.querySelector('.modal .btn:not(.btn-primary)');
  back.__cancel = cancel;
  back.addEventListener('click', (e) => { if (e.target === back) { e.stopImmediatePropagation(); cancel.click(); } }, true);
  back.addEventListener('keydown', (e) => { if (e.key === 'Escape') { e.stopPropagation(); cancel.click(); } });
}

const rowsOf = (nodes, moves, fn) => [...moves].map(([k, mv]) => ({ i: nodes.get(k).i, changes: fn(mv) }));

/** No request needed: the new dates go straight in, the knock-on included, logged as a Forecast change. */
export async function applyPlanMoves(store, nodes, moves, id, reason, cr, agreed = false) {
  const why = agreed ? 'Already agreed' : 'Within the plan change rules: no approval needed';
  await store.saveMany('tblPlan', rowsOf(nodes, moves, (mv) => ({ 'Planned start': mv.to.s, 'Planned finish': mv.to.f })));
  const me = nodes.get(id), mv = moves.get(id);
  await store.need(['tblChange']);
  const impact = `${reason ? reason + ' ' : ''}${id} ${mv.from.f === mv.to.f ? `now starts ${fmtDate(mv.to.s)} (was ${fmtDate(mv.from.s)}); its finish stays ${fmtDate(mv.to.f)}` : `moves from ${fmtDate(mv.from.f)} to ${fmtDate(mv.to.f)}`}${moves.size > 1 ? `, with ${plural(moves.size - 1, 'item')} downstream` : ''}. No change request needed.`;
  if (cr) {   // a request from the form that the plan rules allow: done, and closed with the reason
    await store.save('tblChange', cr.i, { 'Item ID': id, 'Impact summary': impact, Status: 'Implemented', Decision: why, 'Decision date': asOf(store.names) });
    return `Saved. ${moves.size > 1 ? `${plural(moves.size, 'item')} moved` : 'The item moved'}; ${cr.get('CR ID') || 'the request'} is closed as implemented (${agreed ? 'already agreed' : 'no approval needed'}).`;
  }
  await store.add('tblChange', {
    'Request type': agreed ? 'Plan change' : 'Forecast change', 'TSA ID': me.tsa, Title: `Plan dates moved: ${me.name}`, 'Raised on': asOf(store.names), 'Item ID': id,
    'Impact summary': impact, Status: 'Implemented', Decision: why, 'Decision date': asOf(store.names)
  });
  return `Saved. ${moves.size > 1 ? `${plural(moves.size, 'item')} moved` : 'The item moved'}, ${agreed ? 'and Change Requests has the record' : 'logged as a forecast change'}.`;
}

/** A request is needed: a Pending Plan change with the impact written for you; the items show their proposed dates. */
export async function raisePlanCR(store, nodes, moves, id, a, reason, cr) {
  const me = nodes.get(id), mv = moves.get(id);
  await store.need(['tblChange']);
  const lines = Object.entries(a.byWs).map(([ws, list]) => `${ws}: ${list.map((x) => `${x.id} ${fmtDate(x.from.f)} → ${fmtDate(x.to.f)}`).join('; ')}`);
  const row = {
    'Request type': 'Plan change', 'TSA ID': me.tsa, Title: `Plan change: ${me.name} to ${fmtDate(mv.to.f)}`, 'Raised on': cr ? cr.get('Raised on') || asOf(store.names) : asOf(store.names), 'Item ID': id,
    'Impact summary': [reason, ...a.reasons.map((r) => withDates(r, fmtDate)), `Moves: ${lines.join('. ')}.`].filter(Boolean).join(' '), Status: 'Pending'
  };
  let i;
  if (cr) { i = cr.i; await store.save('tblChange', i, row); } else i = await store.add('tblChange', row);
  const rec = store.records('tblChange').find((r) => r.i === i);
  const crId = (rec && rec.get('CR ID')) || (cr && cr.get('CR ID')) || `CR-${String(i + 1).padStart(3, '0')}`;
  await store.saveMany('tblPlan', rowsOf(nodes, moves, (m) => ({ 'Proposed start': m.to.s, 'Proposed finish': m.to.f, 'Change request': crId })));
  return `Change request ${crId} ${cr ? 'is now Pending' : 'raised'} for the change forum. The plan keeps its current dates until it is approved.`;
}

/** The forum's decision on a Plan change: approved applies the proposed dates; rejected clears them and asks the owner to recover. */
export async function decidePlanCR(store, cr, approved) {
  await store.need(['tblPlan']);
  const crId = String(cr.get('CR ID') || `CR-${String(cr.i + 1).padStart(3, '0')}`);
  const rows = store.records('tblPlan').filter((r) => String(r.get('Change request')) === crId);
  if (approved) {
    await store.saveMany('tblPlan', rows.map((r) => ({ i: r.i, changes: { 'Planned start': r.get('Proposed start') || r.get('Planned start'), 'Planned finish': r.get('Proposed finish') || r.get('Planned finish'), 'Proposed start': '', 'Proposed finish': '', 'Change request': '' } })));
    return `${plural(rows.length, 'plan item')} moved to the approved dates.`;
  }
  await store.saveMany('tblPlan', rows.map((r) => ({ i: r.i, changes: { 'Proposed start': '', 'Proposed finish': '', 'Change request': '' } })));
  const item = store.records('tblPlan').find((r) => String(r.get('Activity ID')) === String(cr.get('Item ID')));
  if (item && store.has('tblActions')) {
    await store.add('tblActions', { Action: `Recover the plan for ${item.get('Activity ID')} ${item.get('Activity')}: plan change ${crId} was rejected`, Owner: item.get('Owner'), 'Linked ID': item.get('Activity ID') }).catch(() => {});
  }
  return 'Rejected. The plan keeps its dates, and the owner has an action to recover it.';
}

/** For the plan screen: move an item by typing its new finish (and start). */
export function planDateField(ctx, rec) {
  const box = dateBox(Number(rec.get('Planned finish')) || '', { 'aria-label': 'New planned finish' });
  const go = h('button.btn.btn-sm', { type: 'button', onclick: () => { const d = isoToSerial(box.value); if (d) openPlanChange(ctx, rec.get('Activity ID'), d); } }, 'Check the impact');
  return h('div', { style: { display: 'flex', gap: '6px', alignItems: 'center', flexWrap: 'wrap' } }, box, go);
}
