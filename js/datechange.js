// Change control on exit dates (evaluation brief B, Tim 6 Nov 2026).
// The programme office runs change control, so the action is "Process a date change": it raises a change request
// in Change Requests (status Pending) with the impact worked out. The planned exit date only moves when the forum
// approves it: the workbook's Planned exit date formula takes the latest approved Extend or Early exit request.
// A forecast exit date stays editable; moving it is logged in Change Requests as a "Forecast change".
import { h, toast, sure, fmtDate, fmtMoney, plural, serialToIso, isoToSerial, fromSerial, asOf, realToday, dateBox, dateProblem } from './util.js?v=0.17.27.20261231203608';
import { decidePlanCR, applyApprovedDate } from './daterules.js?v=0.17.27.20261231203608';
import { ptOn, markupRule } from './findata.js?v=0.17.27.20261231203608';
import { feeRule } from './fees.js?v=0.17.27.20261231203608';
import { openFeeChange } from './feechange.js?v=0.17.27.20261231203608';

const num = (v) => Number(v) || 0;
const monthsBetween = (a, b) => { const x = fromSerial(a), y = fromSerial(b); return (y.getUTCFullYear() - x.getUTCFullYear()) * 12 + (y.getUTCMonth() - x.getUTCMonth()); };
export const OPEN_CR = /^(Draft|Submitted|Pending|Under review)$/;

/** What moving a service's exit from `from` to `to` does: months, fees, notice deadline, plan items, interviews. */
/** True when the Hub's own side receives this service's fees: a reverse TSA in a buyer's Hub, or a forward TSA in a seller's. */
export function weReceive(store, rec) {
  const id = String(rec.get('TSA ID') || ''), dir = rec.get('Direction') || (/^rTSA/i.test(id) ? 'Reverse' : 'Forward');
  return (dir === 'Reverse') === (store.names.Perspective !== 'Seller');
}
/** "Reverse TSA: Quillmere Life provides this service and Farnholt Mutual pays." */
export function whoLine(store, rec) {
  const n = store.names, buyer = n.BuyerName || 'the buyer', seller = n.SellerName || 'the seller';
  const id = String(rec.get('TSA ID') || ''), rev = (rec.get('Direction') || (/^rTSA/i.test(id) ? 'Reverse' : 'Forward')) === 'Reverse';
  return rev ? `Reverse TSA: ${buyer} provides this service and ${seller} pays.` : `TSA: ${seller} provides this service and ${buyer} pays.`;
}
export function impactOf(store, rec, from, to) {
  const n = store.names, sym = n.CcySym || '';
  const out = { months: 0, fees: 0, lines: [] };
  if (!from || !to || from === to) return out;
  out.months = monthsBetween(from, to);
  // the fees for the months added or removed, with the contract's extension mark-ups (as the Cost Tracker; 9 Dec 2026)
  const feeAt = feeRule(rec), mks = num(rec.get('Mark-up starts')), MK = markupRule(store);
  const ms = (d) => { const x = fromSerial(d); return Date.UTC(x.getUTCFullYear(), x.getUTCMonth(), 1) / 864e5 + 25569; };
  // a month is charged when it starts before the exit, as on the Cost Tracker: so count the first days of months between the two dates
  const a = Math.min(from, to), b = Math.max(from, to), lo = ms(a) === a ? a : (() => { const x = fromSerial(a); return Date.UTC(x.getUTCFullYear(), x.getUTCMonth() + 1, 1) / 864e5 + 25569; })();
  const k = lo < b ? monthsBetween(lo, b) + (ms(b) === b ? 0 : 1) : 0;
  out.feeMonths = Math.sign(to - from) * k;
  let plain = 0, marked = 0;
  for (let i = 0; i < k; i++) { const x = fromSerial(lo); const m = Date.UTC(x.getUTCFullYear(), x.getUTCMonth() + i, 1) / 864e5 + 25569; const fee = feeAt(m); plain += fee; marked += fee * MK.contract(m, mks); }
  const sign = Math.sign(to - from), whole = fromSerial(from).getUTCDate() === fromSerial(to).getUTCDate() && out.months !== 0;
  out.fees = sign * marked; out.plain = sign * plain; out.markup = sign * (marked - plain);
  const later = to > from;
  out.lines.push(`${later ? 'Exit moves later' : 'Exit moves earlier'} by ${whole ? plural(Math.abs(out.months), 'month') : plural(Math.abs(to - from), 'day')} (${fmtDate(from)} → ${fmtDate(to)}).${whole ? '' : ` Fees are worked out by whole months: ${k ? `this ${later ? 'adds' : 'takes off'} ${plural(k, 'month')}` : 'this changes none'}. Agree any part-month fee with the other party.`}`);
  // who pays (Tim, 9 Dec 2026): on a reverse TSA a buyer's Hub provides the service, so an extension is income, not a cost
  out.income = weReceive(store, rec);
  out.who = whoLine(store, rec);
  const mk = out.markup ? `, of which ${fmtMoney(Math.abs(out.markup), sym)} is the extension mark-up` : '';
  if (out.fees) out.lines.push(out.income
    ? `${out.fees > 0 ? 'Adds about' : 'Removes about'} ${fmtMoney(Math.abs(out.fees), sym)} ${out.fees > 0 ? 'to' : 'from'} the fees we receive${mk}. ${out.who}`
    : `${out.fees > 0 ? 'Adds about' : 'Saves about'} ${fmtMoney(Math.abs(out.fees), sym)} ${out.fees > 0 ? 'to' : 'in'} the fees we pay${mk}. ${out.who}`);
  // Notice (Tim, 4 Dec 2026, test 84): an early exit needs the early exit notice before the new date; an extension needs the
  // extension notice before the current exit date. Warn when the date chosen doesn't leave it.
  const T = asOf(n);
  const notice = num(rec.get(later ? 'On-time exit notice (days)' : 'Early exit notice (days)')) || num(rec.get('On-time exit notice (days)'));
  if (notice) out.lines.push(`The exit notice deadline becomes ${fmtDate(to - notice)}${to - notice < T ? ' (already passed)' : ''}.`);
  if (!later && notice && to - notice < T) {
    out.warn = `Notice period not met: an early exit needs ${notice} days' notice, so ${fmtDate(to)} needed notice by ${fmtDate(to - notice)}. Giving notice today (${fmtDate(T)}), the earliest exit date is ${fmtDate(T + notice)}. Agree a shorter notice with the provider, or choose a later date.`;
  }
  const extN = num(rec.get('Extension notice (days)'));
  if (later && extN && from - extN < T) {
    out.warn = `Extension notice not met: an extension needs ${extN} days' notice before the current exit (${fmtDate(from)}), so by ${fmtDate(from - extN)}${from - extN < T ? ', which has passed' : ''}. The provider would have to agree to it.`;
  }
  // the register's own limit for this service: past it, the contract gives no right to extend (Fable, 24 Dec 2026)
  const most = num(rec.get('Maximum extension (months)')), end0 = num(rec.get('Initial end date'));
  if (later && rec.get('Qualifies for extension') === 'N' && end0 && to > end0) out.lines.push('The register says this service can\'t be extended under the contract. The provider would have to agree to it.');
  else if (later) { if (pastMost(rec, to)) out.lines.push(`Longer than this service can be extended: at most ${plural(most, 'month')} after ${fmtDate(end0)}. The provider would have to agree to it.`); }
  const long = num(n.LongStop);
  if (long && to > long) out.lines.push(`Beyond the long-stop date (${fmtDate(long)}): this needs a special approval.`);
  const id = rec.get('TSA ID');
  const plan = store.records('tblPlan').filter((r) => r.get('TSA ID') === id && r.get('Status') !== 'Complete');
  const hit = later ? plan.filter((r) => r.get('Type') === 'TSA exit' || num(r.get('Planned finish')) >= from)
    : plan.filter((r) => num(r.get('Planned finish')) > to);
  if (hit.length) out.lines.push(`${plural(hit.length, 'exit plan item')} ${later ? 'can move with it' : 'now finish after the new exit date and need re-planning'}.`);
  // pass-through charges linked to the service (P7) run on or stop with it
  if (ptOn(store)) {
    const ptr = store.records('tblPassThrough').filter((r) => r.get('TSA ID') === id && !/^(Cancelled|Canceled|Ended)$/.test(r.get('Status')) && r.get('Frequency') !== 'One-off');
    const pm = ptr.reduce((a, r) => a + num(r.get('New amount per month (reporting currency)') || r.get('Per month (reporting currency)')), 0);
    if (pm) { out.pt = out.feeMonths * pm; out.lines.push(`Linked pass-through (${ptr.map((r) => r.get('PT ID')).join(', ')}) ${out.pt > 0 ? 'adds about' : 'saves about'} ${fmtMoney(Math.abs(out.pt), sym)}: move ${ptr.length === 1 ? 'its' : 'their'} To date with the exit.`); }
  }
  const pts = [n.RevPt1, n.RevPt2, n.RevPt3, n.RevPt4].map(num).filter(Boolean);
  if (pts.length) out.lines.push(`Readiness interviews move to ${pts.map((p) => fmtDate(to - p, true)).join(', ')}.`);
  return out;
}

const DATE_CR = ['Extend', 'Early exit', 'Terminate'];
const exitNow = (rec) => num(rec.get('Planned exit date')) || num(rec.get('Initial end date'));
const waitingText = (list) => list.map((r) => `${r.get('CR ID') || 'a request'} (${String(r.get('Status')).toLowerCase()}${num(r.get('Proposed exit date')) ? `, to ${fmtDate(num(r.get('Proposed exit date')))}` : ''})`).join(', ');
/** Change requests for this service that are still waiting for a decision. */
export function pendingFor(store, id) {
  return store.records('tblChange').filter((r) => r.get('TSA ID') === id && OPEN_CR.test(r.get('Status')) && DATE_CR.includes(r.get('Request type')));
}

function modal(title, body, actions) {
  document.querySelector('.modal-back')?.remove();
  const back = h('div.modal-back', { onclick: (e) => { if (e.target === back) back.remove(); } },
    h('div.modal', { role: 'dialog', 'aria-modal': 'true', 'aria-label': title, style: { maxWidth: '560px' } }, h('h2', title), body,
      h('div', { style: { display: 'flex', gap: '8px', justifyContent: 'flex-end', marginTop: '12px' } }, actions)));
  back.addEventListener('keydown', (e) => { if (e.key === 'Escape') back.remove(); });
  document.body.appendChild(back);
  return back;
}

/** Why a date cannot be a planned exit date, or '' (P3-028). */
export function exitDateProblem(store, to) {
  const close = num(store.names.CloseDate), T = asOf(store.names);
  if (close && to <= close) return `${fmtDate(to)} is on or before closing (${fmtDate(close)}), when the service starts. Pick a later date.`;
  if (to < T) return `${fmtDate(to)} has already passed. If the service has ended, enter its Actual exit date on the Exit tab instead.`;
  return '';
}

/** "Process a date change": raise a Pending change request with its impact. opts.cr: a New request from the change request
 *  form (P1) being reviewed; it becomes the Pending request instead of a new row. */
export function openDateChange(ctx, rec, proposed, opts = {}) {
  const { store } = ctx;
  const cr = opts.cr || null;
  const planned = num(rec.get('Planned exit date')) || num(rec.get('Initial end date'));
  const forums = (store.options({ h: 'Approval forum', t: 'I', dv: { name: 'L_Forum' } }) || []);
  const date = dateBox(proposed || planned, { 'aria-label': 'New planned exit date' });
  const reason = h('textarea', { rows: 3, placeholder: 'Why the date needs to change, and who asked' });
  if (cr) reason.value = [cr.get('Requested by') ? `Asked by ${cr.get('Requested by')}.` : '', cr.get('Reason for the change') || ''].filter(Boolean).join(' ');
  const forum = h('select', { 'aria-label': 'Approval forum' }, forums.map((f) => h('option', { value: f }, f)));
  const def = forums.find((f) => /change|separation committee/i.test(f)); if (def) forum.value = def;
  if (cr && cr.get('Approval forum') && forums.includes(cr.get('Approval forum'))) forum.value = cr.get('Approval forum');
  if (opts.forum && forums.includes(opts.forum)) forum.value = opts.forum;
  const waiting = pendingFor(store, rec.get('TSA ID')).filter((r) => !cr || r.i !== cr.i);
  const waitNote = waiting.length ? h('div.banner.warn', `Already waiting for a decision on this service: ${waitingText(waiting)}. Record that decision first, or this will be a second request for the same date.`) : null;
  const imp = h('div.banner.info', { style: { margin: '8px 0 0' } });
  const show = () => {
    const to = isoToSerial(date.value);
    const bad = date.bad ? dateProblem(date.typed) : to ? exitDateProblem(store, to) : '';
    if (bad) { imp.replaceChildren(h('div', { style: { color: 'var(--r-fg)', fontWeight: 600 } }, bad)); return; }
    const i = impactOf(store, rec, planned, to);
    imp.replaceChildren(...(i.lines.length ? i.lines.map((l) => h('div', l)) : [h('div', 'Pick the new exit date to see the impact.')]),
      ...(i.warn ? [h('div', { style: { color: 'var(--r-fg)', fontWeight: 600, marginTop: '4px' } }, '⚠ ' + i.warn)] : []));
  };
  date.addEventListener('input', show);
  const go = h('button.btn.btn-primary', { type: 'button' }, cr ? 'Send to the forum' : 'Raise the change request');
  // agreed before anyone opened this window: one step, not a request and then a decision (Tim, 30 Dec 2026)
  const agreed = h('input', { type: 'checkbox', id: 'dc-agreed' });
  agreed.addEventListener('change', () => { go.textContent = agreed.checked ? 'Move the date now' : cr ? 'Send to the forum' : 'Raise the change request'; });
  go.addEventListener('click', async () => {
    const to = isoToSerial(date.value);
    if (!to || to === planned) { toast('Pick a new exit date', true); return; }
    const bad = exitDateProblem(store, to); if ((bad) && !sure(bad)) return;
    if ((!reason.value.trim()) && !sure('Say why the date needs to change')) return;
    const same = waiting.find((r) => num(r.get('Proposed exit date')) === to);
    if ((same) && !sure(`${same.get('CR ID') || 'A request'} already asks for ${fmtDate(to)} and is waiting for a decision. Record that decision on Change Requests.`)) return;
    const i = impactOf(store, rec, planned, to);
    go.disabled = true;
    try {
      await store.need(['tblChange']);
      const row = {
        'Request type': to > planned ? 'Extend' : 'Early exit', 'TSA ID': rec.get('TSA ID'),
        Title: `${to > planned ? 'Extend' : 'Early exit'}: ${rec.get('Service name')} to ${fmtDate(to)}`,
        'Raised on': cr ? cr.get('Raised on') || asOf(store.names) : asOf(store.names), 'Exit date before change': planned, 'Proposed exit date': to,
        'Impact summary': `${reason.value.trim()} ${i.lines.join(' ')}${i.warn ? ' ' + i.warn : ''}`.trim(), 'Approval forum': forum.value, Status: 'Pending',
        ...(agreed.checked ? { Status: 'Approved', Decision: `Already agreed${forum.value ? ': ' + forum.value : ''}`, 'Decision date': asOf(store.names) } : {})
      };
      if (cr) await store.save('tblChange', cr.i, row); else await store.add('tblChange', row);
      back.remove();
      toast(agreed.checked ? `Done. The planned exit date is now ${fmtDate(to)}; Change Requests has the record.` : `${cr ? `${cr.get('CR ID') || 'The request'} is now Pending` : 'Change request raised'} and waiting for ${forum.value || 'the forum'}. The planned exit date moves when it is approved.`);
      ctx.rerender();
    } catch (e) { go.disabled = false; toast('Could not raise it: ' + (e.message || e), true); }
  });
  const back = modal(cr ? `Process a date change: ${cr.get('CR ID') || 'new request'}` : 'Process a date change',
    h('div', { style: { display: 'flex', flexDirection: 'column', gap: '10px' } },
      h('p.small.muted', { style: { margin: 0 } }, `${rec.get('TSA ID')} ${rec.get('Service name')}. The planned exit date is part of the agreed plan (now ${fmtDate(planned)}). This raises a change request in Change Requests, shown in the forum's governance pack under outstanding items. The date moves only when the forum approves it.`),
      h('div.field', h('label.field-label', 'New planned exit date'), date),
      h('div', { style: { display: 'flex', gap: '8px', alignItems: 'center' } }, agreed, h('label', { for: 'dc-agreed' }, 'It is already agreed: move the date now')),
      h('div.field', h('label.field-label', 'Approval forum'), forum),
      h('div.field', h('label.field-label', 'Reason'), reason),
      waitNote, imp),
    [h('button.btn', { type: 'button', onclick: () => back.remove() }, 'Cancel'), go]);
  show();
  return back;
}

/** Record the forum's decision on a pending date change. */
export function openDecision(ctx, cr) {
  const { store } = ctx;
  const opened = { Status: cr.get('Status') };   // what the decision is being made on
  const forums = (store.options({ h: 'Approval forum', t: 'I', dv: { name: 'L_Forum' } }) || []);
  const forum = h('select', { 'aria-label': 'Forum' }, forums.map((f) => h('option', { value: f }, f)));
  if (cr.get('Approval forum')) forum.value = cr.get('Approval forum');
  const date = dateBox(asOf(store.names), { 'aria-label': 'Decision date' });
  const note = h('input', { type: 'text', placeholder: 'Optional: minute reference or conditions' });
  // an extension's mark-up (Tim, 9 Dec 2026): the forum may waive it or agree another rate for the months the extension adds
  const isExt = String(cr.get('Request type')) === 'Extend' && store.t.tblChange.idx['Mark-up agreed (%)'] != null;
  let mkField = null, mkChoice = null, mkOther = null, mkNote = null;
  if (isExt) {
    const svc = store.records('tblTSA').find((r) => r.get('TSA ID') === cr.get('TSA ID'));
    const im = svc && num(cr.get('Proposed exit date')) > exitNow(svc) ? impactOf(store, svc, exitNow(svc), num(cr.get('Proposed exit date'))) : null;
    const sym = store.names.CcySym || '';
    mkChoice = h('select', { 'aria-label': 'Extension mark-up' },
      h('option', { value: 'contract' }, 'As in the contract'), h('option', { value: 'waived' }, 'Mark-up waived (0%)'), h('option', { value: 'other' }, 'Another rate'),
      h('option', { value: 'free' }, 'No charge for these months'));
    mkOther = h('input', { type: 'number', min: 0, max: 100, step: 0.5, 'aria-label': 'Agreed mark-up (%)', placeholder: '%', style: { width: '80px' }, hidden: true });
    const was = cr.get('Mark-up agreed (%)');
    if (was !== '' && was != null) { if (num(was) <= -1) mkChoice.value = 'free'; else if (num(was) === 0) mkChoice.value = 'waived'; else { mkChoice.value = 'other'; mkOther.hidden = false; mkOther.value = Math.round(num(was) * 1000) / 10; } }
    mkNote = h('p.small.muted', { style: { margin: '4px 0 0' } });
    const show = () => {
      mkOther.hidden = mkChoice.value !== 'other';
      if (!im || !im.feeMonths) { mkNote.textContent = ''; return; }
      const pct = mkChoice.value === 'free' ? -1 : mkChoice.value === 'waived' ? 0 : mkChoice.value === 'other' ? num(mkOther.value) / 100 : null;
      const side = im.income ? 'we receive' : 'we pay';
      if (pct === -1) { mkNote.textContent = `No charge: the ${plural(Math.abs(im.feeMonths), 'month')} added cost nothing. ${im.income ? `This gives up ${fmtMoney(Math.abs(im.fees), sym)} of income` : `This saves ${fmtMoney(Math.abs(im.fees), sym)}`} against the contract. ${im.who}`; return; }
      mkNote.textContent = (im.markup
        ? `Fees ${side} for the months added: ${fmtMoney(im.fees, sym)} with the contract mark-up (${fmtMoney(im.markup, sym)}); ${fmtMoney(pct == null ? im.fees : im.plain * (1 + pct), sym)} ${pct == null ? 'as agreed' : `at ${Math.round(pct * 1000) / 10}%`}.`
          + (pct === 0 && im.markup ? (im.income ? ` Waiving it gives up ${fmtMoney(Math.abs(im.markup), sym)} of income.` : ` Waiving it saves ${fmtMoney(Math.abs(im.markup), sym)}.`) : '')
        : `These months are within the initial term, so no extension mark-up applies (${fmtMoney(im.plain, sym)} ${side}).`) + ' ' + im.who;
    };
    mkChoice.addEventListener('change', show); mkOther.addEventListener('input', show); show();
    mkField = h('div.field', h('label.field-label', { title: 'The forum can waive the extension mark-up, agree a different rate, or agree no charge at all for the months this extension adds. The TSA Cost Tracker and Finance use it once the request is approved.' }, 'Extension mark-up'),
      h('div', { style: { display: 'flex', gap: '8px', alignItems: 'center' } }, mkChoice, mkOther), mkNote);
  }
  // the date may have moved since the request was raised (an extension applied meanwhile). Approving it then left the date alone, said that it had
  // moved, and counted its cost in the approved total, so it can only be rejected (RX30, 25 Dec 2026)
  const svcNow = DATE_CR.includes(String(cr.get('Request type'))) ? store.records('tblTSA').find((r) => r.get('TSA ID') === cr.get('TSA ID')) : null;
  const nowAt = svcNow ? exitNow(svcNow) : 0, wasAt = num(cr.get('Exit date before change')), toAt = num(cr.get('Proposed exit date'));
  const moved = !!(nowAt && wasAt && toAt && nowAt !== wasAt);
  const movedNote = moved ? h('div.banner.warn', h('b', 'This request is out of date: it can\'t be approved. '), `When it was raised, the planned exit date was ${fmtDate(wasAt)}. It is now ${fmtDate(nowAt)}. `,
    toAt === nowAt ? 'That is already the date asked for, so reject this request to close it.' : `Reject this request to close it. If ${fmtDate(toAt)} is still what was agreed, use Process a date change on the service.`) : null;
  if (moved) note.value = `Out of date: the planned exit date has since moved to ${fmtDate(nowAt)}`;
  const decide = (ok) => async () => {
    const d = isoToSerial(date.value);
    if (!d) { toast('Pick the decision date', true); return; }
    if (ok && moved) return;
    try {
      const type = String(cr.get('Request type'));
      const mk = isExt && ok ? (mkChoice.value === 'free' ? -1 : mkChoice.value === 'waived' ? 0 : mkChoice.value === 'other' ? num(mkOther.value) / 100 : '') : null;
      if (isExt && ok && mkChoice.value === 'other' && !(mkOther.value !== '' && num(mkOther.value) >= 0 && num(mkOther.value) <= 100)) { toast('Type the agreed mark-up, from 0 to 100%', true); return; }
      const mkWords = mk === -1 ? '; no charge for the extension months' : mk === 0 ? '; extension mark-up waived' : typeof mk === 'number' ? `; extension mark-up agreed at ${Math.round(mk * 1000) / 10}%` : '';
      await store.save('tblChange', cr.i, { Status: ok ? 'Approved' : 'Rejected', Decision: `${ok ? 'Approved' : 'Rejected'} by ${forum.value}${mkWords}${note.value.trim() ? ': ' + note.value.trim() : ''}`, 'Decision date': d, 'Approval forum': forum.value,
        ...(mk != null ? { 'Mark-up agreed (%)': mk } : {}) }, { was: opened });
      let msg = ok ? `Approved. The planned exit date is now ${fmtDate(cr.get('Proposed exit date'))}.` : 'Rejected. The planned exit date stays as it was.';
      if (!/^(Extend|Early exit|Terminate|Plan change|Contract change|Date change)$/.test(type)) msg = ok ? `Approved. Make the change where it belongs (the TSA register for a fee, scope or service level), then set the status to Implemented.` : 'Rejected.';
      if (type === 'Plan change') msg = (ok ? 'Approved. ' : '') + await decidePlanCR(store, cr, ok);
      else if (type === 'Contract change') {
        const m = /^Setting: (\w+) = (.*)$/.exec(String(cr.get('Item ID') || ''));
        if (ok && m) { await store.writeNames([[m[1], /^\d+(\.\d+)?$/.test(m[2]) ? Number(m[2]) : m[2]]]); msg = `Approved. The set-up answer is now ${m[2]}; the notice deadlines follow it.`; }
        else msg = ok ? 'Approved. Change the answer on Start Here.' : 'Rejected. The set-up answer stays as it was.';
      } else if (type === 'Date change') msg = ok ? `Approved. ${await applyApprovedDate(store, cr) || 'Change the date on its register.'}` : 'Rejected. The date stays as it was.';
      back.remove();
      if (type === 'Fee change' && ok) {   // agreed: now put it on the TSA Cost Tracker, from its month
        const svc = store.records('tblTSA').find((r) => r.get('TSA ID') === cr.get('TSA ID')), now = store.records('tblChange').find((r) => r.i === cr.i);
        ctx.rerender();
        if (svc) { toast('Approved. Now pick the month the new fee starts.'); openFeeChange(ctx, svc, { cr: now || cr }); return; }
      }
      toast(msg);
      ctx.rerender();
    } catch (e) { toast('Could not record it: ' + (e.message || e), true); }
  };
  const back = modal(`Decision on ${cr.get('CR ID')}`,
    h('div', { style: { display: 'flex', flexDirection: 'column', gap: '10px' } },
      h('p', { style: { margin: 0 } }, cr.get('Title') || `${cr.get('Request type')} ${cr.get('TSA ID')}`),
      h('p.small.muted', { style: { margin: 0 } }, cr.get('Impact summary')), movedNote,
      h('div.field', h('label.field-label', 'Decided by'), forum),
      h('div.field', h('label.field-label', 'Decision date'), date),
      mkField,
      h('div.field', h('label.field-label', 'Note'), note)),
    [h('button.btn', { type: 'button', onclick: () => back.remove() }, 'Cancel'), h('button.btn', { type: 'button', onclick: decide(false) }, 'Reject'), h('button.btn.btn-primary', { type: 'button', disabled: moved, onclick: decide(true) }, 'Approve')]);
}

/** A forecast exit date was saved: log it in Change Requests so every move has a record. */
export async function logForecast(store, rec, from, to) {
  if (!to || from === to) return;
  const i = impactOf(store, rec, from || to, to);
  await store.need(['tblChange']);
  await store.add('tblChange', {
    'Request type': 'Forecast change', 'TSA ID': rec.get('TSA ID'), Title: `Expected exit moved, not an agreed change: ${rec.get('Service name')}`,
    'Raised on': realToday(), 'Exit date before change': from || '', 'Proposed exit date': to,
    'Impact summary': i.lines.join(' '), Status: 'Implemented', Decision: 'No approval needed: only the expected exit date has moved. The agreed exit date has not.', 'Decision date': realToday()
  });
}

// Contract-wide extensions (evaluation C, Tim 6 Nov 2026). Use it when the parties jointly agree a contractual
// extension to the initial term, or to a term already extended. Only after management or Legal confirm it.
// Each service gets an approved Extend change request (one request, a line per service), so the Planned exit
// date formula moves every one of them, and Key dates, readiness interviews and the exit plan follow.
export const EXTEND_HELP = 'Use this when the parties jointly agree a contractual extension to the initial term, or to a term already extended. It moves the planned exit date of every service you pick by the same number of months.';

/** Past the longest extension the register allows for this service? */
function pastMost(rec, to) {
  const typed = rec.get('Maximum extension (months)'), most = Number(typed) || 0, end0 = Number(rec.get('Initial end date')) || 0;
  return !!(typed !== '' && typed != null && end0 && to > end0) && monthsBetween(end0, to) - most + (fromSerial(to).getUTCDate() > fromSerial(end0).getUTCDate() ? 1 : 0) > 0;
}

export function openExtension(ctx) {
  const { store } = ctx;
  const n = store.names, sym = n.CcySym || '', T = asOf(n);
  const open = store.records('tblTSA').filter((r) => !['Exited', 'Terminated'].includes(r.get('Status')));
  const months = h('input', { type: 'number', min: '1', max: '60', step: '1', value: String(Number(n.ExtMaxMonths) || 6), style: { width: '90px' }, 'aria-label': 'Months' });
  const forums = (store.options({ h: 'Approval forum', t: 'I', dv: { name: 'L_Forum' } }) || []);
  const forum = h('select', { 'aria-label': 'Agreed at' }, forums.map((f) => h('option', { value: f }, f)));
  const def = forums.find((f) => /separation committee|steering/i.test(f)); if (def) forum.value = def;
  const chosen = new Set(open.filter((r) => r.get('Qualifies for extension') !== 'N').map((r) => r.i));
  const confirm = h('input', { type: 'checkbox', id: 'ext-ok' });
  const list = h('div', { style: { maxHeight: '38vh', overflowY: 'auto', border: '1px solid var(--line)', borderRadius: '8px' } });
  const longStop = h('div.banner.warn', { style: { display: 'none' } });   // N-R4-08
  const total = h('div.small', { style: { fontWeight: 600 } });
  const tooLong = h('div.banner.warn', { style: { display: 'none' } });
  const waits = h('div.banner.warn', { style: { display: 'none' } });
  const waitFor = new Map(open.map((r) => [r.i, pendingFor(store, r.get('TSA ID'))]).filter((x) => x[1].length));
  const forOne = h('div.banner.info'), forMany = h('div', { style: { display: 'flex', flexDirection: 'column', gap: '10px' } });
  const draw = () => {
    const m = Math.max(0, Math.round(Number(months.value) || 0)), stop = Number(n.LongStop) || 0;
    let fees = 0, income = 0, past = 0; const late = [], over = [];
    list.replaceChildren(...open.map((r) => {
      const from = Number(r.get('Planned exit date')) || Number(r.get('Initial end date')) || 0;
      const d = fromSerial(from), to = from ? Math.round(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + m, d.getUTCDate()) / 864e5 + 25569) : 0;
      const fee = from && m ? impactOf(store, r, from, to).fees : 0;   // with the contract's extension mark-ups (9 Dec 2026)
      const on = chosen.has(r.i), qual = r.get('Qualifies for extension') !== 'N';
      if (on) { if (weReceive(store, r)) income += fee; else fees += fee; }   // what we receive is not a cost (Fable, 24 Dec 2026)
      if (on && m && stop && to > stop) { past++; late.push(r.get('TSA ID')); }
      if (on && m && (r.get('Qualifies for extension') === 'N' || pastMost(r, to))) over.push(`${r.get('TSA ID')} (${r.get('Qualifies for extension') === 'N' ? 'not extendable under the contract' : `${r.get('Maximum extension (months)')} months`})`);
      const notice = Number(r.get('On-time exit notice (days)'));
      const cb = h('input', { type: 'checkbox', checked: on, 'aria-label': r.get('TSA ID') });
      cb.addEventListener('change', () => { cb.checked ? chosen.add(r.i) : chosen.delete(r.i); draw(); });
      return h('label', { style: { display: 'flex', gap: '8px', alignItems: 'flex-start', padding: '6px 10px', borderBottom: '1px solid var(--line-soft)', background: on ? 'var(--row-pick)' : '#fff', cursor: 'pointer' } }, cb,
        h('span', { style: { flex: '1 1 auto', fontSize: '12.5px' } }, h('b', r.get('TSA ID')), ' ', r.get('Service name'), qual ? null : h('span.small', { style: { color: 'var(--a-fg)' } }, ' · not extendable under the contract'),
          h('div.small.muted', from ? `${fmtDate(from)} → ${fmtDate(to)} · ${fmtMoney(fee, sym)} more${weReceive(store, r) ? ' received' : ''}${notice ? ` · exit notice by ${fmtDate(to - notice)}` : ''}` : 'No planned exit date')));
    }));
    const wl = open.filter((r) => chosen.has(r.i) && waitFor.has(r.i));
    waits.style.display = wl.length && chosen.size > 1 ? '' : 'none';
    waits.textContent = `Already waiting for a decision: ${wl.slice(0, 6).map((r) => `${r.get('TSA ID')}: ${waitingText(waitFor.get(r.i))}`).join('; ')}${wl.length > 6 ? ` and ${wl.length - 6} more` : ''}. Record ${wl.length === 1 ? 'that decision' : 'those decisions'} first. Once this extension is applied, ${wl.length === 1 ? 'that request is' : 'those requests are'} out of date and can only be rejected.`;
    forOne.style.display = chosen.size === 1 ? '' : 'none'; forMany.style.display = chosen.size === 1 ? 'none' : 'flex';
    tooLong.style.display = over.length ? '' : 'none';
    tooLong.textContent = `Longer than ${over.length === 1 ? 'this service' : 'these services'} can be extended after the initial end date: ${over.slice(0, 6).join(', ')}${over.length > 6 ? ` and ${over.length - 6} more` : ''}. The provider would have to agree to it.`;
    longStop.style.display = past ? '' : 'none';
    longStop.textContent = past ? `Past the long-stop date (${fmtDate(stop)}): ${plural(past, 'service')} (${late.slice(0, 6).join(', ')}${late.length > 6 ? ` and ${late.length - 6} more` : ''}). An exit after it needs a special approval.` : '';
    go.textContent = chosen.size === 1 ? 'Process a date change ›' : 'Apply the extension';
    total.textContent = `${plural(chosen.size, 'service')} · about ${fmtMoney(fees, sym)} more in fees we pay${income ? `, and ${fmtMoney(income, sym)} more in fees we receive` : ''}`;
  };
  months.addEventListener('input', () => draw());
  const go = h('button.btn.btn-primary', { type: 'button' }, 'Apply the extension');
  go.addEventListener('click', async () => {
    const m = Math.round(Number(months.value) || 0);
    if (!(m >= 1 && m <= 60) || m !== Number(months.value)) { toast('Type a whole number of months, from 1 to 60. An extension can only move exit dates later: for an earlier exit use Process a date change.', true); return; }
    if (!chosen.size) { toast('Pick at least one service', true); return; }
    if (chosen.size === 1) {   // one service's date goes to its forum (Tim, 25 Dec 2026); this window is for an extension of the whole contract
      const r = open.find((x) => chosen.has(x.i)), from = Number(r.get('Planned exit date')) || Number(r.get('Initial end date')) || 0, d = fromSerial(from);
      back.remove();
      openDateChange(ctx, r, from ? Math.round(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + m, d.getUTCDate()) / 864e5 + 25569) : undefined, { forum: forum.value });
      toast(`You picked one service, so this goes through Process a date change: the forum decides first, and the date moves when its approval is recorded.`);
      return;
    }
    if (!confirm.checked) { toast('Tick the box to confirm the extension has been agreed', true); return; }
    go.disabled = true;
    try {
      await store.need(['tblChange']);
      const title = `Contract-wide extension: ${m} months`;
      for (const r of open.filter((x) => chosen.has(x.i))) {
        const from = Number(r.get('Planned exit date')) || Number(r.get('Initial end date')) || 0;
        const d = fromSerial(from), to = Math.round(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + m, d.getUTCDate()) / 864e5 + 25569);
        await store.add('tblChange', { 'Request type': 'Extend', 'TSA ID': r.get('TSA ID'), Title: title, 'Raised on': T, 'Exit date before change': from, 'Proposed exit date': to,
          'Approval forum': forum.value, Status: 'Approved', Decision: `Agreed by the parties (${forum.value}); applied to ${plural(chosen.size, 'service')}`, 'Decision date': T });
      }
      back.remove();
      toast(`Extension applied: ${plural(chosen.size, 'service')} moved by ${plural(m, 'month')} and logged in Change Requests`);
      ctx.rerender();
    } catch (e) { go.disabled = false; toast('Could not apply it: ' + (e.message || e), true); }
  });
  const back = modal('Apply an extension',
    h('div', { style: { display: 'flex', flexDirection: 'column', gap: '10px' } },
      h('p.small.muted', { style: { margin: 0 } }, EXTEND_HELP),
      h('div', { style: { display: 'flex', gap: '12px', alignItems: 'center', flexWrap: 'wrap' } }, h('span.small', { style: { fontWeight: 600 } }, 'Extend by'), months, h('span.small', 'months'), h('span.small', { style: { fontWeight: 600, marginLeft: '12px' } }, 'Agreed at'), forum),
      h('div.small', 'Services (all open services that qualify are picked):'), list, total, tooLong, waits, longStop, forOne, forMany),
    [h('button.btn', { type: 'button', onclick: () => back.remove() }, 'Cancel'), go]);
  forOne.textContent = 'With one service picked, the forum decides first. The next window raises a change request, and the date moves only when its approval is recorded.';
  forMany.append(h('div.banner.warn', h('b', 'Use this only to record an extension that has already been agreed. '), 'Every service you pick gets an approved change request, and its planned exit date moves as soon as you apply it.'),
    h('label', { style: { display: 'flex', gap: '8px', alignItems: 'center', fontSize: '13px' } }, confirm, 'Management or Legal have confirmed the extension is agreed'));
  ['input', 'change'].forEach((ev) => back.addEventListener(ev, () => { back.__typed = true; }));   // asks before Escape or a click outside loses the choices
  draw();
}
