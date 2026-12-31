// Change the fee (Tim, 26 Dec 2026): the parties agree a new monthly fee from a month on. This does in one step what the programme office does
// on the sheet: the new fee goes in that month's cell on the TSA Cost Tracker's Forecast row, where it carries forward to the end of the term;
// a Fee change request records it, as already agreed; and the change log shows it. The service description can change with it.
import { h, toast, fmtDate, fmtMonth, fmtMoney, plural, asOf, dateBox, isoToSerial, askYes } from './util.js?v=0.17.26.20261231010405';
import { markupRule } from './findata.js?v=0.17.26.20261231010405';
import { feeChanges, feeRule, feeRate, startFee, requestFor, hasFeeMonths, firstOfMonth, unrecorded, TRACKER, FIRST_ROW, FIRST_COL } from './fees.js?v=0.17.26.20261231010405';
import { fromSerial, toSerial } from './util.js?v=0.17.26.20261231010405';
import { colName } from './data.js?v=0.17.26.20261231010405';

const num = (v) => Number(v) || 0;
const addM = (m, k) => { const d = fromSerial(m); return toSerial(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + k, 1))); };
const apart = (a, b) => { const x = fromSerial(a), y = fromSerial(b); return (x.getUTCFullYear() - y.getUTCFullYear()) * 12 + x.getUTCMonth() - y.getUTCMonth(); };
const round2 = (v) => Math.round(v * 100) / 100;
const income = (store, rec) => (rec.get('Direction') === 'Reverse') === (store.names.Perspective !== 'Seller');

/** The months the service is charged for: first and the month after the last. */
export function chargedMonths(store, rec) {
  const n = store.names, from = firstOfMonth(num(rec.get('Service start')) || num(n.CloseDate));
  const end = num(rec.get('Actual exit date')) || num(rec.get('Forecast exit date')) || num(rec.get('Planned exit date')) || num(rec.get('Initial end date'));
  const out = []; for (let m = from, k = 0; m && m < end && k < 60; m = addM(m, 1), k++) out.push(m);
  return out;
}
/** What a new fee from month m does to the total, to the end of the term, against the fees now in force. */
export function feeImpact(store, rec, m, fee) {
  const at = feeRule(rec), MK = markupRule(store), id = rec.get('TSA ID'), mks = num(rec.get('Mark-up starts'));
  const next = (feeChanges(rec).find((c) => c.m > m) || {}).m || Infinity;   // a later change already on the tracker still applies from its month
  const months = chargedMonths(store, rec).filter((x) => x >= m && x < next);
  return { months: months.length, before: at(addM(m, -1)) || startFee(rec), next: next === Infinity ? 0 : next, total: months.reduce((s, x) => s + (fee - at(x)) * MK.mult(id, x, mks), 0) };
}
/** Months from m on that the other side (or we) have already invoiced, in this service's currency. */
export function invoicedFrom(store, rec, m) {
  if (!store.has('tblInvoices')) return [];
  const party = rec.get('Direction') === 'Reverse' ? 'Buyer' : 'Seller', ccy = String(rec.get('Fee currency') || store.names.RepCcy || '');
  return [...new Set(store.records('tblInvoices').filter((r) => r.get('Issued by') === party && String(r.get('Currency') || '') === ccy && num(r.get('Date received')) && num(r.get('Service month')) >= m).map((r) => firstOfMonth(num(r.get('Service month')))))].sort((a, b) => a - b);
}
const cellAt = (store, rec, m) => { const k = apart(m, num(store.names.FEE_Start) || firstOfMonth(num(store.names.CloseDate))); if (k < 0 || k > 59) throw new Error('that month is outside the Cost Tracker'); return { row: FIRST_ROW + 2 * rec.i, col: FIRST_COL + k, addr: colName(FIRST_COL + k) + (FIRST_ROW + 2 * rec.i) }; };

/** Nobody has changed this service's fee, or moved it to another row, since it was read. */
async function stillAsRead(store, rec) {
  const T = store.t.tblTSA, [ids, chg] = await Promise.all([store.fresh('tblTSA', T.idx['TSA ID']), store.fresh('tblTSA', T.idx['Fee changes'])]);
  if (ids && String(ids[rec.i] ?? '') !== String(rec.get('TSA ID'))) throw new Error('the service has moved on the TSA register. Refresh from the workbook and try again');
  if (chg && String(chg[rec.i] ?? '') !== String(rec.get('Fee changes') || '')) throw new Error('somebody has just changed this service\'s fee. Refresh from the workbook to see it');
}
/** An invoice that has arrived keeps the amount it was billed at: where that is still the Hub's suggestion (the expected fee), it is typed in
 *  before the fee under it changes, so the past isn't rewritten. */
export async function keepBilled(store, rec, m) {
  await store.need(['tblInvoices']).catch(() => {}); if (!store.has('tblInvoices')) return;
  const months = new Set(invoicedFrom(store, rec, m)), H = 'Total billed (invoice currency)', T = store.t.tblInvoices, col = T.idx[H]; if (!months.size || col == null) return;
  const party = rec.get('Direction') === 'Reverse' ? 'Buyer' : 'Seller', ccy = String(rec.get('Fee currency') || store.names.RepCcy || '');
  const list = store.records('tblInvoices').filter((r) => r.get('Issued by') === party && String(r.get('Currency') || '') === ccy && num(r.get('Date received')) && months.has(firstOfMonth(num(r.get('Service month')))) && T.rows[r.i].f[col] && num(r.get(H)))
    .map((r) => ({ i: r.i, changes: { [H]: num(r.get(H)) } }));
  if (list.length) await store.saveMany('tblInvoices', list, { force: true });
}
/** Put a new fee on the tracker. fee: per month in the reporting currency, before any mark-up. */
export async function writeFee(store, rec, m, fee) {
  await stillAsRead(store, rec);
  await keepBilled(store, rec, m);
  if (store.src.kind === 'preview') store.src.markup = markupRule(store).mult;   // the preview works out the register's columns itself
  const c = cellAt(store, rec, m), mu = markupRule(store).mult(rec.get('TSA ID'), m, num(rec.get('Mark-up starts'))), old = feeRule(rec)(m);
  await store.writeCells(TRACKER, [{ addr: c.addr, value: mu ? Math.round(fee * mu * 1e6) / 1e6 : fee }],
    [{ item: `${rec.get('TSA ID')}: ${rec.get('Service name')}`, field: `Monthly fee from ${fmtMonth(m)}`, from: String(round2(old)), to: String(round2(fee)) }]);
  document.dispatchEvent(new Event('ts-fees'));   // app.js: this change is already in the log
}
/** The request that records a fee change, as already agreed. */
export function feeRequest(store, rec, m, fee, x = {}) {
  const im = feeImpact(store, rec, m, fee), sym = store.names.CcySym || '', T = asOf(store.names);
  return {
    'Request type': 'Fee change', 'TSA ID': rec.get('TSA ID'), Title: `Fee change: ${rec.get('Service name')} from ${fmtMonth(m)}`,
    'Raised on': x.raised || T, 'New fee applies from': m, 'Monthly fee before (reporting currency)': round2(x.before ?? im.before), 'New monthly fee (reporting currency)': round2(fee),
    'Impact summary': `${x.why ? x.why.replace(/([^.!?])$/, '$1.') + ' ' : ''}Monthly fee changes from ${fmtMoney(x.before ?? im.before, sym)} to ${fmtMoney(fee, sym)} from ${fmtMonth(m)}.${x.desc ? ' The service description was updated too.' : ''}`,
    Status: 'Implemented', Decision: x.forum ? `Agreed by ${x.forum}` : 'Agreed by the parties', 'Decision date': x.on || T, ...(x.forum ? { 'Approval forum': x.forum } : {})
  };
}
/** Take a fee change off the tracker: the month goes back to the fee carried forward, and its request is withdrawn. */
export async function removeFee(store, rec, m) {
  await stillAsRead(store, rec);
  const c = cellAt(store, rec, m), old = feeRule(rec)(m), back = feeRule(rec)(addM(m, -1)), cr = requestFor(store, rec.get('TSA ID'), m);
  await store.restoreForecast(TRACKER, c, { item: `${rec.get('TSA ID')}: ${rec.get('Service name')}`, field: `Monthly fee from ${fmtMonth(m)}`, from: String(round2(old)), to: `${round2(back)} (change taken off)` });
  document.dispatchEvent(new Event('ts-fees'));
  if (cr) await store.save('tblChange', cr.i, { Status: 'Withdrawn', Decision: 'The fee change was taken off the TSA Cost Tracker' });
}

/** A fee request already approved for this service whose fee has not been changed yet: the change completes it, rather than adding a second one. */
export const agreedRequest = (store, id) => (store.has('tblChange') ? store.records('tblChange') : []).find((r) => r.get('Request type') === 'Fee change' && r.get('TSA ID') === id && r.get('Status') === 'Approved'
  && !(num(r.get('New fee applies from')) && feeChanges(store.records('tblTSA').find((x) => x.get('TSA ID') === id)).some((c) => c.m === firstOfMonth(num(r.get('New fee applies from')))))) || null;

/** The request in one line, for the user to read: its title, what should change (once), and "From x to y". */
export function askedWords(cr) {
  const t = (k) => String(cr.get(k) || '').trim().replace(/[.;,\s]+$/, ''), a = t('Title'), b = t('What should change'), f = t('Change from'), to = t('Change to'), low = (x) => x.toLowerCase();
  const first = b && low(a).includes(low(b)) ? [a] : a && low(b).includes(low(a)) ? [b] : [a, b];
  return [...first, f && to ? `From ${f} to ${to}` : f ? `From ${f}` : to ? `To ${to}` : ''].filter(Boolean).join('. ') + '.';
}

/** "Change the fee" for one service. opts: cr (an approved Fee change request), fee (own currency), month; record: a change already typed on the tracker. */
export function openFeeChange(ctx, rec, opts = {}) {
  const { store } = ctx, n = store.names, sym = n.CcySym || '', id = rec.get('TSA ID'), cr = opts.cr || (opts.record ? null : agreedRequest(store, id)), record = opts.record || null;
  if (!hasFeeMonths(store)) { toast('This Hub holds one fee for the whole term. Bring your data into the latest Hub to change a fee part-way through.', true); return null; }
  const own = String(rec.get('Fee currency') || n.RepCcy || ''), rate = feeRate(store, rec), months = chargedMonths(store, rec);
  if (!months.length) { toast('Give the service a start and an exit date first, so the Hub knows which months it is charged for.', true); return null; }
  const T = asOf(n), wanted = record ? record.m : opts.month || (cr && num(cr.get('New fee applies from')) && firstOfMonth(num(cr.get('New fee applies from')))) || months.find((m) => m > T) || months[months.length - 1];
  const from = h('select', { 'aria-label': 'First month at the new fee', disabled: !!record }, months.map((m) => h('option', { value: m }, fmtMonth(m)))); from.value = String(months.includes(wanted) ? wanted : months[months.length - 1]);
  // from an approved request: only what is certain is filled in. The fee and month from their own columns, or a "to" that is a figure and nothing
  // else; words ("41,000 a month from Jan 2027", "36k") are shown for the user to read, never turned into a figure (Fable's C22, 26 Dec 2026)
  const crM = cr && num(cr.get('New fee applies from')) ? firstOfMonth(num(cr.get('New fee applies from'))) : 0, crF = cr ? num(cr.get('New monthly fee (reporting currency)')) : 0;
  const plain0 = cr ? /^\s*([A-Z]{3}\s*)?([£$€])?\s*(\d{1,3}(?:,\d{3})+|\d+)(\.\d{1,2})?\s*(?:a|per|\/)?\s*(?:month)?\s*$/i.exec(String(cr.get('Change to') || '')) : null;
  // a bare year, or an amount in another currency than the service's, isn't a fee we can be sure of
  const plain = plain0 && !(!plain0[2] && !plain0[1] && /^20\d\d(\d{4})?$/.test(plain0[3]) && !plain0[4]) && (!plain0[1] || plain0[1].trim().toUpperCase() === own) && (!plain0[2] || ({ GBP: '£', EUR: '€' }[own] || '$') === plain0[2]) ? plain0 : null;
  const inRep = !!crF && (!crM || Math.abs(crF - feeRule(rec)(crM)) >= 0.005), asked = inRep ? crF : plain ? Number(plain[3].replace(/,/g, '') + (plain[4] || '')) : '';
  if (cr && !crM && !opts.month) { from.prepend(h('option', { value: '' }, 'Pick the month…')); from.value = ''; }
  const fee = h('input', { type: 'number', min: '0', step: 'any', 'aria-label': 'New monthly fee', value: record ? round2(record.fee) : opts.fee ?? asked, disabled: !!record, style: { maxWidth: '150px' } });
  const ccys = [...new Set(record || !rate || own === n.RepCcy ? [n.RepCcy] : [own, n.RepCcy])];
  const ccy = h('select', { 'aria-label': 'Currency' }, ccys.map((c) => h('option', { value: c }, c))); if (inRep) ccy.value = n.RepCcy;
  const why = h('textarea', { rows: 2, placeholder: 'For example: scope reduced, claims reporting no longer needed' });
  if (cr) why.value = [cr.get('Requested by') ? `Asked by ${cr.get('Requested by')}.` : '', cr.get('Reason for the change') || ''].filter(Boolean).join(' ');
  const forums = store.options({ h: 'Approval forum', t: 'I', dv: { name: 'L_Forum' } }) || [];
  const forum = h('select', { 'aria-label': 'Agreed by' }, h('option', { value: '' }, 'The parties'), forums.map((f) => h('option', { value: f }, f)));
  if (cr && forums.includes(cr.get('Approval forum'))) forum.value = cr.get('Approval forum');
  const on = dateBox((cr && num(cr.get('Decision date'))) || T, { 'aria-label': 'Agreed on' });
  const desc = h('textarea', { rows: 3, 'aria-label': 'Service description' }); const desc0 = String(rec.get('Service description') || ''); desc.value = desc0;
  const out = h('div.banner.info', { style: { margin: '4px 0 0' } });
  const rep = () => (fee.value === '' ? NaN : num(fee.value) * (ccy.value === n.RepCcy ? 1 : rate));
  const show = () => {
    const m = num(from.value), f = rep(), L = [];
    if (record) {
      const before = feeRule(rec)(addM(m, -1));
      out.replaceChildren(h('div', `Already on the TSA Cost Tracker: ${fmtMoney(before, sym)} a month until ${fmtMonth(addM(m, -1))}, then ${fmtMoney(record.fee, sym)} from ${fmtMonth(m)}. This adds the change request that records it.`)); return;
    }
    if (Number.isNaN(f)) { out.replaceChildren(h('div', 'Type the new fee to see what it does.')); return; }
    if (!m) { out.replaceChildren(h('div', 'Pick the first month at the new fee to see what it does.')); return; }
    const im = feeImpact(store, rec, m, f), last = im.next ? addM(im.next, -1) : months[months.length - 1], mu = markupRule(store).mult(id, m, num(rec.get('Mark-up starts')));
    if (m > months[0]) L.push(`Up to ${fmtMonth(addM(m, -1))}: no change (${fmtMoney(im.before, sym)} a month in ${fmtMonth(addM(m, -1))}).`);
    L.push(`${m === last ? fmtMonth(m) : `${fmtMonth(m)} to ${fmtMonth(last)}`}: ${fmtMoney(f, sym)} a month${im.next ? `. From ${fmtMonth(im.next)} the change already on the tracker applies` : ', the end of the term'}.`);
    if (mu !== 1) L.push(mu ? `An extension mark-up of ${Math.round((mu - 1) * 1000) / 10}% is added on top in ${fmtMonth(m)}.` : `⚠ No charge was agreed for ${fmtMonth(m)} when the service was extended. This charges it.`);
    const t = im.total, inc = income(store, rec);
    L.push(!Math.round(t) ? 'This is the fee already in force.' : inc ? `${t > 0 ? 'Adds' : 'Removes'} ${fmtMoney(Math.abs(t), sym)} ${t > 0 ? 'to' : 'from'} the fees we receive over ${plural(im.months, 'month')}.` : `${t > 0 ? 'Adds' : 'Saves'} ${fmtMoney(Math.abs(t), sym)} ${t > 0 ? 'to' : 'in'} the fees we pay over ${plural(im.months, 'month')}.`);
    const inv = invoicedFrom(store, rec, m);
    out.replaceChildren(...L.map((x) => h('div', x)), ...(inv.length ? [h('div', { style: { color: 'var(--r-fg)', fontWeight: 600, marginTop: '4px' } }, `⚠ Already invoiced: ${inv.map((x) => fmtMonth(x)).join(', ')}. The invoice stays as it was billed, and the Invoices log will show the difference: agree a credit or a further charge.`)] : []));
  };
  [from, fee, ccy].forEach((el) => { el.addEventListener('input', show); el.addEventListener('change', show); });
  const loaded = () => store.need(['tblInvoices', 'tblChange']).catch(() => {});
  const go = h('button.btn.btn-primary', { type: 'button' }, record ? 'Record it' : 'Change the fee');
  go.addEventListener('click', async () => {
    const m = num(from.value), f = record ? record.fee : rep();
    if (Number.isNaN(f) || f < 0) { toast('Type the new monthly fee', true); return; }
    if (!m) { toast('Pick the first month at the new fee', true); return; }
    const d = isoToSerial(on.value); if (!d) { toast('Pick the date it was agreed', true); return; }
    if (!record && Math.abs(f - feeRule(rec)(m)) < 0.005) { toast(`${fmtMoney(f, sym)} is already the fee in ${fmtMonth(m)}.`, true); return; }
    if (!record) { go.disabled = true; await loaded(); go.disabled = false; }
    const inv = record ? [] : invoicedFrom(store, rec, m);
    if (inv.length && !(await askYes('Change the fee for months already invoiced?', `${inv.map((x) => fmtMonth(x)).join(', ')} ${inv.length === 1 ? 'has' : 'have'} already been invoiced at the old fee. Do this only if the new fee was agreed for ${inv.length === 1 ? 'that month' : 'those months'} too. The invoices stay as they were billed.`, 'Yes, from ' + fmtMonth(m)))) return;
    go.disabled = true;
    try {
      await store.need(['tblTSA', 'tblChange']);
      const newDesc = desc.value.trim() !== desc0.trim() ? desc.value.trim() : null, before = feeRule(rec)(addM(m, -1)) || startFee(rec);
      const row = feeRequest(store, rec, m, f, { why: why.value.trim(), forum: forum.value, on: d, desc: newDesc != null, before });
      if (!record) await writeFee(store, rec, m, f);
      const was = cr || requestFor(store, id, m);
      if (was) { const { 'Raised on': _r, Title: _t, ...keep } = row; await store.save('tblChange', was.i, keep); } else await store.add('tblChange', row);
      if (newDesc != null) await store.save('tblTSA', rec.i, { 'Service description': newDesc });
      back.remove();
      toast(record ? 'Recorded on Change Requests.' : `The fee is ${fmtMoney(f, sym)} a month from ${fmtMonth(m)}. Earlier months keep the old fee. It is recorded on Change Requests and in the change log.`);
      ctx.rerender();
    } catch (e) { go.disabled = false; toast('Could not change the fee: ' + (e.message || e), true); }
  });
  const list = record ? [] : feeChanges(rec);
  const back = h('div.modal-back', { onclick: (e) => { if (e.target === back) back.remove(); } },
    h('div.modal', { role: 'dialog', 'aria-modal': 'true', 'aria-label': 'Change the fee', style: { maxWidth: '580px' } }, h('h2', record ? 'Record a fee change' : 'Change the fee'),
      h('div', { style: { display: 'flex', flexDirection: 'column', gap: '10px' } },
        h('p.small.muted', { style: { margin: 0 } }, `${id} ${rec.get('Service name')}. ${record ? '' : 'Use this when a new fee has been agreed. The months before it keep the fee they had. To move money between services, change each service\'s fee from the same month.'}`),
        cr ? h('div.banner.info', { 'data-asked': '1' }, h('b', `${cr.get('CR ID') || 'The request'}: `), askedWords(cr)) : null,
        h('div.grid2', h('div.field', h('label.field-label', 'New monthly fee'), h('div', { style: { display: 'flex', gap: '6px' } }, fee, ccys.length > 1 ? ccy : h('span.small.muted', { style: { alignSelf: 'center' } }, ccys[0]))), h('div.field', h('label.field-label', 'First month at the new fee'), from)),
        out,
        h('div.field', h('label.field-label', 'Why'), why),
        h('div.grid2', h('div.field', h('label.field-label', 'Agreed by'), forum), h('div.field', h('label.field-label', 'Agreed on'), on)),
        h('div.field', h('label.field-label', 'Service description (change it if the scope has changed)'), desc),
        list.length ? h('div', h('div.sec', 'Fee changes on this service'), list.map((c) => h('div', { style: { display: 'flex', gap: '8px', alignItems: 'center', padding: '3px 0' } }, h('span.small', { style: { flex: '1 1 auto' } }, `${fmtMonth(c.m)}: ${fmtMoney(c.fee, sym)} a month${requestFor(store, id, c.m) ? ` (${requestFor(store, id, c.m).get('CR ID') || 'recorded'})` : ', no change request yet'}`),
          h('button.link-btn', { type: 'button', onclick: async () => {
            if (!(await askYes('Take this fee change off?', `From ${fmtMonth(c.m)} the service goes back to ${fmtMoney(feeRule(rec)(addM(c.m, -1)), sym)} a month. Its change request is marked Withdrawn.`, 'Take it off'))) return;
            try { await removeFee(store, rec, c.m); back.remove(); toast('Taken off. The earlier fee carries forward again.'); ctx.rerender(); } catch (e) { toast('Could not take it off: ' + (e.message || e), true); }
          } }, 'Take it off')))) : null),
      h('div', { style: { display: 'flex', gap: '8px', justifyContent: 'flex-end', marginTop: '12px' } }, h('button.btn', { type: 'button', onclick: () => back.remove() }, 'Cancel'), go)));
  back.addEventListener('keydown', (e) => { if (e.key === 'Escape') back.remove(); });
  document.querySelector('.modal-back')?.remove(); document.body.appendChild(back);
  show(); if (!record) fee.focus();
  loaded().then(() => { if (back.isConnected) show(); });   // the screen behind may not have read the invoices, so the window reads them itself (Fable's C24)
  return back;
}

/** The register's fee box was changed on a service that is already running: a correction, or a new fee from a month? Resolves 'fix', 'change' or ''. */
export function askWhichFee(store, rec, to) {
  return new Promise((res) => {
    const done = (v) => { back.remove(); res(v); };
    const back = h('div.modal-back', { onclick: (e) => { if (e.target === back) done(''); } }, h('div.modal', { role: 'dialog', 'aria-modal': 'true', 'aria-label': 'Has the fee changed?', style: { maxWidth: '520px' } }, h('h2', 'Has the fee changed, or was it wrong?'),
      h('p', `This box is the fee at the start of ${rec.get('Service name')}. Changing it to ${fmtMoney(to, '')} changes every month from the start${feeChanges(rec).length ? ` until ${fmtMonth(feeChanges(rec)[0].m)}, when a later fee takes over` : ''}, including months already invoiced.`),
      h('div', { style: { display: 'flex', gap: '8px', justifyContent: 'flex-end', flexWrap: 'wrap', marginTop: '12px' } },
        h('button.btn', { type: 'button', onclick: () => done('') }, 'Cancel'), h('button.btn', { type: 'button', onclick: () => done('fix') }, feeChanges(rec).length ? `It was wrong: correct it up to ${fmtMonth(addM(feeChanges(rec)[0].m, -1))}` : 'It was wrong: correct every month'), h('button.btn.btn-primary', { type: 'button', onclick: () => done('change') }, 'A new fee was agreed: pick the month'))));
    back.addEventListener('keydown', (e) => { if (e.key === 'Escape') done(''); });
    document.body.appendChild(back); back.querySelector('.btn-primary').focus();
  });
}

/** A fee typed over on the TSA Register sheet while the panel is open. Kept until the user says which it was: a new fee, or a correction. */
export function feeOver(store, id, from, to) {
  store.feeOver = store.feeOver || {}; const o = store.feeOver[id], first = o ? o.from : from;
  if (first === to) delete store.feeOver[id]; else store.feeOver[id] = { from: first, to };
}
function typedOverLines(ctx) {
  const { store } = ctx; return Object.entries(store.feeOver || {}).map(([id, o]) => {
    const rec = store.records('tblTSA').find((r) => r.get('TSA ID') === id), done = () => { delete store.feeOver[id]; ctx.rerender(); };
    const inv = rec && num(rec.get(FEE)) === o.to ? invoicedFrom(store, rec, 0).filter((m) => chargedMonths(store, rec).includes(m) && !(feeChanges(rec).length && m >= feeChanges(rec)[0].m)) : []; if (!inv.length) return null;
    const ccy = rec.get('Fee currency') || store.names.RepCcy || '', f = (v) => `${ccy} ${fmtMoney(v, '')}`;
    return h('div.banner.warn', { style: { marginBottom: '8px' }, 'data-over': id }, h('b', `The fee for ${id} ${rec.get('Service name')} was changed on the TSA Register from ${f(o.from)} to ${f(o.to)}.`),
      h('div', `This also changed ${plural(inv.length, 'month')} already invoiced (${inv.length > 1 ? `${fmtMonth(inv[0])} to ${fmtMonth(inv[inv.length - 1])}` : fmtMonth(inv[0])}). Was a new fee agreed, or was the old one wrong?`),
      h('div', { style: { display: 'flex', gap: '8px', flexWrap: 'wrap', marginTop: '6px' } },
        h('button.btn.btn-sm', { type: 'button', onclick: async (e) => { e.target.disabled = true; try { await store.save('tblTSA', rec.i, { [FEE]: o.from }); delete store.feeOver[id]; await ctx.rerender(); const now = store.records('tblTSA').find((r) => r.i === rec.i) || rec; openFeeChange(ctx, now, { fee: o.to }); toast(`The fee at the start is ${f(o.from)} again. Pick the month the new fee starts.`); } catch (x) { e.target.disabled = false; toast('Could not put the old fee back: ' + (x.message || x), true); } } }, 'A new fee was agreed: pick the month'),
        h('button.btn.btn-sm', { type: 'button', onclick: done }, 'The old fee was wrong: keep the change')));
  }).filter(Boolean);
}
const FEE = 'Monthly fee (key input)';
/** A line for fees typed on the Cost Tracker that no change request records yet. null when there are none. */
export function unrecordedBanner(ctx) {
  if (ctx.connected) return '';
  const list = unrecorded(ctx.store), sym = ctx.store.names.CcySym || '', over = typedOverLines(ctx); if (!list.length) return over.length ? h('div', over) : '';
  const inv = (c) => { const m = invoicedFrom(ctx.store, c.rec, c.m); return m.length ? ` ⚠ Already invoiced: ${m.slice(0, 6).map((x) => fmtMonth(x)).join(', ')}${m.length > 6 ? '…' : ''}.` : ''; };
  return h('div', over, h('div.banner.warn', { style: { marginBottom: '8px' }, 'data-fees': '1' }, h('b', `${plural(list.length, 'fee change')} on the TSA Cost Tracker ${list.length === 1 ? 'has' : 'have'} no change request yet.`),
    list.slice(0, 5).map((c) => h('div', { style: { display: 'flex', gap: '8px', alignItems: 'center', marginTop: '4px' } }, h('span', { style: { flex: '1 1 auto' } }, `${c.rec.get('TSA ID')} ${c.rec.get('Service name')}: ${fmtMoney(c.fee, sym)} a month from ${fmtMonth(c.m)}.${inv(c)}`),
      h('button.btn.btn-sm', { type: 'button', onclick: () => openFeeChange(ctx, c.rec, { record: c }) }, 'Record it'))), list.length > 5 ? h('div.small', `and ${list.length - 5} more`) : null));
}
