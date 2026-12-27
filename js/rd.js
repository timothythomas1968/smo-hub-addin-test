// Change the reporting date: one dialog, opened from the title bar, Home or the workstream report.
// The date lives in the name RD: typed in Home's title band since workbook v0.11 (before that, 'Consolidated WS Reporting'!B5).
// It is written by name, so both work; every screen reports to its month.
import { leaveMonth, enterMonth } from './rollreports.js?v=0.17.25.20261227052551';
import { h, toast, fmtDate, fmtMonth, serialToIso, isoToSerial, fromSerial, dateBox, unit, monthly, periodLabel, reportingDates, dateProblem, askYes, ed } from './util.js?v=0.17.25.20261227052551';

const monthNo = (n) => { const d = fromSerial(n); return d ? d.getUTCFullYear() * 12 + d.getUTCMonth() : 0; };

let saving = false;   // a month being saved or opened: a second change waits for it
/** after(): called once the date is saved and the workbook re-read. */
export function openRDDialog(store, after) {
  if (saving) { toast('The reporting date is still being changed. Wait for it to finish, then try again.', true); return; }
  document.querySelector('.modal-back')?.remove();
  const RD = Number(store.names.RD) || 0;
  const input = dateBox(RD, { 'aria-label': 'Reporting date' });
  const warn = h('div.banner.warn', { style: { display: 'none' } });
  const setBtn = h('button.btn.btn-primary', { type: 'button' }, 'Set the date');
  const from = document.activeElement, close = () => { if (busy) return; back.remove(); if (from && from.isConnected) from.focus(); };
  let told = 0, isBack = false, isFar = false, busy = false;   // once the month is being saved the date will change: Cancel and Escape wait for it
  const check = () => {
    const v = isoToSerial(input.value);
    const P = Number(store.names.WR_Period) || RD;   // the period the reports on the sheet belong to (XF-029)
    const backwards = v && RD && monthNo(v) < monthNo(P) && monthNo(v) < monthNo(RD);
    const out = v && ((Number(store.names.SpanEnd) && v > Number(store.names.SpanEnd) + 31) || (Number(store.names.CloseDate) && v < Number(store.names.CloseDate)));
    const far = isFar = out; isBack = backwards; if (backwards) told = told || Date.now(); else told = 0;
    if (input.bad) { warn.style.display = ''; warn.textContent = dateProblem(input.typed); setBtn.textContent = 'Set the date'; return; }
    warn.style.display = backwards || far ? '' : 'none';
    warn.textContent = ed(backwards
      ? `You are moving back from ${fmtMonth(RD)} to ${fmtMonth(v)}. Screens and packs will report on ${fmtMonth(v)}; the workstream report shows ${fmtMonth(v)}'s reports from the stored history, read-only. The reports on the Workstream Reports sheet stay as they are, for ${fmtMonth(P)}.${far ? ` ${fmtDate(v)} is also before closing (${fmtDate(store.names.CloseDate)}).` : ''}`
      : far ? `${fmtDate(v)} is outside the programme's own dates (closing ${fmtDate(store.names.CloseDate) || 'not set'}${Number(store.names.SpanEnd) ? `, ending ${fmtMonth(store.names.SpanEnd)}` : ''}). Check the year.` : '');
    setBtn.textContent = backwards ? 'Move back anyway' : far ? 'Set it anyway' : 'Set the date';
  };
  input.addEventListener('input', check);
  input.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); setBtn.click(); } });
  // the reporting dates of the programme's cycle (set-up: How often do the workstreams report?)
  const list = reportingDates(RD || Math.floor(Date.now() / 86400000) + 25569, 8);
  const pick = h('select', { 'aria-label': `Pick a ${unit()}` }, h('option', { value: '' }, `Pick a ${monthly() ? 'month-end' : 'reporting date'}…`),
    list.map((d) => h('option', { value: String(d) }, `${fmtDate(d)}${monthly() ? '' : ''}${d === RD ? ' (now)' : ''}`)));
  pick.addEventListener('change', () => { if (pick.value) { input.value = serialToIso(Number(pick.value)); check(); } });
  const nextD = list.find((d) => d > RD);
  setBtn.addEventListener('click', async () => {
    const v = isoToSerial(input.value);
    if (!v) { toast('Pick a date', true); return; }
    const knew = isBack && told; check(); if (isBack && (!knew || Date.now() - told < 120)) return;   // the warning has only just appeared (a date typed and entered in one go): it is read first
    if (isFar && !(await askYes('Outside the programme', ed(`${fmtDate(v)} is outside the programme's own dates. Is that the date you want?`), setBtn.textContent, 'Cancel', true))) return;   // X1-120
    if (busy || saving) return; setBtn.disabled = true; busy = saving = true; const no = back.querySelector('.btn:not(.btn-primary):not(.btn-sm)'); if (no) no.disabled = true;
    try {
      // a finished month is kept before the date moves on: its live rows still read as they did (P2-190, XF-055)
      let kept = 0;
if (RD && monthNo(v) !== monthNo(RD)) { setBtn.textContent = `Saving ${fmtMonth(RD)}…`; try { kept = await leaveMonth(store, v); } catch (e) { throw new Error(`${fmtMonth(RD)} could not be saved to history first (${e.message || e}), so the date was not changed`); } }
      // "Reports for" on the sheet follows the reporting date until a report is saved. With reports on the sheet, write down the month they
      // belong to first, or they would read as the new month's (0.17.6 re-test: only Excel shows it)
      const P = Number(store.names.WR_Period), pin = RD && P === RD && (store.names.WRS_Sum || []).some((x) => String(x ?? '').trim());
      await store.writeNames(pin ? [['WR_Period', RD], ['RD', v]] : [['RD', v]]);
      setBtn.textContent = `Opening ${fmtMonth(v)}…`;
      await store.refresh();
      if (RD && monthNo(v) !== monthNo(RD)) await enterMonth(store);
      busy = false; close();
      toast(`Reporting date set to ${fmtDate(v)}. Every screen now reports to ${monthly() ? '' : 'the '}${periodLabel(v)}.${kept ? ` ${fmtMonth(RD)} is saved in the history.` : ''}`);
      if (after) await after();
      saving = false;
      // Connected level: leads and executives see the new period straight away (Tim, 4 Dec 2026)
      import('./connected.js?v=0.17.25.20261227052551').then(async (C) => { if (!C.autoOn(C.connectConfig(store))) return; const line = C.autoLine(await C.autoPublish(store, 'new reporting date')); if (line) toast(line); }).catch(() => {});
    } catch (e) { busy = saving = false; if (no) no.disabled = false; setBtn.disabled = false; toast('Could not set the date: ' + (e.message || e), true); }
  });
  const back = h('div.modal-back', { onclick: (e) => { if (e.target === back) close(); } },
    h('div.modal', { role: 'dialog', 'aria-modal': 'true', 'aria-label': 'Reporting date' },
      h('h2', 'Reporting date'),
      h('p.small.muted', monthly()
        ? 'Every screen reports to the month of this date: workstream reports, the governance pack, service levels, readiness and the Home checklist. It is usually the last day of the month you are reporting on.'
        : `The workstreams report every ${unit()}, so this is the last day of the ${unit()} you are reporting on. Workstream reports, the pack and the Home checklist follow it. Invoices, service levels and fees stay monthly, by the month of this date.`),
      h('div', { style: { display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center' } }, pick,
        nextD ? h('button.btn.btn-sm', { type: 'button', onclick: () => { input.value = serialToIso(nextD); check(); } }, `Next ${unit()}: ${fmtDate(nextD)}`) : null),
      h('div.field', input),
      warn,
      h('div', { style: { display: 'flex', gap: '8px', justifyContent: 'flex-end' } }, h('button.btn', { type: 'button', onclick: close }, 'Cancel'), setBtn)));
  back.addEventListener('keydown', (e) => { if (e.key === 'Escape') close(); });
  document.body.appendChild(back);
  input.focus();
}
