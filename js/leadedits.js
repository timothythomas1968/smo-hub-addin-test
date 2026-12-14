// What a workstream lead may change from the leads' page (Teams or the web page), and nothing else (Tim, 14 Dec 2026).
// Leads see the plans, the TSA register, RAID and third parties read-only; they can set the status of an exit plan,
// Day 1 or First 100 days item, and of a third-party consent. The leads' page sends each change as a submission;
// the Hub applies it automatically the next time the panel runs, checking it again here, and logs the lead as the one
// who made it. Dates, descriptions and owners never change from the leads' page: they keep going through change requests.

export const LEAD_EDITS = {
  tblPlan: { id: 'Activity ID', name: 'Activity', cols: ['% complete', 'Actual finish', 'Reported status', 'Reported by', 'Reported on'] },
  tblDay1: { id: 'D1 ID', name: 'Task', cols: ['Status'] },
  tblFirst100: { id: 'ID', name: 'Task', cols: ['Status', 'Completed on'] },
  tblTPC: { id: 'TPC ID', name: 'Contract', cols: ['Status', 'Date response received'] }
};
/** The choices a lead has for an exit plan item. Its Status in the Hub is worked out from % complete and the dates;
 *  "Delayed" is kept in Reported status, beside it. */
export const PLAN_CHOICES = ['Not started', 'In progress', 'Delayed', 'Complete'];
const DATE_COLS = ['Actual finish', 'Reported on', 'Completed on', 'Date response received'];
const isDate = (v) => v === '' || (typeof v === 'number' && v > 20000 && v < 80000);

/** Is this a change a lead may make? store gives the column's list of values (its dropdown, in the workbook's edition). */
export function validEdit(store, table, col, value) {
  const E = LEAD_EDITS[table];
  if (!E || !E.cols.includes(col)) return false;
  if (DATE_COLS.includes(col)) return isDate(value);
  if (col === '% complete') return value === '' || (typeof value === 'number' && value >= 0 && value <= 1);
  if (col === 'Reported by') return typeof value === 'string' && value.length <= 120;
  if (col === 'Reported status') return PLAN_CHOICES.includes(String(value));
  const opts = store.options(store.colDef(table, col)) || [];
  return opts.map(String).includes(String(value));
}

/** The cells to write when a lead sets an exit plan item to `choice` (one of PLAN_CHOICES), with an optional % complete. */
export function planChanges(rec, choice, pct, today, who) {
  const ch = { 'Reported status': choice, 'Reported by': who || '', 'Reported on': today };
  const now = Number(rec.get('% complete')) || 0, done = Number(rec.get('Actual finish')) > 0;
  if (choice === 'Complete') { ch['% complete'] = 1; if (!done) ch['Actual finish'] = today; return ch; }
  if (done) ch['Actual finish'] = '';                          // reopened
  if (choice === 'Not started') ch['% complete'] = 0;
  else if (pct != null && pct !== '') ch['% complete'] = Math.max(0, Math.min(0.99, Number(pct)));
  else if (choice === 'In progress' && (now <= 0 || now >= 1)) ch['% complete'] = 0.1;
  else if (now >= 1) ch['% complete'] = 0.9;                    // was complete, now in progress or delayed
  return ch;
}

/** What a lead last said about an exit plan item: their reported status, unless the plan has since been finished. */
export function reportedStatus(rec) {
  const r = String(rec.get('Reported status') || '');
  if (!r) return '';
  if (rec.get('Status') === 'Complete' && r !== 'Complete') return '';
  return r;
}
