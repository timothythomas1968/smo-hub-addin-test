import { h, theTeam, fmtDate, localSerial } from './util.js?v=0.17.20.20261225204230';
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

// ---------- what a lead has sent but the published Hub does not show yet (Tim, 14 Dec 2026)
// The leads' page shows the Hub as last published. A status a lead sends waits on the submissions list until the panel takes
// it in and publishes again, so after a refresh the lead would see the old status. GraphSource.loadPending() reads the lead's
// own status updates and keeps three kinds: waiting (not taken in yet), taken (taken in after this publish) and declined.

/** Reads one submissions-list item into a pending entry, or null if it is not a status update of this person's still to show. */
export function pendingEntry(f, who, published) {
  let b; try { b = JSON.parse(f.Payload || ''); } catch (e) { return null; }
  if (!b || b.kind !== 'status' || !LEAD_EDITS[b.table] || b.id == null) return null;
  if ((b.by || '') !== (who || '')) return null;
  const st = String(f.Status || ''), pub = String(published || '');
  let state = 'waiting', on = '', why = '';
  const m = /^(Taken in|Declined)\s*(\d{4}-\d{2}-\d{2}(?:T\d{2}:\d{2}(?::\d{2})?(?:\.\d+)?Z)?)?:?\s*(.*)$/.exec(st);
  if (m) {
    on = m[2] || ''; why = m[3] || '';
    if (m[1] === 'Taken in') {
      // taken in: shown until a publish after it (a day only, from before 0.14.7: until a publish on a later day)
      if (on && pub && (on.length <= 10 ? on >= pub.slice(0, 10) : Date.parse(on) > Date.parse(pub))) state = 'taken'; else return null;
    } else {
      const age = (Date.now() - Date.parse((on || '').slice(0, 10))) / 864e5;
      if (!(age <= 14)) return null;
      state = 'declined';
    }
  }
  return { table: b.table, id: String(b.id), item: b.item || '', changes: b.changes || {}, at: b.at || f._on || '', state, on, why };
}

/** A short description of what was sent: "Complete", "In progress, 70%", "Agreed". */
export function describeChange(table, ch) {
  if (table === 'tblPlan') {
    const pct = ch['% complete'];
    const s = ch['Reported status'] || (pct === 1 ? 'Complete' : pct === 0 ? 'Not started' : pct != null ? 'In progress' : 'updated');
    return s !== 'Complete' && s !== 'Not started' && typeof pct === 'number' && pct > 0 && pct < 1 ? `${s}, ${Math.round(pct * 100)}%` : s;
  }
  return ch.Status || 'updated';
}

/** One line for a pending entry. day(isoOrSerial) formats a date in the edition's style. */
export function pendingText(p, team, day) {
  const what = `${p.id}${p.item ? ' ' + p.item : ''}: ${describeChange(p.table, p.changes)}`;
  const when = (v) => { try { return v ? day(v) : ''; } catch (e) { return ''; } };
  if (p.state === 'taken') return `${what}. Taken in by ${team}'s Hub${p.on ? ' ' + when(p.on) : ''}; it shows here after the next publish.`;
  if (p.state === 'declined') return `${what}. Not taken in by ${team}'s Hub${p.why ? ': ' + p.why : ''}. Ask ${team} if you are not sure why.`;
  return `${what}. Sent${p.at ? ' ' + when(p.at) : ''}, waiting for ${team}'s Hub to take it in.`;
}

/** A note for the item's detail panel on the leads' page, or null when nothing is waiting for it. */
export function pendingNote(store, table, id) {
  const p = store.src && store.src.pendingFor ? store.src.pendingFor(table, id) : null;
  if (!p) return null;
  const day = (v) => fmtDate(typeof v === 'number' ? v : localSerial(new Date(v)));
  return h(p.state === 'declined' ? 'div.banner.err.pending-note' : 'div.banner.warn.pending-note', { style: { margin: '0 0 12px' } }, pendingText(p, theTeam(), day));
}
