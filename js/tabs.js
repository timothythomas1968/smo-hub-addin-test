// Tabs (Tim, 8 Dec 2026): every sheet stays visible, with or without the panel, and the tab colours say how often a sheet is
// used: navy = the main sheets, used in every reporting cycle; blue = the registers and logs after the MORE tab, used when
// needed; grey = set-up, rarely needed. (Before 0.13.5 the panel hid all but the main sheets; Tim found himself unhiding
// sheets to see them.) When the workbook opens, the panel shows any tab an earlier version hid and sets the colours, so a Hub
// built before the colours changed gets them too. The Hub's own working sheets stay hidden.
import { ed } from './util.js?v=0.17.27.20261231203608';

export const MAIN = ['Home', 'Contents', 'Calendar', 'TSA Register', 'TSA Cost Tracker', 'One-off Costs', 'Consolidated WS Reporting', 'RAID Summary',
  'Actions', 'Plan & Gantt', 'Readiness Interview'];
// The sheets each set-up switch turns off (the Use_ answers on Start Here)
const SWITCH = { 'Plan & Gantt': 'Use_SP', 'Readiness Interview': 'Use_XR', 'Exit Readiness': 'Use_XR', 'One-off Costs': 'Use_CL', 'Day 1': 'Use_D1',
  'First 100 Days': 'Use_F100', 'SLA': 'Use_SLA', 'Invoices Log': 'Use_INV', 'Our Invoice': 'Use_INV', 'Third Parties': 'Use_TPC', 'Obligations': 'Use_OBL',
  'Regulatory': 'Use_REG', 'Data Requests': 'Use_DR', 'Work Orders': 'Use_WO', 'Pass-through Expenses': 'Use_PT' };
const ALWAYS_HIDDEN = ['Governance dates', 'Fees Summary', 'Change Log', 'Baseline History'];   // the Hub's own working sheets: never shown
export const TAB_COLOURS = { main: '#003A70', more: '#007BFF', setup: '#9CA3AF' };

/** The colour of each tab, by group (the same as the builder, hub3_e.py). Day 1 and First 100 Days keep the colour of the
 *  place they sit in: with the main sheets in a client Hub, after MORE in the DEMO. */
export function tabColours() {
  const out = {};
  GROUPS.forEach(([g, items]) => items.forEach(([s]) => { out[ed(s)] = g === 'Set-up' ? TAB_COLOURS.setup : g === 'Registers and logs' ? TAB_COLOURS.more : TAB_COLOURS.main; }));
  out[ed('Contents')] = TAB_COLOURS.main; out['▸ MORE'] = TAB_COLOURS.more; out['▸ SET-UP'] = TAB_COLOURS.setup; out['▸ YOUR SHEETS'] = TAB_COLOURS.setup;
  return out;
}

export async function tidyTabs(store) {
  if (!store.src.setVisibleSheets) return;   // the preview has no tabs
  await store.src.setVisibleSheets(null, ALWAYS_HIDDEN.map(ed));
  if (store.src.setTabColours) await store.src.setTabColours(tabColours(), ['Day 1', 'First 100 Days'].map(ed)).catch((e) => console.warn('tab colours', e));
  if (store.src.watchLinks) await store.src.watchLinks().catch((e) => console.warn('links to hidden sheets', e));
  // the monthly grids hold five years: hide the months after the programme's span (SpanEnd, on Home)
  if (store.src.hideMonthsAfter && Number(store.names.SpanEnd)) await store.src.hideMonthsAfter(['FEE_Months', 'CM_Hdr', 'SLA_Hdr'], Number(store.names.SpanEnd));
}

// The panel's Contents: the same groups and wording as the workbook's Contents sheet (polish_part.py, PURPOSE)
export const GROUPS = [
  ['Main sheets', [['Home', 'Where the programme office starts each day: this month\'s workflow, the health check and what is coming up.'],
    ['Overview', 'The programme on one page: exits, workstream status and every cost by year.'],
    ['Calendar', 'Every date in one calendar: click one to change it. Add your own dates below it.'],
    ['TSA Register', 'Every service: owners, fees, exit dates, notice deadlines and RAG.'],
    ['TSA Cost Tracker', 'TSA fees by month, forecast and actual, against the fee cap.'],
    ['Pass-through Expenses', 'Costs passed on at cost, outside the TSA fees.'],
    ['One-off Costs', 'The one-off separation budget, actuals and forecast.'],
    ['Consolidated WS Reporting', 'This month\'s status for every workstream, built from the reports; the history of past months.'],
    ['RAID Summary', 'Risks, issues, decisions, assumptions and actions on one page.'],
    ['Actions', 'Every action, its owner and due date.'],
    ['Plan & Gantt', 'The exit plan: activities, milestones and the Gantt.'],
    ['Readiness Interview', 'The readiness interview for each service before it exits: script and record.']]],
  ['Around closing', [['Day 1', 'The Day 1 checklist, before and on closing.'],
    ['First 100 Days', 'Isolation, security and brand tasks for the first 100 days after closing.']]],
  ['Registers and logs', [['Report Log', 'Without the panel: paste each workstream report here, once. It keeps every month.'],
    ['Workstream Reports', 'Each workstream\'s report for the reporting period.'],
    ['Change Requests', 'Extensions, early exits and other change requests, with their impact and decision.'],
    ['Invoices Log', 'Invoices received and issued, checked against the TSA fees.'],
    ['Our Invoice', 'The invoice for the services we provide, ready to print or save as PDF.'],
    ['Risks', 'The risk log, with the risks raised in this month\'s reports.'],
    ['Issues', 'The issue log, with the issues raised in this month\'s reports.'],
    ['Decisions', 'Decisions needed and made, and the forum that makes them.'],
    ['Assumptions & Dependencies', 'The assumptions the plan rests on and what it depends on.'],
    ['Exit Readiness', 'How ready each service is to exit, from the interviews.'],
    ['Third Parties', 'Third-party contracts and the consents the separation needs.'],
    ['Regulatory', 'Regulatory approvals and filings, by regulator.'],
    ['SLA', 'Monthly service level results for every service.'],
    ['Obligations', 'Contract obligations and entitlements, with their next due date.'],
    ['Data Requests', 'Data requested from the other party, and when it is due.'],
    ['Work Orders', 'Extra work ordered under the TSA, quoted and approved.'],
    ['Baselines', 'The agreed plans the reports measure against.'],
    ['Data Quality', 'What the Hub\'s own checks have found, and how to fix it.']]],
  ['Set-up', [['Start Here', 'The set-up questions, answered once.'],
    ['Meetings', 'Every forum meeting, with the place to type a new date.'],
    ['Lists', 'Yours to fill in: workstreams, entities, currencies, forums and agreements.'],
    ['Library', 'The library of standard TSA services to start from.'],
    ['Standard Lists', 'Exit routes, roles, regulators, plan templates and drop-down values. Already filled in.'],
    ['Built by the Hub', 'Lists the Hub builds or keeps for itself. Nothing to fill in.'],
    ['People', 'Everyone on the programme, with their role and workstream.'],
    ['AI Prompts', 'Prompts for your AI assistant to pull set-up answers out of the deal documents.']]]];
export const isOff = (store, sheet) => !!(SWITCH[sheet] && store.names[SWITCH[sheet]] === 'N');
