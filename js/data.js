// Data layer. The workbook is the database: every screen reads Excel tables and named cells,
// and every edit is written straight back to the cell it came from.
// Two sources share one interface:
//   ExcelSource   - inside Excel, through Office.js
//   PreviewSource - in a plain browser, from a snapshot of the demo workbook (edits kept in memory only)
// The screens always use the UK column names from schema.json. In a US workbook a few names are spelt
// the US way (e.g. "Organization"), so need() also files each column under its UK name.
import { ed, isUS, setTeam, setCycle, fmtDate, fmtMonth, fmtNum, fromSerial } from './util.js?v=0.17.26.20261231010405';
import { LEAD_EDITS, pendingEntry } from './leadedits.js?v=0.17.26.20261231010405';
import { LIVE } from './live.js?v=0.17.26.20261231010405';

/** Sheets renamed since an earlier Hub: the new name and the old one. */
// columns renamed in the simpler Hub (30 Dec 2026): new heading -> the heading in an older Hub, so both work
export const OLD_HEADERS = { 'Shareable with other party Y/N': 'Shareable', 'Why the ID is red or amber': 'Data checks', 'Monthly fee today (calculated)': 'Monthly fee now (reporting currency)',
  'Our share': 'Our share of forecast (reporting currency)' };
const OLD_SHEET_NAMES = { 'Change Requests': 'TSA Changes' };

const SCALAR_NAMES = ['Today', 'RepFreq', 'RepDay', 'PlanXWS', 'PlanMSCR', 'RevPt1', 'RevPt2', 'RevPt3', 'RevPt4',
  // this month's workflow ticks, shared with Home on the sheet (workbook v0.11)
  'QDone', 'QReq',   // set-up progress, the same cells Start Here shows
  'WF_Mark', 'WF_ToDo', 'WF_cal', 'WF_start', 'WF_cost', 'WF_inv', 'WF_ourinv', 'WF_cons', 'WF_pack', 'ConsentCap', 'TPC_OurTotal', 'ProgName', 'TeamName', 'TeamShort', 'BuyerName', 'SellerName', 'Perspective', 'HubOwner', 'SignDate', 'CloseDate', 'RepCcy', 'CcySym', 'Edition',
  'RD', 'RP', 'LongStop', 'FEE_Start', 'MkPct1', 'MkPct2', 'MkPct3', 'MkPct4', 'MkCum1', 'MkCum2', 'MkCum3', 'FEE_MkSaved', 'InvC2S', 'InvC2B', 'InvC3S', 'InvC3B', 'PayTerms', 'DQ_Errors', 'DQ_First', 'MTG_Typed', 'DQ_Warnings', 'FeeCap', 'FEE_FwdFcTot', 'FEE_FwdActTot', 'FEE_Headroom', 'Use_D1', 'Use_F100', 'Use_XR', 'Use_OBL', 'Use_SP', 'Use_TPC', 'Use_DR', 'Use_WO', 'Use_INV', 'Use_SLA', 'Use_REG', 'Use_CL', 'Use_PT', 'Mod_CR', 'SpanEnd', 'SpanMonths', 'WR_Period', 'TS_Licensee', 'TS_Build', 'TS_Version', 'TS_AddinId'];
const LIST_NAMES = ['WS_Code', 'WS_Name', 'WS_Active', 'L_People', 'TSA_ID', 'WRS_WS', 'WRS_Sum', 'TSA_NoTax', 'TSA_TaxID', 'TSA_TaxYN', 'DCR_Key', 'DCR_Rule', 'MV_Forum', 'MV_From', 'MV_To', 'OWN_Date', 'OWN_What', 'OWN_Owner', 'MD_Type', 'MD_Ref', 'MD_From', 'MD_New', 'MD_Pend'];
// Columns that have no dropdown in the workbook but are easier to fill from a list.
const FALLBACK_LISTS = { Workstream: 'WS_Code', Owner: 'L_People', 'TSA ID': 'TSA_ID' };

/** Text from anywhere outside the panel (a lead's submission, an imported report, a typed field) must never become a
 *  formula: Excel reads a value starting with = (and, when typed, + - @) as one, and a formula could call out to the web.
 *  Such text is written into a text-formatted cell, so Excel keeps it exactly as typed (security review R1, Dec 2026).
 *  Plain numbers written as text ("-5", "+3.2") are left alone, so Excel still stores them as numbers. */
export function looksLikeFormula(v) {
  if (typeof v !== 'string' || !/^[=+\-@\t\r]/.test(v)) return false;
  return !/^[+-]?(\d+(\.\d*)?|\.\d+)(e[+-]?\d+)?$/i.test(v.trim());
}
export function put(rng, v) { if (looksLikeFormula(v)) rng.numberFormat = [['@']]; rng.values = [[v]]; }

/** Excel works the whole Hub out again after every cell the panel writes, which made the first save of a month take 4 to 6 minutes in
 *  Excel on the web (0.17.5 re-test). Within one trip it now waits until the end, and works everything out once. */
function pause(ctx) { try { if (Office.context.requirements.isSetSupported('ExcelApi', '1.6')) ctx.workbook.application.suspendApiCalculationUntilNextSync(); } catch (e) { /* older Excel: slower, not wrong */ } }
/** Rows of a table, [{row, writes: [{col, value}]}], as blocks of cells side by side, so 130 log lines are one write and not 900. */
export function asBlocks(rows) {
  const out = [];
  for (const { row, writes } of [...rows].sort((a, b) => a.row - b.row)) {
    const w = [...writes].sort((a, b) => a.col - b.col); let run = null; const runs = [];
    for (const x of w) { if (run && x.col === run.col + run.vals.length) run.vals.push(cellValue(x)); else { run = { col: x.col, vals: [cellValue(x)] }; runs.push(run); } }
    for (const r of runs) {
      const up = out.find((b) => b.col === r.col && b.rows[0].length === r.vals.length && b.row + b.rows.length === row);
      if (up) up.rows.push(r.vals); else out.push({ row, col: r.col, rows: [r.vals] });
    }
  }
  return out;
}
/** Text that Excel would turn into something else on the way in: 9.10 into 9.1, 0207… into 207…, 3-4 into a date, 50% into 0.5 (0.17.8, real
 *  Excel, 23 Dec 2026). A plain whole number stays as it is, so an ID typed as 1001 still matches one typed on the sheet. */
export function changesInExcel(v) {
  if (typeof v !== 'string') return false;
  const t = v.trim(); if (!t || t.length > 40 || looksLikeFormula(v)) return false;
  if (/^[\d.,]+(e[+-]?\d+)?$/i.test(t) && /\d/.test(t)) { const x = Number(t.replace(/,/g, '')); return !Number.isNaN(x) && String(x) !== t; }
  return /^(true|false)$/i.test(t) || /^[£$€]\s?[\d.,]+$/.test(t) || /^[\d.,]+\s?%$/.test(t) || /^\d{1,4}\s?[-/]\s?\d{1,4}(\s?[-/]\s?\d{1,4})?$/.test(t) || /^\d{1,2}:\d{2}(:\d{2})?(\s?[ap]m)?$/i.test(t)
    || /^(\d{1,4}[\s-])?(jan(uary)?|feb(ruary)?|mar(ch)?|apr(il)?|may|june?|july?|aug(ust)?|sept?(ember)?|oct(ober)?|nov(ember)?|dec(ember)?)([\s-]\d{1,4})?(,?[\s-]\d{2,4})?$/i.test(t) && /\d/.test(t);
}
/** What goes into the cell: an apostrophe in front tells Excel the rest is text, and is not part of the value. */
const cellValue = (w) => (w.text && changesInExcel(w.value) ? `'${w.value}` : w.value);
const zeroFirst = (v) => (typeof v === 'string' && /^0\d+$/.test(v.trim()) ? `'${v}` : v);   // named cells (the set-up answers)
/** Plain cells (reports, interviews, Our invoice): the screens send numbers and dates as numbers, so anything sent as words is kept as
 *  typed. A charge described as 1/2 went onto the invoice as 46024 (Fable, 23 Dec 2026). */
export const plainValue = (v) => cellValue({ text: true, value: v });
/** put() for a block: text that looks like a formula goes in as text here too. */
function putBlock(body, b) {
  b.rows.forEach((vals, i) => vals.forEach((v, j) => { if (looksLikeFormula(v)) body.getCell(b.row + i, b.col + j).numberFormat = [['@']]; }));
  const first = body.getCell(b.row, b.col), wide = b.rows[0].length, tall = b.rows.length;
  (wide === 1 && tall === 1 ? first : first.getResizedRange(tall - 1, wide - 1)).values = b.rows;
}

export function colNum(L) { let n = 0; for (const ch of L) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
export function colName(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

// Excel on the web refuses an answer over 5 MB. Values run to a few characters a cell; formulas to 200 or more.
const VALUE_CELLS = 40000, FORMULA_CELLS = 8000;
const tooBig = (e) => /payload|ResponsePayloadSizeLimitExceeded|exceeded the limit/i.test(`${(e && e.code) || ''} ${(e && e.message) || e}`);
/** Read blocks of table rows ({q: {body}, r, n}) in as few trips as fit, about `budget` cells a trip. A trip Excel still finds too
 *  big is cut in half and tried again. */
export async function readBlocks(ctx, list, prop, budget, take) {
  const trip = async (some) => {
    const got = some.map((b) => b.q.body.getCell(b.r, 0).getResizedRange(b.n - 1, b.q.body.columnCount - 1).load(prop));
    try { await ctx.sync(); } catch (e) {
      if (!tooBig(e) || (some.length === 1 && some[0].n === 1)) throw e;
      if (some.length > 1) { const m = some.length >> 1; await trip(some.slice(0, m)); await trip(some.slice(m)); return; }
      const b = some[0], m = b.n >> 1;
      await trip([{ q: b.q, r: b.r, n: m }]); await trip([{ q: b.q, r: b.r + m, n: b.n - m }]); return;
    }
    some.forEach((b, i) => take(b, got[i][prop]));
  };
  let batch = [], cells = 0;
  for (const b of list) {
    const c = b.n * b.q.body.columnCount;
    if (batch.length && cells + c > budget) { await trip(batch); batch = []; cells = 0; }
    batch.push(b); cells += c;
  }
  if (batch.length) await trip(batch);
}

export class ExcelSource {
  constructor() { this.kind = 'excel'; }

  async fileName() {
    try {
      const url = Office.context.document.url || '';
      return decodeURIComponent(url.split(/[\\/]/).pop() || '') || 'this workbook';
    } catch (e) { return 'this workbook'; }
  }

  async readNames(wanted) {
    return Excel.run(async (ctx) => {
      const coll = ctx.workbook.names.load('items/name,items/type');
      await ctx.sync();
      const have = new Set(coll.items.filter((n) => n.type === 'Range').map((n) => n.name));
      const reqs = wanted.filter((n) => have.has(n)).map((n) => ({ n, r: ctx.workbook.names.getItem(n).getRange().load('values') }));
      await ctx.sync();
      const out = {};
      for (const { n, r } of reqs) {
        const v = r.values;
        out[n] = (v.length === 1 && v[0].length === 1) ? v[0][0] : v.map((row) => row[0]);
      }
      return out;
    });
  }

  /** Tables are read in parts. Excel on the web refuses an answer over 5 MB (test finding STB-001: a set-up Hub's Home asked for about
   *  11 MB of formulas in one go), so the values come first, a block of rows at a time, and the formulas only for rows that show
   *  something: they are needed just to tell a suggestion from a typed value, and an empty register row has neither. */
  async readTables(names) {
    return Excel.run(async (ctx) => {
      const coll = ctx.workbook.tables.load('items/name');
      await ctx.sync();
      const have = new Set(coll.items.map((t) => t.name));
      const reqs = names.filter((n) => have.has(n)).map((n) => {
        const t = ctx.workbook.tables.getItem(n), body = t.getDataBodyRange();
        return { n, hr: t.getHeaderRowRange().load('values'), body: body.load('rowCount,columnCount'), ws: t.worksheet.load('name') };
      });
      await ctx.sync();
      const blocks = (q, from, to, size) => { const out = [], step = Math.max(1, Math.floor(size / q.body.columnCount)); for (let r = from; r < to; r += step) out.push({ q, r, n: Math.min(step, to - r) }); return out; };
      reqs.forEach((q) => { q.vals = new Array(q.body.rowCount); q.f = new Array(q.body.rowCount); });
      await readBlocks(ctx, reqs.flatMap((q) => blocks(q, 0, q.body.rowCount, VALUE_CELLS)), 'values', VALUE_CELLS, (b, got) => got.forEach((row, k) => { b.q.vals[b.r + k] = row; }));
      const wanted = [];
      for (const q of reqs) {
        let from = -1;
        for (let r = 0; r <= q.body.rowCount; r++) {
          const shows = r < q.body.rowCount && q.vals[r].some((x) => x !== '');
          if (shows && from < 0) from = r;
          if (!shows && from >= 0) { wanted.push(...blocks(q, from, r, FORMULA_CELLS)); from = -1; }
        }
      }
      await readBlocks(ctx, wanted, 'formulas', FORMULA_CELLS, (b, got) => got.forEach((row, k) => { b.q.f[b.r + k] = row.map((x) => typeof x === 'string' && /^\{?=/.test(x)); }));   // "{=…}": an array formula (Excel for Mac)
      const out = {};
      for (const { n, hr, body, ws, vals, f } of reqs) {
        out[n] = { sheet: ws.name, headers: hr.values[0].map(String), rows: vals.map((v, i) => ({ i, v, f: f[i] || new Array(body.columnCount).fill(false) })) };
      }
      return out;
    });
  }

  /** writes: [{col, value}] into data-body row `row` of table `name`. */
  async write(name, row, writes, unhide) {
    return Excel.run(async (ctx) => {
      const body = ctx.workbook.tables.getItem(name).getDataBodyRange();
      pause(ctx);
      for (const w of writes) put(body.getCell(row, w.col), cellValue(w));
      await ctx.sync();
      if (unhide) {
        try { body.getRow(row).rowHidden = false; await ctx.sync(); } catch (e) { /* protected sheet: leave hidden */ }
      }
    });
  }

  /** Several rows of one table in one trip to the workbook: [{row, writes}]. (One trip each made a 200-row log take minutes.) */
  async readColumn(name, col) {
    return Excel.run(async (ctx) => {
      const r = ctx.workbook.tables.getItem(name).getDataBodyRange().getColumn(col).load('values');
      await ctx.sync();
      return r.values.map((x) => x[0]);
    });
  }

  async writeRows(name, rows, unhide) {
    if (!rows.length) return;
    return Excel.run(async (ctx) => {
      const body = ctx.workbook.tables.getItem(name).getDataBodyRange();
      pause(ctx);
      for (const b of asBlocks(rows)) putBlock(body, b);
      await ctx.sync();
      if (unhide) {
        try {
          pause(ctx);
          for (const b of asBlocks(rows.map((r) => ({ row: r.row, writes: [{ col: 0, value: 0 }] })))) body.getRow(b.row).getResizedRange(b.rows.length - 1, 0).rowHidden = false;
          await ctx.sync();
        } catch (e) { /* protected sheet */ }
      }
    });
  }

  /** Values of a plain range, e.g. readRange('Readiness Interview', 'B22:I37'). */
  async readRange(sheet, addr) {
    return Excel.run(async (ctx) => {
      const r = ctx.workbook.worksheets.getItem(sheet).getRange(addr).load('values');
      await ctx.sync();
      return r.values;
    });
  }

  async writeNames(pairs) {
    return Excel.run(async (ctx) => {
      pause(ctx);
      for (const [n, v] of pairs) put(ctx.workbook.names.getItem(n).getRange(), zeroFirst(v));
      await ctx.sync();
    });
  }

  /** Write item i (0-based) of a one-column named range, e.g. WS_Active. */
  async writeNameItem(name, i, value) {
    return Excel.run(async (ctx) => {
      put(ctx.workbook.names.getItem(name).getRange().getCell(i, 0), value);
      await ctx.sync();
    });
  }

  /** cells: [{addr, value}] on one sheet. */
  async writeCells(sheet, cells) {
    return Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItem(sheet);
      pause(ctx);
      for (const c of cells) put(ws.getRange(c.addr), plainValue(c.value));
      await ctx.sync();
    });
  }

  /** Empty the finished period's reports (rollreports.js): the paste areas are cleared and each report cell gets back the formula it
   *  was built with, written as a formula on purpose (never text from outside). */
  async clearReports(sheet, secs) {
    return Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItem(sheet);
      pause(ctx);
      for (const x of secs) { ws.getRange(x.paste).clear(Excel.ClearApplyTo.contents); for (const c of x.cells) ws.getRange(c.addr).formulas = [[c.f]]; }
      await ctx.sync();
    });
  }

  /** Cells of a table back to the formula they were built with, copied from the same column of row `from` (0-based), which is never
   *  typed in; a column with no formula is emptied. cells: [{row, col}]. */
  /** from: how many rows at the top of the table are worked out by formula. The formula is taken from the first of them, or the last row of the
   *  table, that still has it: one fixed row failed once a saved month had been written over it (0.17.7, real Excel, 23 Dec 2026). */
  async resetToFormula(name, cells, from) {
    return Excel.run(async (ctx) => {
      const body = ctx.workbook.tables.getItem(name).getDataBodyRange(), cols = [...new Set(cells.map((c) => c.col))];
      const top = body.getCell(0, 0).getResizedRange(from - 1, Math.max(...cols)).load('formulasR1C1'), last = body.getLastRow().load('formulasR1C1');
      await ctx.sync();
      pause(ctx);
      const F = Object.fromEntries(cols.map((c) => [c, [...top.formulasR1C1, ...last.formulasR1C1].map((r) => r[c]).find((f) => typeof f === 'string' && f.startsWith('='))]));
      for (const c of cells) { const f = F[c.col], cell = body.getCell(c.row, c.col); if (f) cell.formulasR1C1 = [[f]]; else cell.values = [['']]; }
      await ctx.sync();
    });
  }

  /** A forecast month on the TSA Cost Tracker back to its formula, copied from another month on the same row that still has it (or from
   *  any other service's row). c: {row, col}. */
  async restoreForecast(sheet, c) {
    return Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItem(sheet), months = ws.getRange(`X${c.row}:CE${c.row}`).load('formulasR1C1'), other = ws.getRange('X14:CE14').load('formulasR1C1');
      await ctx.sync();
      const f = [...months.formulasR1C1[0], ...other.formulasR1C1[0]].find((x) => typeof x === 'string' && x.startsWith('='));
      if (!f) throw new Error('no forecast formula is left to copy');
      // the same fee filled along the row goes with it, up to the next different fee
      const row = months.formulasR1C1[0], k0 = c.col - 24, isF = (x) => typeof x === 'string' && x.startsWith('=');
      pause(ctx);
      for (let k = k0; k < row.length && (k === k0 || (!isF(row[k]) && row[k] === row[k0])); k++) ws.getCell(c.row - 1, 23 + k).formulasR1C1 = [[f]];
      await ctx.sync();
    });
  }

  async showRange(sheet, addr) {
    return Excel.run(async (ctx) => {
      let ws = ctx.workbook.worksheets.getItemOrNullObject(sheet);
      await ctx.sync();
      // a sheet renamed since: an older Hub still has its old name (Change Requests was TSA Changes before 0.13.1)
      if (ws.isNullObject && OLD_SHEET_NAMES[sheet]) ws = ctx.workbook.worksheets.getItem(OLD_SHEET_NAMES[sheet]);
      else if (ws.isNullObject) throw new Error(`There is no sheet called ${sheet} in this workbook.`);
      ws.visibility = Excel.SheetVisibility.visible;   // a sheet the panel tidied away comes back when it is opened (tabs.js)
      ws.activate(); ws.getRange(addr).select();
      await ctx.sync();
    });
  }

  /** Links on Home and Contents to a sheet the panel tidied away (Tim, tests 32 and 34). Excel can't follow a link to a hidden
   *  sheet, but clicking the link still selects its cell: so the panel watches the selection on those sheets and, when the cell
   *  holds a link to a hidden sheet, shows that sheet and opens it. Needs ExcelApi 1.9; older Excel just keeps the old behaviour. */
  async watchLinks(sheetsWithLinks = ['Home', 'Contents']) {
    if (!(Office.context.requirements && Office.context.requirements.isSetSupported('ExcelApi', '1.9'))) return;
    const links = new Map();   // "<worksheet id>|<cell>" -> target sheet name
    await Excel.run(async (ctx) => {
      const found = [];
      for (const name of sheetsWithLinks) {
        const ws = ctx.workbook.worksheets.getItemOrNullObject(name); ws.load('id');
        const used = ws.getUsedRangeOrNullObject(true);
        await ctx.sync();
        if (ws.isNullObject || used.isNullObject) continue;
        found.push({ ws, props: used.getCellProperties({ address: true, hyperlink: true }) });
      }
      await ctx.sync();
      for (const { ws, props } of found) {
        for (const row of props.value) for (const c of row) {
          const ref = c.hyperlink && c.hyperlink.documentReference;
          if (!ref) continue;
          const m = /^'?(.+?)'?!/.exec(ref); if (!m) continue;
          links.set(`${ws.id}|${String(c.address).split('!').pop().replace(/\$/g, '')}`, m[1].replace(/''/g, "'"));
        }
      }
      if (!links.size) return;
      ctx.workbook.worksheets.onSelectionChanged.add(async (ev) => {
        const cell = String(ev.address || '').split(':')[0].replace(/\$/g, '');
        const target = links.get(`${ev.worksheetId}|${cell}`);
        if (!target) return;
        await Excel.run(async (c2) => {
          const t = c2.workbook.worksheets.getItemOrNullObject(target); t.load('visibility');
          await c2.sync();
          if (t.isNullObject || t.visibility !== 'Hidden') return;   // a visible sheet: Excel follows the link itself
          t.visibility = Excel.SheetVisibility.visible; t.activate(); t.getRange('A1').select();
          await c2.sync();
        }).catch(() => {});
      });
      await ctx.sync();
    });
  }

  /** Tidy tabs (tabs.js): show the sheets in `show` (all when null), hide the rest except very hidden ones; `never` stay hidden. */
  async setVisibleSheets(show, never = []) {
    return Excel.run(async (ctx) => {
      const sheets = ctx.workbook.worksheets; sheets.load('items/name,items/visibility');
      const active = sheets.getActiveWorksheet(); active.load('name');
      await ctx.sync();
      // only a Hub with the v0.11 tab layout (it has a Contents sheet) is tidied: in an older Hub "Calendar" is the hidden event list
      if (!sheets.items.some((w) => w.name === 'Contents')) return;
      const want = (w) => !never.includes(w.name) && (!show || show.has(w.name));
      // show first, then hide, so the workbook always has a visible sheet; the active one is never hidden
      sheets.items.forEach((w) => { if (w.visibility !== 'VeryHidden' && want(w) && w.visibility !== 'Visible') w.visibility = Excel.SheetVisibility.visible; });
      await ctx.sync();
      sheets.items.forEach((w) => { if (w.visibility !== 'VeryHidden' && !want(w) && w.name !== active.name && w.visibility === 'Visible') w.visibility = Excel.SheetVisibility.hidden; });
      await ctx.sync();
      // the Change Log is very hidden (security review R8): out of the Unhide list, read by the panel's Change log screen
      sheets.items.forEach((w) => { if (w.name === 'Change Log' && w.name !== active.name && w.visibility !== 'VeryHidden') w.visibility = Excel.SheetVisibility.veryHidden; });
      await ctx.sync().catch(() => {});
    });
  }

  /** Tab colours by sheet name (tabs.js). `followPlace` sheets take the colour of the divider tab they sit after
   *  (Day 1 and First 100 Days: with the main sheets in a client Hub, after MORE in the DEMO). */
  async setTabColours(colours, followPlace = []) {
    return Excel.run(async (ctx) => {
      const sheets = ctx.workbook.worksheets; sheets.load('items/name,items/tabColor,items/position');
      await ctx.sync();
      if (!sheets.items.some((w) => w.name === 'Contents')) return;   // only a Hub with the v0.11 tab layout
      const pos = (nm) => { const w = sheets.items.find((x) => x.name === nm); return w ? w.position : Infinity; };
      const more = pos('▸ MORE'), setup = pos('▸ SET-UP');
      sheets.items.forEach((w) => {
        let c = colours[w.name];
        if (followPlace.includes(w.name)) c = w.position > setup ? colours['▸ SET-UP'] : w.position > more ? colours['▸ MORE'] : colours.Home;
        if (w.name === 'Start Here' && w.position < more) c = colours.Home;
        if (c && String(w.tabColor || '').toUpperCase() !== c.toUpperCase()) w.tabColor = c;
      });
      await ctx.sync();
    });
  }

  /** The months after the programme's span (Tim, 20 Nov 2026): hide the columns whose month header (in each named header row) is after `end`,
   *  and show the rest. A protected sheet that refuses is left as it is: the workbook greys those months anyway. */
  async hideMonthsAfter(names, end) {
    if (!end) return;
    for (const nm of names) {
      try {
        await Excel.run(async (ctx) => {
          const it = ctx.workbook.names.getItemOrNullObject(nm); await ctx.sync();
          if (it.isNullObject) return;
          const r = it.getRange(); r.load('values'); await ctx.sync();
          (r.values[0] || []).forEach((v, i) => { r.getColumn(i).columnHidden = typeof v === 'number' && v > end; });
          await ctx.sync();
        });
      } catch (e) { console.warn('hide months', nm, e); }
    }
  }

  getSetting(k) { try { return Office.context.document.settings.get(k); } catch (e) { return null; } }
  /** Remove a document setting altogether (Settings screen, Clear before sharing). */
  removeSetting(k) { return new Promise((res) => { try { Office.context.document.settings.remove(k); Office.context.document.settings.saveAsync(() => res()); } catch (e) { res(); } }); }
  setSetting(k, v) {
    // Office document settings are saved inside the workbook, so ticks travel with the file.
    return new Promise((res) => { try { Office.context.document.settings.set(k, v); Office.context.document.settings.saveAsync(() => res()); } catch (e) { res(); } });
  }

  async show(name, row) {
    return Excel.run(async (ctx) => {
      const t = ctx.workbook.tables.getItem(name);
      t.worksheet.visibility = Excel.SheetVisibility.visible;
      t.worksheet.activate();
      (row == null ? t.getHeaderRowRange() : t.getDataBodyRange().getRow(row)).select();
      await ctx.sync();
    });
  }
}

/** The column that makes a row an item (a title, a request type): emptied, the item vanishes from every screen and can't be opened to put
 *  it back (Fable, 24 Dec 2026). Removing an item has its own button (clearRow). */
function mustStay(t, name, hd, col, val, row) {
  if (val !== '' || col !== t.live || name === 'tblSettings' || String(t.rows[row].v[col] ?? '') === '') return;
  throw new Error(`"${hd}" can't be left empty, because the Hub would no longer show this item.${t.headers.some((x) => /^Status/.test(x)) ? ' If it is not wanted, change its status instead.' : ''}`);
}
/** A list whose empty answer means something (no owner, not in this forum, no service) may stay empty. */
const MAY_BE_EMPTY = /^(L_People|TSA_ID|LIB_ID|L_Forum|L_LOB|L_Phase)$/;
/** Clearing a suggested date, number, status or list brings the Hub's suggestion back; it used to leave the cell empty for good, and a service
 *  with no forecast exit date was charged to the end of the table (Fable, 23 Dec 2026). Words may be left empty, so those stay empty. */
const suggests = (name, def) => !!def && def.t === 'D' && !/^tbl(Status|SLA)$/.test(name) && (/^(date|int|money|pct|month)$/.test(def.f || '') || /^Status/.test(def.h || '') || (!!def.dv && !def.dv.date && name !== 'tblPeople' && (!!def.dv.list || !!def.dv.lit || (!!def.dv.name && !MAY_BE_EMPTY.test(def.dv.name)))));

export class PreviewSource {
  constructor(snapshot) { this.kind = 'preview'; this.snap = snapshot; }
  async fileName() { return this.snap.file; }
  async readNames(wanted) {
    const out = {};
    wanted.forEach((n) => { if (n in this.snap.names) out[n] = this.snap.names[n]; });
    const p = this.snap.tables.tblPeople;   // in the workbook L_People is the People sheet's Name column: follow edits made in the preview
    if (p && p.full && 'L_People' in out) { const c = p.headers.indexOf('Name'); out.L_People = p.full.map((r) => r.v[c]).filter((v) => v !== ''); }
    return out;
  }
  async readTables(names) {
    const out = {};
    for (const n of names) {
      const t = this.snap.tables[n];
      if (!t) continue;
      if (!t.full) {           // expand the sparse snapshot to the table's real size once
        const blank = () => t.headers.map(() => '');
        const rows = Array.from({ length: t.size }, (_, i) => ({ i, v: blank(), f: t.headers.map(() => false) }));
        t.rows.forEach((r) => { rows[r.i] = { i: r.i, v: r.v.slice(), f: [...r.f].map((c) => c === '1') }; });
        t.full = rows;
      }
      out[n] = { sheet: t.sheet, headers: t.headers, rows: t.full.map((r) => ({ i: r.i, v: r.v.slice(), f: r.f.slice() })) };
    }
    return out;
  }
  async write(name, row, writes) {
    const r = this.snap.tables[name].full[row];
    if (name === 'tblTSA') this.reporting(r, writes);
    for (const w of writes) { if (r.f[w.col]) (r.was = r.was || {})[w.col] = r.v[w.col]; r.v[w.col] = w.value; r.f[w.col] = false; }
    // the workbook works these out again by itself; the preview does it for the plan and the RAID with the edit form's rules (live.js)
    const L = /^tbl(Plan|Actions|Risks|Issues|Decisions)$/.test(name) && LIVE[name], H = this.snap.tables[name].headers; if (!L) return;
    const at = (hd) => { const i = H.indexOf(hd); return i >= 0 ? i : H.indexOf(ed(hd)); }, v = (hd) => { const i = at(hd); return i < 0 ? '' : r.v[i]; }, st = { names: this.snap.names };
    for (const [hd, fn] of [...Object.entries(L.sugg || {}), ...Object.entries(L.calc || {})]) { const i = at(hd); if (i < 0 || !r.f[i]) continue; const x = fn(v, st); if (x !== undefined) r.v[i] = x; }
  }
  /** A changed monthly fee, in the reporting currency too: the workbook's own formula does this in Excel (the rate is the one the row had). */
  reporting(r, writes) {
    const H = this.snap.tables.tblTSA.headers, a = H.indexOf('Monthly fee (key input)'), b = H.indexOf('Monthly fee (reporting currency)'), w = writes.find((x) => x.col === a);
    if (w && b >= 0 && Number(r.v[a]) && Number(r.v[b])) r.v[b] = Number(w.value) * r.v[b] / r.v[a];
    const c = H.indexOf('Monthly fee today (calculated)'); if (w && c >= 0 && !r.v[H.indexOf('Fee changes')]) r.v[c] = r.v[b];
  }
  async readRange(sheet, addr) {
    const cells = (this.snap.cells || {})[sheet] || {};
    const [a, b] = addr.split(':');
    const p = (x) => { const m = /^([A-Z]+)(\d+)$/.exec(x); return [colNum(m[1]), Number(m[2])]; };
    const [c1, r1] = p(a), [c2, r2] = p(b || a);
    const out = [];
    for (let r = r1; r <= r2; r++) { const row = []; for (let c = c1; c <= c2; c++) { const v = cells[colName(c) + r]; row.push(v == null ? '' : v); } out.push(row); }
    return out;
  }
  async writeNames(pairs) {
    pairs.forEach(([n, v]) => { this.snap.names[n] = v; if (n === 'RD' && this.snap.names.WF_Mark) this.snap.names.WF_Mark = `Done ${/^(Monthly)?$/.test(this.snap.names.RepFreq || '') ? fmtMonth(v) : fmtDate(v)}`; });
    // the live rows of Consolidated WS Reporting are for the reporting month: their Period is a formula on the sheet
    const rd = pairs.find(([n, v]) => n === 'RD' && v), t = rd && this.snap.tables.tblStatus, c = t ? t.headers.indexOf('Period') : -1;
    if (c >= 0) { const d = fromSerial(rd[1]), m = Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), 1) / 864e5 + 25569; (t.full || t.rows || []).forEach((r) => { if (r && r.f && r.f[c] && r.v[c] !== '') r.v[c] = m; }); }
  }
  async writeNameItem(name, i, value) {
    const arr = this.snap.names[name] = [...(this.snap.names[name] || [])]; arr[i] = value;
    if (name === 'WS_Active') {   // the Lists table shows the answer: keep the preview's copy in step
      const t = this.snap.tables.tblWorkstreams, c = t && t.headers.indexOf('Active (Y/N)');
      if (t && c >= 0 && t.full && t.full[i]) t.full[i].v[c] = value;
    }
  }
  async writeCells(sheet, list) {
    this.snap.cells = this.snap.cells || {};
    const cells = this.snap.cells[sheet] = this.snap.cells[sheet] || {};
    list.forEach((c) => { cells[c.addr] = c.value; });
    // Named cells the screens write directly (in Excel the name follows the cell by itself).
    const named = { 'Consolidated WS Reporting!B5': 'RD', 'Home!L1': 'RD' };
    list.forEach((c) => { const n = named[sheet + '!' + c.addr]; if (n) this.snap.names[n] = c.value; });
    if (sheet === 'TSA Cost Tracker') list.forEach((c) => this.typedFee(c.addr, c.value));
    // a report's summary is what makes it "in" (WRS_Sum reads those cells on the sheet)
    if (sheet === 'Workstream Reports' && Array.isArray(this.snap.names.WRS_Sum)) list.forEach((c) => { const m = /^C(\d+)$/.exec(c.addr), k = m ? (Number(m[1]) - 15) / 35 : -1; if (Number.isInteger(k) && k >= 0 && k < this.snap.names.WRS_Sum.length) this.snap.names.WRS_Sum[k] = c.value; });
  }
  async restoreForecast(sheet, c) { this.typedFee(colName(c.col) + c.row, null); }
  /** What the workbook works out from a fee typed on the Cost Tracker: the register's Fee changes and Monthly fee now (fees.js). */
  typedFee(addr, value) {
    const x = /^([A-Z]+)(\d+)$/.exec(addr), t = this.snap.tables.tblTSA; if (!x || !t || !t.full) return;
    const k = colNum(x[1]) - 24, i = (Number(x[2]) - 14) / 2, r = t.full[i], H = t.headers, a = H.indexOf('Fee changes'), b = H.indexOf('Monthly fee today (calculated)'); if (!r || a < 0 || k < 0 || k > 59) return;
    const st = fromSerial(this.snap.names.FEE_Start), ym = (j) => new Date(Date.UTC(st.getUTCFullYear(), st.getUTCMonth() + j, 1)).toISOString().slice(0, 7);
    const m = Object.fromEntries(String(r.v[a] || '').split('; ').filter(Boolean).map((s) => s.split('=')));
    const sh = (h) => Number(r.v[H.indexOf(h)]) || 0, d = Date.parse(ym(k) + '-01') / 864e5 + 25569;
    const mu = this.markup ? this.markup(String(r.v[H.indexOf('TSA ID')]), d, sh('Mark-up starts')) : 1;
    if (value == null || value === '') delete m[ym(k)]; else m[ym(k)] = String(Math.round(Number(value) / (mu || 1) * 1e6) / 1e6);
    const keys = Object.keys(m).sort(); r.v[a] = keys.map((q) => `${q}=${m[q]}`).join('; ');
    const now = fromSerial(this.snap.names.Today).toISOString().slice(0, 7), at = keys.filter((q) => q <= now).pop(); if (b >= 0) r.v[b] = at ? Number(m[at]) : sh('Monthly fee (reporting currency)');
  }
  async clearReports(sheet, secs) {
    const cells = this.snap.cells && this.snap.cells[sheet]; if (!cells) return;
    secs.forEach((x) => { x.cells.forEach((c) => { cells[c.addr] = ''; });
      const [a, b] = x.paste.split(':').map((v) => Number(v.slice(1))); for (let r = a; r <= b; r++) for (const L of 'LMNOPQRS') delete cells[L + r]; });
    if (Array.isArray(this.snap.names.WRS_Sum)) this.snap.names.WRS_Sum = this.snap.names.WRS_Sum.map(() => '');
  }
  async resetToFormula(name, cells) {   // the preview remembers what a suggestion said before it was typed over
    const t = this.snap.tables[name], rows = t && (t.full || t.rows); if (!rows) return;
    const first = rows.find((r) => r && r.f && cells.every((c) => r.f[c.col])) || { f: [] };
    cells.forEach((c) => { const r = rows[c.row]; if (!r || r.f[c.col]) return;   /* still the suggestion */ const was = r.was && c.col in r.was; r.v[c.col] = was ? r.was[c.col] : ''; r.f[c.col] = was || !!first.f[c.col];
      const L = LIVE[name], hd = t.headers[c.col], fn = L && ((L.sugg || {})[hd] || (L.calc || {})[hd]);   // no memory of it (typed before this session): the edit form's rule
      if (!was && fn) { const x = fn((k) => { const i = t.headers.indexOf(k); return i < 0 ? '' : r.v[i]; }, { names: this.snap.names }); if (x !== undefined) { r.v[c.col] = x; r.f[c.col] = true; } } });
  }
  async showRange() { throw new Error('Preview only: open the add-in in Excel to jump to the worksheet.'); }
  getSetting(k) { try { return JSON.parse(localStorage.getItem('smohub.' + k)); } catch (e) { return null; } }
  async setSetting(k, v) { try { localStorage.setItem('smohub.' + k, JSON.stringify(v)); } catch (e) { /* ignore */ } }
  async removeSetting(k) { try { localStorage.removeItem('smohub.' + k); } catch (e) { /* ignore */ } }
  async show() { throw new Error('Preview only: open the add-in in Excel to jump to the worksheet.'); }
}

/** Two people's changes to one shared setting: keep what the other person changed, part by part, and lay this person's own changes on
 *  top (0.17.1: a setting used to be saved whole from this panel's copy, so one save could undo another). base: as this panel last
 *  read it; theirs: in the workbook now; mine: what this panel wants to save. */
export function mergeSetting(base, theirs, mine) {
  const plain = (x) => x && typeof x === 'object' && !Array.isArray(x), same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
  if (!plain(theirs) || !plain(mine) || same(base, theirs)) return mine;
  const b = plain(base) ? base : {}, out = { ...theirs };
  for (const k of new Set([...Object.keys(b), ...Object.keys(mine)])) {
    if (same(b[k], mine[k])) continue;
    if (mine[k] === undefined) delete out[k]; else out[k] = plain(mine[k]) && plain(theirs[k]) ? mergeSetting(b[k], theirs[k], mine[k]) : mine[k];
  }
  return out;
}

/** The Connected level (build waves P8): the same screens on the snapshot the Hub publishes to the programme's SharePoint site
 *  ("TransitionSuite published"), read live after sign-in and never kept on the web host. It reads like PreviewSource. It writes
 *  nothing back to the Hub: a change request saved by the screens (a row added to Change Requests) becomes one item on the
 *  "TransitionSuite submissions" list, which the programme office takes in from the panel. Reports are sent by sendReport().
 *  `client` is the Graph client (graph.js) or, for tests and demos, any object with listAdd(list, title, payload). */
export class GraphSource extends PreviewSource {
  constructor(snapshot, client, who) { super(snapshot); this.kind = 'graph'; this.client = client; this.who = who || ''; this.sent = []; this.pending = []; }
  /** The lead's own status updates the published Hub does not show yet (leadedits.js pendingEntry); waiting and taken ones are
   *  shown on the screens straight away, as they will be once the Hub publishes again. Call before the Store reads the tables. */
  async loadPending() {
    if (!this.client.listItems) return this.pending;
    let items = [];
    try { items = await this.client.listItems('TransitionSuite submissions', '', 'Title,Payload,Status'); } catch (e) { return this.pending; }
    // reports this person has sent that the Hub has not taken in yet (C1-099)
    this.reportsSent = {};
    items.forEach((f) => { if (/^(Taken in|Declined)/.test(String(f.Status || ''))) return; try { const b = JSON.parse(f.Payload || ''); if (b.kind === 'report' && (b.by || '') === (this.who || '')) this.reportsSent[b.code] = { at: b.at || f._on || '', month: Number(b.month) || 0 }; } catch (e) { /* not readable */ } });
    const byKey = new Map();
    items.map((f) => pendingEntry(f, this.who, this.snap.published)).filter(Boolean)
      .sort((a, b) => String(a.at).localeCompare(String(b.at))).forEach((p) => byKey.set(p.table + '|' + p.id, p));   // the latest per item
    this.pending = [...byKey.values()];
    const show0 = this.pending.filter((p) => p.state !== 'declined' && this.snap.tables[p.table]);
    if (show0.length) await this.readTables([...new Set(show0.map((p) => p.table))]);   // expands the snapshot's tables, so rows can be found
    // one taken in that the published Hub already shows is done, whatever the dates say (Tim, 14 Dec 2026: updates taken in
    // with a day-only stamp stayed in the amber box all day)
    this.pending = this.pending.filter((p) => !(p.state === 'taken' && this.published(p)));
    const show = this.pending.filter((p) => p.state !== 'declined' && this.snap.tables[p.table]);
    show.forEach((p) => this.overlay(p));
    return this.pending;
  }
  /** Whether the published snapshot already shows every change in an update. */
  published(p) {
    const t = this.snap.tables[p.table], E = LEAD_EDITS[p.table];
    if (!t || !E) return false;
    const ci = t.headers.indexOf(E.id), r = (t.full || []).find((x) => String(x.v[ci]) === p.id);
    if (ci < 0 || !r) return false;
    const same = (a, b) => (typeof b === 'number' || typeof a === 'number') ? Math.abs(Number(a) - Number(b)) < 1e-9 : String(a ?? '') === String(b ?? '');
    const ch = Object.entries(p.changes).filter(([k]) => t.headers.indexOf(k) >= 0);
    return ch.length > 0 && ch.every(([k, v]) => same(r.v[t.headers.indexOf(k)], v));
  }
  overlay(p) {
    const t = this.snap.tables[p.table], E = LEAD_EDITS[p.table];
    if (!t || !E) return;
    const ci = t.headers.indexOf(E.id), row = (t.full || []).findIndex((r) => String(r.v[ci]) === p.id);
    if (ci < 0 || row < 0) return;
    const writes = Object.entries(p.changes).map(([k, v]) => ({ col: t.headers.indexOf(k), value: v })).filter((w) => w.col >= 0);
    if (writes.length) PreviewSource.prototype.write.call(this, p.table, row, writes);
  }
  /** The pending entry for one item, or null. */
  pendingFor(table, id) { return this.pending.find((p) => p.table === table && p.id === String(id)) || null; }
  async submit(kind, title, body) {
    const payload = JSON.stringify(Object.assign({ kind, v: 1, by: this.who, at: new Date().toISOString(), hub: this.snap.file || '' }, body));
    await this.client.listAdd('TransitionSuite submissions', title, payload);
    this.sent.push({ kind, title, payload });
  }
  async write(name, row, writes) {
    if (name === 'tblChangeLog') return;   // the Hub keeps its own change log when the request is taken in
    const E = LEAD_EDITS[name], t0 = this.snap.tables[name];
    if (E && t0 && writes.every((w) => E.cols.includes(t0.headers[w.col]))) {
      // a status a lead may set (leadedits.js): shown at once here, sent to the Hub, which applies it the next time the panel runs
      const r = (t0.full || [])[row] || { v: [] }, at = (h) => r.v[t0.headers.indexOf(h)];
      const changes = Object.fromEntries(writes.map((w) => [t0.headers[w.col], w.value]));
      await super.write(name, row, writes);
      await this.submit('status', `status ${at(E.id) || ''} ${at(E.name) || ''}`.trim().slice(0, 240), { table: name, id: at(E.id), item: at(E.name), changes });
      const key = String(at(E.id)), prev = this.pendingFor(name, key);
      this.pending = this.pending.filter((p) => p !== prev).concat({ table: name, id: key, item: at(E.name) || '', changes: Object.assign({}, prev && prev.state !== 'declined' ? prev.changes : {}, changes), at: new Date().toISOString(), state: 'waiting', on: '', why: '' });
      return;
    }
    if (name !== 'tblChange') throw new Error('Read-only here: changes are made in the Hub. Use Request a change, or send your report.');
    const t = this.snap.tables[name];
    const record = {};
    for (const w of writes) record[t.headers[w.col]] = w.value;
    await super.write(name, row, writes);   // so the screen shows it straight away
    await this.submit('cr', `change request ${record['Request type'] || ''} ${record['TSA ID'] || record['Item ID'] || ''}`.trim(), { record });
  }
  async writeCells() { throw new Error('Read-only here: changes are made in the Hub.'); }
  async writeNames() { throw new Error('Read-only here: changes are made in the Hub.'); }
  async writeNameItem() { throw new Error('Read-only here: changes are made in the Hub.'); }
}

/** A column that holds words: what is typed there is kept as typed. */
const isText = (def) => !!def && (def.f === 'text' || def.f === 'long' || !def.f);

/** Where a change was made, for the change log: the sheet's name rather than the table's code. */
export function logPlace(schema, table) { const s = (schema || {})[table] || (schema || {})['tbl' + table]; return s && s.sheet ? ed(s.sheet) : String(table).replace(/^tbl/, ''); }

export class Store {
  constructor(source, schema) {
    this.src = source; this.schema = schema; this.t = {}; this.stale = new Set(); this.names = {};
  }

  async init() {
    await this.reloadNames();
    this.file = await this.src.fileName();
    if (this.schema.tblPeople) await this.need(['tblPeople']);   // for "Name (role)" in every people dropdown
    await this.need(['tblSettings']).catch(() => {});             // the panel's settings, kept in the workbook (Lists, Panel settings)
    this.installSettings();
  }

  /** The panel's settings live in the workbook (v0.11 item 5; build waves P5): the Panel settings table on the Lists sheet, so they
   *  travel with the file and show in Excel's change history. A workbook without that table (before v0.12.4) keeps using Office's
   *  document settings, and a setting not yet in the table is read from there too, so nothing is lost when a Hub is upgraded.
   *  The logo stays in the document settings: a picture is too large for a cell. */
  installSettings() {
    if (this.settingsInstalled) return;
    this.settingsInstalled = true;
    const src = this.src, get0 = src.getSetting.bind(src), set0 = src.setSetting.bind(src), store = this;
    src.getDocSetting = get0;   // the hidden document setting itself (Settings screen)
    const inCells = (k) => k !== 'logo' && !String(k).startsWith('Office.');
    const row = (k) => { const t = store.t.tblSettings; return t ? t.rows.find((x) => String(x.v[t.idx.Setting] ?? '') === k) : null; };
    src.getSetting = (k) => {
      const t = store.t.tblSettings, r = inCells(k) ? row(k) : null;
      if (r) { const v = r.v[t.idx.Value]; if (v !== '' && v != null) { try { return JSON.parse(v); } catch (e) { return v; } } }
      return get0(k);
    };
    // the value in the workbook now, which another person's panel may have changed since this one read it; undefined where it can't be read
    store.freshSetting = async (k) => {
      const t = store.t.tblSettings; if (!t || !inCells(k)) return undefined;
      const K = await store.fresh('tblSettings', t.idx.Setting); if (!K) return undefined;
      const i = K.findIndex((x) => String(x ?? '') === k); if (i < 0) return undefined;
      const V = await store.fresh('tblSettings', t.idx.Value); if (!V) return undefined;
      const text = String(V[i] ?? ''), r = t.rows[i];
      if (r) { r.v[t.idx.Setting] = k; r.v[t.idx.Value] = text; }
      if (!text) return null;
      try { return JSON.parse(text); } catch (e) { return text; }
    };
    src.setSetting = async (k, v) => {
      const t = store.t.tblSettings;
      if (t && inCells(k) && !String(k).startsWith('report-pic-')) { const base = src.getSetting(k), now = await store.freshSetting(k); if (now !== undefined) v = mergeSetting(base, now, v); }
      // a picture on a customised report (reportblocks.js) is kept in parts in the table only, so the document settings don't fill
      // up; where the table has no room (an older Hub) it goes to the document settings instead (it then shows in Excel only)
      if (t && String(k).startsWith('report-pic-')) {
        const text = v == null ? '' : JSON.stringify(v);
        try { const r = row(k); if (r) await store.save('tblSettings', r.i, { Value: text }, { force: true }); else if (text) await store.add('tblSettings', { Setting: k, Value: text }); return; }
        catch (e) { await set0(k, v); return; }
      }
      await set0(k, v);
      if (!t || !inCells(k)) return;
      const text = v == null ? '' : JSON.stringify(v);
      if (text.length > 32000) return;   // longer than a cell holds: the document setting keeps it
      try { const r = row(k); if (r) await store.save('tblSettings', r.i, { Value: text }, { force: true }); else if (text) await store.add('tblSettings', { Setting: k, Value: text }); }
      catch (e) { console.warn('panel setting', k, e); }
    };
  }

  /** "Workstream lead, CON" for a person on the People sheet, or '' if not found. */
  roleOf(name) {
    const t = this.t.tblPeople;
    if (!t || !name) return '';
    const r = t.rows.find((x) => x.v[t.idx.Name] === name);
    if (!r) return '';
    const role = r.v[t.idx.Role] || '', ws = t.idx['Workstream code'] != null ? r.v[t.idx['Workstream code']] : '';
    const prog = ['Programme', 'Program', 'PRG', ''];
    return [role, prog.includes(String(ws)) ? '' : ws].filter(Boolean).join(', ');
  }

  /** Re-read the named cells and dropdown lists (people, IDs, workstreams), which change when tables change. */
  async reloadNames() {
    const lists = new Set(LIST_NAMES);
    Object.values(this.schema).forEach((t) => t.cols.forEach((c) => { if (c.dv && c.dv.name) lists.add(c.dv.name); }));
    this.names = await this.src.readNames([...SCALAR_NAMES, ...lists]);
    setTeam(this.names); setCycle(this.names);
  }

  /** Make sure these tables are loaded and fresh. */
  async need(names) {
    const todo = names.filter((n) => !this.t[n] || this.stale.has(n));
    if (!todo.length) return;
    const got = await this.src.readTables(todo);
    for (const [n, t] of Object.entries(got)) {
      const s = this.schema[n] || {};
      t.idx = Object.fromEntries(t.headers.map((hd, i) => [hd, i]));
      (s.cols || []).forEach((c) => { if (t.idx[c.h] == null && t.idx[ed(c.h, true)] != null) t.idx[c.h] = t.idx[ed(c.h, true)]; if (t.idx[c.h] == null && OLD_HEADERS[c.h] && t.idx[OLD_HEADERS[c.h]] != null) t.idx[c.h] = t.idx[OLD_HEADERS[c.h]]; });
      t.live = s.live && t.idx[s.live] != null ? t.idx[s.live] : null;
      t.cols = Object.fromEntries((s.cols || []).map((c) => [c.h, c]));
      this.t[n] = t; this.stale.delete(n);
    }
  }

  async refresh() {
    this.gen = (this.gen || 0) + 1;   // screens that cache plain-sheet ranges read them again
    Object.keys(this.t).forEach((n) => this.stale.add(n));
    await this.init();   // the names in use stay until the new ones are read, or a screen drawn meanwhile would lose them
  }

  has(name) { return !!this.t[name]; }

  /** Rows that hold a record (the column that makes a row live is filled in). Each row: {i, get(h), sugg(h)}. */
  records(name, unused = false) {
    const t = this.t[name];
    if (!t) return [];
    // a service with Status "Not used" is left out of every count, total and list (30 Dec 2026), unless the caller asks for it
    const st = name === 'tblTSA' && !unused ? t.idx.Status : null;
    return t.rows.filter((r) => (t.live == null ? r.v.some((x) => x !== '') : r.v[t.live] !== '') && (st == null || r.v[st] !== 'Not used')).map((r) => this.wrap(t, r));
  }

  wrap(t, r) {
    return { i: r.i, get: (hd) => (t.idx[hd] == null ? '' : r.v[t.idx[hd]]), sugg: (hd) => (t.idx[hd] == null ? false : r.f[t.idx[hd]]) };
  }

  colDef(name, header) { return (this.t[name] && this.t[name].cols[header]) || null; }

  options(col) {
    if (col && !col.dv && col.t === 'I' && FALLBACK_LISTS[col.h]) col = { ...col, dv: { name: FALLBACK_LISTS[col.h] } };
    if (!col || !col.dv) return null;
    if (col.dv.list) return isUS() ? col.dv.list.map((x) => ed(x)) : col.dv.list;
    if (col.dv.name) {
      const v = this.names[col.dv.name];
      return Array.isArray(v) ? [...new Set(v.filter((x) => x !== '' && x != null).map(String))] : null;
    }
    return null;
  }

  /** Saves run one after another: two at once could pick the same empty row, or save against a row read before the other (STB-007). */
  queue(fn) {
    this.saving = (this.saving || 0) + 1; window.__tsSaving = (window.__tsSaving || 0) + 1;
    const run = (this._q || Promise.resolve()).then(fn, fn), done = () => { this.saving--; window.__tsSaving--; }; run.then(done, done);
    this._q = run.catch(() => {}); return run;
  }
  /** One column straight from the workbook, so a row is not taken, or written over, that someone else has just changed. null where the
   *  source has no such read (the preview, the leads' page). */
  async fresh(name, col) { try { return this.src.readColumn ? await this.src.readColumn(name, col) : null; } catch (e) { return null; } }
  save(name, rowIndex, changes, opts = {}) { const p = this.queue(() => this._save(name, rowIndex, changes, opts)); return name === 'tblChange' ? p.then(async (n) => { await this.followDecision(rowIndex); return n; }) : p; }
  add(name, values) { const p = this.queue(() => this._add(name, values)); return name === 'tblChange' ? p.then(async (i) => { await this.followDecision(i); return i; }) : p; }
  /** An approved extension or early exit moves the planned exit date by the Hub's own formula. A date somebody typed over that formula stayed
   *  where it was, though the panel said it had moved (Fable, 24 Dec 2026): the approved date takes over again. */
  async followDecision(i) {
    try {
      const r = this.records('tblChange').find((x) => x.i === i);
      if (!r || !/^(Approved|Implemented)$/.test(r.get('Status')) || !/^(Extend|Early exit|Terminate)$/.test(r.get('Request type')) || !Number(r.get('Proposed exit date'))) return;
      await this.need(['tblTSA']);
      const svc = this.records('tblTSA').find((x) => x.get('TSA ID') === r.get('TSA ID'));
      if (!svc || svc.sugg('Planned exit date')) return;
      await this.resetToFormula('tblTSA', [{ i: svc.i, h: 'Planned exit date' }], this.t.tblTSA.rows.length, `${r.get('TSA ID')}: planned exit date follows the approved request again (it had been typed over)`);
    } catch (e) { console.warn('planned exit date', e); }
  }
  fixServices() { return this.queue(() => this._fixServices()); }
  saveMany(name, list, opts = {}) { return this.queue(() => this._saveMany(name, list, opts)); }
  clearRow(name, rowIndex) { return this.queue(() => this._clearRow(name, rowIndex)); }
  writeNameItem(name, i, value, opts) { return this.queue(() => this._writeNameItem(name, i, value, opts)); }
  writeNames(pairs) { return this.queue(() => this._writeNames(pairs)); }
  writeCells(sheet, cells, log) { return this.queue(() => this._writeCells(sheet, cells, log)); }

  /** changes: {header: value}. Only cells whose value differs are written (a suggestion is overwritten only if you change it). */
  async _save(name, rowIndex, changes, opts = {}) {
    await this.need([name]);
    const t = this.t[name];
    if (!opts.unhide && t.live != null && name !== 'tblSettings') {   // the row must still hold the item that was opened
      const was = t.rows[rowIndex].v[t.live], now = await this.fresh(name, t.live);
      // the item was removed and the screen's copy is out of date: a typed email went to whoever took the empty row next (Fable, 24 Dec 2026)
      if (was === '' && (!now || now[rowIndex] === '' || now[rowIndex] == null) && !(t.headers[t.live] in changes)) throw new Error('this item is no longer in the workbook: someone has removed it. Nothing was saved');
      if (now && was !== '' && String(now[rowIndex]) !== String(was)) throw new Error('someone else has changed or moved this item since the panel read it. Choose Refresh from the workbook, then make your change again');
    }
    const writes = [], back = [];
    for (const [hd, raw] of Object.entries(changes)) {
      const val = typeof raw === 'string' && !raw.trim() ? '' : raw;   // spaces only is empty: an item kept a name nobody could see
      const col = t.idx[hd];
      if (col == null) throw new Error(`Column "${hd}" not found in ${name}.`);
      const def = t.cols[hd];
      if (def && def.t === 'C') continue;   // calculated: never written
      if (String(t.rows[rowIndex].v[col]) === String(val) && !opts.force) continue;
      if (val === '' && suggests(name, def)) { back.push({ row: rowIndex, col }); continue; }
      if (!opts.force) mustStay(t, name, hd, col, val, rowIndex);   // force: Delete task, which clears the row on purpose
      writes.push({ col, value: val, text: isText(def) });
    }
    if (!writes.length && !back.length) return 0;
    await this.notOvertaken(name, rowIndex, writes.map((w) => w.col), opts.was, Object.fromEntries(writes.map((w) => [w.col, w.value])));
    const logged = this.logEntries(name, rowIndex, [...writes, ...back.map((b) => ({ col: b.col, value: 'suggested by the Hub again' }))]);
    this.lastWrite = Date.now();
    if (writes.length) await this.src.write(name, rowIndex, writes, opts.unhide);
    if (back.length) await this.src.resetToFormula(name, back, t.rows.length);
    this.lastWrite = Date.now();
    await this.writeLog(logged);
    // Re-read so formulas that depend on the change (scores, ratings, IDs) come back recalculated.
    this.stale.add(name);
    Object.keys(this.t).forEach((n) => this.stale.add(n));
    await this.need([name]);
    await this.reloadNames();   // a new or renamed person, service or workstream must show in every dropdown at once
    return writes.length + back.length;
  }

  /** Add a record in the first empty row of the table. Returns the row index. */
  /** Someone else has changed the same thing since this panel read it, or since a window was opened (was: {header: value it was opened on}):
   *  the save stops and says so. One person's approval was reversed by another's older window with no word to either (Fable, 24 Dec 2026). */
  async notOvertaken(name, row, cols, was = {}, mine = {}) {
    if (name === 'tblSettings' || name === 'tblChangeLog' || !this.src.readColumn) return;
    const t = this.t[name], r = t.rows[row], check = new Map();
    Object.entries(was || {}).forEach(([hd, v]) => { if (t.idx[hd] != null) check.set(t.idx[hd], v); });
    // a suggestion moves by itself, so only what somebody typed is compared; a long form is not held up by a read for every box
    if (cols.length <= 6) cols.forEach((c) => { if (!check.has(c) && !r.f[c] && !/^Status/.test(t.headers[c]) ) check.set(c, r.v[c]); if (/^Status/.test(t.headers[c]) && !check.has(c)) check.set(c, r.v[c]); });
    const now = await Promise.all([...check.keys()].map((c) => this.fresh(name, c)));
    [...check].forEach(([c, v], k) => {
      if (!now[k]) return; const x = now[k][row];
      if (String(x ?? '') === String(v ?? '') || (c in mine && String(x ?? '') === String(mine[c] ?? ''))) return;   // unchanged, or changed to the same thing
      this.stale.add(name);
      const def = t.cols[t.headers[c]], say = (y) => (y === '' || y == null ? 'empty' : def && def.f === 'date' && Number(y) > 20000 ? fmtDate(Number(y)) : `"${String(y).slice(0, 60)}"`);
      throw new Error(`someone else has changed ${ed(t.headers[c])} from ${say(v)} to ${say(x)} since you opened this. Close it, look at the item again, and save only if your change still stands`);
    });
  }

  async _add(name, values) {
    await this.need([name]);
    const t = this.t[name];
    const key = t.live != null ? t.live : 0;   // lists without a register definition (Workstreams, Currencies): the first column
    const now = await this.fresh(name, key);   // a row someone else has just filled is passed over
    const empty = t.rows.find((r) => (r.v[key] === '' || r.v[key] == null) && (!now || now[r.i] === '' || now[r.i] == null));
    const dup = name === 'tblTSA' && now && String(values['TSA ID'] || '').trim().toLowerCase();
    if (dup && now.some((x) => String(x ?? '').trim().toLowerCase() === dup)) { this.stale.add(name); throw new Error(`${values['TSA ID']} is already in the register: someone else has just added it. Give this one another TSA ID`); }
    if (!empty) throw new Error('This register is full. Ask the Hub owner to extend it.');
    const vals = Object.fromEntries(Object.entries(values).filter(([, v]) => v !== '' && v != null));
    // without the column that makes a row count, the item would be saved, never listed, and written over by the next one (STB-007)
    const must = t.live != null ? t.headers[t.live] : null, md = must && t.cols[must];
    if (must && !(must in vals) && !(md && (md.t === 'C' || md.t === 'D'))) throw new Error(`${ed(must)} is missing, so this could not be added`);
    if (name === 'tblTSA' && !('Library ID' in vals) && 'Library ID' in t.idx) vals['Library ID'] = '';   // a service of their own: this row must not take the next one marked in the Library
    await this._save(name, empty.i, vals, { unhide: true, force: true });
    if (name === 'tblTSA') await this.fillGaps(empty.i, vals);
    return empty.i;
  }

  /** A row cleared on the sheet with Delete has lost its suggestions: a service added there had no planned exit date and showed as overdue (W20, 25 Dec 2026). */
  async fillGaps(i, given) {
    await this.need(['tblTSA']); const t = this.t.tblTSA, r = t.rows.find((x) => x.i === i);
    const back = ['Service start', 'Initial term (months)', 'Planned exit date', 'Forecast exit date', 'Fee currency'].filter((h) => t.idx[h] != null && !(h in given) && r && !r.f[t.idx[h]] && (r.v[t.idx[h]] === '' || r.v[t.idx[h]] == null));
    if (!back.length) return;
    await this.src.resetToFormula('tblTSA', back.map((h) => ({ row: i, col: t.idx[h] })), t.rows.length);
    this.stale.add('tblTSA'); await this.need(['tblTSA']);
  }

  /** The TSA register lists the services marked in the Library, by formula. Once anything is typed against them, each service's ID and
   *  Library ID are typed into its row, so that marking or unmarking a service can't move the others away from their fees (E1-084, Fable, 24 Dec 2026). */
  async _fixServices() {
    const name = 'tblTSA'; await this.need([name]); const t = this.t[name], id = t.idx['TSA ID'], lib = t.idx['Library ID'];
    if (id == null || lib == null) return 0;
    const live = t.rows.filter((r) => String(r.v[id] ?? '') !== '');
    if (!live.some((r) => t.headers.some((hd, c) => c !== id && c !== lib && t.cols[hd] && t.cols[hd].t !== 'C' && !r.f[c] && r.v[c] !== '' && r.v[c] != null))) return 0;
    const rows = live.filter((r) => r.f[id] || r.f[lib]).map((r) => ({ row: r.i, isNew: false, writes: [{ col: id, value: r.v[id], text: true }, { col: lib, value: r.v[lib], text: true }] }));
    if (!rows.length) return 0;
    this.lastWrite = Date.now();
    if (this.src.writeRows) for (let i = 0; i < rows.length; i += 100) await this.src.writeRows(name, rows.slice(i, i + 100), false);
    else for (const x of rows) await this.src.write(name, x.row, x.writes, false);
    await this.writeLog([{ where: logPlace(this.schema, name), item: 'All services', field: 'TSA ID and Library ID', from: 'suggested', to: `fixed to their rows (${rows.length})` }]);
    this.lastWrite = Date.now(); this.stale.add(name); await this.need([name]);
    return rows.length;
  }

  /** What to write in the Library for a mark. From 0.17.15 it carries the service's row on the TSA register, "TSA (9)", so no other mark can
   *  move it (Fable, 24 Dec 2026). A marked service keeps its number; a new one gets the first free row, as LIB_Next does on the sheet.
   *  Workbooks from before have no Register row column and take the plain word. */
  async libraryMark(i, v) {
    if (!v) return v;
    await this.need(['tblLibrary', 'tblTSA']);
    const L = this.t.tblLibrary, T = this.t.tblTSA, use = L.idx['Include as (TSA or rTSA)'];
    if (L.idx['Register row'] == null) return v;
    const no = (r) => Number((/\((\d+)\)/.exec(String(r.v[use] ?? '')) || [])[1]) || 0, pick = L.idx['Pick TSA'];
    // the end of the mark names the service, and from 0.17.17 a check letter: "TSA (9) CUS-003 K". The Hub's own drop-down says which this Hub writes
    const rec = L.rows.find((r) => r.i === i) || { v: [] }, tail = pick == null ? '' : (/\)(.*)$/.exec(String(rec.v[pick] ?? '')) || [])[1] || '';
    const id = String(rec.v[L.idx['Library ID']] ?? ''), sum = [...(id.toUpperCase() + ' '.repeat(12)).slice(0, 12)].reduce((a, c, k) => a + c.charCodeAt(0) * (k + 1), 0);
    const own = (n) => (L.idx['Check number'] == null ? tail : ` ${id.replace('LIB-', '')} ${String.fromCharCode(65 + (7 * n + sum) % 26)}`);
    const all = L.rows.map(no).filter(Boolean), mine = no(L.rows.find((r) => r.i === i));
    if (mine && all.filter((n) => n === mine).length === 1) return `${v} (${mine})${own(mine)}`;
    // the sheet's own answer; empty register rows are read without their formulas, so only it knows whether they are in place
    const at = (await this.src.readNames(['LIB_Next']).catch(() => ({}))).LIB_Next, next = Number(Array.isArray(at) ? at[0] : at) || 0;
    const tid = T.idx['TSA ID'], typed = ['Monthly fee (key input)', 'Fee basis note', 'Comments', 'Actual exit date', 'Path to green', 'Move group'].map((x) => T.idx[x]).filter((x) => x != null);
    const k = T.rows.findIndex((r, n) => n + 1 >= next && !all.includes(n + 1) && !(Number(r.v[T.idx['Cells typed on this row']]) > 0) && [tid, ...typed].every((c) => r.v[c] === '' || r.v[c] == null));
    if (k < 0) throw new Error('the TSA register has no free row');
    return `${v} (${k + 1})${own(k + 1)}`;
  }
  /** One at a time, number and all, so that marking several services quickly never gives two the same row. */
  saveMark(i, v) { return this.queue(async () => { await this._fixServices();
    const k = await this._save('tblLibrary', i, { 'Include as (TSA or rTSA)': await this.libraryMark(i, v) }, { force: true });
    if (v) await this.ownServiceId();
    return k; }); }
  /** A suggested TSA ID must not be one already in use. Hubs from before 0.17.16 count the services above and miss the typed ones (Fable, 24 Dec 2026). */
  async ownServiceId() {
    this.stale.add('tblTSA'); await this.need(['tblTSA']);
    const T = this.t.tblTSA, id = T.idx['TSA ID'], of = (r) => String(r.v[id] ?? '').trim(), all = T.rows.map(of).filter(Boolean);
    for (const r of T.rows) {
      const was = of(r), m = r.f[id] && /^(.*-)(\d+)$/.exec(was);
      if (!m || all.filter((x) => x === was).length < 2) continue;
      const top = Math.max(...all.filter((x) => x.startsWith(m[1])).map((x) => Number(x.slice(m[1].length)) || 0)), now = m[1] + String(top + 1).padStart(m[2].length, '0');
      all.push(now); await this._save('tblTSA', r.i, { 'TSA ID': now }, { force: true });
    }
  }

  /** Several rows at once (People: Paste from Excel). list: [{i, changes}], i null for a new record in the next empty row.
   *  Writes every row, then re-reads once. Returns {added, updated}. */
  /** opts.log: what to say in the change log instead of a line per cell. */
  async _saveMany(name, list, opts = {}) {
    await this.need([name]);
    const t = this.t[name];
    const key = t.live != null ? t.live : 0;
    const taken = new Set(list.map((x) => x.i).filter((x) => x != null));
    const now = list.some((x) => x.i == null) ? await this.fresh(name, key) : null;
    const free = t.rows.filter((r) => (r.v[key] === '' || r.v[key] == null) && !taken.has(r.i) && r.i >= (opts.below || 0) && (!now || now[r.i] === '' || now[r.i] == null)).map((r) => r.i);
    let added = 0, updated = 0;
    const rows = [], logged = [];
    this.lastWrite = Date.now();
    for (const { i, changes } of list) {
      const isNew = i == null, row = isNew ? free.shift() : i;
      if (row == null) throw new Error('This register is full. Ask the Hub owner to extend it.');
      const writes = [];
      for (const [hd, val] of Object.entries(changes)) {
        const col = t.idx[hd];
        if (col == null || (t.cols[hd] && t.cols[hd].t === 'C') || (isNew && (val === '' || val == null))) continue;
        if (!isNew && !opts.force && String(t.rows[row].v[col]) === String(val)) continue;
        writes.push({ col, value: val, text: isText(t.cols[hd]) });
      }
      if (!writes.length) continue;
      logged.push(...this.logEntries(name, row, writes)); rows.push({ row, writes, isNew });
      if (isNew) added++; else updated++;
    }
    // every row in a few trips, then the log in one: a trip or more each made saving a month to history take 20 to 40 seconds in
    // Excel on the web (0.17.5 re-test)
    if (this.src.writeRows) {
      for (const fresh of [true, false]) {
        const some = rows.filter((x) => x.isNew === fresh);
        for (let i = 0; i < some.length; i += 100) { await this.src.writeRows(name, some.slice(i, i + 100), fresh); this.lastWrite = Date.now(); }
      }
    } else for (const x of rows) await this.src.write(name, x.row, x.writes, x.isNew);
    await this.writeLog(opts.log && rows.length ? opts.log.map((x) => ({ where: logPlace(this.schema, name), ...x })) : logged);
    this.lastWrite = Date.now();
    Object.keys(this.t).forEach((n) => this.stale.add(n));
    await this.need([name]);
    await this.reloadNames();
    return { added, updated };
  }

  /** Take a record off its register: clear every value typed on the row (calculated and suggestion formulas stay),
   *  so the row is empty again and the next Add can reuse it. */
  async _clearRow(name, rowIndex) {
    const t = this.t[name], r = t.rows[rowIndex];
    const writes = [];
    t.headers.forEach((hd, col) => {
      const def = t.cols[hd];
      if (def && def.t === 'C') return;
      if (r.f[col]) return;                        // a formula: leave it
      if (r.v[col] === '' || r.v[col] == null) return;
      writes.push({ col, value: '' });
    });
    if (!writes.length) return 0;
    const logged = this.logEntries(name, rowIndex, writes);
    this.lastWrite = Date.now();
    await this.src.write(name, rowIndex, writes);
    this.lastWrite = Date.now();
    await this.writeLog(logged);
    Object.keys(this.t).forEach((n) => this.stale.add(n));
    await this.need([name]);
    await this.reloadNames();
    return writes.length;
  }

  // ---------- audit trail (Stage 3b; build waves P6): every change the panel saves is added to the Change Log sheet (tblChangeLog):
  // when, who, where, item, field, old value, new value. Typed changes in the sheets are not seen here (Excel's Show Changes has those).
  /** Who is signed in to Office, where Office says (Microsoft 365 accounts); '' if it doesn't. Asked once. */
  async who() {
    if (this._who != null) return this._who;
    this._who = '';
    try {
      if (window.Office && Office.auth && Office.auth.getAuthContext) {
        const c = await Promise.race([Office.auth.getAuthContext(), new Promise((_, no) => setTimeout(() => no(new Error('no answer')), 2500))]);
        this._who = (c && (c.userPrincipalName || c.displayName)) || '';
      } else if (!(this.src instanceof ExcelSource)) this._who = 'Browser preview';
    } catch (e) { /* not offered */ }
    return this._who;
  }
  /** The log rows for a set of writes to a table, made before the write so the old values are known. */
  logEntries(name, rowIndex, writes) {
    if (name === 'tblChangeLog') return [];
    const t = this.t[name]; if (!t) return [];
    const r = t.rows[rowIndex]; if (!r) return [];
    const live = t.live != null ? t.live : 0, short = (v) => { const x = v == null ? '' : String(v); return x.length > 500 ? x.slice(0, 497) + '…' : x; };
    const lc = t.cols[t.headers[live]], lv = r.v[live], name0 = (lc && (lc.f === 'date' || lc.f === 'month') && Number(lv) > 20000 ? (lc.f === 'date' ? fmtDate(Number(lv)) : fmtMonth(Number(lv))) : String(lv ?? '')) || writes.map((w) => (w.col === live ? w.value : null)).find((v) => v != null && v !== '') || `row ${rowIndex + 1}`;
    // the ID first, then what it is, the sheet's own name, and dates as dates (P3-123, XF-024, XF-081)
    const idc = t.headers.findIndex((hd) => /(^|\s)ID$/.test(hd)), id = idc >= 0 && idc !== live ? String(r.v[idc] ?? '') : '';
    // a person is named, with the role beside it: many people share one role (XF-081, N-R1-02)
    const pn = name === 'tblPeople' && t.idx.Name != null ? String(r.v[t.idx.Name] ?? '') || String((writes.find((w) => w.col === t.idx.Name) || {}).value || '') : '';
    const item = pn ? `${pn}${name0 && name0 !== pn ? ` (${name0})` : ''}` : id && id !== name0 ? `${id}: ${name0}` : name0;
    const say = (hd, v) => { const c = t.cols[hd]; return c && (c.f === 'date' || (c.dv && c.dv.date)) && Number(v) > 20000 ? fmtDate(Number(v)) : c && c.f === 'month' && Number(v) > 20000 ? fmtMonth(Number(v)) : c && c.f === 'pct' && v !== '' && v != null && !isNaN(Number(v)) ? `${Math.round(Number(v) * 1000) / 10}%` : c && c.f === 'money' && v !== '' && v != null && !isNaN(Number(v)) ? fmtNum(Number(v)) : short(v); };
    return writes.map((w) => ({ where: logPlace(this.schema, name), item: short(item), field: t.headers[w.col], from: say(t.headers[w.col], r.v[w.col]), to: say(t.headers[w.col], w.value) }))
      .filter((e) => e.from !== e.to);
  }
  /** Add log rows to the Change Log (the first empty rows). A Hub before 0.12.5 has no log: nothing is written. */
  /** Two panels saving at the same moment can both write to the same free lines, and the later one wins. A few seconds later, lines of ours
   *  that are not there any more are written again (Fable, 24 Dec 2026: two of 192 were lost). */
  checkLog(entries, where, batch, n) {
    if (!this.src.readColumn || n > 2) return;
    setTimeout(() => this.queue(async () => {
      const [who, item, to] = await Promise.all([1, 3, 6].map((c) => this.fresh('tblChangeLog', c)));
      if (!who || !item || !to) return;
      const same = (a, b) => String(a ?? '') === String(b ?? '');
      const lost = batch.map((b, i) => ({ b, i })).filter(({ b }) => !(same(who[b.r.i], b.vals[1]) && same(item[b.r.i], b.vals[3]) && String(to[b.r.i] ?? '').slice(0, 20) === String(b.vals[6] ?? '').slice(0, 20)));
      // only a line that somebody else now holds was lost; one that merely reads differently (a date, a number) is ours
      const gone = lost.filter(({ b }) => !same(who[b.r.i], b.vals[1])).map(({ i }) => entries[i]);
      if (gone.length) { this.stale.add('tblChangeLog'); await this.need(['tblChangeLog']); await this.writeLog(gone, where, { n: n + 1 }); }
    }).catch(() => {}), 4000);
  }

  async writeLog(entries, where, tries = {}) {
    if (!entries || !entries.length) return;
    if (typeof document !== 'undefined' && entries.some((e) => (e.where || where) === 'TSA Register')) document.dispatchEvent(new Event('ts-fees'));   // app.js: the fees it compares with are read again
    try {
      // read once, then kept up to date here (only the panel writes the log), so a save doesn't re-read 3,000 rows
      if (!this.t.tblChangeLog) await this.need(['tblChangeLog']).catch(() => {});
      this.stale.delete('tblChangeLog');
      const t = this.t.tblChangeLog; if (!t) return;
      const now = await this.fresh('tblChangeLog', 0);   // lines another panel has added since are passed over, not written over
      if (now) now.forEach((v, i) => { const x = t.rows[i]; if (x && v !== '' && v != null && (x.v[0] === '' || x.v[0] == null)) x.v = [v, ...x.v.slice(1)]; });
      const who = this.logAs || await this.who(), when = Math.round((Date.now() / 864e5 + 25569) * 1e5) / 1e5;   // Excel serial date and time, in UTC; logAs: a lead's change taken in from the leads' page
      const batch = [];
      for (const e of entries) {
        const r = t.rows.find((x) => (x.v[0] === '' || x.v[0] == null) && !batch.some((b) => b.r === x));
        if (!r) { if (!this._logFull) { this._logFull = true; console.warn('The change log is full.'); } break; }
        const vals = [when, who, e.where || where || '', e.item, e.field, e.from, e.to];
        batch.push({ r, vals });
      }
      const rows = batch.map(({ r, vals }) => ({ row: r.i, writes: vals.map((value, col) => ({ col, value, text: col > 0 })) }));
      if (this.src.writeRows) await this.src.writeRows('tblChangeLog', rows, true);
      else for (const x of rows) await this.src.write('tblChangeLog', x.row, x.writes, true);
      batch.forEach(({ r, vals }) => { r.v = vals; });
      if (batch.length && !tries.last) this.checkLog(entries, where, batch, tries.n || 0);
    } catch (err) { console.warn('change log', err); }
  }

  /** Write item i of a one-column named range (WS_Active: which workstreams are in use, on Start Here since v0.11). */
  async _writeNameItem(name, i, value, opts = {}) {
    this.lastWrite = Date.now();
    const was = Array.isArray(this.names[name]) ? this.names[name][i] : '';
    await this.src.writeNameItem(name, i, value);
    const ws = name === 'WS_Active' ? (this.names.WS_Name || [])[i] || (this.names.WS_Code || [])[i] : '';
    if (!opts.quiet && String(was ?? '') !== String(value ?? '')) await this.writeLog([{ where: 'Set-up answers', item: ws ? `Workstream: ${ws}` : `${name} ${i + 1}`, field: ws ? 'In use' : name, from: String(was ?? ''), to: String(value ?? '') }]);
    this.lastWrite = Date.now();
    Object.keys(this.t).forEach((n) => this.stale.add(n));
    await this.reloadNames();
  }

  show(name, row) { return this.src.show(name, row); }

  readRange(sheet, addr) { return this.src.readRange(sheet, addr); }
  readNamesNow(list) { return this.src.readNames(list); }
  async _writeNames(pairs) {
    this.lastWrite = Date.now();
    // an answer the panel hasn't read yet is read first, so the log has what it was (XF-044)
    const unread = pairs.map(([n]) => n).filter((n) => !(n in this.names)), old = unread.length ? await this.src.readNames(unread).catch(() => ({})) : {};
    const before = pairs.map(([n]) => (n in this.names ? this.names[n] : old[n]));
    await this.src.writeNames(pairs);
    this.lastWrite = Date.now();
    const say = (n, v) => { const f = (this.qText || {})[n] || []; return v !== '' && v != null && (f[1] === 'date' || /^(RD|WR_Period)$/.test(n)) && Number(v) > 20000 ? fmtDate(Number(v)) : v !== '' && v != null && f[1] === 'pct' ? `${Math.round(Number(v) * 1000) / 10}%` : String(v ?? ''); };
    const NAMED = { RD: 'Reporting date', WR_Period: 'Workstream reports are for' };
    await this.writeLog(pairs.map(([n, v], k) => { const label = NAMED[n] || (((this.qText || {})[n] || [])[0]) || n; return { where: 'Set-up answers', item: label.slice(0, 200), field: 'Answer', from: say(n, before[k]), to: say(n, v) }; }).filter((e) => e.from !== e.to));
    pairs.forEach(([n, v]) => { this.names[n] = v; });
    if (this.src.kind !== 'excel' && this.src.snap) this.names.WF_Mark = this.src.snap.names.WF_Mark;
    Object.keys(this.t).forEach((t) => this.stale.add(t));
    this.namesRev = (this.namesRev || 0) + 1;
    // everything the workbook works out from an answer (the team's short name, the set-up count, the parts in use) is read again, so
    // the menu, Home and the wizard follow it without Refresh (P1-124, P1-125, G2-001)
    if (this.src.kind === 'excel') await this.reloadNames();
    else { if (pairs.some(([n]) => n === 'TeamName')) this.names.TeamShort = ''; setTeam(this.names); setCycle(this.names); }
  }
  /** log: what to say in the change log instead of the cell addresses: [{item, field, from, to}]. */
  async _writeCells(sheet, cells, log) {
    this.lastWrite = Date.now();
    await this.src.writeCells(sheet, cells);
    // a block of cells (a report taken in) is one line in the log, not one per cell
    const filled = cells.filter((c) => c.value !== '' && c.value != null);
    await this.writeLog(log ? log.map((x) => ({ where: sheet, ...x })) : cells.length > 20
      ? [{ where: sheet, item: `${cells[0].addr}:${cells[cells.length - 1].addr}`, field: 'Cells', from: '', to: `${filled.length} of ${cells.length} cells filled in` }]
      : cells.map((c) => ({ where: sheet, item: c.addr, field: 'Cell ' + c.addr, from: '', to: String(c.value ?? '').slice(0, 500) })));
    this.lastWrite = Date.now();
    Object.keys(this.t).forEach((n) => this.stale.add(n));   // formulas elsewhere depend on these cells
    await this.reloadNames();
  }
  /** A fee change taken off the TSA Cost Tracker (feechange.js): the cell's own formula comes back. */
  restoreForecast(sheet, c, log) {
    return this.queue(async () => {
      this.lastWrite = Date.now(); await this.src.restoreForecast(sheet, c);
      await this.writeLog([{ where: sheet, ...log }]); this.lastWrite = Date.now();
      Object.keys(this.t).forEach((n) => this.stale.add(n)); await this.reloadNames();
    });
  }
  showRange(sheet, addr) { return this.src.showRange(sheet, addr); }
  /** cells: [{i, h}] of a table back to their formulas; say: the line for the change log. */
  resetToFormula(name, cells, from, say) {
    return this.queue(async () => {
      const t = this.t[name]; this.lastWrite = Date.now();
      await this.src.resetToFormula(name, cells.map((c) => ({ row: c.i, col: t.idx[c.h] })), from);
      await this.writeLog([{ where: logPlace(this.schema, name), item: say, field: `${cells.length} cell${cells.length === 1 ? '' : 's'}`, from: 'typed', to: 'worked out by the Hub again' }]);
      this.lastWrite = Date.now();
      Object.keys(this.t).forEach((n) => this.stale.add(n)); await this.need([name]);
    });
  }
  clearReports(sheet, secs) {
    return this.queue(async () => {
      this.lastWrite = Date.now();
      await this.src.clearReports(sheet, secs);
      await this.writeLog([{ where: sheet, item: 'All sections', field: 'Reports', from: "last period's reports", to: 'cleared for the new period (kept in the history)' }]);
      this.lastWrite = Date.now();
      Object.keys(this.t).forEach((n) => this.stale.add(n));
      await this.reloadNames();
    });
  }
}
