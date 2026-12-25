// The model check (Tim, 14 Dec 2026; brief docs/briefs/2026-12-05-support-boundary.md, decisions 1 to 3).
// Compares the Hub's own sheets with the copy of its fingerprint kept on the very hidden About sheet (name TS_FP, written by the
// builder: workbook/builder/model_part.py), column by column, and writes what it finds, once, to the model log on the same sheet
// (TS_MLog: date, who, sheet, what). The log is for support: the client cannot see the About sheet from Excel's menus.
// norm(), pattern() and fnv() must stay the same as in workbook/builder/fingerprint.py.
import { put, readBlocks } from './data.js?v=0.17.15.20261225000500';
import { h, toast } from './util.js?v=0.17.15.20261225000500';

const STR = /"(?:[^"]|"")*"/g;
const REF = /(?<![A-Z0-9_.$])(\$?)([A-Z]{1,3})(\$?)([0-9]+)(?![0-9A-Z_(])/g;

export function fnv(s) {
  let x = 0x811c9dc5;
  for (const b of new TextEncoder().encode(s)) { x ^= b; x = Math.imul(x, 0x01000193) >>> 0; }
  return x.toString(16).padStart(8, '0');
}
function outside(f, fn) {
  let out = '', i = 0;
  for (const m of f.matchAll(STR)) { out += fn(f.slice(i, m.index)) + m[0]; i = m.index + m[0].length; }
  return out + fn(f.slice(i));
}
const NUM = /(?<![A-Z0-9_.$[])(\d+\.?\d*(?:E[+-]?\d+)?|\.\d+(?:E[+-]?\d+)?)(?![A-Z0-9_.(\]])/g;
/** A number written the one way, as Excel writes it back (1E7 is 10000000, 0.50 is 0.5); the same as fingerprint.py. */
function num(all, s) {
  const x = Number(s);
  if (Number.isInteger(x) && Math.abs(x) < 1e15) return String(x);
  let r = String(x); if (!r.includes('.') && !r.includes('e')) r += '.0';
  return r.replace(/e\+?/, 'e');
}
/** A formula cell as Office.js gives it: "=…", or "{=…}" for an array (Ctrl+Shift+Enter) formula, as Excel for Mac returns them
 *  (Tim's Mac, 15 Dec 2026: every array formula showed as lost). The builder writes array formulas without the braces. */
export const isFormula = (f) => typeof f === 'string' && /^\{?=/.test(f);
export function norm(f) {
  if (/^\{=.*\}$/s.test(f)) f = f.slice(1, -1);
  f = f.startsWith('=') ? f.slice(1) : f;
  return outside(f, (t) => t.toUpperCase().replace(/_XLFN\.|_XLWS\.|_XLUDF\.|@|'|\s+/g, '').replace(/(TRUE|FALSE)\(\)/g, '$1').replace(NUM, num));
}
const colNum = (s) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
const colName = (n) => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
export function pattern(f, row, col) {
  return outside(norm(f), (t) => t.replace(REF, (all, ca, cl, ra, rn) => {
    const c = colNum(cl), r = Number(rn);
    if (c > 16384 || r > 1048576) return all;
    return (ra ? `R${r}` : `R[${r - row}]`) + (ca ? `C${c}` : `C[${c - col}]`);
  }));
}
/** "A1:B3" style ranges as a set of "row,col" keys. */
function cellSet(ranges) {
  const out = new Set();
  for (const g of ranges || []) {
    const m = g.replace(/\$/g, '').match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/); if (!m) continue;
    const c0 = colNum(m[1]), r0 = Number(m[2]), c1 = m[3] ? colNum(m[3]) : c0, r1 = m[4] ? Number(m[4]) : r0;
    for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) out.add(r + ',' + c);
  }
  return out;
}
const unq = (s) => String(s || '').replace(/^=/, '').replace(/'/g, '');

/** The column summaries of one sheet: { column letter: [formula cells, hash of the runs] }, as the builder writes them. */
function summarise(formulas, top, left, skip) {
  const cols = {};
  for (let i = 0; i < formulas.length; i++) for (let j = 0; j < formulas[i].length; j++) {
    const f = formulas[i][j];
    if (!isFormula(f)) continue;
    const r = top + i, c = left + j;
    if (skip.has(r + ',' + c)) continue;
    (cols[c] = cols[c] || []).push([r, fnv(pattern(f, r, c))]);
  }
  const out = {};
  for (const c of Object.keys(cols).map(Number).sort((a, b) => a - b)) {
    const runs = [];
    for (const [r, hh] of cols[c].sort((a, b) => a[0] - b[0])) {
      const last = runs[runs.length - 1];
      if (last && last[1] === r - 1 && last[2] === hh) last[1] = r; else runs.push([r, r, hh]);
    }
    out[colName(c)] = [runs.reduce((n, x) => n + x[1] - x[0] + 1, 0), fnv(runs.map((x) => x.join(',')).join('|'))];
  }
  return out;
}

/** Run the check in Excel. Returns { fp, findings: [{sheet, what}] } or { none: reason }. */
export async function checkModel() {
  return Excel.run(async (ctx) => {
    const wb = ctx.workbook;
    const fpName = wb.names.getItemOrNullObject('TS_FP'); await ctx.sync();
    if (fpName.isNullObject) return { none: 'This Hub was built before the model check (workbook builds from 14 Dec 2026 have it).' };
    const fr = fpName.getRange().load('values'); await ctx.sync();
    const fp = JSON.parse(fr.values.map((r) => r[0] || '').join(''));
    const findings = [];
    // sheets and formulas
    const sheets = wb.worksheets.load('items/name'); await ctx.sync();
    const have = new Set(sheets.items.map((s) => s.name));
    const reads = [];
    for (const [name, cols] of Object.entries(fp.sheets)) {
      if (!have.has(name)) { findings.push({ sheet: name, what: 'Sheet renamed or deleted' }); continue; }
      const u = wb.worksheets.getItem(name).getUsedRangeOrNullObject(true).load('rowCount,columnCount,address');
      reads.push([name, cols, u]);
    }
    await ctx.sync();
    // in parts: Excel on the web refuses an answer over 5 MB (STB-001)
    for (const [, , u] of reads) {
      if (u.isNullObject) continue;
      const all = new Array(u.rowCount), step = Math.max(1, Math.floor(8000 / u.columnCount)), list = [];
      for (let r = 0; r < u.rowCount; r += step) list.push({ q: { body: u }, r, n: Math.min(step, u.rowCount - r) });
      await readBlocks(ctx, list, 'formulas', 8000, (b, got) => got.forEach((row, k) => { all[b.r + k] = row; }));
      u.__formulas = all;
    }
    for (const [name, cols, u] of reads) {
      const got = u.isNullObject ? {} : (() => {
        const m = u.address.split('!').pop().replace(/\$/g, '').match(/^([A-Z]+)(\d+)/);
        return summarise(u.__formulas, Number(m[2]), colNum(m[1]), cellSet((fp.sugg || {})[name]));
      })();
      for (const [col, [n, hh]] of Object.entries(cols)) {
        const g = got[col];
        if (g && g[1] === hh) continue;
        if (!g || g[0] < n) findings.push({ sheet: name, what: `Column ${col}: ${n - (g ? g[0] : 0)} formula(s) typed over, cleared or lost with a deleted row or column` });
        else findings.push({ sheet: name, what: `Column ${col}: formulas changed, moved or added` });
      }
    }
    // tables: place, size and headings (columns added on the right are the client's own, and allowed)
    const tabs = wb.tables.load('items/name'); await ctx.sync();
    const tinfo = new Map();
    for (const t of tabs.items) tinfo.set(t.name, { r: t.getRange().load('address'), hd: t.getHeaderRowRange().load('values') });
    await ctx.sync();
    for (const [tn, [sheet, ref, hh, ncols]] of Object.entries(fp.tables || {})) {
      const x = tinfo.get(tn);
      if (!x) { findings.push({ sheet, what: `Table ${tn} renamed or deleted` }); continue; }
      const got = x.r.address.split('!').pop().replace(/\$/g, '');
      const [a, b] = ref.split(':'), [ga, gb] = got.split(':');
      const rowsOf = (s) => Number(s.match(/\d+/)[0]), colOf = (s) => colNum(s.match(/[A-Z]+/)[0]);
      const grewRight = a === ga && rowsOf(b) === rowsOf(gb) && colOf(gb) > colOf(b);
      if (got !== ref && !grewRight) findings.push({ sheet, what: `Table ${tn} moved or resized (${ref} is now ${got}): rows or columns inserted or deleted` });
      const heads = x.hd.values[0].slice(0, ncols).map((v) => (v == null ? '' : String(v)));
      if (fnv(heads.join('\t')) !== hh) findings.push({ sheet, what: `Table ${tn}: a column heading changed` });
    }
    // defined names
    if (fp.names) {
      const nm = wb.names.load('items/name,items/formula'); await ctx.sync();
      const got = new Map(nm.items.map((x) => [x.name, unq(x.formula)]));
      for (const [n, ref] of Object.entries(fp.names)) {
        if (n.includes('!')) continue;   // sheet-level names: support's check covers them
        if (!got.has(n)) findings.push({ sheet: '', what: `Defined name ${n} renamed or deleted` });
        else if (got.get(n) !== unq(ref)) findings.push({ sheet: '', what: `Defined name ${n} changed` });
      }
    }
    return { fp, findings };
  });
}

/** Add new findings to the model log on the About sheet (first time each is seen). */
export async function logFindings(store, findings) {
  if (!findings.length) return 0;
  const who = await store.who().catch(() => '');
  return Excel.run(async (ctx) => {
    const n = ctx.workbook.names.getItemOrNullObject('TS_MLog'); await ctx.sync();
    if (n.isNullObject) return 0;
    const rg = n.getRange().load('values'); await ctx.sync();
    const seen = new Set(rg.values.filter((r) => r[3]).map((r) => r[2] + '|' + r[3]));
    let k = rg.values.findIndex((r) => !r[0] && !r[3]); if (k < 0) return 0;
    const today = new Date(), stamp = today.toISOString().slice(0, 16).replace('T', ' ');
    let added = 0;
    for (const f of findings) {
      if (seen.has(f.sheet + '|' + f.what) || k >= rg.values.length) continue;
      [stamp, who || '', f.sheet, f.what].forEach((v, c) => put(rg.getCell(k, c), v));   // text stays text (R1)
      k++; added++;
    }
    await ctx.sync();
    return added;
  });
}

/** Once a week when the panel opens: a quiet check. Only says something when it finds a change. */
export async function weeklyCheck(store) {
  const last = Number(store.src.getSetting('model-check-last') || 0);
  if (Date.now() - last < 7 * 86400000) return;
  const r = await checkModel();
  if (r.none) return;
  await store.src.setSetting('model-check-last', Date.now());
  await logFindings(store, r.findings);
  if (r.findings.length) toast(`Your Hub still works. The weekly check noticed ${r.findings.length} change(s) to TransitionSuite's own formulas or headings: see Help › About TransitionSuite.`, true);
}

/** The "Check the model" part of Help › About. */
export function modelCheckBox(store, inExcel) {
  const out = h('div.small', { style: { marginTop: '6px' } });
  const run = async () => {
    out.replaceChildren(h('span.muted', 'Checking every TransitionSuite sheet… (up to half a minute)'));
    try {
      const r = await checkModel();
      if (r.none) { out.replaceChildren(h('span.muted', r.none)); return; }
      await logFindings(store, r.findings);
      await store.src.setSetting('model-check-last', Date.now());
      out.replaceChildren(r.findings.length
        ? h('div', h('div.banner.warn', `${r.findings.length} change(s) to TransitionSuite's own formulas or headings. Your Hub still works and your own columns and sheets are fine. If you didn't mean to make these changes, put them back (Undo) or ask Whisper Consulting, who can check and restore them for you.`),
          h('ul', { style: { margin: '6px 0 0 16px', maxHeight: '180px', overflowY: 'auto' } }, ...r.findings.slice(0, 60).map((f) => h('li', (f.sheet ? f.sheet + ': ' : '') + f.what))))
        : h('span', { style: { color: 'var(--green-text, #1B5E36)' } }, '✓ No changes to TransitionSuite\'s own sheets, tables, names or formulas.'));
    } catch (e) { out.replaceChildren(h('span.muted', 'The check could not run: ' + (e.message || e))); }
  };
  return h('div', { style: { marginTop: '8px' } },
    inExcel ? h('button.btn.btn-sm', { type: 'button', onclick: run, title: 'Compares TransitionSuite\'s own sheets with how they were built: formulas, headings, tables and names. Your own columns and sheets are left out.' }, 'Check the model')
      : h('span.muted', 'Check the model works in Excel, in the panel.'),
    out);
}
