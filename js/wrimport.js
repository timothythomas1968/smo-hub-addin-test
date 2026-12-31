// Import reports (Levels 1 and 2; build waves P8): the leads' standalone workstream report files, read in the browser with
// xlsxread.js (nothing leaves the computer) and written into each workstream's paste area on Workstream Reports, exactly as
// the Level 1 copy-and-paste route does. The section's suggestions then read the pasted report, so the RAG, trend, words and
// new risks, issues and decisions appear as they would after a paste. Several files can be picked at once.
// The cells read are the report file's Export block A3:H30 (workbook/builder/wr_file_part.py); the paste area is L:S of each
// section, from row s+5 (wr_part.py PASTE_OFF = 10). Keep the three in step.
import { startPeriod, touchStatus } from './rollreports.js?v=0.17.27.20261231203608';
import { h, toast, plural, fmtMonth, theTeam, asOf } from './util.js?v=0.17.27.20261231203608';
import { fromBlock } from './wrblock.js?v=0.17.27.20261231203608';
import { open as openBook } from './xlsxread.js?v=0.17.27.20261231203608';

const SHEET = 'Workstream Reports';
const SEC0 = 9, SECH = 35, ROWS = 28, COLS = 'ABCDEFGH';
const CR_MARK = 'TransitionSuite change request';

/** Read one report file. Returns {code, month, block} or {error}. */
export async function readReport(file) {
  if (!/\.xlsx$/i.test(file.name)) return { error: 'not an .xlsx file' };
  let book;
  try { book = await openBook(file); } catch (e) { return { error: e.message || String(e) }; }
  const sheet = book.sheets.find((s) => s === 'Export');
  if (!sheet) return { error: 'not a TransitionSuite workstream report (it has no Export sheet)' };
  if (String(await book.cell(sheet, 'B10')).startsWith(CR_MARK)) return { error: 'this is a change request form: use Import change requests on Change requests' };
  const g = await book.grid(sheet);
  const block = [];
  for (let i = 0; i < ROWS; i++) block.push([...COLS].map((c) => { const v = g[c + (3 + i)]; return v === undefined || v === false ? '' : v; }));
  const code = String(block[0][0] || '').trim();
  if (!code) {
    const any = block.some((r) => r.some((v) => String(v).trim()));
    return { error: any ? 'no workstream came through. Either none is chosen on the report, or the form was filled in without Excel, so its hidden Export sheet was never worked out. Ask the lead to open it in Excel, check the workstream, save it and send it again' : 'the file has no saved values. Ask the lead to open it in Excel, fill it in and save it, then import it again' };
  }
  return { code, month: Number(block[0][2]) || 0, block };
}

/** Write a report block (28 x 8) into its workstream's paste area. Returns the section's first row, or throws. */
export async function writeBlock(store, code, block) {
  const codes = (store.names.WS_Code || []).map(String);
  const k = codes.indexOf(String(code)) + 1;
  if (!k) throw new Error(`workstream ${code} is not one of the Hub's workstreams`);
  if ((store.names.WS_Active || [])[k - 1] === 'N') throw new Error(`workstream ${code} is switched off in this Hub, so its report would not be seen anywhere. Switch it on first (Set-up wizard, Workstreams)`);
  await startPeriod(store);   // the first report of a new period: last period's go to the history and off the sheet
  const s = SEC0 + SECH * (k - 1), cells = [];
  block.forEach((row, i) => row.forEach((v, j) => cells.push({ addr: `${'LMNOPQRS'[j]}${s + 5 + i}`, value: v == null ? '' : v })));
  await store.writeCells(SHEET, cells);
  if (store.names.WR_Period !== undefined && Number(store.names.WR_Period) !== Number(store.names.RD)) await store.writeNames([['WR_Period', Number(store.names.RD)]]);
  await touchStatus(store, code);
  const added = await addReportItems(store, code, block);
  return { s, added };
}

/** The month a report is for, if it is not the Hub's reporting month ('' when it is, or when the report has no month). */
export function otherMonth(store, month) {
  const RD = Number(store.names.RD) || 0;
  return month && RD && fmtMonth(month) !== fmtMonth(RD) ? fmtMonth(month) : '';
}

/** A report's risks, issues and decisions go into the logs as New (as when a report is saved in the panel; evaluation D),
 *  unless the log already has an item of that workstream with the same title. Returns {risk, iss, dec, titles}. */
const RAID_REG = { risk: ['tblRisks', 'Risk'], iss: ['tblIssues', 'Issue'], dec: ['tblDecisions', 'Decision needed'] };
/** The Decisions log has its own Context column since 0.17.27; an older Hub keeps the context after the title. */
export const withContext = (store, title, ctx) => (store.t.tblDecisions && store.t.tblDecisions.idx.Context != null ? { 'Decision needed': title, Context: ctx ?? '' }
  : { 'Decision needed': [title, ctx].filter((v) => String(v || '').trim()).join(': ') });
/** One risk, issue or decision into its RAID log as New (from a report, or raised on the leads' page). */
async function addOne(store, k, code, x, today) {
  let rec;
  if (k === 'risk') rec = { Risk: x.Title, Description: x.Desc, 'TSA ID': x.TSA, 'Likelihood (1-5)': x.L, 'Impact (1-5)': x.I, Owner: x.Owner, 'Mitigation / response': x.Resp, 'Status (adopt or remove)': 'New', Workstream: code, 'Date raised': today };
  if (k === 'iss') rec = { Issue: x.Title, Description: x.Desc, 'TSA ID': x.TSA, Priority: x.Pri, 'Due date': x.Due, Owner: x.Owner, 'Other party must act': x.XP, Status: 'New', Workstream: code, 'Date raised': today, 'Latest update': x.Resp };
  if (k === 'dec') rec = { ...withContext(store, x.Title, x.Desc), 'TSA ID': x.TSA, 'Needed by': x.Due, 'Decided by': x.Forum, Owner: x.Owner, Decision: x.Dec, Status: 'New', Workstream: code };
  const t = RAID_REG[k][0], T = store.t[t];
  await store.add(t, Object.fromEntries(Object.entries(rec).filter(([h, v]) => T.idx[h] != null && v !== undefined && !(T.cols[h] && T.cols[h].t === 'C'))));
}
/** A risk or issue raised on the leads' page (kind "raid"): into RAID as New, unless one with that title is already there for the workstream.
 *  Returns the counts addReportItems returns, so the same message says what was added. */
export async function addRaidItem(store, k, code, x) {
  if (!['risk', 'iss'].includes(k)) throw new Error('only a risk or an issue can be raised from the leads\' page');
  if (!String(x && x.Title || '').trim()) throw new Error('it has no title');
  const codes = (store.names.WS_Code || []).map(String);
  if (!codes.includes(String(code))) throw new Error(`workstream ${code} is not one of the Hub's workstreams`);
  const [t, tc] = RAID_REG[k], out = { risk: 0, iss: 0, dec: 0, titles: [] };
  await store.need([t]);
  const norm = (v) => String(v || '').trim().toLowerCase();
  const dup = store.records(t).some((r) => String(r.get('Workstream')) === String(code) && norm(String(r.get(tc)).split(': ')[0]) === norm(x.Title));
  if (dup) return out;
  await addOne(store, k, code, x, asOf(store.names));
  out[k] = 1; out.titles.push(`${k === 'risk' ? 'risk' : 'issue'} "${x.Title}"`);
  return out;
}

export async function addReportItems(store, code, block) {
  const r = fromBlock(block), today = asOf(store.names), out = { risk: 0, iss: 0, dec: 0, titles: [] };
  const REG = RAID_REG;
  await store.need(Object.values(REG).map((x) => x[0]));
  const norm = (x) => String(x || '').trim().toLowerCase();
  for (const k of ['risk', 'iss', 'dec']) {
    const [t, tc] = REG[k];
    const have = new Set(store.records(t).filter((x) => String(x.get('Workstream')) === String(code)).map((x) => norm(String(x.get(tc)).split(': ')[0])));
    for (const x of r[k]) {
      if (have.has(norm(x.Title))) continue;
      await addOne(store, k, code, x, today);
      have.add(norm(x.Title)); out[k]++; out.titles.push(`${({ risk: 'risk', iss: 'issue', dec: 'decision' })[k]} "${x.Title}"`);
    }
  }
  return out;
}

/** "2 risks, 1 issue added to RAID as New" (or ''). */
export function addedLine(a) {
  const parts = [a.risk && plural(a.risk, 'risk'), a.iss && plural(a.iss, 'issue'), a.dec && plural(a.dec, 'decision')].filter(Boolean);
  return parts.length ? `${parts.join(', ')} added to RAID as New` : '';
}

// One Import reports for both routes (Tim, 4 Dec 2026): report files the leads emailed, and what leads sent from Teams or the
// web page (the Connected level). Change requests sent from there are listed too and go into Change Requests as New.
// opts.crOnly: open from Change requests (lists only the change requests sent in, no report files).
export function openReportImport(ctx, onDone, opts = {}) {
  const { store } = ctx;
  document.querySelector('.modal-back')?.remove();
  const n = store.names;
  const codes = (n.WS_Code || []).map(String);
  const RD = Number(n.RD) || 0;
  const input = h('input', { type: 'file', accept: '.xlsx', multiple: true, 'aria-label': 'Workstream report files', style: { display: 'none' } });
  const fileName = h('span.small.muted', 'No files chosen yet');
  const list = h('div', { style: { display: 'flex', flexDirection: 'column', gap: '8px' } });
  const subList = h('div', { style: { display: 'flex', flexDirection: 'column', gap: '8px' } });
  const go = h('button.btn.btn-primary', { type: 'button', disabled: true }, 'Bring in');
  let ready = [];          // report files: {code, s, block}
  let subs = [];           // submissions: {sub, on (ticked), why (not allowed)}
  let C = null;            // connected.js, once loaded
  const count = () => ready.length + subs.filter((x) => x.on && !x.why).length;
  const refresh = () => { const k = count(); go.disabled = !k; go.textContent = k ? `Bring in ${k}` : 'Bring in'; };

  input.addEventListener('change', async () => {
    fileName.textContent = input.files.length ? [...input.files].map((f) => f.name).join(', ') : 'No files chosen yet';
    list.replaceChildren(h('p.small.muted', 'Reading…'));
    const out = [], seen = {};
    ready = [];
    let pasted = [];
    try { pasted = await store.readRange(SHEET, `L${SEC0}:L${SEC0 + SECH * Math.max(codes.length, 1)}`); } catch (e) { pasted = []; }
    for (const f of input.files) {
      const r = await readReport(f);
      if (r.error) { out.push(h('div.banner.warn', { style: { margin: 0 } }, h('b', f.name + ': '), r.error + '.')); continue; }
      const k = codes.indexOf(r.code) + 1;
      if (!k) { out.push(h('div.banner.warn', { style: { margin: 0 } }, h('b', f.name + ': '), `it is for workstream ${r.code}, which is not one of the Hub's workstreams. Add it on Start Here (Your workstreams) first.`)); continue; }
      if ((n.WS_Active || [])[k - 1] === 'N') { out.push(h('div.banner.warn', { style: { margin: 0 } }, h('b', `${r.code} · ${f.name}: `), `workstream ${r.code} is switched off in this Hub, so its report is not brought in: it would not be seen anywhere. Switch the workstream on first (Set-up wizard, Workstreams).`)); continue; }
      const om = otherMonth(store, r.month);
      if (om) {
        out.push(h('div.banner.warn', { style: { margin: 0 } }, h('b', `${r.code} · ${f.name}: `), `it is for ${om}, but the Hub's reporting month is ${fmtMonth(RD)}, so it is not brought in. Workstream Reports holds one month at a time. To take in ${om} reports, first change the reporting month (the date in the title bar) to ${om}, then import it again.`));
        continue;
      }
      const s = SEC0 + SECH * (k - 1);
      const notes = [];
      const had = pasted[s + 5 - SEC0] && String(pasted[s + 5 - SEC0][0] || '').trim();
      if (had) notes.push('It replaces the report already brought in for this workstream.');
      if (seen[r.code]) notes.push(`A second file for ${r.code}: this one is used.`);
      seen[r.code] = true;
      ready = ready.filter((x) => x.code !== r.code).concat([{ code: r.code, s, block: r.block, file: f.name }]);
      out.push(reportCard(`${r.code} · ${f.name}`, r.month, r.block, notes));
    }
    list.replaceChildren(...(out.length ? out : [h('p.small.muted', 'No files picked.')]));
    refresh();
  });

  function reportCard(title, month, block, notes, extra) {
    const rag = String(block[0][1] || '');
    const fb = fromBlock(block), raised = [fb.risk.length && plural(fb.risk.length, 'risk'), fb.iss.length && plural(fb.iss.length, 'issue'), fb.dec.length && plural(fb.dec.length, 'decision')].filter(Boolean);
    return h('div.card', { style: { padding: '10px 12px', borderLeft: `4px solid var(--${notes.length ? 'a' : 'g'}-bar)`, display: 'flex', gap: '10px', alignItems: 'flex-start' } },
      extra || null,
      h('div', { style: { flex: 1, minWidth: 0 } },
        h('div', { style: { fontWeight: 600 } }, title),
        h('div.small.muted', `${month ? fmtMonth(month) : 'No month given'}${rag ? ' · RAG ' + rag : ''}`),
        raised.length ? h('div.small', h('span.tag-new', 'NEW'), ` Raises ${raised.join(', ')}: they go into RAID as New (unless already there).`) : null,
        notes.map((x) => h('div.small', { style: { color: 'var(--a-fg)' } }, x))));
  }

  async function loadSubs() {
    C = await import('./connected.js?v=0.17.27.20261231203608');
    if (!C.isSetUp(C.connectConfig(store))) { subList.replaceChildren(); subSec.hidden = true; return; }
    subSec.hidden = false;
    subList.replaceChildren(h('div.loading', h('div.spinner'), 'Checking what leads have sent…'));
    let items;
    try { items = await C.inbox(store); } catch (e) { subList.replaceChildren(h('div.banner.warn', { style: { margin: 0 } }, 'Could not read what leads have sent: ' + (e.message || e))); return; }
    if (items.some((x) => x.kind === 'status')) {
      try {
        const r = await C.applyStatusUpdates(store, items);
        if (r.applied.length || r.refused.length) toast(`${r.applied.length} status update${r.applied.length === 1 ? '' : 's'} from leads applied${r.refused.length ? `; ${r.refused.length} refused (${r.refused[0]})` : ''}.`, !!r.refused.length);
      } catch (e) { toast('Could not apply the status updates from leads: ' + (e.message || e), true); }
      items = items.filter((x) => x.kind !== 'status');
    }
    if (opts.crOnly) items = items.filter((x) => x.kind === 'cr');
    subs = items.map((sub) => {
      let why = sub.error || '';
      if (!why && sub.kind === 'report') {
        const om = otherMonth(store, Number(sub.body.month) || Number(sub.body.block[0][2]) || 0);
        if (om) why = `It is for ${om}, but the Hub's reporting month is ${fmtMonth(RD)}. To take it in, change the reporting month to ${om} first.`;
        else if (!codes.includes(String(sub.body.code))) why = `Workstream ${sub.body.code} is not one of the Hub's workstreams.`;
      }
      if (!why && !['report', 'cr', 'raid'].includes(sub.kind)) why = 'This version of the panel does not know this kind of submission.';
      return { sub, on: !why, why };
    });
    if (!subs.length) { subList.replaceChildren(h('p.small.muted', opts.crOnly ? 'No change requests waiting from Teams or the web page.' : 'Nothing waiting from Teams or the web page.')); refresh(); return; }
    subList.replaceChildren(...subs.map((x) => {
      const { sub } = x;
      const by = `${sub.by || 'Someone'}${sub.on ? ' · sent ' + String(sub.on).slice(0, 16).replace('T', ' ') : ''}`;
      const tick = h('input.cb-plain', { type: 'checkbox', checked: x.on || null, disabled: !!x.why || null, 'aria-label': 'Bring this in', onchange: (e) => { x.on = e.target.checked; refresh(); } });
      if (sub.kind === 'report' && !sub.error) {
        const c = reportCard(`Workstream report: ${sub.body.code} · ${by}`, Number(sub.body.month) || Number(sub.body.block[0][2]) || 0, sub.body.block, x.why ? [x.why] : [], tick);
        return c;
      }
      const rec = (sub.body && sub.body.record) || {};
      return h('div.card', { style: { padding: '10px 12px', borderLeft: `4px solid var(--${x.why ? 'r' : 'a'}-bar)`, display: 'flex', gap: '10px', alignItems: 'flex-start' } }, tick,
        h('div', { style: { flex: 1, minWidth: 0 } },
          h('div', { style: { fontWeight: 600 } }, sub.kind === 'cr' ? `Change request: ${rec.Title || sub.title}` : sub.kind === 'raid' ? `${sub.body.type === 'risk' ? 'Risk' : 'Issue'} raised (${sub.body.code}): ${(sub.body.item || {}).Title || ''}` : sub.title),
          h('div.small.muted', by),
          sub.kind === 'cr' ? h('div.small', 'Goes into Change Requests as New, to review there.') : sub.kind === 'raid' ? h('div.small', h('span.tag-new', 'NEW'), ' Goes into RAID as New, to accept there.') : null,
          x.why ? h('div.small', { style: { color: 'var(--r-fg)' } }, x.why) : null));
    }));
    refresh();
  }

  go.addEventListener('click', async () => {
    go.disabled = true; go.textContent = 'Bringing them in…';
    const tot = { risk: 0, iss: 0, dec: 0 }, done = [], failed = [];
    const addUp = (a) => { if (a) for (const k in tot) tot[k] += a[k]; };
    for (const r of ready) { try { addUp((await writeBlock(store, r.code, r.block)).added); done.push(`${r.code} report`); await store.writeLog([{ where: 'Import reports', item: `${r.code} report`, field: r.file || 'report file', from: '', to: 'Imported' }]).catch(() => {}); } catch (e) { failed.push(`${r.code}: ${e.message || e}`); } }
    for (const x of subs.filter((y) => y.on && !y.why)) {
      try { const r = await C.takeIn(store, x.sub); addUp(r.added); done.push(r.added && x.sub.kind === 'report' ? `${x.sub.body.code} report` : r.line); } catch (e) { failed.push(`${x.sub.title}: ${e.message || e}`); }
    }
    back.remove();
    const al = addedLine(tot);
    if (done.length) toast(`Brought in: ${done.join('; ')}.` + (al ? ` ${al}, for ${theTeam()} to accept.` : ''));
    if (failed.length) toast('Not brought in: ' + failed.join('; '), true);
    if (done.length && C && subs.some((y) => y.on && !y.why)) C.autoPublish(store, 'reports and requests taken in').then((res) => { const l = C.autoLine(res); if (l) toast(l); });
    if (store.reloadNames) await store.reloadNames();
    if (onDone) onDone();
    ctx.rerender();
  });

  const fileSec = opts.crOnly ? null : h('section', { style: { display: 'flex', flexDirection: 'column', gap: '8px' } },
    h('h3.cap', 'Report files'),
    h('p.small.muted', 'The report files the leads emailed you (one per workstream; several at once is fine). Each goes into its workstream\'s section on Workstream Reports. The file is read here: nothing leaves this computer.'),
    h('div', { style: { display: 'flex', gap: '10px', alignItems: 'center', flexWrap: 'wrap' } }, h('button.btn', { type: 'button', onclick: () => input.click() }, 'Choose files'), fileName, input),
    list);
  const subSec = h('section', { hidden: true, style: { display: 'flex', flexDirection: 'column', gap: '8px' } },
    h('h3.cap', opts.crOnly ? 'Sent in from Teams and the web page' : 'Sent from Teams and the web page'),
    h('p.small.muted', opts.crOnly ? 'Change requests sent in from the leads\' Teams tab or web page. Tick the ones to bring in; the rest wait here.' : 'Reports and change requests leads sent from their Teams tab or web page. Tick the ones to bring in; the rest wait here for next time.'),
    subList);
  const back = h('div.modal-back', { onclick: (e) => { if (e.target === back) back.remove(); } },
    h('div.modal', { role: 'dialog', 'aria-modal': 'true', 'aria-label': opts.crOnly ? 'Import change requests sent in' : 'Import reports', style: { maxWidth: '660px', maxHeight: '86vh', overflowY: 'auto' } },
      h('h2', opts.crOnly ? 'Change requests sent in' : 'Import reports'),
      h('p.small', RD ? `Reporting month: ${fmtMonth(RD)}. Only reports for this month are brought in.` : ''),
      h('div', { style: { display: 'flex', flexDirection: 'column', gap: '16px' } }, fileSec, subSec),
      h('div', { style: { display: 'flex', gap: '8px', justifyContent: 'flex-end', marginTop: '12px' } },
        h('button.btn', { type: 'button', onclick: () => back.remove() }, 'Cancel'), go)));
  back.addEventListener('keydown', (e) => { if (e.key === 'Escape') back.remove(); });
  document.body.appendChild(back); const b0 = back.querySelector('button'); if (b0) b0.focus();
  loadSubs().catch(() => {});
  return back;
}
