// Set-up wizard: the Start Here questions, the people in each role, the services marked in the Library,
// and the letterhead, in five steps. Every answer is written straight to the workbook cell the sheets use.
import { h, fmtDate, toast, monthly, unit, reportingDates, isoToSerial, serialToIso, plural, ed, isUS, fieldBox, dateBox, team, fromSerial, asOf, readLogo, safeLogo, classLine, blockBadDate, blockBadNumber, officeName, askYes } from '../util.js?v=0.17.24.20261227030947';
import { buildForm, personLabel } from '../form.js?v=0.17.24.20261227030947';

const STEPS = [
  ['deal', 'The deal', ['About the programme', 'Key dates', 'Money']],
  ['terms', 'Contract terms', ["The TSA's terms", 'Extension fee mark-ups', 'Invoices and payment', 'Readiness and service levels', 'Reporting and change control']],
  ['parts', 'Which parts you use', ['Which parts you use']],
  ['workstreams', 'Workstreams', null], ['people', 'People', null], ['services', 'Services', null], ['review', 'Letterhead and review', null]
];
const ui = { step: 0, qs: null, vals: null, edits: {}, libQ: '', libWs: '', libOnly: false, peopleEdit: null };

document.addEventListener('ts-discard', () => { ui.edits = {}; });
export default {
  tables: ['tblPeople', 'tblLibrary', 'tblWorkstreams', 'tblCurrencies'],
  render(ctx) {
    const page = h('div.page', h('div.loading', h('div.spinner'), 'Reading the set-up answers…'));
    load(ctx, page);
    return page;
  }
};

async function load(ctx, page) {
  const { store } = ctx;
  try {
    if (!ui.qs) {
      const qs = await (await fetch(new URL('../../data/questions.json', import.meta.url))).json();
      // US edition: the questions, help and dropdown values as the US workbook spells them. Group names stay as keys for STEPS.
      ui.qs = !isUS() ? qs : qs.map((g) => ({ ...g, qs: g.qs.map((q) => ({ ...q, q: ed(q.q), help: ed(q.help),
        example: usDate(ed(q.example_us ?? q.example)), dv: Array.isArray(q.dv) ? q.dv.map((x) => ed(x)) : q.dv && q.dv.pick ? { pick: q.dv.pick.map((x) => ed(x)), free: true } : q.dv })) }));
    }
    // answers changed elsewhere (Refresh, or an approved change request) are read again; the wizard's own saves are already here
    if (ui.gen !== store.gen || ui.rev !== store.namesRev) { ui.gen = store.gen; ui.rev = store.namesRev; ui.vals = null; }
    if (!ui.vals) await store.reloadNames();   // lists typed on the sheets (a currency added on Lists) appear straight away
    if (!ui.vals) ui.vals = await store.readNamesNow(ui.qs.flatMap((g) => g.qs.map((q) => q.name)));
    page.replaceChildren(...build(ctx).childNodes);
  } catch (e) {
    page.replaceChildren(h('div.banner.warn', 'Could not read the set-up answers: ' + (e.message || e)));
  }
}

const blank = (v) => v === '' || v == null;
/** The workstreams switched off in step 4, by code and by name. */
function offWorkstreams(store) {
  const n = store.names, a = n.WS_Active || [], c = n.WS_Code || [], w = n.WS_Name || [], codes = new Set(), names = new Set();
  a.forEach((x, i) => { if (String(x) === 'N' || (String(c[i] || '') && String(x) !== 'Y')) { if (c[i]) codes.add(String(c[i])); if (w[i]) names.add(String(w[i])); } });
  return { codes, names };
}
// The builder writes example dates the UK way ("1 Mar 2026"); the US edition shows "Mar 1, 2026".
const usDate = (s) => (typeof s === 'string' ? s.replace(/\b(\d{1,2}) ([A-Z][a-z]{2}) (\d{4})\b/g, '$2 $1, $3') : s);

function build(ctx) {
  const { store } = ctx;
  const V = ui.vals;
  const groups = Object.fromEntries(ui.qs.map((g) => [g.group, g.qs]));
  // The wizard must ask everything Start Here asks (Tim, 4 and 7 Dec 2026): a group of questions that no step names
  // (one added to the builder later) is shown at the end of Contract terms, never dropped.
  const named = new Set(STEPS.flatMap((x) => x[2] || []));
  ui.qs.forEach((g) => { if (!named.has(g.group)) { STEPS[1][2].push(g.group); named.add(g.group); } });
  const extCount = Number(V.ExtCount) || 0;
  const relevant = (q) => !(/^Ext(Months|Pct)(\d)$/.test(q.name) && Number(q.name.slice(-1)) > extCount);
  const stepQs = (i) => (STEPS[i][2] || []).flatMap((g) => (groups[g] || []).filter(relevant));
  const answered = (qs) => qs.filter((q) => !blank(V[q.name])).length;
  const people = store.records('tblPeople');
  // Only the lead of the team running the programme is required; a small team leaves other roles empty (evaluation E10).
  const unnamed = store.schema.tblPeople ? store.t.tblPeople.rows.filter((r) => String(r.v[store.t.tblPeople.idx.Role]).toLowerCase() === `${team()} lead`.toLowerCase() && r.v[store.t.tblPeople.idx.Name] === '').length : 0;
  const wsActive = store.records('tblWorkstreams').filter((r) => r.get('Active (Y/N)') === 'Y').length;
  const lib = store.records('tblLibrary');
  const USE = 'Include as (TSA or rTSA)';
  const marked = lib.filter((r) => r.get(USE)).length;
  const reqMissing = ui.qs.flatMap((g) => g.qs).filter((q) => q.required && relevant(q) && blank(V[q.name]));

  const nParts = stepQs(2).filter((q) => String(V[q.name] ?? 'Y').toUpperCase() !== 'N').length;
  // an optional question left empty does not make a step look unfinished
  const cnt = (i) => { const qs = stepQs(i), a = answered(qs), opt = qs.filter((q) => !q.required && blank(V[q.name])).length; return `${a} of ${qs.length}${opt ? ` · ${opt} optional left` : ''}`; };
  const counts = [cnt(0), cnt(1), `${nParts} of ${stepQs(2).length} in use`, `${wsActive} in use`, `${people.filter((r) => r.get('Name')).length} named`, `${marked} marked`, reqMissing.length + (unnamed ? 1 : 0) + (marked ? 0 : 1) ? `${reqMissing.length + (unnamed ? 1 : 0) + (marked ? 0 : 1)} to do` : 'ready'];
  const totalQ = stepQs(0).length + stepQs(1).length, doneQ = answered(stepQs(0)) + answered(stepQs(1));
  ui.pctBase = [doneQ, totalQ];
  const pct = Math.round((doneQ + (marked ? 1 : 0) + (unnamed ? 0 : 1)) / (totalQ + 2) * 100);
  // Leaving a step by any route (a step above, Back, Fix, Save and continue) saves what was typed first (P1-138)
  ctx.store.qText = Object.fromEntries(ui.qs.flatMap((g) => g.qs).map((q) => [q.name, [q.q, q.fmt]]));   // the change log names the question (XF-044, XF-109)
  const go = async (i, q) => {
    if (blockBadDate(document.getElementById('main')) || blockBadNumber(document.getElementById('main'))) return;
    const emptied = ui.qs.flatMap((g) => g.qs).filter((q) => q.required && q.name in ui.edits && blank(ui.edits[q.name]) && !blank(V[q.name]));
    if (!(await saveEdits(ctx))) return;
    if (emptied.length) toast(`Saved, but ${emptied.length === 1 ? 'a required answer is' : 'required answers are'} now empty: ${emptied.map((q) => q.q).join(' · ')}`, true);   // XF-046
    ui.step = i; ui.find = q || null; ctx.rerender(); window.scrollTo(0, 0);
  };

  const progress = h('div.card', { style: { display: 'flex', flexDirection: 'column', gap: '12px' } },
    h('div', { style: { display: 'flex', alignItems: 'center', gap: '12px', flexWrap: 'wrap' } },
      h('b', { 'data-pct': '1', style: { color: 'var(--navy)' } }, `Set-up ${pct}% complete`),
      h('div.bar', { style: { flex: '1 1 200px' } }, h('div', { style: { width: pct + '%' } })),
      h('span.small.muted', (store.names.QReq ? `${Math.min(Number(store.names.QDone) || 0, Number(store.names.QReq) - reqMissing.length)} of ${Number(store.names.QReq) || 0} required answered · ` : '') + (reqMissing.length ? `${plural(reqMissing.length, 'required answer')} still to give` : 'All required answers given'))),
    h('div', { style: { display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(150px, 1fr))', gap: '8px' } },
      STEPS.map(([, label], i) => h('button', { type: 'button', onclick: () => go(i), 'aria-current': i === ui.step ? 'step' : null,
        style: { textAlign: 'left', cursor: 'pointer', borderRadius: '8px', padding: '8px 10px', border: `2px solid ${i === ui.step ? 'var(--navy)' : 'var(--line)'}`, background: i === ui.step ? 'var(--selected)' : '#fff' } },
        h('div', { style: { fontWeight: 700, fontSize: '13px', color: 'var(--navy)' } }, `${i + 1}. ${label}`), h('div.small.muted', { 'data-count': i }, counts[i])))));

  let body;
  const k = STEPS[ui.step][0];
  if (k === 'deal' || k === 'terms' || k === 'parts') body = questionsStep(ctx, STEPS[ui.step][2], groups, relevant);
  else if (k === 'workstreams') body = workstreamsStep(ctx);
  else if (k === 'people') body = peopleStep(ctx);
  else if (k === 'services') body = servicesStep(ctx, lib, USE);
  else body = reviewStep(ctx, reqMissing, unnamed, marked, go);

  return h('div',
    h('div.page-head', h('div', h('h1', 'Set-up wizard'), h('p.lede', 'Everything the Hub needs to know, in seven steps. Your answers fill in the Start Here sheet. You don\'t need to fill it in as well. People and services go into People and Library, and you can stop and come back at any time.')),
      h('button.btn', { type: 'button', onclick: () => store.showRange('Start Here', 'B1').catch((e) => toast(e.message, true)) }, 'Start Here sheet')),
    h('div', { style: { display: 'flex', flexDirection: 'column', gap: '18px', marginTop: '18px' } }, progress, body,
      h('div', { style: { display: 'flex', gap: '8px' } },
        ui.step > 0 ? h('button.btn', { type: 'button', onclick: () => go(ui.step - 1) }, '‹ Back') : null,
        ui.step < STEPS.length - 1 ? h('button.btn.btn-primary', { type: 'button', onclick: async (e) => { const b = e.currentTarget; b.disabled = true; b.textContent = 'Saving…'; await go(ui.step + 1); if (b.isConnected) { b.disabled = false; b.textContent = 'Save and continue ›'; } } }, 'Save and continue ›')
          : h('button.btn.btn-primary', { type: 'button', onclick: () => ctx.go('home') }, 'Finish and go to Home'))));
}

// Contract terms behind the calendar's notice deadlines (Tim, 17 Nov 2026): once set-up is done, changing one is a contract
// amendment, so it raises a change request and the answer changes only when the request is approved (datechange.js, openDecision).
export const CONTRACT_TERMS = { DefExitNotice: 'Notice to end a service on its planned date (days)', DefEENotice: 'Notice to end a service early (days)', DefExtNotice: 'Notice to extend a service (days)' };
async function saveEdits(ctx) {
  let pairs = Object.entries(ui.edits).filter(([n, v]) => String(v) !== String(ui.vals[n] ?? ''));
  if (!pairs.length) return true;
  const n = ctx.store.names, setUp = Number(n.QReq) > 0 && Number(n.QDone) >= Number(n.QReq);
  let termNote = '';
  const terms = pairs.filter(([k]) => CONTRACT_TERMS[k] && setUp && String(ui.vals[k] ?? '') !== '');
  if (terms.length) {
    try {
      await ctx.store.need(['tblChange']);
      for (const [k, v] of terms) {
        await ctx.store.add('tblChange', { 'Request type': 'Contract change', Title: `Contract change: ${CONTRACT_TERMS[k]} from ${ui.vals[k]} to ${v}`,
          'Raised on': asOf(n), 'Item ID': `Setting: ${k} = ${v}`, Status: 'Pending',
          'Impact summary': `${CONTRACT_TERMS[k]} changes from ${ui.vals[k]} to ${v}. Every service's notice deadline moves with it. The answer changes when this request is approved.` });
        delete ui.edits[k];
      }
      termNote = `${plural(terms.length, 'notice period')} ${terms.length === 1 ? 'is a contract term' : 'are contract terms'}: a change request is raised, and the answer stays as it was until it is approved (Change requests › Record decision).`;
    } catch (e) { toast('Could not raise the change request: ' + (e.message || e), true); return false; }
    pairs = pairs.filter(([k]) => !terms.some(([t]) => t === k));
    if (!pairs.length) { toast(termNote, false, { label: 'OK', fn: () => {} }); return true; }
  }
  // the frequency and the day the period ends have to agree (N-R2-05)
  const at = (k) => (k in ui.edits ? ui.edits[k] : ui.vals[k]), fr = String(at('RepFreq') || ''), dy = String(at('RepDay') || '');
  if (pairs.some(([k]) => k === 'RepFreq' || k === 'RepDay') && fr && dy) {
    const weekday = /day$/i.test(dy) && !/^last/i.test(dy), mon = /^Monthly$/i.test(fr);
    if (mon === weekday) { toast(mon ? `Reports are monthly, so each period ends at the month-end or on the last working day, not on a ${dy}. Change one of the two answers.` : `Reports are ${fr.toLowerCase()}, so each period ends on a day of the week, not at the ${dy.toLowerCase()}. Change one of the two answers.`, true); return false; }
  }
  try {
    await ctx.store.writeNames(pairs);
    ui.rev = ctx.store.namesRev;
    // only what was saved is cleared: an answer typed while the save was running is kept for the next one (STB-003)
    pairs.forEach(([n, v]) => { ui.vals[n] = v; if (String(ui.edits[n]) === String(v)) delete ui.edits[n]; });
    if (!Object.keys(ui.edits).length) document.querySelectorAll('[data-unsaved]').forEach((x) => x.removeAttribute('data-unsaved'));
    // a new cycle can leave the reporting date on a day no period ends on (N-R2-05)
    const RD = Number(ctx.store.names.RD) || 0, off = pairs.some(([k]) => k === 'RepFreq' || k === 'RepDay') && RD && !reportingDates(RD, 1).includes(RD);
    if (off) toast(`Saved. The reporting date, ${fmtDate(RD)}, is not the end of a ${unit()} any more: choose the new one.${termNote ? ' ' + termNote : ''}`, false, { label: 'Choose the date', fn: () => ctx.changeRD && ctx.changeRD() });
    else if (termNote) toast(`Saved ${plural(pairs.length, 'answer')} to Start Here. ${termNote}`, false, { label: 'OK', fn: () => {} });
    else toast(`Saved ${plural(pairs.length, 'answer')} to Start Here`);
    return true;
  } catch (e) { toast('Could not save: ' + (e.message || e), true); return false; }
}

/** What each number answer may be (XF-052): [least, most]. */
const NUM_RANGE = { FYStart: [1, 12], InvDay: [1, 31], ExtCount: [0, 4], DefTerm: [1, 120], ExtMaxMonths: [1, 60], ExtMonths1: [1, 60], ExtMonths2: [1, 60], ExtMonths3: [1, 60], ExtMonths4: [1, 60], Shortfall: [1, 24] };
function questionsStep(ctx, groupNames, groups, relevant) {
  const { store } = ctx;
  const V = ui.vals;
  // The initial term must not run past the long-stop date (evaluation E6): checked as you type.
  const termWarn = h('div.small', { style: { color: 'var(--r-fg)', marginTop: '4px' } });
  const val = (k) => (k in ui.edits ? ui.edits[k] : V[k]);
  const checkTerm = () => {
    const close = Number(val('CloseDate')) || 0, term = Number(val('DefTerm')) || 0, stop = Number(val('LongStop')) || 0;
    let msg = '';
    if (close && term && stop) {
      const d = fromSerial(close), end = Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + term, d.getUTCDate()) / 864e5 + 25569;
      if (end > stop) msg = `A ${term}-month term from closing ends on ${fmtDate(end)}, after the long-stop date (${fmtDate(stop)}). Shorten the term or check the long-stop date.`;
    }
    document.querySelectorAll('.term-warn').forEach((x) => { x.textContent = msg; });
  };
  termWarn.className = 'small term-warn';
  setTimeout(checkTerm);
  const qEl = (q) => {
    const cur = q.name in ui.edits ? ui.edits[q.name] : V[q.name];
    // typed back to what the workbook holds is not a change; the two that save at once always count
    const set = (v, bad) => {
      const was = V[q.name], same = !bad && q.name in V && q.name !== 'ExtCount' && q.name !== 'Perspective' && (blank(v) ? blank(was) : !blank(was) && (String(v) === String(was).trim() || (typeof v === 'number' && Math.abs(v - Number(was)) < 1e-9)));
      if (same) delete ui.edits[q.name]; else ui.edits[q.name] = v;
      if (row) { if (same) row.removeAttribute('data-unsaved'); else row.setAttribute('data-unsaved', '1'); }
    };
    let row = null;
    let el;
    if (!(q.name in V) && store.src && store.src.constructor && store.src.constructor.name === 'ExcelSource') {
      // A workbook from before this question existed (e.g. the team's name, new in Hub v0.11)
      el = h('div.small.muted', 'Not in this workbook yet: it arrives with TransitionSuite Hub v0.11.');
    }
    const opts = Array.isArray(q.dv) ? q.dv : q.dv && q.dv.name ? store.options({ h: q.name, t: 'I', dv: q.dv }) : null;
    if (el) { /* already decided above */ } else if (q.dv && q.dv.free) {   // pick from the list, or type your own
      const id = 'dl-' + q.name;
      el = h('span', h('input', { type: 'text', list: id, value: blank(cur) ? '' : String(cur), style: inp(), 'aria-label': q.q, oninput: (e) => set(e.target.value.trim()) }),
        h('datalist', { id }, q.dv.pick.map((o) => h('option', { value: o }))));
    } else if (opts) {
      el = h('select', { style: inp() }, h('option', { value: '' }, ''), [...new Set([String(cur ?? ''), ...opts].filter(Boolean))].map((o) => h('option', { value: o }, q.dv && q.dv.name === 'L_People' ? personLabel(store, o) : o)));
      el.value = blank(cur) ? '' : String(cur);
      // saved straight away; the page is not redrawn, so nothing typed meanwhile is lost (STB-002, STB-003, P1-016)
      el.addEventListener('change', () => { set(el.value); if (q.name === 'ExtCount') showExt(el.value); if (q.name === 'ExtCount' || q.name === 'Perspective') saveEdits(ctx).then(() => ctx.updateTop && ctx.updateTop()); });
    } else if (q.fmt === 'date') {
      el = dateBox(cur, { style: inp() });
      el.addEventListener('input', () => { set(isoToSerial(el.value), el.bad); checkTerm(); });
    } else if (q.fmt === 'pct') {
      el = h('input', { type: 'number', step: '0.5', min: '0', max: '100', value: blank(cur) ? '' : String(Math.round(Number(cur) * 1000) / 10), style: inp() });
      el.addEventListener('input', () => set(el.value === '' ? '' : Number(el.value) / 100));
    } else if (q.fmt === 'int' || q.fmt === 'money') {
      const rg = NUM_RANGE[q.name] || (q.fmt === 'int' ? [0, 730] : [0, null]);
      el = h('input', { type: 'number', 'aria-label': q.q, step: q.fmt === 'int' ? '1' : 'any', min: String(rg[0]), max: rg[1] == null ? null : String(rg[1]), value: blank(cur) ? '' : String(cur), style: inp() });
      el.addEventListener('input', () => { set(el.value === '' ? '' : Number(el.value)); checkTerm(); });
      // How many extensions: show that many extension questions straight away (evaluation C)
      if (q.name === 'ExtCount') el.addEventListener('change', () => { if (blockBadNumber(row)) return; showExt(el.value); saveEdits(ctx); });
    } else {
      el = h('input', { type: 'text', value: blank(cur) ? '' : String(cur), style: inp() });
      el.addEventListener('input', () => set(el.value.trim()));
    }
    const missing = q.required && blank(cur);
    if (ui.find === q.name) setTimeout(() => { ui.find = null; const b = document.querySelector(`[data-q="${q.name}"]`); if (!b) return; b.scrollIntoView({ block: 'center' }); const f = b.querySelector('input:not([type=date]), select'); if (f) f.focus({ preventScroll: true }); }, 60);   // Fix goes to the question itself (P1-133)
    row = h('div', { 'data-q': q.name, 'data-unsaved': q.name in ui.edits ? '1' : null, style: { display: relevant(q) ? 'grid' : 'none', gridTemplateColumns: 'minmax(0, 1.4fr) minmax(160px, 1fr)', gap: '6px 16px', padding: '10px 0', borderTop: '1px solid var(--line-soft)', alignItems: 'start' } },
      h('div', missing ? h('span.chip.Amber', { style: { marginBottom: '4px' } }, 'Still to answer') : null, h('div', { style: { fontWeight: 600, fontSize: '13px', color: missing ? 'var(--ink)' : 'var(--heading)' } }, q.q, q.required ? null : h('span.small.muted', ' (optional)')),
        h('div.small.muted', [q.help, q.example ? `Example: ${q.example}.` : ''].filter(Boolean).join(' '),
          q.ai ? [' Your AI assistant can find this in the deal agreements: ', h('button.link-btn', { type: 'button', onclick: () => store.showRange('AI Prompts', 'A1').catch((e) => toast(e.message, true)) }, 'AI Prompts sheet ›')] : null)),
      h('div', el, q.name === 'DefTerm' || q.name === 'LongStop' ? h('div.small.term-warn', { style: { color: 'var(--r-fg)', marginTop: '4px' } }) : null, q.name === 'RepCcy' ? addCurrency(ctx) : null));
    return row;
  };
  // how many extensions: that many extension questions show, without redrawing the page
  const showExt = (v) => document.querySelectorAll('[data-q]').forEach((x) => { const m = /^Ext(?:Months|Pct)(\d)$/.exec(x.getAttribute('data-q')); if (m) x.style.display = Number(m[1]) > (Number(v) || 0) ? 'none' : 'grid'; });
  return h('div.card', groupNames.map((g) => [h('div.sec', { style: { marginTop: 0, borderTop: 0 } }, ed(g)), (groups[g] || []).map(qEl)]));
}

// Add a currency from the wizard (evaluation E4): code and rate, written to the Currencies list on the Lists sheet.
function addCurrency(ctx) {
  const { store } = ctx;
  const code = h('input', { type: 'text', maxlength: '3', placeholder: 'Code, e.g. AUD', style: { ...inp(), width: '110px', textTransform: 'uppercase' }, 'aria-label': 'Currency code' });
  const rate = h('input', { type: 'number', step: 'any', min: '0', placeholder: 'Rate', style: { ...inp(), width: '110px' }, 'aria-label': 'Rate' });
  const have = (store.options({ h: 'RepCcy', t: 'I', dv: { name: 'CcyCode' } }) || []);
  const add = async () => {
    const c = code.value.trim().toUpperCase();
    if (!/^[A-Z]{3}$/.test(c)) { toast('Type the three-letter currency code, for example AUD', true); return; }
    if (have.includes(c)) { toast(`${c} is already on the list`, true); return; }
    if (!(Number(rate.value) > 0)) { toast(`Type the value of one ${c} in the base currency`, true); return; }
    try {
      await store.need(['tblCurrencies']);
      await store.add('tblCurrencies', { Code: c, 'Rate (value of one unit in the base currency)': Number(rate.value), 'Rate source and date': 'Added in the set-up wizard ' + fmtDate(Math.floor(Date.now() / 864e5 + 25569)) });
      await store.reloadNames(); ui.vals = null;
      toast(`${c} added to the currencies on the Lists sheet`); ctx.rerender();
    } catch (e) { toast('Could not add it: ' + (e.message || e), true); }
  };
  return h('details', { style: { marginTop: '6px' } }, h('summary.small', { style: { cursor: 'pointer', color: 'var(--link)', fontWeight: 600 } }, 'Add a currency'),
    h('div', { style: { display: 'flex', gap: '6px', flexWrap: 'wrap', marginTop: '6px', alignItems: 'center' } }, code, rate, h('button.btn.btn-sm', { type: 'button', onclick: add }, 'Add')),
    h('div.small.muted', { style: { marginTop: '4px' } }, `Currencies now: ${have.join(', ') || 'none'}. The rate is the value of one unit in the base currency (usually the reporting currency, rate 1).`));
}

// Workstreams come before People (evaluation E7): tick the programme's workstreams, or add your own.
function workstreamsStep(ctx) {
  const { store } = ctx;
  const T = 'tblWorkstreams';
  const rows = store.records(T);
  const toggle = async (r, on) => {
    if (!on) {   // its services, people and items stay in the Hub but drop out of the lists: say so first
      await store.need(['tblTSA']).catch(() => {});
      const c = String(r.get('Code')), nS = store.has('tblTSA') ? store.records('tblTSA').filter((x) => String(x.get('Workstream')) === c).length : 0;
      if (nS && !(await askYes(`Stop using ${r.get('Name')}?`, `${plural(nS, 'service')} on the TSA register ${nS === 1 ? 'belongs' : 'belong'} to it. ${nS === 1 ? 'It stays' : 'They stay'} on the register, but the workstream is no longer asked for a report and leaves the lists. Move ${nS === 1 ? 'the service' : 'the services'} to another workstream if someone still looks after ${nS === 1 ? 'it' : 'them'}.`, 'Stop using it', 'Keep it', true))) { const cb = document.getElementById('ws-' + r.i); if (cb) cb.checked = true; return; }
    }
    // written by name: since v0.11 the answer lives on Start Here (Your workstreams), and Lists shows it
    // ticks are saved one after another and the page is not redrawn, so quick ticking keeps every one (STB-003)
    try { await store.writeNameItem('WS_Active', r.i, on ? 'Y' : 'N'); const c = document.querySelector('[data-count="3"]'); if (c) c.textContent = `${document.querySelectorAll('input[id^="ws-"]:checked').length} in use`; } catch (e) { const cb = document.getElementById('ws-' + r.i); if (cb) cb.checked = !on; toast('Could not save: ' + (e.message || e), true); }
  };
  // the guides promise a rename here (P1-128, P1-169): the code stays, so nothing that uses it breaks
  const rename = (r, btn) => {
    const box = h('input', { type: 'text', maxlength: '60', value: r.get('Name'), 'aria-label': `New name for ${r.get('Code')}`, style: { ...inp(), width: '260px' } });
    const done = async () => {
      const v = box.value.trim(), old = String(r.get('Name')); if (!v || v === old) { ctx.rerender(); return; }
      const low = v.toLowerCase();   // one name, one workstream (N-R3-01)
      const twin = rows.find((x) => x.i !== r.i && (String(x.get('Name')).trim().toLowerCase() === low || String(x.get('Code')).toLowerCase() === low));
      if (twin || low === ed('Programme').toLowerCase()) { toast(twin ? `${twin.get('Code')} is already called ${twin.get('Name')}. Give this one a different name.` : `"${v}" is what the Hub calls the whole programme. Give the workstream a different name.`, true); box.focus(); return; }
      try {
        await store.save(T, r.i, { Name: v });
        // the people whose workstream was typed by name move with it (N-R3-02)
        await store.need(['tblPeople']);
        const P = store.t.tblPeople, wc = P.idx['Workstream or function'];
        const ppl = wc == null ? [] : P.rows.filter((x) => !x.f[wc] && String(x.v[wc] ?? '').trim().toLowerCase() === old.trim().toLowerCase());
        if (ppl.length) await store.saveMany('tblPeople', ppl.map((x) => ({ i: x.i, changes: { 'Workstream or function': v } })));
        toast(`${r.get('Code')} is now called ${v}${ppl.length ? `. ${plural(ppl.length, 'row')} on People moved with it` : ''}`);
      } catch (e) { toast('Could not rename: ' + (e.message || e), true); }
      ctx.rerender();
    };
    box.addEventListener('keydown', (e) => { if (e.key === 'Enter') done(); if (e.key === 'Escape') ctx.rerender(); });
    btn.replaceWith(h('span', { 'data-form': '1', style: { display: 'flex', gap: '6px', flex: '0 1 auto' } }, box, h('button.btn.btn-sm', { type: 'button', onclick: done }, 'Save'))); box.focus(); box.select();
  };
  const codeIn = h('input', { type: 'text', maxlength: '6', placeholder: 'e.g. LEG', style: { ...inp(), textTransform: 'uppercase' } });
  const nameIn = h('input', { type: 'text', maxlength: '60', placeholder: 'e.g. Legal entity and governance', style: inp() });
  const add = async () => {
    const c = codeIn.value.trim().toUpperCase(), nm = nameIn.value.trim();
    if (!c || !nm) { toast('Type a short code and a name', true); return; }
    if (!/^[A-Z0-9]{2,6}$/.test(c)) { toast('A short code is 2 to 6 letters or numbers, with no spaces: it is part of the service and report numbers.', true); return; }
    if (nm.toLowerCase() === ed('Programme').toLowerCase()) { toast(`"${nm}" is what the Hub calls the whole programme. Give the workstream a different name.`, true); return; }   // as Rename (N-R3-01)
    if (rows.some((r) => String(r.get('Name')).trim().toLowerCase() === nm.toLowerCase())) { toast(`${nm} is already a workstream`, true); return; }
    if (rows.some((r) => String(r.get('Code')).toUpperCase() === c)) { toast(`${c} is already a workstream`, true); return; }
    try { const i = await store.add(T, { Code: c, Name: nm }); await store.writeNameItem('WS_Active', i, 'Y'); await store.need([T]); toast(`${c} added`); ctx.rerender(); } catch (e) { toast('Could not add: ' + (e.message || e), true); }
  };
  return h('div.row-wrap',
    h('div.card', { style: { flex: '999 1 480px', minWidth: 0 } },
      h('p.small.muted', { style: { margin: '0 0 8px' } }, ed('Tick the workstreams your programme has. People, services, reports and the RAID use this list. Saved as you tick.')),
      rows.map((r) => {
        const id = 'ws-' + r.i, on = r.get('Active (Y/N)') === 'Y';
        const cb = h('input', { type: 'checkbox', id, checked: on, style: { width: '18px', height: '18px', accentColor: 'var(--navy)' } });
        cb.addEventListener('change', () => toggle(r, cb.checked));
        return h('div', { style: { display: 'flex', gap: '10px', alignItems: 'center', padding: '7px 0', borderTop: '1px solid var(--line-soft)' } }, cb,
          h('label', { for: id, style: { flex: '1 1 auto', cursor: 'pointer' } }, h('b', r.get('Code')), ' · ', h('span', { 'data-wsname': r.i }, r.get('Name')), r.get('Description') ? h('div.small.muted', r.get('Description')) : null),
          h('button.link-btn', { type: 'button', 'aria-label': `Rename ${r.get('Name')}`, onclick: (e) => rename(r, e.currentTarget) }, 'Rename'));
      })),
    h('aside.panel', { 'data-form': '1' }, h('div.panel-head', h('span.panel-id', 'Not on the list'), h('h2.panel-title', 'Add a workstream')),
      h('div.panel-body', fieldBox('Short code', codeIn), fieldBox('Name', nameIn)),
      h('div.panel-foot', h('button.btn.btn-primary', { type: 'button', onclick: add }, 'Add'))));
}

/** The step tiles follow a change made on the open step, without redrawing it (P1-133). */
function paintTiles(ctx) {
  const { store } = ctx, put = (i, t) => { const el = document.querySelector(`[data-count="${i}"]`); if (el) el.textContent = t; };
  const P = store.t.tblPeople, lead = `${team()} lead`.toLowerCase();
  const unnamed = P.rows.some((r) => String(r.v[P.idx.Role]).toLowerCase() === lead && r.v[P.idx.Name] === '');
  const marked = store.records('tblLibrary').filter((r) => r.get('Include as (TSA or rTSA)')).length;
  const extCount = Number(ui.vals.ExtCount) || 0;
  const miss = ui.qs.flatMap((g) => g.qs).filter((q) => q.required && !(/^Ext(Months|Pct)(\d)$/.test(q.name) && Number(q.name.slice(-1)) > extCount) && blank(ui.vals[q.name])).length;
  put(4, `${store.records('tblPeople').filter((r) => r.get('Name')).length} named`);
  const todo = miss + (unnamed ? 1 : 0) + (marked ? 0 : 1);
  put(6, todo ? `${todo} to do` : 'ready');
  const b = document.querySelector('[data-pct]'), [dq, tq] = ui.pctBase || []; if (b && tq) b.textContent = `Set-up ${Math.round((dq + (marked ? 1 : 0) + (unnamed ? 0 : 1)) / (tq + 2) * 100)}% complete`;
}

function peopleStep(ctx) {
  const { store } = ctx;
  const T = 'tblPeople';
  const t = store.t[T];
  // roles of workstreams the programme does not use are left out, unless someone is already named (STB-004)
  const off = offWorkstreams(store), code = (r) => String(t.idx['Workstream code'] != null ? r.v[t.idx['Workstream code']] : '');
  const listed = t.rows.filter((r) => r.v[t.idx.Role] !== '' || r.v[t.idx.Name] !== '');
  const roles = listed.filter((r) => r.v[t.idx.Name] !== '' || !(off.codes.has(code(r)) || off.names.has(String(r.v[t.idx['Workstream or function']] ?? ''))));
  const rows = roles.map((r) => {
    const rec = store.wrap(t, r);
    const nameIn = h('input', { type: 'text', value: rec.get('Name'), placeholder: 'Type the name', style: inp() });
    const emailIn = h('input', { type: 'email', value: rec.get('Email'), placeholder: 'Email (optional)', style: inp() });
    const save = async () => {
      const ch = {};
      if (nameIn.value.trim() !== rec.get('Name')) ch.Name = nameIn.value.trim();
      if (emailIn.value.trim() !== rec.get('Email')) ch.Email = emailIn.value.trim();
      if (!Object.keys(ch).length) return;
      try { await store.save(T, r.i, ch); paintTiles(ctx); toast(`${rec.get('Role')}: saved`); } catch (e) { toast('Could not save: ' + (e.message || e), true); }
    };
    if (ui.find === 'lead' && String(rec.get('Role')).toLowerCase() === `${team()} lead`.toLowerCase()) setTimeout(() => { ui.find = null; nameIn.scrollIntoView({ block: 'center' }); nameIn.focus({ preventScroll: true }); });
    nameIn.addEventListener('change', save); emailIn.addEventListener('change', save);
    return h('tr', h('td', { style: { fontWeight: 600 } }, rec.get('Role') || '–'), h('td.muted', rec.get('Organisation')), h('td.muted', rec.get('Workstream or function')), h('td', nameIn), h('td', emailIn));
  });
  const form = buildForm(store, T, null, ['Name', 'Organisation', 'Email']);
  // Role and workstream: pick from the lists or type your own (evaluation E8)
  const typed = (label, list, ph) => { const id = 'dl-p-' + label.replace(/\W/g, ''); const i = h('input', { type: 'text', list: id, placeholder: ph, style: inp() }); return { i, el: fieldBox(label, h('span', i, h('datalist', { id }, (list || []).map((o) => h('option', { value: o }))))) }; };
  const roleF = typed('Role', store.options({ h: 'Role', t: 'I', dv: { name: 'L_Role' } }), 'Pick or type a role');
  const wsF = typed(ed('Workstream or function'), store.options({ h: 'Workstream', t: 'I', dv: { name: 'L_WSP' } }) || store.options({ h: 'Workstream', t: 'I', dv: { name: 'WS_Code' } }), 'Pick or type');
  const add = async () => {
    const v = form.collect();
    if (roleF.i.value.trim()) v.Role = roleF.i.value.trim();
    if (wsF.i.value.trim()) v['Workstream or function'] = wsF.i.value.trim();
    if (!v.Role) { toast('Pick or type a role: the Hub only counts people who have one', true); return; }   // STB-007
    try { await store.add(T, v); toast('Added to People'); ctx.rerender(); } catch (e) { toast('Could not add: ' + (e.message || e), true); }
  };
  return h('div.row-wrap',
    h('div.card', { style: { flex: '999 1 560px', minWidth: 0 } },
      h('p.small.muted', { style: { margin: '0 0 8px' } }, 'The usual roles for every workstream are listed. Type the person\'s name against each role: owners, chairs and forum members are then suggested everywhere else. Names save as you leave each box.', roles.length < listed.length ? ` Roles for workstreams not in use are left out (${listed.length - roles.length}).` : ''),
      h('div', { style: { overflowX: 'auto' } }, h('table.grid', h('thead', h('tr', ['Role', 'Organisation', 'Workstream', 'Name', 'Email'].map((x) => h('th', ed(x))))), h('tbody', rows)))),
    h('aside.panel', { 'data-form': '1' }, h('div.panel-head', h('span.panel-id', 'Someone else'), h('h2.panel-title', 'Add a person')), h('div.panel-body', form.el, roleF.el, wsF.el),
      h('div.panel-foot', h('button.btn.btn-primary', { type: 'button', onclick: add }, 'Add'))));
}

function servicesStep(ctx, lib, USE) {
  const { store } = ctx;
  const q = ui.libQ.toLowerCase();
  // services of workstreams the programme does not use are left out, unless already marked (STB-004)
  const off = offWorkstreams(store);
  const use0 = lib.filter((r) => !off.codes.has(String(r.get('Workstream'))) || r.get(USE));
  const wsList = [...new Set(use0.map((r) => r.get('Workstream')).filter(Boolean))];
  if (ui.libWs && !wsList.includes(ui.libWs)) ui.libWs = '';
  const rows = use0.filter((r) => (!ui.libWs || r.get('Workstream') === ui.libWs) && (!ui.libOnly || r.get(USE)) && (!q || String(r.get('Service')).toLowerCase().includes(q) || String(r.get('Description')).toLowerCase().includes(q) || String(r.get('Library ID')).toLowerCase().includes(q)));
  const plain = (v) => (/^rTSA/.test(v || '') ? 'rTSA' : v ? 'TSA' : '');   // from 0.17.15 the mark carries its row on the TSA register, and from 0.17.16 its service: "TSA (9) CUS-003"
  const marks = Object.fromEntries(lib.map((r) => [r.i, plain(r.get(USE))])), hiddenMarked = lib.filter((r) => r.get(USE) && !rows.includes(r)).length;
  const setUse = async (r, v) => {
    // taking a mark away from a service that is on the register, with its fees and dates, asks first (P1-131)
    let off = null, turn = null;
    if (!v && marks[r.i] && r.__sure) off = r.__sure;
    if (!v && marks[r.i] && !r.__sure) {
      await store.need(['tblTSA']).catch(() => {});
      const live = store.has('tblTSA') && store.records('tblTSA').find((x) => (x.get('Library ID') && String(x.get('Library ID')) === String(r.get('Library ID'))) || String(x.get('Service name')).trim().toLowerCase() === String(r.get('Service')).trim().toLowerCase());
      if (live) {
        const back = h('div.modal-back', h('div.modal', { role: 'dialog', 'aria-modal': 'true', 'aria-label': 'Take this service off?' }, h('h2', `Mark ${r.get('Service')} as not used?`),
          h('p', `It is on the TSA register as ${live.get('TSA ID')}. Marking it Not used clears its row on the register, with its fees, dates and owners. If the service has ended, leave it marked and enter its actual exit date instead. If fees have been changed on the TSA Cost Tracker, check the other services' fees there afterwards.`),
          h('div', { style: { display: 'flex', gap: '8px', justifyContent: 'flex-end' } }, h('button.btn', { type: 'button', onclick: () => back.remove() }, 'Keep it'),
            h('button.btn', { type: 'button', style: { color: 'var(--r-fg)' }, onclick: () => { back.remove(); r.__sure = live; setUse(r, v); } }, 'Mark as not used'))));
        back.addEventListener('keydown', (e) => { if (e.key === 'Escape') back.remove(); });
        document.body.appendChild(back); back.querySelector('button').focus(); return;
      }
    }
    r.__sure = false;
    if (v && marks[r.i] && marks[r.i] !== v) {   // TSA to reverse TSA turns round who provides it and who pays
      await store.need(['tblTSA']).catch(() => {});
      const live = store.has('tblTSA') && store.records('tblTSA').find((x) => String(x.get('Service name')).trim().toLowerCase() === String(r.get('Service')).trim().toLowerCase());
      if (live && !(await askYes(`Change ${r.get('Service')} to ${v}?`, `It is on the TSA register as ${live.get('TSA ID')}. ${v === 'rTSA' ? 'As a reverse service, the buyer provides it and the seller pays.' : 'As a TSA service, the seller provides it and the buyer pays.'} Check its fees, owners and notice periods afterwards.`, `Change it to ${v}`, 'Keep it', true))) return;
      turn = live;
    }
    // shown at once and saved one after another, without redrawing the list, so marking quickly keeps every one (STB-003)
    const paint = (x) => {
      const line = document.querySelector(`[data-lib="${r.i}"]`); if (!line) return;
      line.style.background = x ? 'var(--row-pick)' : '#fff';
      line.querySelectorAll('button[data-v]').forEach((b) => b.setAttribute('aria-pressed', String(b.dataset.v === x)));
      const nEl = document.querySelector('[data-marked]'); if (nEl) nEl.textContent = String(document.querySelectorAll('[data-lib] button[data-v]:not([data-v=""])[aria-pressed="true"]').length + hiddenMarked);
      const cEl = document.querySelector('[data-count="5"]'); if (cEl && nEl) cEl.textContent = `${nEl.textContent} marked`;
    };
    const was = marks[r.i]; marks[r.i] = v; paint(v);
    try {
      await store.saveMark(r.i, v);   // no other service moves away from its fees (E1-084)
      const now = (x) => x && store.records('tblTSA').find((y) => String(y.get('TSA ID')) === String(x.get('TSA ID')));
      if (off && now(off) && !now(off).sugg('TSA ID')) await store.clearRow('tblTSA', now(off).i);
      if (turn && now(turn) && !now(turn).sugg('TSA ID')) await store.resetToFormula('tblTSA', [{ i: now(turn).i, h: 'TSA ID' }], store.t.tblTSA.rows.length, `${turn.get('Service name')}: now ${v}`);
      paintTiles(ctx);
    } catch (e) { marks[r.i] = was; paint(was); toast('Could not save: ' + (e.message || e), true); }
  };
  setTimeout(() => { const box = document.getElementById('lib-list'); if (box && ui.libScroll) box.scrollTop = ui.libScroll; });
  const search = h('input.search', { id: 'lib-q', type: 'search', placeholder: 'Search the service library', value: ui.libQ });
  search.addEventListener('input', () => { ui.libQ = search.value; const p = search.selectionStart; ctx.rerender(); setTimeout(() => { const n = document.getElementById('lib-q'); if (n) { n.focus(); n.setSelectionRange(p, p); } }); });
  const wsSel = h('select.search', { style: { flex: '0 1 200px' } }, h('option', { value: '' }, 'All workstreams'), wsList.map((w) => h('option', { value: w }, w)));
  wsSel.value = ui.libWs; wsSel.addEventListener('change', () => { ui.libWs = wsSel.value; ctx.rerender(); });
  return h('div.card', { style: { display: 'flex', flexDirection: 'column', gap: '10px' } },
    h('p.small.muted', { style: { margin: 0 } }, 'Mark each service the TSA covers: TSA for services the seller provides to the buyer, rTSA for reverse services. Marked services appear on the TSA register with their details suggested; you then enter their fees there.'),
    h('div.filters', search, wsSel, h('button.fchip', { type: 'button', 'aria-pressed': String(ui.libOnly), onclick: () => { ui.libOnly = !ui.libOnly; ctx.rerender(); } }, 'Marked only', h('span.n', { 'data-marked': '1' }, String(lib.filter((r) => r.get(USE)).length)))),
    h('p.small.muted', { style: { margin: 0 } }, 'To rename a service or change its description, edit it on the TSA register once it is marked. For a service that is not in the library, use + Add a service on the TSA register.'),
    h('div', { id: 'lib-list', style: { maxHeight: '60vh', overflowY: 'auto', border: '1px solid var(--line)', borderRadius: '8px' } },
      rows.map((r) => {
        const v = plain(r.get(USE));
        return h('div', { 'data-lib': r.i, style: { display: 'flex', gap: '12px', alignItems: 'center', padding: '9px 12px', borderBottom: '1px solid var(--line-soft)', background: v ? 'var(--row-pick)' : '#fff' } },
          h('div', { style: { flex: '1 1 auto', minWidth: 0 } }, h('div', { style: { fontWeight: 600, fontSize: '13px' } }, r.get('Service'), h('span.small.muted', ` · ${r.get('Workstream')} · ${r.get('Library ID')}`)),
            h('div.small.muted', { style: { whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' } }, r.get('Description'))),
          h('div.opts', { role: 'group', 'aria-label': 'Include as', style: { flexWrap: 'nowrap', flex: '0 0 auto' } }, [['TSA', 'TSA'], ['rTSA', 'rTSA'], ['', 'Not used']].map(([val, label]) =>
            h('button', { type: 'button', 'data-v': val, 'aria-pressed': String((v || '') === val), onclick: () => setUse(r, val) }, label))));
      }), rows.length ? null : h('p.muted', { style: { padding: '14px' } }, 'No service matches. Try fewer words, or All workstreams.')));
}

function reviewStep(ctx, reqMissing, unnamed, marked, go) {
  const { store } = ctx;
  const n = store.names;
  const office = officeName(store);
  const logo = safeLogo(store.src.getSetting('logo'));
  const officeIn = h('input', { type: 'text', value: office, style: inp() });
  const clsIn = h('input', { type: 'text', value: classLine(store), placeholder: 'e.g. Confidential', style: inp() });
  clsIn.addEventListener('change', async () => { await store.src.setSetting('classification', clsIn.value.trim()); toast(clsIn.value.trim() ? 'Classification line saved' : 'No classification line on packs'); });
  officeIn.addEventListener('change', async () => { await store.src.setSetting('office-name', officeIn.value.trim()); toast('Office name saved'); });
  const logoIn = h('input', { type: 'file', accept: 'image/png,image/jpeg' });
  logoIn.addEventListener('change', async () => {
    const f = logoIn.files[0];
    if (!f) return;
    try { await store.src.setSetting('logo', await readLogo(f)); toast('Logo saved with the workbook'); ctx.rerender(); }
    catch (e) { toast(e.message, true); logoIn.value = ''; }
  });
  const item = (ok, title, sub, step, q) => h('div', { style: { display: 'flex', gap: '10px', padding: '8px 0', borderTop: '1px solid var(--line-soft)', alignItems: 'flex-start' } },
    h('span', { style: { fontWeight: 700, color: ok ? 'var(--g-fg)' : 'var(--a-fg)', width: '16px' } }, ok ? '✓' : '!'),
    h('div', { style: { flex: '1 1 auto' } }, h('div', { style: { fontWeight: 600 } }, title), h('div.small.muted', sub)),
    step != null && !ok ? h('button.link-btn', { type: 'button', onclick: () => go(step, q) }, 'Fix') : null);
  return h('div.row-wrap',
    h('div.card', { style: { flex: '999 1 480px' } }, h('h2.cap', { style: { marginBottom: '6px' } }, 'Review'),
      item(!!(n.BuyerName && n.SellerName && n.CloseDate), 'The deal', `${n.SellerName || '?'} to ${n.BuyerName || '?'} · closing ${fmtDate(n.CloseDate) || 'not set'} · you are the ${String(n.Perspective || '?').toLowerCase()}`, 0, !n.CloseDate ? 'CloseDate' : !n.SellerName ? 'SellerName' : 'BuyerName'),
      item(!reqMissing.length, 'Required answers', reqMissing.length ? reqMissing.map((q) => q.q).slice(0, 4).join(' · ') + (reqMissing.length > 4 ? ` and ${reqMissing.length - 4} more` : '') : 'All given', reqMissing.length ? (STEPS.findIndex((s) => (s[2] || []).some((g) => ui.qs.find((x) => x.group === g)?.qs.some((q) => q.name === reqMissing[0].name))) || 0) : null, reqMissing.length ? reqMissing[0].name : null),
      item(!unnamed, 'People', unnamed ? `Name the ${team()} lead (the Hub owner)` : 'The Hub owner is named; other roles are optional', 4, 'lead'),
      item(marked > 0, 'Services', marked ? [`${plural(marked, 'service')} marked. `, h('button.link-btn', { type: 'button', onclick: () => ctx.go('register') }, 'Enter their monthly fees on the TSA register ›')] : 'No services marked yet', 5)),
    h('aside.panel', h('div.panel-head', h('span.panel-id', 'Shown on invoices and packs'), h('h2.panel-title', 'Your letterhead')),
      h('div.panel-body', fieldBox('Office name', officeIn), fieldBox('Classification line (packs, slides, executive summary)', clsIn),
        h('div.field', h('span.field-label', 'Logo (PNG or JPG, under 300 KB)'), logo ? h('img', { src: logo, alt: 'Current logo', style: { maxHeight: '56px', maxWidth: '220px', objectFit: 'contain' } }) : h('span.small.muted', 'No logo yet'), logoIn,
          logo ? h('button.link-btn', { type: 'button', style: { alignSelf: 'flex-start' }, onclick: async () => { await store.src.setSetting('logo', null); ctx.rerender(); } }, 'Remove logo') : null))));
}

function inp() { return { border: '1px solid var(--line-strong)', background: 'var(--input)', borderRadius: '6px', padding: '7px 9px', fontSize: '13px', width: '100%', minWidth: 0 }; }
