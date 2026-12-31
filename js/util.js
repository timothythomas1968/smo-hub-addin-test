// Small helpers: element builder, formatting, toasts. No libraries.

/** h('div.card', {onclick}, child, 'text', [more]) builds DOM safely (text is never parsed as HTML). */
/** US edition: every piece of text the screens draw goes through ed() here, so a screen cannot show UK spelling by leaving ed()
 *  out (Tim, 8 Dec 2026: "programme" on the Teams executive summary). Web and email addresses are left alone. */
const TEXT_ATTRS = new Set(['title', 'placeholder', 'aria-label']);
const usText = (s) => (US && typeof s === 'string' && !/:\/\/|@/.test(s) ? ed(s) : s);
export function h(sel, attrs, ...kids) {
  const [tag, ...cls] = sel.split('.');
  const el = document.createElement(tag || 'div');
  if (cls.length) el.className = cls.join(' ');
  if (attrs && (typeof attrs !== 'object' || attrs instanceof Node || Array.isArray(attrs))) { kids.unshift(attrs); attrs = null; }
  for (const [k, v] of Object.entries(attrs || {})) {
    if (v == null || v === false) continue;
    if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (k === 'class') el.className += (el.className ? ' ' : '') + v;
    else if (k === 'style' && typeof v === 'object') Object.assign(el.style, v);
    else if (k === 'value') el.value = v;
    else if (k === 'checked') el.checked = !!v;
    else el.setAttribute(k, v === true ? '' : (TEXT_ATTRS.has(k) ? usText(v) : v));
  }
  const add = (c) => {
    if (c == null || c === false) return;
    if (Array.isArray(c)) c.forEach(add);
    else el.appendChild(c instanceof Node ? c : document.createTextNode(usText(String(c))));
  };
  kids.forEach(add);
  return el;
}

export const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const EPOCH = Date.UTC(1899, 11, 30);

/** Excel serial date -> JS Date (UTC midnight). */
export function fromSerial(n) {
  if (n === '' || n == null || isNaN(n)) return null;
  return new Date(EPOCH + Math.round(Number(n)) * 86400000);
}
export function toSerial(d) { return Math.round((d.getTime() - EPOCH) / 86400000); }
export function isoToSerial(s) { const m = /^(\d{4})-(\d\d)-(\d\d)$/.exec(s || ''); return m ? toSerial(new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]))) : ''; }
export function serialToIso(n) { const d = fromSerial(n); return d ? d.toISOString().slice(0, 10) : ''; }

let US = false;
export function setEdition(e) { US = e === 'US'; }
export const isUS = () => US;

// The programme's own name for the team that runs it (SMO, IMO, PMO, Transition Office...), from the
// workbook's set-up answer TeamName (short form TeamShort). Screens say team() + ' lead', 'From the ' + team()...
// A workbook from before v0.11 has no answer; its own text says "SMO", so the panel keeps "SMO" for it.
let TEAM = 'SMO';
export function setTeam(names) {
  const short = String((names && names.TeamShort) || '').trim(), full = String((names && names.TeamName) || '').trim();
  if (short) TEAM = short;
  else if (full) { const m = /\(([^)]+)\)/.exec(full); TEAM = m ? m[1].trim() : full; }
  else TEAM = names && 'TeamName' in names && names.TeamName !== undefined && names.TeamName !== null ? ed('programme office') : 'SMO';
}
/** A US workbook spells Fortnightly "Every two weeks" (Tim, 10 Dec 2026): the code uses the UK value. */
export const fortnightly = (v) => (/^every two weeks$/i.test(String(v || '').trim()) ? 'Fortnightly' : v);
// The reporting cycle (Tim, 17 Nov 2026; brief 4.4b): a set-up answer, RepFreq (Monthly, Fortnightly or Weekly) with RepDay
// (Month-end or Last working day for monthly; a weekday for the others). Before v0.11 every Hub reported monthly.
let CYCLE = { freq: 'Monthly', day: 'Month-end' };
export function setCycle(names) {
  const f = fortnightly(String((names && names.RepFreq) || '').trim());
  CYCLE = { freq: /^(Weekly|Fortnightly)$/.test(f) ? f : 'Monthly', day: String((names && names.RepDay) || '').trim() || (f === 'Weekly' || f === 'Fortnightly' ? 'Friday' : 'Month-end') };
}
/** 'month', 'fortnight' or 'week': for wording such as `this ${unit()}`. */
export const unit = () => ({ Weekly: 'week', Fortnightly: 'fortnight' }[CYCLE.freq] || 'month');
export const monthly = () => CYCLE.freq === 'Monthly';
/** The reporting period a date reports on, for titles: "Oct 2026" when monthly, else "week to 9 Oct 2026". */
/** An address an email can go to (one address, no list). */
export const okEmail = (s) => /^[^\s@,;:<>()"?]+@[^\s@,;:<>()"?.]+(\.[^\s@,;:<>()"?.]+)+$/.test(String(s || '').trim()) && !/^\.|\.\.|\.@/.test(String(s).trim());
export const periodLabel = (rd) => (monthly() ? fmtMonth(rd) : `${unit()} to ${fmtDate(rd)}`);
/** When the workstream reports are wanted: two days before the reporting period ends, or the Friday before when that is a weekend (Tim, 23 Dec 2026). */
export function reportsDue(rd) { const d = Number(rd) - 2, w = fromSerial(d).getUTCDay(); return d - (w === 6 ? 1 : w === 0 ? 2 : 0); }
/** When to ask for them: a week before the period ends; for a weekly report, the first working day of the week (Tim, 23 Dec 2026). The Home sheet's
 *  workflow has the same rule (ASK_ in polish_part.py). */
export function reportsAsk(rd) { if (CYCLE.freq !== 'Weekly') return Number(rd) - 7; const d = Number(rd) - 6, w = fromSerial(d).getUTCDay(); return d + (w === 6 ? 2 : w === 0 ? 1 : 0); }
/** The request in the emails to leads: the period and the date, or, once that date has gone, that the report is still wanted. */
export function askReport(what, rd, today) {
  const due = reportsDue(rd), day = WEEKDAYS[(fromSerial(due).getUTCDay() + 6) % 7], per = `${monthly() ? '' : 'the '}${periodLabel(rd)}`;
  return today > due ? `Please send ${what} for ${per} as soon as you can. It was due on ${fmtDate(due)}.` : `Please send ${what} for ${per} by ${day}, ${fmtDate(due)}.`;
}
const WEEKDAYS = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'];
/** The first day of the reporting period that ends on `rd` (a month, a fortnight or a week). */
export function periodStart(rd) {
  const RD = Number(rd) || 0;
  if (!RD) return 0;
  if (monthly()) { const d = fromSerial(RD); return toSerial(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), 1))); }
  return RD - (CYCLE.freq === 'Weekly' ? 6 : 13);
}
/** The reporting dates around `from` (Excel serials), stepping by the cycle: n before and n after. */
export function reportingDates(from, n = 6) {
  const d0 = Number(from) || 0;
  if (!d0) return [];
  const out = [];
  if (monthly()) {
    const base = fromSerial(d0);
    for (let k = -n; k <= n; k++) {
      let e = toSerial(new Date(Date.UTC(base.getUTCFullYear(), base.getUTCMonth() + k + 1, 0)));
      if (/working/i.test(CYCLE.day)) { while (((e - 1) % 7) === 0 || ((e - 1) % 7) === 6) e--; }
      out.push(e);
    }
    return out;
  }
  const step = CYCLE.freq === 'Weekly' ? 7 : 14, wd = Math.max(0, WEEKDAYS.indexOf(CYCLE.day));   // 0 = Monday
  const mon0 = (d) => (d - 2 + 7) % 7;   // serial -> 0 = Monday
  let first = d0 + ((wd - mon0(d0) + 7) % 7);   // the reporting day on or after `from`
  for (let k = -n; k <= n; k++) out.push(first + k * step);
  return out;
}

/** Today, as an Excel serial: the workbook's Today name (pinned in the DEMO), else the computer's date.
 *  Live alerts (overdue, due soon, closing soon) measure against this; reports measure against RD. */
export function asOf(names) {
  const t = Number(names && names.Today);
  return t > 0 ? Math.floor(t) : realToday();
}
/** The Excel serial of a moment's date where the reader is (not in UTC: at 6 pm in Chicago it is already tomorrow in UTC,
 *  and the leads' page showed "Published" a day ahead; Tim, 8 Dec 2026). */
export const localSerial = (d = new Date()) => Math.floor(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) / 864e5 + 25569);
export const realToday = () => localSerial();
export const team = () => TEAM;
/** "the SMO", "the programme office": an abbreviation keeps its capitals; a phrase is lower case after "the". */
export const theTeam = () => (/^[A-Z]{2,5}$/.test(TEAM) ? 'the ' + TEAM : 'the ' + TEAM.charAt(0).toLowerCase() + TEAM.slice(1));

// UK -> US spelling. The same list, in the same order, as GLOSS in workbook/builder/hub3_a.py:
// keep the two in step, because the US workbook's own column names and dropdown values go through it too.
export const GLOSS = [['Fortnightly', 'Every two weeks'], ['fortnightly', 'every two weeks'], ['Fortnight', 'Two-week period'], ['fortnight', 'two-week period'],
  ['programme', 'program'], ['Programme', 'Program'], ['organisation', 'organization'], ['Organisation', 'Organization'],
  ['Operationalisation', 'Operationalization'], ['operationalisation', 'operationalization'], ['prioritis', 'prioritiz'],
  ['colour', 'color'], ['Colour', 'Color'], ['behaviour', 'behavior'], ['centre', 'center'], ['licence', 'license'], ['Licence', 'License'],
  ['authoris', 'authoriz'], ['summaris', 'summariz'], ['recognis', 'recogniz'], ['cancelled', 'canceled'], ['Cancelled', 'Canceled'],
  ['judgement', 'judgment'], ['catalogue', 'catalog'], ['customis', 'customiz'], ['Customis', 'Customiz'], ['CUSTOMIS', 'CUSTOMIZ'], ['Authoris', 'Authoriz'], ['enquir', 'inquir'], ['Enquir', 'Inquir'], ['cheque', 'check'], ['Cheque', 'Check'],
  ['optimis', 'optimiz'], ['Optimis', 'Optimiz'], ['modelling', 'modeling'], ['Modelling', 'Modeling'], ['travelling', 'traveling'], ['traveller', 'traveler']];
// Whole words only, so "ticket" and "sticky" are left alone. Same as GLOSS_WORDS in hub3_a.py.
export const GLOSS_WORDS = { tick: 'check', ticks: 'checks', ticked: 'checked', ticking: 'checking', untick: 'uncheck', unticked: 'unchecked',
  grey: 'gray', greyed: 'grayed', greys: 'grays' };
for (const [a, b] of Object.entries(GLOSS_WORDS)) GLOSS_WORDS[a[0].toUpperCase() + a.slice(1)] = b[0].toUpperCase() + b.slice(1);
const WORDS_RE = new RegExp('\\b(' + Object.keys(GLOSS_WORDS).join('|') + ')\\b', 'g');
/** The add-in's own text in the workbook's edition, like ed() in the builder. UK text is returned as it is. */
export function ed(s, us = US) {
  if (!us || typeof s !== 'string' || s.startsWith('=')) return s;
  for (const [a, b] of GLOSS) s = s.split(a).join(b);
  return s.replace(WORDS_RE, (w) => GLOSS_WORDS[w]);
}
/** Example dates written into fixed text ("1 Mar 2026"), in the US edition's style. */
export const usDates = (s) => (US && typeof s === 'string' ? s.replace(/\b(\d{1,2}) (Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec) (\d{4})\b/g, '$2 $1, $3') : s);
export function fmtDate(n, short) {
  const d = fromSerial(n);
  if (!d) return '';
  const day = d.getUTCDate(), mon = MONTHS[d.getUTCMonth()], yr = d.getUTCFullYear();
  if (short) return US ? `${mon} ${day}` : `${day} ${mon}`;
  return US ? `${mon} ${day}, ${yr}` : `${day} ${mon} ${yr}`;
}
export function fmtMonth(n) { const d = fromSerial(n); return d ? `${MONTHS[d.getUTCMonth()]} ${d.getUTCFullYear()}` : ''; }
export function fmtMoney(n, sym) {
  if (n === '' || n == null || isNaN(n)) return '';
  const v = Number(n);
  return (v < 0 ? '−' : '') + (sym || '') + Math.abs(Math.round(v)).toLocaleString(US ? 'en-US' : 'en-GB');
}
export function fmtNum(n) { return n === '' || n == null ? '' : Number(n).toLocaleString(US ? 'en-US' : 'en-GB'); }
/** A labelled field. The control sits beside its label, not inside it: a <select> inside a <label> closes as soon as
 *  it opens in Edge's engine (WebView2), so the user has to hold the mouse button down (Tim's evaluation, 5 Nov 2026). */
let fid = 0;
export function fieldBox(label, el, attrs) {
  const ctl = el && el.matches && el.matches('input,select,textarea') ? el : el && el.querySelector ? el.querySelector('input,select,textarea') : null;
  if (ctl && !ctl.id) ctl.id = 'fb' + (++fid);
  return h('div.field', attrs || null, h('label.field-label', { for: ctl ? ctl.id : null }, label), el);
}
/** Read a typed date in either edition's style: 1 Mar 2026, Mar 1, 2026, 1/3/2026 (UK) or 3/1/2026 (US), 2026-03-01. */
export function parseDate(text) {
  const t = String(text || '').trim().replace(/\s+/g, ' ');
  if (!t) return '';
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(t);
  if (m) return mk(+m[1], +m[2], +m[3]);
  const mon = (x) => MONTHS.findIndex((k) => k.toLowerCase() === String(x).slice(0, 3).toLowerCase()) + 1;
  const yr = (y) => (y.length === 2 ? 2000 + +y : +y);
  m = /^(\d{1,2})(?:st|nd|rd|th)? ([A-Za-z]{3,9})\.?,? (\d{2}|\d{4})$/.exec(t);
  if (m && mon(m[2])) return mk(yr(m[3]), mon(m[2]), +m[1]);
  m = /^([A-Za-z]{3,9})\.? (\d{1,2})(?:st|nd|rd|th)?,? (\d{2}|\d{4})$/.exec(t);
  if (m && mon(m[1])) return mk(yr(m[3]), mon(m[1]), +m[2]);
  m = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2}|\d{4})$/.exec(t);
  if (m) return US ? mk(yr(m[3]), +m[1], +m[2]) : mk(yr(m[3]), +m[2], +m[1]);
  return null;
  function mk(y, mo, d) { if (y < 1990 || y > 2100) return null; const dt = new Date(Date.UTC(y, mo - 1, d)); return dt.getUTCMonth() === mo - 1 && dt.getUTCDate() === d ? toSerial(dt) : null; }
}

/** A date box in the workbook's edition (1 Mar 2026 or Mar 1, 2026), not the computer's locale (evaluation E5).
 *  Typed, or picked from the calendar button. Its .value is ISO (yyyy-mm-dd) like <input type=date>, so callers
 *  read it the same way; 'input' and 'change' events bubble from the text box. */
export function dateBox(serial, attrs = {}) {
  const { style, ...rest } = attrs;
  const txt = h('input', { type: 'text', inputmode: 'text', autocomplete: 'off', placeholder: US ? 'e.g. Mar 1, 2026' : 'e.g. 1 Mar 2026', value: serial ? fmtDate(serial) : '', style: style || null, ...rest });
  const pick = h('input', { type: 'date', tabindex: '-1', 'aria-hidden': 'true', value: serialToIso(serial) });
  const btn = h('button.date-pick', { type: 'button', title: 'Pick from a calendar', 'aria-label': 'Pick from a calendar' }, '▾');
  const box = h('span.date-box', txt, btn, pick);
  let cur = serial ? Number(serial) : '';
  const show = () => { txt.value = cur ? fmtDate(cur) : ''; txt.classList.remove('bad'); txt.title = ''; };
  txt.addEventListener('input', () => {
    const v = parseDate(txt.value);
    if (v === null) { txt.classList.add('bad'); txt.title = US ? 'Type a date like Mar 1, 2026' : 'Type a date like 1 Mar 2026'; return; }
    txt.classList.remove('bad'); txt.title = ''; cur = v;
  });
  txt.addEventListener('blur', () => { if (parseDate(txt.value) !== null) show(); });
  // The browser's own calendar can't open inside another site's frame (a Teams tab: Tim, 4 Dec 2026), so there, or wherever
  // it refuses, the page draws its own.
  const setIso = (iso) => { cur = isoToSerial(iso); show(); txt.dispatchEvent(new Event('input', { bubbles: true })); txt.dispatchEvent(new Event('change', { bubbles: true })); };
  btn.addEventListener('click', () => {
    pick.value = serialToIso(cur);
    if (inForeignFrame() || !pick.showPicker) { miniCalendar(btn, serialToIso(cur), setIso); return; }
    try { pick.showPicker(); } catch (e) { miniCalendar(btn, serialToIso(cur), setIso); }
  });
  pick.addEventListener('change', () => setIso(pick.value));
  Object.defineProperty(box, 'value', { get: () => serialToIso(cur), set: (v) => { cur = isoToSerial(v); show(); } });
  Object.defineProperty(box, 'bad', { get: () => txt.classList.contains('bad') });   // the text can't be read: .value is still the last good date
  Object.defineProperty(box, 'typed', { get: () => txt.value });
  box.focus = () => txt.focus();
  return box;
}

/** Keep the splash on top while the app rebuilds the page under it, then fade it out with endSplash(). */
export function keepSplash() {
  const s = document.getElementById('splash');
  if (!s || s.__kept) return;
  s.__kept = true; window.__tsSplash = s;
  const mo = new MutationObserver(() => { if (!s.isConnected && !s.dataset.gone) document.body.appendChild(s); });
  mo.observe(document.body, { childList: true });
  s.__mo = mo;
  setTimeout(endSplash, 12000);   // never stays up if something goes wrong
}
export function endSplash() {
  const s = window.__tsSplash || document.getElementById('splash');
  if (!s || s.dataset.gone) return;
  const wait = Math.max(0, 600 - performance.now());
  setTimeout(() => { s.dataset.gone = '1'; if (s.__mo) s.__mo.disconnect(); s.classList.add('gone'); setTimeout(() => s.remove(), 350); }, wait);
}

/** True inside a frame from another site (a Teams tab, Excel on the web), where the browser's own pickers may not open. */
export function inForeignFrame() { try { if (window.self === window.top) return false; void window.top.location.href; return false; } catch (e) { return true; } }

/** A small calendar under `anchor`; calls done(iso) with the day picked. */
export function miniCalendar(anchor, iso, done) {
  document.querySelector('.mini-cal')?.remove();
  const today = new Date(), start = /^\d{4}-\d\d-\d\d$/.test(iso || '') ? new Date(iso + 'T00:00:00Z') : new Date(Date.UTC(today.getFullYear(), today.getMonth(), today.getDate()));
  let y = start.getUTCFullYear(), m = start.getUTCMonth();
  const first = US ? 0 : 1;   // weeks start on Sunday in the US edition, Monday in the UK
  const days = US ? ['Su', 'Mo', 'Tu', 'We', 'Th', 'Fr', 'Sa'] : ['Mo', 'Tu', 'We', 'Th', 'Fr', 'Sa', 'Su'];
  const pad = (n) => String(n).padStart(2, '0');
  const cal = h('div.mini-cal', { role: 'dialog', 'aria-label': 'Pick a date' });
  const close = () => { cal.remove(); document.removeEventListener('mousedown', away, true); document.removeEventListener('keydown', esc, true); };
  const away = (e) => { if (!cal.contains(e.target) && e.target !== anchor) close(); };
  const esc = (e) => { if (e.key === 'Escape') { e.preventDefault(); close(); anchor.focus(); } };
  const draw = () => {
    const lead = (new Date(Date.UTC(y, m, 1)).getUTCDay() - first + 7) % 7, n = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
    const cells = [];
    for (let i = 0; i < lead; i++) cells.push(h('span'));
    for (let d = 1; d <= n; d++) {
      const key = `${y}-${pad(m + 1)}-${pad(d)}`;
      cells.push(h('button', { type: 'button', class: key === iso ? 'on' : null, onclick: () => { close(); done(key); } }, String(d)));
    }
    cal.replaceChildren(
      h('div.mini-cal-head',
        h('button', { type: 'button', 'aria-label': 'Previous month', onclick: () => { m--; if (m < 0) { m = 11; y--; } draw(); } }, '‹'),
        h('b', `${MONTHS[m]} ${y}`),
        h('button', { type: 'button', 'aria-label': 'Next month', onclick: () => { m++; if (m > 11) { m = 0; y++; } draw(); } }, '›')),
      h('div.mini-cal-grid', days.map((d) => h('span.dow', d)), cells));
  };
  draw();
  document.body.appendChild(cal);
  const r = anchor.getBoundingClientRect(), w = 238;
  cal.style.left = Math.max(8, Math.min(r.right - w, window.innerWidth - w - 8)) + 'px';
  const below = r.bottom + 4, hgt = cal.offsetHeight || 250;
  cal.style.top = (below + hgt > window.innerHeight - 8 && r.top - hgt - 4 > 8 ? r.top - hgt - 4 : below) + 'px';
  setTimeout(() => { document.addEventListener('mousedown', away, true); document.addEventListener('keydown', esc, true); }, 0);
  (cal.querySelector('button.on') || cal.querySelector('.mini-cal-grid button'))?.focus();
}

/** An unreadable date is never saved as the last good one (C1-104, P1-158, X1-120, XF-050, P3-020): the box says so, and the button
 *  that would save it is stopped until the date is put right or cleared. */
export function blockBadDate(scope) {
  const bad = [...((scope || document).querySelectorAll('.date-box input.bad'))].find((x) => x.offsetParent !== null);
  if (!bad) return false;
  toast(dateProblem(bad.value), true);
  bad.focus();
  return true;
}
/** Why a typed date was not taken: a readable date outside 1990 to 2100 says so (N-R4-06). */
export function dateProblem(text) {
  const y = /\b(\d{4})\b/.exec(String(text)), n = y && Number(y[1]);
  if (n && (n < 1990 || n > 2100) && parseDate(String(text).replace(y[1], n % 4 ? '2027' : '2028'))) return `"${text}" is outside the years the Hub takes (1990 to 2100). Check the year.`;
  return `"${text}" is not a date the Hub can read. ${US ? 'Type a date like Mar 1, 2026' : 'Type a date like 1 Mar 2026'}.`;
}
/** A number outside what its box allows (its min, max and whole-number step) stops the save and says so (XF-052, P2-069). */
export function blockBadNumber(scope) {
  const bad = [...((scope || document).querySelectorAll('input[type=number]'))].find((x) => x.offsetParent !== null && x.value !== '' && ((x.min !== '' && Number(x.value) < Number(x.min)) || (x.max !== '' && Number(x.value) > Number(x.max)) || (x.step === '1' && !Number.isInteger(Number(x.value)))));
  if (!bad) return false;
  const lab = bad.getAttribute('aria-label') || (bad.closest('.field') && bad.closest('.field').querySelector('.field-label') || {}).textContent || '';
  const want = bad.min !== '' && bad.max !== '' ? `between ${bad.min} and ${bad.max}` : bad.min !== '' ? `${bad.min} or more` : bad.max !== '' ? `${bad.max} or less` : '';
  toast(`${lab ? lab.replace(/\s*\*?$/, '') + ': ' : ''}${bad.value} can't be right. Type ${bad.step === '1' ? 'a whole number' : 'a number'}${want ? ' ' + want : ''}, or clear the box.`, true);
  bad.focus(); return true;
}
/** Shared guards, installed once by the panel and the leads' page. */
export function installGuards() {
  if (window.__tsGuards) return; window.__tsGuards = true;
  document.addEventListener('click', (e) => {
    const t = e.target && e.target.closest ? e.target : null; if (!t) return;
    if (t.closest('.pick-pop') || (t.matches('select') && t.closest('tr.pick'))) return;   // choosing from a drop-down: its change is what counts
    const btn = t.closest('button.btn');
    if (btn && (btn.classList.contains('btn-primary') || /^(Save|Send|Add|Set|Approve|Reject|Apply|Raise)\b/.test(btn.textContent)) && [blockBadDate, blockBadNumber].some((f) => f(btn.closest('.modal, .panel') || document.getElementById('main') || document))) { e.preventDefault(); e.stopImmediatePropagation(); return; }
    if (btn && btn.classList.contains('btn-primary') && /^(Save|Add)\b/.test(btn.textContent)) { const p = btn.closest('.panel, [data-form]'); if (p) p.__sent = true; }
    // unsaved edits: leaving by another row, a filter, Add or the menu asks first (XF-083, P1-138)
    // One rule for every form (0.17.4): typing in a [data-form] or a .panel form is asked about before any button or link outside it,
    // whatever that button does. New screens only need data-form on the box that holds the form.
    const typedIn = [...new Set(unsaved().map((x) => x.closest('[data-form], .panel')).filter(Boolean))];
    const away = typedIn.length && !typedIn.some((s) => s.contains(t)) ? t.closest('button, a[href], [role=tab], .plan-row') : null;
    const outside = away && !away.closest('.pick-pop, .top-date, .icon-btn, .toast, .nav-group, .skip-link, .to-list, .mini-cal, .hint-wide, summary') ? away : null;
    const dim = t.matches('.drawer-back') && unsaved().length ? t : null;   // the dimmed area beside a drawer closes it
    const leave = outside || dim || t.closest('.nav-item, tr.pick, .item-main, .fchip, .tab, .drawer-x, .filters input, .filters label, input.search, .drill, [data-leaves]') || (btn && /^\+ /.test(btn.textContent) ? btn : null);
    if (leave && !leave.__go && !leave.closest('[data-stays]') && !leave.matches('.panel .tab') && !document.querySelector('.modal-back')) {
      if (dim || unsaved(leave).length) { e.preventDefault(); e.stopImmediatePropagation(); askLeave(leave); return; }
    }
    if (t.closest('.panel:not(.drawer), .card') && document.querySelector('.to-list')) { window.__toList = true; }
    if (window.__toList) [200, 600, 1200].forEach((ms) => setTimeout(() => addToList(), ms));
    if (t.closest('tr.pick, .item-main') || (btn && /^\+ /.test(btn.textContent))) setTimeout(revealPanel, 150);
  }, true);
  document.addEventListener('focusin', (e) => { const x = e.target; if (x.closest && x.closest('[data-form]') && x.value !== undefined && x.__v0 === undefined) x.__v0 = x.value; }, true);
  document.addEventListener('input', (e) => {
    const x = e.target; if (!x.closest || x.matches('[type=checkbox], [type=radio], [type=file], [type=search]')) return;
    const f = x.closest('[data-form]'), pn = x.closest('.panel, [data-form]'); if (pn) pn.__sent = false;   // typed again after Save
    if (f && [...f.querySelectorAll('input, select, textarea')].some((y) => (y === x && y.__v0 === undefined) || (y.__v0 !== undefined && y.value !== y.__v0))) f.setAttribute('data-unsaved', '1');
    else if (f && f.getAttribute('data-unsaved') === '1') f.removeAttribute('data-unsaved');   // typed back to what it was
    const m = x.closest('.modal-back'); if (m && x.matches('textarea, input[type=text], input:not([type])') && !x.closest('.date-box')) m.__typed = x.value.trim() !== '';
  }, true);
  // a window with typing in it asks before Escape or a click beside it closes it; Escape also closes one the cursor is not in
  const top = () => [...document.querySelectorAll('body > .modal-back')].pop();
  const askWindow = (m) => askLeave({ click() { if (m.__cancel) m.__cancel.click(); else m.remove(); } }, null, 'If you close this window, what you typed in it is lost.');
  document.addEventListener('click', (e) => { const m = top(); if (m && e.target === m && m.__typed) { e.preventDefault(); e.stopImmediatePropagation(); askWindow(m); } }, true);
  document.addEventListener('keydown', (e) => {
    const m = e.key === 'Escape' ? top() : null; if (!m || document.querySelector('.mini-cal')) return;
    if (m.__typed) { e.preventDefault(); e.stopImmediatePropagation(); askWindow(m); return; }
    if (!m.contains(document.activeElement)) { const b = [...m.querySelectorAll('button')].find((x) => /^(Cancel|Close|× Close|Keep)/.test(x.textContent.trim())); if (b) { e.stopImmediatePropagation(); b.click(); } }
  }, true);
  // typing in a search box redraws the list and the details: ask first there too (N-R5-02)
  document.addEventListener('input', (e) => {
    const s = e.target; if (!s.matches || !s.matches('input.search, .filters input[type=search]') || s.closest('[data-stays]') || s.__go || document.querySelector('.modal-back')) return;
    if (!unsaved().length) { s.__was = s.value; return; }
    e.stopImmediatePropagation(); const want = s.value; s.value = s.__was || '';
    s.__go = true; s.click = () => { delete s.click; s.value = want; s.dispatchEvent(new Event('input', { bubbles: true })); s.__go = false; }; askLeave(s, () => { delete s.click; s.__go = false; });
  }, true);
  // a drop-down that filters the list redraws the details: ask first, and put the old choice back meanwhile (XF-025)
  // so does a drop-down in a list row that saves at once (Status on the Day 1 and First 100 days plans, 0.17.4 re-test)
  const isFilter = (s) => s && s.matches && s.matches('select.search, .filters select, tr.pick select') && !s.closest('.panel, [data-form]');
  ['focusin', 'mousedown'].forEach((ev) => document.addEventListener(ev, (e) => { if (isFilter(e.target)) e.target.__was = e.target.value; if (e.target.closest && e.target.closest('.panel .field, [data-unsaved]')) lastField = e.target; }, true));
  document.addEventListener('change', (e) => {
    const s = e.target; if (!isFilter(s) || s.__go || document.querySelector('.modal-back') || !unsaved().length) return;
    e.stopImmediatePropagation(); const want = s.value; s.value = s.__was || '';
    s.click = () => { delete s.click; s.value = want; s.dispatchEvent(new Event('change', { bubbles: true })); }; askLeave(s, () => { delete s.click; });
  }, true);
  // keyboard use (X1-113): Enter or space opens a plan row, focus stays with the chosen row, and Tab stays inside an open dialog
  // a problem message stays until it is read, but not over the button of someone who is already putting it right
  ['input', 'change'].forEach((ev) => document.addEventListener(ev, () => document.querySelectorAll('.toast.err').forEach((x) => { if (Date.now() - (x.__at || 0) > 100) x.remove(); }), true));
  document.addEventListener('keydown', (e) => {
    const row = e.target.closest && e.target.closest('tr.pick, .plan-row');
    if (row && row === e.target && (e.key === 'Enter' || (e.key === ' ' && row.classList.contains('plan-row')))) {
      const plan = row.classList.contains('plan-row'), key = plan ? row.getAttribute('data-act') : '';
      if (plan) { e.preventDefault(); row.click(); }
      setTimeout(() => { const n = plan ? document.querySelector(`.plan-row[data-act="${CSS.escape(key || '')}"]`) : document.querySelector('tr.pick.sel'); if (n && document.activeElement === document.body) n.focus({ preventScroll: true }); }, 250);
    }
    if (e.key === 'Tab') {
      const m = [...document.querySelectorAll('.modal')].pop() || document.querySelector('.drawer'); if (!m || document.activeElement.closest('.mini-cal')) return;
      const f = [...m.querySelectorAll('button, input, select, textarea, a[href], [tabindex="0"]')].filter((x) => !x.disabled && x.tabIndex >= 0 && x.offsetParent !== null); if (!f.length) return;
      const i = f.indexOf(document.activeElement);
      if (i < 0 || (e.shiftKey && i === 0) || (!e.shiftKey && i === f.length - 1)) { e.preventDefault(); f[e.shiftKey ? f.length - 1 : 0].focus(); }
    }
  }, true);
}
/** What has been typed on this screen and not saved. */
export const unsaved = (not) => [...document.querySelectorAll('.panel .field.dirty, [data-unsaved]')].filter((x) => x.isConnected && !(not && x.contains(not)) && !beingSaved(x));
/** Save has been pressed on this form and the save is still running: what was typed is on its way, so leaving loses nothing. */
const beingSaved = (x) => { const p = window.__tsSaving > 0 && x.closest('.panel, [data-form]'); return !!(p && p.__sent); };
/** A yes or no question: resolves true for yes. */
export function askYes(title, text, yes, no = 'Cancel', safe = false) {   // safe: the keyboard starts on the answer that changes nothing
  return new Promise((ok) => {
    const from = document.activeElement, end = (v) => { back.remove(); if (from && from.isConnected) from.focus(); ok(v); };
    const back = h('div.modal-back', h('div.modal', { role: 'dialog', 'aria-modal': 'true', 'aria-label': title }, h('h2', title), h('p', text),
      h('div', { style: { display: 'flex', gap: '8px', justifyContent: 'flex-end' } }, h('button.btn', { type: 'button', onclick: () => end(false) }, no), h('button.btn.btn-primary', { type: 'button', onclick: () => end(true) }, yes))));
    back.addEventListener('keydown', (e) => { if (e.key === 'Escape') end(false); });
    document.body.appendChild(back); back.querySelector(safe ? '.btn:not(.btn-primary)' : '.btn-primary').focus();
  });
}
/** Redraw without losing the user's place: the box being typed in (with what is typed), the scroll of the page and of its lists. */
const placeKey = (x) => { const own = x.closest('[data-key]'), lab = x.getAttribute('aria-label') || (x.closest('label') && x.closest('label').firstChild ? x.closest('label').firstChild.textContent : '') || x.placeholder || (x.type === 'checkbox' ? '' : x.textContent) || ''; return [own ? own.getAttribute('data-key') : '', x.tagName, x.type || '', x.id || '', lab].join('|'); };
const FIELDS = 'input, textarea, select, button';
export async function keepPlace(draw) {
  const ys = [...document.querySelectorAll('[data-scroll]')].map((x) => [x.getAttribute('data-scroll'), x.scrollTop]), main = document.getElementById('main'), my = main ? main.scrollTop : 0, wy = window.scrollY;
  keepPlace.at = null;
  await draw();
  const a = keepPlace.at; keepPlace.at = null;
  ys.forEach(([k, y]) => { const n = document.querySelector(`[data-scroll="${k}"]`); if (n) n.scrollTop = y; });
  if (main) { const m = document.getElementById('main'); if (m) m.scrollTop = my; } window.scrollTo(0, wy);
  if (!a || (document.activeElement && document.activeElement !== document.body)) return;
  const n = [...document.querySelectorAll(FIELDS)].filter((x) => placeKey(x) === a.key)[a.i]; if (!n) return;
  n.focus({ preventScroll: true });
  if (a.text && n.value !== a.value) {
    n.value = a.value; let sent = false;   // typed while the page was redrawing: saved when the box is left, as usual
    n.addEventListener('change', () => { sent = true; }); n.addEventListener('blur', () => { if (!sent) n.dispatchEvent(new Event('change', { bubbles: true })); });
  }
  if (a.text) try { n.setSelectionRange(a.s, a.e); } catch (e) { /* not a text box */ }
}
/** Remember the box in use, just before the page is replaced (called by the shells' render). */
export function markPlace() {
  const x = document.activeElement; if (!x || !x.matches || !x.matches(FIELDS)) return;
  const key = placeKey(x), text = x.matches('textarea, input[type=text], input[type=search], input:not([type])');
  keepPlace.at = { key, i: [...document.querySelectorAll(FIELDS)].filter((y) => placeKey(y) === key).indexOf(x), text, value: x.value, s: x.selectionStart, e: x.selectionEnd };
}
/** Drop what was typed and not saved. */
export function discardTyped() { document.querySelectorAll('.field.dirty').forEach((x) => x.classList.remove('dirty')); document.querySelectorAll('[data-unsaved]').forEach((x) => x.removeAttribute('data-unsaved')); document.dispatchEvent(new Event('ts-discard')); }
/** The unsaved-changes question for a step that is not a click: resolves true for "Leave without saving". */
export function askUnsaved(why) {
  return new Promise((ok) => askLeave({ click() { ok(true); } }, () => ok(false), why));
}
let lastField = null;   // the box last typed in, to go back to
function askLeave(leave, stay, why) {
  const keep = () => { back.remove(); if (stay) stay(); if (lastField && lastField.isConnected) lastField.focus({ preventScroll: true }); };
  const back = h('div.modal-back', h('div.modal', { role: 'dialog', 'aria-modal': 'true', 'aria-label': 'Unsaved changes' }, h('h2', 'You have unsaved changes'),
    h('p', (why || 'If you go on, what you typed here is lost.') + ' To keep it, choose Keep editing, then Save.'),
    h('div', { style: { display: 'flex', gap: '8px', justifyContent: 'flex-end' } },
      h('button.btn', { type: 'button', onclick: () => { back.remove(); discardTyped(); document.querySelectorAll('.toast.err').forEach((x) => x.remove()); leave.__go = true; if (leave.focus) leave.focus(); leave.click(); leave.__go = false; } }, 'Leave without saving'),
      h('button.btn.btn-primary', { type: 'button', onclick: keep }, 'Keep editing'))));
  back.addEventListener('keydown', (e) => { if (e.key === 'Escape') { e.stopPropagation(); keep(); } });
  document.body.appendChild(back); back.querySelector('.btn-primary').focus();
}
/** The way back to the list stays there when the details are redrawn (N-R6-04). */
function addToList() {
  const ri = document.querySelector('#main .ri-list'), p = ri ? ri.nextElementSibling : document.querySelector('#main .panel:not(.drawer), .page .panel:not(.drawer)'), list = p && p.previousElementSibling; if (!list || p.querySelector('.loading') || p.querySelector('.to-list')) return;
  if (p.getBoundingClientRect().top < list.getBoundingClientRect().bottom - 4) return;   // side by side
  p.prepend(h('button.link-btn.to-list', { type: 'button', style: { alignSelf: 'flex-start', padding: '10px 16px 0' }, onclick: () => list.scrollIntoView({ block: 'start', behavior: 'smooth' }) }, '↑ Back to the list'));
}
/** In a narrow panel the details open under the list: bring them into view, with a way back (X1-117, XF-040, XF-118). */
export function revealPanel() {
  const p = document.querySelector('#main .panel:not(.drawer), .page .panel:not(.drawer)'); if (!p) return;
  const list = p.previousElementSibling; if (!list) return;
  const r = p.getBoundingClientRect(), l = list.getBoundingClientRect();
  if (r.top < l.bottom - 4) return;   // side by side
  if (!p.querySelector('.to-list')) p.prepend(h('button.link-btn.to-list', { type: 'button', style: { alignSelf: 'flex-start', padding: '10px 16px 0' }, onclick: () => list.scrollIntoView({ block: 'start', behavior: 'smooth' }) }, '↑ Back to the list'));
  p.scrollIntoView({ block: 'start', behavior: 'smooth' });
}

/** The office's name on invoices and packs: the one typed on Your letterhead, else the team's name from set-up (STB-005). */
export function officeName(store) {
  const own = store.src.getSetting('office-name'); if (own) return own;
  const t = String((store.names && store.names.TeamName) || '').replace(/\s*\([^)]*\)\s*$/, '').trim();
  return t || ed('Programme office');
}

export const plural = (n, one, many) => `${n} ${n === 1 ? one : (many || one + 's')}`;

let toastTimer;
/** A person's name for comparing: capitals and spaces of any kind don't matter. */
export const plainName = (s) => String(s || '').replace(/\s+/g, ' ').trim().toLowerCase();

// Something that looks wrong but may be right: the message shows once, and doing the same again goes ahead (Tim, 26 and 30 Dec 2026: warnings that can
// be accepted, never refusals). Use a plain toast and return only where the Hub can't work without it.
let asked = null;
export function sure(msg) {
  if (asked && asked.msg === msg && Date.now() - asked.at < 120000) { asked = null; return true; }
  asked = { msg, at: Date.now() };
  toast(`${msg} If it is right as it is, do the same again to carry on.`, true); return false;
}

export function toast(msg, err, action) {
  document.querySelectorAll('.toast').forEach((t) => t.remove());
  // Long enough to read (Tim, 15 Dec 2026: "all messages disappear too quickly"): a problem stays 30 s, anything else
  // about 3 s plus a little per word; the pointer over it holds it, and × closes it.
  const t = h('div.toast', { role: 'status', class: err ? 'err' : null }, msg,
    action ? h('button.toast-act', { type: 'button', onclick: () => { t.remove(); action.fn(); } }, action.label) : null,
    h('button.toast-x', { type: 'button', title: 'Close', 'aria-label': 'Close', onclick: () => t.remove() }, '×'));
  t.__at = Date.now();
  document.body.appendChild(t);
  const words = String(msg || '').split(/\s+/).length;
  const ms = err ? 30000 : action ? 12000 : Math.min(15000, 3000 + words * 250);
  const start = () => { clearTimeout(toastTimer); toastTimer = setTimeout(() => t.remove(), ms); };
  t.addEventListener('mouseenter', () => clearTimeout(toastTimer));
  t.addEventListener('mouseleave', start);
  start();
}

/** Print just this element (also how users save a PDF: choose "Microsoft Print to PDF" or "Save as PDF"). */
/** Excel for Mac ignores print() in the panel (proof, 4 Nov 2026), but downloads work. There the page is saved as
 *  a web page file the user opens in Safari and prints, or saves as PDF. Everything stays on the computer. */
export const printNeedsFile = () => { try { return Office.context.diagnostics.platform === 'Mac'; } catch (e) { return false; } };
async function saveAsPage(node, title) {
  let css = '';
  try { css = await (await fetch(new URL('../css/app.css', import.meta.url))).text(); } catch (e) { /* print without the styles */ }
  css = css.replace(/url\(['"]?\.\.\/fonts\//g, "url('");   // fonts are not carried: the page falls back to system fonts
  const doc = '<!doctype html><html><head><meta charset="utf-8"><title></title><style></style></head><body class="printing"><div id="print-root"></div></body></html>';
  const d = new DOMParser().parseFromString(doc, 'text/html');
  d.title = title || 'TransitionSuite';
  d.querySelector('style').textContent = css + '\n@media screen { #print-root { display: block !important; max-width: 900px; margin: 24px auto; } } body > :not(#print-root) { display: none; }';
  d.getElementById('print-root').appendChild(d.importNode(node, true));
  const blob = new Blob(['<!doctype html>\n' + d.documentElement.outerHTML], { type: 'text/html' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = (title || 'TransitionSuite').replace(/[\\/:*?"<>|]+/g, ' ') + '.html';
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  toast('Saved to your Downloads as a web page. Open it, then choose File > Print (or Save as PDF).');
}

/** A copy of the node for printing, without the parts marked .no-print (screen-only notes and footers). */
function printCopy(node) {
  const c = node.cloneNode(true);
  // a comment box prints as its text (a copy doesn't carry what was typed, so it is read from the original); an empty one is left out
  const typed = [...node.querySelectorAll('textarea')].map((t) => t.value);
  c.querySelectorAll('textarea').forEach((t, i) => { const v = String(typed[i] || '').trim(); if (!v) { t.remove(); return; } const d = document.createElement('div'); d.className = 'print-comment'; d.textContent = v; d.style.cssText = 'margin-top:8px;font-size:12px;font-style:italic;white-space:pre-wrap'; t.replaceWith(d); });
  c.querySelectorAll('.no-print').forEach((e) => e.remove());
  return c;
}

export function printNode(node, title, opts = {}) {
  const copy = printCopy(node);
  // a chosen paper size (Preview PDF on the reports: Letter or A4)
  if (opts.paper) { const st = document.createElement('style'); st.textContent = `@page { size: ${opts.paper === 'A4' ? 'A4' : 'letter'}; margin: 0; }`; copy.prepend(st); }
  if (printNeedsFile()) { saveAsPage(copy, title); return; }
  document.getElementById('print-root')?.remove();
  const root = document.createElement('div');
  root.id = 'print-root';
  root.appendChild(copy);
  document.body.appendChild(root);
  document.body.classList.add('printing');
  const done = () => { document.body.classList.remove('printing'); root.remove(); window.removeEventListener('afterprint', done); };
  window.addEventListener('afterprint', done);
  try { window.print(); } catch (e) { done(); toast('Printing is not available here. Use the worksheet and print from Excel.', true); }
}

/**
 * Dropdowns drawn by the add-in itself. In Excel for Windows (WebView2) a native dropdown list closed as soon as the mouse button
 * was released (Tim, 6 Nov 2026), so there a click on any <select> opens this list instead. The <select> stays the control:
 * its value is set and a change event fired, so every screen works unchanged. The keyboard still uses the native control.
 */
export function installSelectFix(force) {
  const win = /Windows/i.test(navigator.userAgent);
  if (!force && !(win && typeof Office !== 'undefined' && Office.context && Office.context.host)) return;
  let pop = null, owner = null;
  const close = () => { if (pop) { pop.remove(); pop = null; } if (owner) { owner.classList.remove('pick-open'); owner = null; } };
  const open = (sel) => {
    close();
    owner = sel; owner.__open = sel.value; sel.classList.add('pick-open');
    const r = sel.getBoundingClientRect();
    pop = h('div.pick-pop', { role: 'listbox', 'aria-label': sel.getAttribute('aria-label') || 'Choose' });
    [...sel.options].forEach((o) => {
      const b = h('button.pick-opt', { type: 'button', role: 'option', 'aria-selected': String(o.value === sel.value), disabled: o.disabled || null }, o.textContent || ' ');
      b.addEventListener('mousedown', (e) => e.preventDefault());
      b.addEventListener('click', () => {
        const changed = sel.value !== o.value;
        sel.value = o.value; close(); sel.focus();
        if (changed) { sel.dispatchEvent(new Event('input', { bubbles: true })); sel.dispatchEvent(new Event('change', { bubbles: true })); }
      });
      pop.appendChild(b);
    });
    document.body.appendChild(pop);
    const below = window.innerHeight - r.bottom, h0 = Math.min(280, pop.scrollHeight + 2);
    const up = below < h0 + 8 && r.top > below;
    Object.assign(pop.style, { left: Math.max(4, Math.min(r.left, window.innerWidth - Math.max(r.width, 180) - 4)) + 'px', minWidth: r.width + 'px', maxHeight: (up ? Math.min(280, r.top - 8) : Math.min(280, below - 8)) + 'px',
      top: (up ? Math.max(4, r.top - Math.min(h0, r.top - 8)) : r.bottom + 2) + 'px' });
    // a long name and role must not run off the right-hand edge
    pop.style.maxWidth = (window.innerWidth - 8) + 'px';
    pop.style.left = Math.max(4, Math.min(r.left, window.innerWidth - pop.offsetWidth - 4)) + 'px';
    const cur = pop.querySelector('[aria-selected="true"]');
    if (cur) cur.scrollIntoView({ block: 'nearest' });
  };
  const follow = () => { if (!pop || !owner) return; [...pop.children].forEach((b, i) => b.setAttribute('aria-selected', String(i === owner.selectedIndex))); const c = pop.children[owner.selectedIndex]; if (c) c.scrollIntoView({ block: 'nearest' }); };
  document.addEventListener('mousedown', (e) => {
    const sel = e.target && e.target.closest ? e.target.closest('select') : null;
    if (sel && !sel.disabled && !sel.multiple) { e.preventDefault(); if (owner === sel) close(); else { sel.focus(); open(sel); } return; }
    if (pop && !pop.contains(e.target)) close();
  }, true);
  // on window, so an open list takes the key before anything else does: Escape and Enter close it, the arrows and letters move the highlight
  window.addEventListener('keydown', (e) => {
    if (!pop) return;
    if (e.key === 'Escape' && owner && owner.value !== owner.__open) { const s = owner; s.value = s.__open; ['input', 'change'].forEach((ev) => s.dispatchEvent(new Event(ev, { bubbles: true }))); }   // backing out puts the old choice back
    if (e.key === 'Escape' || e.key === 'Enter') { close(); e.preventDefault(); e.stopImmediatePropagation(); } else if (e.key === 'Tab') close(); else setTimeout(follow);
  }, true);
  window.addEventListener('resize', close);
  document.addEventListener('scroll', (e) => { if (pop && !pop.contains(e.target)) close(); }, true);
}

/** Save a file to the user's Downloads (works in Excel on Windows, Mac and the web, and in browsers). Nothing leaves the computer. */
export function saveBlob(blob, filename) {
  try {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = String(filename).replace(/[\\/:*?"<>|]+/g, ' ');
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 4000);
    return true;
  } catch (e) { toast('Download is not available here', true); return false; }
}

/** Open an email (mailto:) without the panel leaving its page. A mailto link with target _blank asks the Windows panel for a
 *  new window, which can take the panel's page with it, so an open pop-up is lost (Tim, test 36). Going to a mailto address
 *  in the same window hands it to the mail program and leaves the page where it is. */
export function openMail(url) {
  try { window.location.href = url; } catch (e) { window.open(url, '_blank'); }
}

/** Logos (security review R3): PNG or JPG only, told apart by the file's own first bytes, not its name, and under 300 KB.
 *  Anything else (an SVG, which can carry code, or a renamed file) is refused. Resolves to a data URL, or rejects with a message. */
export function readLogo(file) { return readImage(file, { maxKB: 300, what: 'logo' }); }

/** A picture for a report (reportblocks.js), checked the same way as a logo: PNG or JPG by its first bytes, under maxKB. */
export function readImage(file, { maxKB = 300, what = 'picture' } = {}) {
  return new Promise((ok, no) => {
    if (!file) return no(new Error('No file chosen'));
    if (file.size > maxKB * 1024) return no(new Error(`Please use a ${what} under ${maxKB} KB`));
    const rd = new FileReader();
    rd.onerror = () => no(new Error('That file could not be read'));
    rd.onload = () => {
      const b = new Uint8Array(rd.result);
      const png = b.length > 8 && [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A].every((x, i) => b[i] === x);
      const jpg = b.length > 3 && b[0] === 0xFF && b[1] === 0xD8 && b[2] === 0xFF;
      if (!png && !jpg) return no(new Error(`Please use a PNG or JPG ${what}`));
      let bin = ''; for (let i = 0; i < b.length; i += 0x8000) bin += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000));
      ok(`data:image/${png ? 'png' : 'jpeg'};base64,${btoa(bin)}`);
    };
    rd.readAsArrayBuffer(file);
  });
}

/** A stored logo, only if it is a PNG or JPG (an older Hub may hold an SVG, which is no longer shown). */
export function safeLogo(url) { return /^data:image\/(png|jpeg);base64,/.test(String(url || '')) ? url : null; }

/** The classification line on packs, slides and the executive summary (security review R9): set on Set-up › Your letterhead,
 *  "Confidential" until the client sets their own wording (an empty answer leaves the line out). */
export function classLine(store) { const v = store && store.src.getSetting('classification'); return v == null ? 'Confidential' : String(v).trim(); }
