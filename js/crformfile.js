// The change request form file with this programme's services in a dropdown (Tim, test 44). The blank form
// (cr_file_part.py) has a hidden Services sheet that the "Which service?" box lists; here the panel fills it with
// "TSA ID name" for every service in the register and saves the result for the programme office to send to leads.
// Nothing leaves the computer: the blank form comes with the add-in's own files, and the new file is saved to Downloads.
import { feeNowOwn } from './fees.js?v=0.17.27.20261231203608';
import { unzip } from './xlsxread.js?v=0.17.27.20261231203608';
import { zip } from './pptx.js?v=0.17.27.20261231203608';
import { h, isUS, saveBlob, toast } from './util.js?v=0.17.27.20261231203608';
import { exitOf } from './crform.js?v=0.17.27.20261231203608';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const COLS = 'ABCDEFGHI';   // the Services sheet's columns: keep in step with SV_HEAD in cr_file_part.py

/** Fill the blank form's Services sheet (its own XML, so the headings, the instructions, the column A formulas and the
 *  date and money formats stay): one row per service from row 2. `rows` are arrays in COLS order, without column A. */
function fillServices(xml, rows) {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const data = doc.getElementsByTagNameNS(MAIN, 'sheetData')[0];
  const rowEl = (r) => {
    let el = Array.from(data.getElementsByTagNameNS(MAIN, 'row')).find((x) => x.getAttribute('r') === String(r));
    if (!el) { el = doc.createElementNS(MAIN, 'row'); el.setAttribute('r', String(r)); data.appendChild(el); }
    return el;
  };
  const cellEl = (row, ref, col) => {
    const cells = Array.from(row.getElementsByTagNameNS(MAIN, 'c'));
    let c = cells.find((x) => x.getAttribute('r') === ref);
    if (!c) {
      c = doc.createElementNS(MAIN, 'c'); c.setAttribute('r', ref);
      const after = cells.find((x) => COLS.indexOf(String(x.getAttribute('r')).replace(/\d+/g, '')) > col);
      row.insertBefore(c, after || null);
    }
    return c;
  };
  const put = (c, v, keepFormula) => {
    const f = keepFormula ? c.getElementsByTagNameNS(MAIN, 'f')[0] : null;
    while (c.firstChild) c.removeChild(c.firstChild);
    c.removeAttribute('t');
    if (f) c.appendChild(f);
    if (v === '' || v == null) return;
    if (typeof v === 'number') { const x = doc.createElementNS(MAIN, 'v'); x.textContent = String(v); c.appendChild(x); return; }
    if (f) { c.setAttribute('t', 'str'); const x = doc.createElementNS(MAIN, 'v'); x.textContent = String(v); c.appendChild(x); return; }
    c.setAttribute('t', 'inlineStr');
    const is = doc.createElementNS(MAIN, 'is'), t = doc.createElementNS(MAIN, 't');
    t.setAttribute('xml:space', 'preserve'); t.textContent = String(v); is.appendChild(t); c.appendChild(is);
  };
  rows.forEach((vals, i) => {
    const r = i + 2, row = rowEl(r);
    put(cellEl(row, `A${r}`, 0), `${vals[0]} ${vals[1]}`, true);   // column A: its formula, with the value Excel will show
    vals.forEach((v, j) => put(cellEl(row, `${COLS[j + 1]}${r}`, j + 1), v, false));
  });
  return new XMLSerializer().serializeToString(doc);
}

/** Which file in the ZIP holds the sheet called `name`. */
async function sheetPath(files, name) {
  const dec = new TextDecoder(), p = (x) => new DOMParser().parseFromString(dec.decode(x), 'application/xml');
  const wb = p(await files['xl/workbook.xml']()), rels = p(await files['xl/_rels/workbook.xml.rels']());
  const sh = Array.from(wb.getElementsByTagNameNS('*', 'sheet')).find((s) => s.getAttribute('name') === name);
  if (!sh) return null;
  const id = sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || sh.getAttribute('r:id');
  const rel = Array.from(rels.getElementsByTagNameNS('*', 'Relationship')).find((r) => r.getAttribute('Id') === id);
  return rel ? 'xl/' + rel.getAttribute('Target').replace(/^\/?xl\//, '') : null;
}

/** Change requests › Form with your services: asks whether to include the fees, then saves the form. */
export function makeServicesForm(store) {
  document.querySelector('.modal-back')?.remove();
  const fees = h('input.cb-plain', { type: 'checkbox' });
  const back = h('div.modal-back', { onclick: (e) => { if (e.target === back) back.remove(); } },
    h('div.modal', { role: 'dialog', 'aria-modal': 'true', 'aria-label': 'Form with your services', style: { maxWidth: '560px' } },
      h('h2', 'Form with your services'),
      h('p.small', 'A copy of the change request form with your services in its "Which service?" list. When someone picks one, the form shows its description, planned exit date, provider and recipient, and fills in "From" for them. Save it and send it to anyone who may ask for a change.'),
      h('label.small', { style: { display: 'flex', gap: '8px', alignItems: 'center', margin: '10px 0' } }, fees, 'Include the monthly fees'),
      h('p.small.muted', 'Leave the fees out if some of the people you send it to should not see them.'),
      h('div', { style: { display: 'flex', gap: '8px', justifyContent: 'flex-end', marginTop: '12px' } },
        h('button.btn', { type: 'button', onclick: () => back.remove() }, 'Cancel'),
        h('button.btn.btn-primary', { type: 'button', onclick: async () => { back.remove(); await saveForm(store, fees.checked); } }, 'Save the form'))));
  back.addEventListener('keydown', (e) => { if (e.key === 'Escape') back.remove(); });
  document.body.appendChild(back);
}

async function saveForm(store, withFees) {
  try {
    const recs = store.records('tblTSA').filter((r) => r.get('TSA ID') && r.get('Service name'));
    if (!recs.length) { toast('The TSA register has no services yet.', true); return; }
    const num = (v) => (Number(v) ? Number(v) : '');
    const rows = recs.map((r) => [String(r.get('TSA ID')), String(r.get('Service name')), String(r.get('Service description') || ''),
      exitOf(r) || '', withFees ? num(feeNowOwn(store, r)) : '', withFees ? String(r.get('Fee currency') || '') : '',
      String(r.get('Provider entity') || ''), String(r.get('Recipient entity') || '')]);
    const ed = isUS() ? 'US' : 'UK';
    const res = await fetch(`assets/forms/change-request-${ed}.xlsx`);
    if (!res.ok) throw new Error('the blank form is missing from the add-in\'s files');
    const files = unzip(await res.arrayBuffer());
    const path = await sheetPath(files, 'Services');
    if (!path || !files[path]) throw new Error('this copy of the blank form has no Services sheet');
    const out = [];
    for (const [name, get] of Object.entries(files)) {
      const bytes = await get();
      out.push([name, name === path ? fillServices(new TextDecoder().decode(bytes), rows) : bytes]);
    }
    saveBlob(new Blob([zip(out)], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), `Change request form (${ed}).xlsx`);
    toast(`Saved to your Downloads, with ${rows.length} services${withFees ? ' and their fees' : ''}. Send it to anyone who may ask for a change.`);
  } catch (e) { toast('Could not make the form: ' + (e.message || e), true); }
}
