// Which add-in opens by itself with a Hub (STB-008, 22 Dec 2026). A Level 2 or 3 Hub names its own add-in on the very hidden About sheet
// (TS_AddinId, from the builder's --addin-id). Excel keeps one automatic-open mark for each add-in inside the workbook, so a second copy
// of TransitionSuite (the test one, or another client's) that marked itself too could open in place of the Hub's own.
const FLAG = 'Office.AutoShowTaskpaneWithDocument';
const GUID = /^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;

/** True when the Hub names an add-in and it is not this one. A Hub that names none (Level 1, or from before 0.17.2) takes any copy. */
export function belongsElsewhere(names, mine) {
  const id = String((names && names.TS_AddinId) || '').trim();
  return GUID.test(id) && GUID.test(mine || '') && id.toLowerCase() !== mine.toLowerCase();
}

/** Mark this workbook to open this panel by itself, or take this copy's own mark away when the Hub belongs to another copy.
 *  settings: Office's document settings, which hold only this add-in's own. Returns true when the Hub belongs elsewhere. */
export function markAutoOpen(settings, names, mine) {
  const other = belongsElsewhere(names, mine), on = settings.get(FLAG) === true;
  if (other && on) { settings.remove(FLAG); settings.saveAsync(() => {}); }
  if (!other && !on) { settings.set(FLAG, true); settings.saveAsync(() => {}); }
  return other;
}
