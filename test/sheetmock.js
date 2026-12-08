// Sheet mock that behaves like real Google Sheets for this recipe (observed in a real sheet, 2026-11-26):
// strings like '2026-12-05' / '2026. 12. 5' / '14:00' written into E (date) / F (time) are stored as
// Date values and displayed as '2026. 12. 5' / '14:00' (ko_KR). A leading apostrophe keeps the text
// as-is (the apostrophe itself is not stored/shown). setNumberFormat('@') is NOT modelled: in the real
// sheet appendRow overrode it on the next row.
// Added 2026-12-08 for the security tests (same rules as services/kit/test/kitmock.js, from Google's reference:
// "If a cell's content begins with =, it's interpreted as a formula"): a string without the apostrophe that starts
// with '=' is kept as { formula } and shown as '#FORMULA'; digits with a leading 0 ('01012345678') become a number.
// Notes (Range.setNote) are kept in sheet.notes as 'row,col' -> text. None of this was checked on a real account.
function makeSheet() {
  const rows = [];
  const notes = {};
  const store = (v, c) => {
    if (typeof v !== 'string') return v;
    if (v.startsWith("'")) return v.slice(1);
    if (v.startsWith('=')) return { formula: v };
    if (/^0\d+$/.test(v)) return Number(v);
    let m;
    if (c === 4 && (m = v.match(/^(\d{4})\D+(\d{1,2})\D+(\d{1,2})\.?$/))) return new Date(+m[1], +m[2] - 1, +m[3]);
    if (c === 5 && (m = v.match(/^(\d{1,2}):(\d{2})$/))) return new Date(1899, 11, 30, +m[1], +m[2]);
    return v;
  };
  const show = (v, c) => {
    if (v instanceof Date && c === 4) return `${v.getFullYear()}. ${v.getMonth() + 1}. ${v.getDate()}`;
    if (v instanceof Date && c === 5) return `${v.getHours()}:${String(v.getMinutes()).padStart(2, '0')}`;
    if (v && typeof v === 'object' && v.formula) return '#FORMULA';
    return v === undefined || v === null ? '' : String(v);
  };
  return {
    rows,
    notes,
    appendRow: (r) => rows.push(r.map(store)),
    getLastRow: () => rows.length,
    getRange: (r, c) => ({ setValue: (v) => { rows[r - 1][c - 1] = store(v, c - 1); }, setNote: (t) => { notes[`${r},${c}`] = t; }, getNote: () => notes[`${r},${c}`] || '' }),
    getDataRange: () => ({
      getValues: () => rows.map((r) => r.slice()),
      getDisplayValues: () => rows.map((r) => r.map(show)),
    }),
  };
}
module.exports = { makeSheet };
