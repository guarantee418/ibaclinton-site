// What people type goes into the workbook as plain words: Excel would run a cell that starts with = + - or @ as a
// formula, or refuse the whole row when it isn't one (a phone number typed as "+1 (301) ..."). A leading apostrophe
// tells Excel the cell is text; it isn't shown, and isn't there when the cell is read back.
export function text(value) {
  const s = String(value == null ? "" : value);
  return /^\s*[=+\-@]/.test(s) ? `'${s}` : s;
}
