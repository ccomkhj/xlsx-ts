import { CellError } from './errors.js';
import { formatKind, formatValue, generalNumber, isDateFormat, type Formatted } from './numfmt.js';
import { numToText } from './formula/coerce.js';
import { editableDate } from './parseInput.js';
import { serialToParts } from './dates.js';
import type { FieldOptions, FieldType, TableColumn } from './model.js';
import type { Scalar } from './formula/values.js';
import type { Sheet } from './sheet.js';

/** Default number format for a typed column when the cell itself has none. */
export function fieldFormat(type: FieldType | undefined, o: FieldOptions = {}): string | undefined {
  const dec = (n: number | undefined, d = 0) => { const p = n ?? d; return p ? '.' + '0'.repeat(p) : ''; };
  switch (type) {
    case 'number': return o.precision !== undefined ? '#,##0' + dec(o.precision) : undefined;
    case 'currency': return `${o.symbol && o.symbol !== '$' ? `"${o.symbol}"` : '$'}#,##0${dec(o.precision, 2)}`;
    case 'percent': return `0${dec(o.precision)}%`;
    case 'date': return o.dateFormat ?? 'mmm d, yyyy';
    case 'datetime': case 'createdTime': case 'modifiedTime': return o.dateFormat ?? 'mmm d, yyyy h:mm AM/PM';
    case 'duration': return o.durationFormat ?? '[h]:mm';
    default: return undefined;
  }
}
/** Typed column owning a data cell, if the cell is inside a table body. */
export function fieldAt(sheet: Sheet, r: number, c: number): TableColumn | null {
  if (!sheet.meta.tables.length) return null;
  const t = sheet.tableAt(r, c);
  if (!t || (t.header && r === t.ref.r1) || (t.totals && r === t.ref.r2)) return null;
  return t.columns[c - t.ref.c1] ?? null;
}
export function cellFormat(sheet: Sheet, r: number, c: number): string | undefined {
  const nf = sheet.style(r, c).nf;
  if (nf) return nf;
  const f = fieldAt(sheet, r, c);
  return f?.type ? fieldFormat(f.type, f.options) : undefined;
}
export function display(sheet: Sheet, r: number, c: number): Formatted {
  const cell = sheet.cell(r, c);
  if (!cell) return { text: '' };
  if (sheet.meta.showFormulas && cell.f) return { text: sheet.wb.formulaText(sheet, r, c)! };
  if (cell.v === 0 && sheet.meta.showZeros === false) return { text: '' };
  return formatValue(cell.v, cellFormat(sheet, r, c), sheet.wb.locale);
}
export const displayText = (sheet: Sheet, r: number, c: number): string => display(sheet, r, c).text;

/** What the editor and formula bar show for a cell. */
export function editText(sheet: Sheet, r: number, c: number): string {
  const cell = sheet.cell(r, c);
  if (!cell) return '';
  if (cell.f) {
    const t = sheet.wb.formulaText(sheet, r, c)!;
    return cell.f.cse ? `{${t}}` : t;
  }
  return valueToEdit(cell.v, cellFormat(sheet, r, c), sheet);
}
export function valueToEdit(v: Scalar, nf: string | undefined, sheet: Sheet): string {
  const L = sheet.wb.locale;
  if (v === null) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (v instanceof CellError) return v.code;
  if (typeof v === 'string') return /^['=]/.test(v) || (nf !== '@' && looksTyped(v)) ? "'" + v : v;
  if (isDateFormat(nf) && v >= 0 && v < 2958466) {
    const k = formatKind(nf);
    if (k === 'time' && v >= 1) { const p = serialToParts(v % 1 || 0); return `${Math.floor(v) * 24 + p.hh}:${String(p.mm).padStart(2, '0')}:${String(p.ss).padStart(2, '0')}`; }
    return editableDate(v, k !== 'time', k !== 'date', L);
  }
  let s = formatKind(nf) === 'percent' ? numToText(+(v * 100).toPrecision(15)) + '%' : numToText(v);
  if (L.decimal !== '.') s = s.replace('.', L.decimal);
  return s;
}
const looksTyped = (v: string) => /^[\s]*[-+(]?[$€£¥]?[\d.]/.test(v) && /^[-+()$€£¥\d.,%/: eE]+$/.test(v) && /\d/.test(v) || /^(true|false)$/i.test(v);
export { generalNumber };
