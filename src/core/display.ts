import { CellError } from './errors.js';
import { formatKind, formatValue, generalNumber, isDateFormat, type Formatted } from './numfmt.js';
import { numToText } from './formula/coerce.js';
import { editableDate } from './parseInput.js';
import { serialToParts } from './dates.js';
import type { FieldOptions, FieldType, Table, TableColumn } from './model.js';
import type { Scalar } from './formula/values.js';
import type { Sheet } from './sheet.js';

/** Default number format for a typed column when the cell itself has none. */
export function fieldFormat(type: FieldType | undefined, o: FieldOptions = {}): string | undefined {
  const dec = (n: number | undefined, d = 0) => { const p = n ?? d; return p ? '.' + '0'.repeat(p) : ''; };
  switch (type) {
    case 'number': return o.precision !== undefined ? '#,##0' + dec(o.precision) : undefined;
    case 'currency': return `${o.symbol && o.symbol !== '$' ? `"${o.symbol}"` : '$'}#,##0${dec(o.precision, 2)}`;
    case 'percent': return `0${dec(o.precision)}%`;
    case 'progress': return '0%';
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
  if (!f?.type) return undefined;
  const e: { type?: FieldType; options?: FieldOptions; nf?: string } = f.type === 'lookup' || f.type === 'rollup' ? effectiveField(sheet, sheet.tableAt(r, c)!, f) : f;
  return e.nf ?? fieldFormat(e.type, e.options);
}
/** What a lookup or rollup yields: the linked column's type, options and number format. Other columns describe themselves. */
export function effectiveField(sheet: Sheet, t: Table, f: TableColumn, depth = 0): { type?: FieldType; options?: FieldOptions; nf?: string } {
  if ((f.type !== 'lookup' && f.type !== 'rollup') || depth > 6) return f;
  if (f.type === 'rollup') { const how = f.options?.rollup ?? 'SUM'; if (how === 'COUNT' || how === 'COUNTA') return { type: 'count' }; if (!/^(SUM|AVERAGE|MIN|MAX)$/.test(how)) return { type: 'text' }; }
  const link = t.columns.find((c) => c.name === f.options?.linkColumn || c.id === f.options?.linkColumn), q = link?.options?.table ? sheet.wb.tableByName(link.options.table) : null, i = q ? q.columns.findIndex((c) => c.name === f.options?.targetColumn || c.id === f.options?.targetColumn) : -1;
  if (!q || i < 0) return { type: undefined };
  const e = effectiveField(q.sheet, q, q.columns[i], depth + 1), nf = q.sheet.style(q.ref.r1 + (q.header ? 1 : 0), q.ref.c1 + i).nf;
  return nf && !e.nf ? { type: e.type, options: e.options, nf } : e;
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
  return valueToEdit(cell.v, cellFormat(sheet, r, c), sheet, isTextField(fieldAt(sheet, r, c)?.type));
}
/** `plain`: the field stores text as it is, so nothing needs an apostrophe. */
export function valueToEdit(v: Scalar, nf: string | undefined, sheet: Sheet, plain = false): string {
  const L = sheet.wb.locale;
  if (v === null) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (v instanceof CellError) return v.code;
  if (typeof v === 'string' && plain && nf === undefined) return v;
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
/** Fields that keep what is typed as text, whatever it looks like. */
export const isTextField = (t: FieldType | undefined) => !!t && /^(text|longText|phone|email|url|barcode|singleSelect|multiSelect|user|link)$/.test(t);
const looksTyped = (v: string) => /^[\s]*[-+(]?[$€£¥]?[\d.]/.test(v) && /^[-+()$€£¥\d.,%/: eE]+$/.test(v) && /\d/.test(v) || /^(true|false)$/i.test(v);
export { generalNumber };
