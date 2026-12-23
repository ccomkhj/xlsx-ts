import { inRange } from './address.js';
import { CellError } from './errors.js';
import { compare, matrix, scalar, str } from './formula/coerce.js';
import { isRef, type Scalar } from './formula/values.js';
import type { Validation } from './model.js';
import { formatValue } from './numfmt.js';
import type { Sheet } from './sheet.js';

export function validationAt(s: Sheet, r: number, c: number): Validation | null {
  for (const v of s.meta.dv) if (v.ranges.some((g) => inRange(g, r, c))) return v;
  return null;
}
/** Items of a list validation as display strings with their underlying values. */
export function listItems(s: Sheet, v: Validation, r: number, c: number): { text: string; v: Scalar }[] {
  const f = v.f1?.trim();
  if (!f) return [];
  if (/^"(?:[^"]|"")*"$/.test(f)) return f.slice(1, -1).replace(/""/g, '"').split(',').map((x) => ({ text: x.trim(), v: x.trim() }));
  const g = v.ranges[0], x = s.wb.evaluate(f, s, r, c, { r: g.r1, c: g.c1 });
  if (x instanceof CellError) return [];
  const nf = isRef(x) && 'r1' in x ? x.sheet.style(x.r1, x.c1).nf : undefined;
  return matrix(x, true).flat().filter((q) => q !== null && q !== '').map((q) => ({ text: formatValue(q, nf, s.wb.locale).text, v: q }));
}
/** Null when `value` is acceptable; otherwise the rule it violates. */
export function checkValidation(s: Sheet, r: number, c: number, value: Scalar): Validation | null {
  const v = validationAt(s, r, c);
  if (!v || v.type === 'any') return null;
  if (value === null || value === '') return v.allowBlank === false ? v : null;
  const g = v.ranges[0], ev = (f: string | undefined): Scalar => (f === undefined || f === '' ? null : scalar(s.wb.evaluate(f, s, r, c, { r: g.r1, c: g.c1 })));
  if (v.type === 'list') { // items typed into the rule are matched exactly, those in cells without regard to case
    const any = v.f1?.trim()[0] !== '"', fold = (t: string) => (any ? t.toLowerCase() : t), t = fold(str(value instanceof CellError ? '' : value)); return listItems(s, v, r, c).some((x) => x.v === value || fold(str(x.v instanceof CellError ? '' : x.v)) === t || fold(x.text) === t) ? null : v;
  }
  if (v.type === 'custom') { const x = ev(v.f1); return x === true || (typeof x === 'number' && x !== 0) ? null : v; }
  let x: Scalar = value;
  if (v.type === 'length') x = str(value instanceof CellError ? '' : value).length;
  else if (typeof value !== 'number') return v;
  if (v.type === 'whole' && !Number.isInteger(x as number)) return v;
  if (v.type === 'time' && ((x as number) < 0 || (x as number) >= 1)) return v;
  const a = ev(v.f1), b = ev(v.f2);
  if (a instanceof CellError || b instanceof CellError) return null;
  const k = compare(x, a), ok = { gt: k > 0, gte: k >= 0, lt: k < 0, lte: k <= 0, eq: k === 0, ne: k !== 0, between: k >= 0 && compare(x, b) <= 0, notBetween: k < 0 || compare(x, b) > 0 }[v.op ?? 'between'];
  return ok ? null : v;
}
export function invalidCells(s: Sheet, limit = 255): { r: number; c: number }[] {
  const o: { r: number; c: number }[] = [];
  for (const v of s.meta.dv) for (const g of v.ranges) s.each(g, (x, r, c) => { if (o.length < limit && x.v !== null && checkValidation(s, r, c, x.v)) o.push({ r, c }); });
  return o;
}
