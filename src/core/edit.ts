import { cellRange, colIndex, colName, contains, inRange, intersect, intersects, MAX_COLS, MAX_ROWS, normRange, parseRange, quoteSheet, rangeName, shiftRange, type Axis, type Range } from './address.js';
import { cellFormat, displayText, fieldAt } from './display.js';
import type { Formula } from './formula/formula.js';
import type { Scalar } from './formula/values.js';
import type { Cell, CellExtra, TableColumn } from './model.js';
import { formatKind } from './numfmt.js';
import { parseInput } from './parseInput.js';
import type { Sheet } from './sheet.js';
import type { Border, Style, StylePatch } from './style.js';
import type { CalcNode } from './graph.js';
import { CellError } from './errors.js';
import { formatPivots, removePivot } from './pivot.js';
import { afterTableEdit, dataRange, followKeys, renameRecordKey, unlinkRows } from './tables.js';
import { coerceField, isReadOnlyField, isTextField } from './fields.js';
import { uid, type Workbook } from './workbook.js';

export const isFullCols = (g: Range) => g.r1 === 0 && g.r2 === MAX_ROWS - 1;
export const isFullRows = (g: Range) => g.c1 === 0 && g.c2 === MAX_COLS - 1;
/** Trim full rows/columns to the populated extent. */
export function clipToUsed(s: Sheet, g: Range): Range {
  return { r1: g.r1, c1: g.c1, r2: isFullCols(g) ? Math.max(g.r1, Math.min(g.r2, s.rowCount - 1)) : g.r2, c2: isFullRows(g) ? Math.max(g.c1, Math.min(g.c2, s.colCount - 1)) : g.c2 };
}
/** The field of a cell that the workbook fills in itself, such as an autonumber, or null. `below`: rows about to join a table count as part of it. */
export function computedCells(s: Sheet, below?: Range): ((r: number, c: number) => TableColumn | null) | null {
  const l = s.meta.tables.flatMap((t) => { if (!t.columns.some((c) => isReadOnlyField(c.type))) return []; let r2 = t.ref.r2 - (t.totals ? 1 : 0); if (below && !t.totals && below.r1 <= t.ref.r2 + 1 && below.r2 > r2 && below.c1 >= t.ref.c1 && below.c2 <= t.ref.c2) { let free = true; s.each({ ...t.ref, r1: t.ref.r2 + 1, r2: below.r2 }, (x) => { if (x.v !== null || x.f) free = false; }); if (free) r2 = below.r2; } return [{ t, r1: t.ref.r1 + (t.header ? 1 : 0), r2 }]; });
  return l.length ? (r, c) => { for (const { t, r1, r2 } of l) if (r >= r1 && r <= r2 && c >= t.ref.c1 && c <= t.ref.c2) { const q = t.columns[c - t.ref.c1]; return q && isReadOnlyField(q.type) ? q : null; } return null; } : null;
}
export const computedError = (q: TableColumn) => new EditError(`"${q.name}" is a computed column and can't be edited.`);

export class EditError extends Error { constructor(m: string) { super(m); this.name = 'EditError'; } }

const mk = (s: Sheet, r: number, c: number, v: Scalar, f: Formula | undefined, st?: number, x?: CellExtra): Cell | undefined => {
  st = st ?? s.styleId(r, c);
  const base = s.rowInfo.get(r)?.s ?? s.colInfo.get(c)?.s ?? 0;
  if (v === null && !f && !x && st === base && !base) return undefined;
  return x ? { v, f, s: st, x } : f ? { v, f, s: st } : { v, s: st };
};
const keepExtra = (x: CellExtra | undefined): CellExtra | undefined => {
  if (!x) return undefined;
  const { files, rich, links, ...rest } = x; void files; void rich; void links;
  return Object.keys(rest).length ? rest : undefined;
};
/** Store a value, preserving formatting and comments. */
export function setValue(s: Sheet, r: number, c: number, v: Scalar, nf?: string) {
  s.wb.transact('Edit', () => {
    let st = s.styleId(r, c);
    if (nf !== undefined) st = s.wb.styles.patch(st, { nf: nf || null });
    s.wb.putCell(s, r, c, mk(s, r, c, v, undefined, st, keepExtra(s.cell(r, c)?.x)));
  });
}
/** Store a compiled or textual formula (leading `=` optional). Throws FormulaSyntaxError. */
export function setFormula(s: Sheet, r: number, c: number, f: string | Formula, nf?: string) {
  s.wb.transact('Edit', () => {
    const fx = typeof f === 'string' ? s.wb.compile(f.replace(/^=/, ''), r, c) : f;
    let st = s.styleId(r, c);
    if (nf) st = s.wb.styles.patch(st, { nf });
    s.wb.putCell(s, r, c, mk(s, r, c, null, fx, st, keepExtra(s.cell(r, c)?.x)));
  });
}
export function patchExtra(s: Sheet, r: number, c: number, p: Partial<CellExtra>) {
  s.wb.transact('Edit', () => {
    const o = s.cell(r, c), x: any = { ...o?.x, ...p };
    for (const k in x) if (x[k] === undefined) delete x[k];
    s.wb.putCell(s, r, c, mk(s, r, c, o?.p ? null : o?.v ?? null, o?.f, undefined, Object.keys(x).length ? x : undefined));
  });
}
const DATE_FN = /^(TODAY|DATE|EDATE|EOMONTH|WORKDAY|WORKDAY\.INTL|DATEVALUE)$/, TIME_FN = /^(TIME|TIMEVALUE)$/;
/** Number format a formula inherits when typed into a General cell. */
function inferFormat(s: Sheet, f: Formula, r: number, c: number): string | undefined {
  const a = f.ast;
  if (a.t === 'call') { if (DATE_FN.test(a.name)) return 'm/d/yyyy'; if (a.name === 'NOW') return 'm/d/yyyy h:mm'; if (TIME_FN.test(a.name)) return 'h:mm AM/PM'; }
  const simple = (n: any): boolean => n.t === 'op' || n.t === 'lit' || ((n.t === 'bin' && (n.op === '+' || n.op === '-')) && simple(n.a) && simple(n.b)) || (n.t === 'call' && /^(SUM|MAX|MIN|AVERAGE|MEDIAN|SUBTOTAL|INDEX|VLOOKUP|XLOOKUP)$/.test(n.name)) || (n.t === 'neg' && simple(n.a));
  const mult = a.t === 'bin' && (a.op === '*' || a.op === '/');
  if (!simple(a) && !mult) return undefined;
  const fmts: string[] = [];
  for (const o of f.ops) if (o.t === 'ref' && !o.dead && o.sheet !== -1) {
    const sh = o.sheet === null ? s : s.wb.sheetById(o.sheet);
    const rr = o.ar1 ? o.r1 : o.r1 + r, cc = o.ac1 ? o.c1 : o.c1 + c;
    const nf = sh && rr >= 0 && cc >= 0 ? cellFormat(sh, rr, cc) : undefined;
    if (nf && nf !== '@') fmts.push(nf);
  }
  if (!fmts.length) return undefined;
  const kinds = fmts.map(formatKind);
  if (a.t === 'bin' && a.op === '-' && kinds.filter((k) => k === 'date' || k === 'datetime').length === 2) return undefined;
  if (mult) { const cur = kinds.indexOf('currency'); return cur >= 0 && !(a.t === 'bin' && a.op === '/' && kinds.filter((k) => k === 'currency').length > 1) ? fmts[cur] : undefined; }
  return fmts[0];
}
export interface InputResult { r: number; c: number }
/** Results of PivotTables and of array formulas entered with Ctrl+Shift+Enter can't be changed in part. `whole`: covering them completely is fine. */
export function refuseParts(s: Sheet, ranges: Range[], whole = false) {
  for (const p of s.meta.pivots) if (p.extent) for (const g of ranges) if (intersects(p.extent, g) && !(whole && contains(g, p.extent))) throw new EditError("You can't change this part of a PivotTable. Change its fields or its source data instead.");
  const at = (q: CalcNode, f: Formula) => ({ r1: q.r, c1: q.c, r2: q.r + f.cse!.rows - 1, c2: q.c + f.cse!.cols - 1 });
  for (const g of ranges) s.each(clipToUsed(s, g), (x) => { const q = x.p ?? x.node, f = q?.cell.f; if (f?.cse && f.cse.rows * f.cse.cols > 1 && !contains(g, at(q!, f)) && !(whole && ranges.some((k) => contains(k, at(q!, f))))) throw new EditError("You can't change part of an array. Select all of it first."); });
}
/** Remove the PivotTables that lie completely inside these ranges, before something else takes their place. */
export function dropPivots(s: Sheet, ranges: Range[], keep?: (g: Range) => boolean) {
  for (const p of s.meta.pivots) if (p.extent && !keep?.(p.extent) && ranges.some((g) => contains(g, p.extent!))) removePivot(s.wb, s, p.id);
}
/** The whole Ctrl+Shift+Enter array a cell belongs to. */
export function arrayAt(s: Sheet, r: number, c: number): Range | null {
  const x = s.cell(r, c), q = x?.p ?? x?.node, k = q?.cell.f?.cse; return q && k ? { r1: q.r, c1: q.c, r2: q.r + k.rows - 1, c2: q.c + k.cols - 1 } : null;
}
/** A new entry under a list takes the format of the list: at least 3 of the last 5 cells look the same. Call before writing. */
export function continueFormat(s: Sheet, r: number, c: number, text = '') {
  const x = s.cell(r, c), t = s.meta.tables.find((q) => !q.totals && r === q.ref.r2 + 1 && c >= q.ref.c1 && c <= q.ref.c2); if (!r || (x && (x.v !== null || x.f || x.s)) || s.styleId(r, c) || (!t && s.tableAt(r, c))) return;
  const above = s.cell(r - 1, c); if (!above || (above.v === null && !above.f)) return; let id = 0;
  if (t) id = r - 1 >= dataRange(t).r1 ? above.s : 0; else { const n = new Map<number, number>(); for (let k = r - 1; k >= Math.max(0, r - 5); k--) { const y = s.cell(k, c); if (y && (y.v !== null || y.f)) n.set(y.s, (n.get(y.s) ?? 0) + 1); } for (const [k, m] of n) if (m >= 3) id = k; }
  if (!id) return; const st = s.wb.styles.get(id), own = text[0] === '=' ? (st.nf === '@' ? 'General' : undefined) : st.nf === '@' ? undefined : parseInput(text, s.wb.locale).nf; // `5%` under a list of dates is a percentage, `=A1` under text is a formula
  if (own && st.nf && formatKind(own) !== formatKind(st.nf)) id = s.wb.styles.patch(id, { nf: null }); s.wb.putCell(s, r, c, { v: null, s: id });
}
/** After an entry under a list: formulas that at least 3 of the last 5 rows share continue in the new row, and totals right below take the entry in. Only for cells that were empty before. */
export function continueList(s: Sheet, r: number, c: number) {
  if (r < 1 || s.tableAt(r, c)) return; const x = s.cell(r, c), name = s.wb.sheetNameOf, filled = (k: number) => { const y = s.cell(r, k); return !!y && (y.v !== null || !!y.f); };
  if (!x || x.p || (x.v === null && !x.f)) return; const grown = [c], open = (q: number, k: number) => !isLocked(s, [cellRange(q, k)]);
  if (!x.f && r >= 3) for (const d of [-1, 1]) for (let k = c + d; k >= 0 && k < MAX_COLS && Math.abs(k - c) < 100; k += d) {
    const y = s.cell(r - 1, k); if (!y || (y.v === null && !y.f)) break; const f = y.f; if (!f || f.cse || filled(k) || y.node?.spill) continue; const at = { r, c: k, sheetName: name }, t = f.text(at); let same = 1; for (let q = 2; q <= 5 && q <= r; q++) if (s.cell(r - q, k)?.f?.text(at) === t) same++; if (same < 3 || !open(r, k)) continue;
    const refs = f.ops.flatMap((o) => (o.t === 'ref' ? [o] : [])); if (refs.some((o) => o.sheet !== null)) continue; const row = [...t.matchAll(/(?<![\w$])([A-Z]{1,3})(\d+)(?![\w(])/g)].filter((m) => +m[2] === r + 1); if (!row.length || row.some((m) => !filled(colIndex(m[1])))) continue;
    s.wb.putCell(s, r, k, { v: null, f, s: y.s }); grown.push(k);
  }
  // totals: a formula in the next row whose range covers a filled column and ends in the row above grows, with its other ranges of the same rows
  const RANGE = /(?<![\w!$'.])(\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?)(\d+)(?![\w(])/g, row = s.rows[r + 1]; if (!row) return;
  const REF = /(?<![\w!$'.])\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?(?![\w(])/g, near = (k: number) => !!row[k] || !!s.cell(r - 1, k), cols = [c]; for (const d of [-1, 1]) for (let k = c + d; k >= 0 && Math.abs(k - c) < 100 && near(k); k += d) cols.push(k); // only below the list itself
  for (const k of cols) {
    const b = row[k]; if (!b?.f || b.f.cse || !open(r + 1, k)) continue; if ([r, r + 2].some((q) => s.cell(q, k)?.f?.text({ r: r + 1, c: k, sheetName: name }) === b.f!.text({ r: r + 1, c: k, sheetName: name }))) continue; /* one of a filled column */ const t = b.f.text({ r: r + 1, c: k, sheetName: name }), from = new Set<string>();
    for (const m of t.matchAll(RANGE)) if (+m[5] === r && +m[3] < r && grown.some((q) => q >= colIndex(m[2]) && q <= colIndex(m[4]))) from.add(m[3]);
    if ([...t.matchAll(REF)].some((m) => +m[2] <= r + 1 && +(m[4] ?? m[2]) >= r + 1 && grown.some((q) => q >= colIndex(m[1]) && q <= colIndex(m[3] ?? m[1])))) continue; // it already uses the new cell
    if (!from.size || (typeof x.v !== 'number' && grown.length === 1 && !/COUNTA|SUBTOTAL|AGGREGATE|IF|PRODUCT/i.test(t))) continue;
    const now = t.split('"').map((q, i) => (i % 2 ? q : q.replace(RANGE, (m, a, _1, f, _2, to) => (+to === r && from.has(f) ? a + (r + 1) : m)))).join('"');
    if (now !== t) try { s.wb.putCell(s, r + 1, k, { ...b, v: null, f: s.wb.compile(now, r + 1, k) }); } catch { /* keep it */ }
  }
}
/** Enter text as if typed: formulas, numbers, dates, percent... Applies implied formats and table behaviours. */
export function setInput(s: Sheet, r: number, c: number, text: string, opts: { raw?: boolean } = {}) {
  if (text.length > 32767) throw new EditError('A cell holds at most 32,767 characters.');
  refuseParts(s, [cellRange(r, c)]);
  s.wb.transact('Typing', () => {
    const t = s.tableAt(r, c), key = t && c === t.ref.c1 && fieldAt(s, r, c) ? displayText(s, r, c) : null;
    writeInput(s, r, c, text, opts.raw);
    if (key !== null) renameRecordKey(s, t!, key, displayText(s, r, c), r);
    afterTableEdit(s, cellRange(r, c), true);
  });
}
/** `+A1*2`, `-5*2` and `@SUM(A1)` are formulas; notes such as "- call back" and phone numbers stay text. */
function leadingFormula(s: Sheet, text: string, r: number, c: number): Formula | null {
  if (/^[+-]\d+:\d/.test(text)) return null; // -1:30 is no formula
  if (!(/^@[A-Za-z_][\w.]*\(/.test(text) || (/^[+-]\s*[\d.(+\-$A-Za-z_']/.test(text) && !/^[+-]\s/.test(text))) || parseInput(text, s.wb.locale).v !== text) return null;
  if (/^\+[\d\s().-]+$/.test(text) && text.replace(/\D/g, '').length >= 8 && !/\.\d*\./.test(text) && (text.match(/[-\s]/g)?.length ?? 0) >= 2) return null;
  try { const f = s.wb.compile(text[0] === '@' ? text.slice(1) : text, r, c); return f.ops.some((o) => o.t === 'name' && !s.wb.meta.names.some((n) => n.name.toLowerCase() === o.name.toLowerCase())) ? null : f; } catch { return null; }
}
function writeInput(s: Sheet, r: number, c: number, text: string, raw?: boolean) {
  const nf = cellFormat(s, r, c), wb = s.wb;
  const field = fieldAt(s, r, c);
  if (field && isTextField(field.type) && !raw && nf === undefined) { setValue(s, r, c, coerceField(s, field, text) ?? null); return; } // like cells formatted as text: no formulas, no apostrophes
  const lead = text.length > 1 && text[0] !== '=' && !field?.type && nf !== '@' && !raw ? leadingFormula(s, text, r, c) : null;
  if (lead || (text.length > 1 && text[0] === '=' && nf !== '@' && !raw)) {
    const f = lead ?? wb.compile(text.slice(1), r, c);
    setFormula(s, r, c, f, nf ? undefined : inferFormat(s, f, r, c));
    return;
  }
  if (nf === '@' || raw) { setValue(s, r, c, text === '' ? null : text[0] === "'" ? text.slice(1) : text); return; }
  if (field?.type) { const v = coerceField(s, field, text); if (v !== undefined) { setValue(s, r, c, v); return; } }
  const p = parseInput(text, wb.locale);
  let v = p.v, fmt = p.nf;
  if (nf) {
    const k = formatKind(nf);
    if (k === 'percent' && typeof v === 'number' && !p.nf) v = +(v / 100).toPrecision(15);
    // a new date typed over a date keeps the existing format; a percent typed into currency switches, as in Excel
    const pk = formatKind(fmt);
    fmt = fmt && k === 'general' ? fmt : undefined;
    void pk;
  }
  setValue(s, r, c, v, fmt);
  if (typeof v === 'string' && /^(https?:\/\/|www\.|mailto:)\S+$/i.test(v)) {
    patchExtra(s, r, c, { link: { url: /^www\./i.test(v) ? 'https://' + v : v } });
    if (!field) setStyle(s, [cellRange(r, c)], { color: '#0563c1', underline: true });
  }
  if (typeof v === 'string' && v.includes('\n') && !s.style(r, c).wrap) setStyle(s, [cellRange(r, c)], { wrap: true });
}
/** Ctrl+Enter: put the same entry in every cell of the selection, adjusting relative references. */
export function fillInput(s: Sheet, ranges: Range[], active: { r: number; c: number }, text: string, opts: { cse?: boolean } = {}) {
  const arr = opts.cse ? arrayAt(s, ranges[0].r1, ranges[0].c1) : null; if (arr && contains(arr, clipToUsed(s, ranges[0]))) ranges = [arr]; // an array is entered again as a whole
  refuseParts(s, ranges, !!opts.cse); s.wb.transact('Typing', () => {
    if (opts.cse && text[0] === '=') {
      const g = clipToUsed(s, ranges[0]), many = g.r1 !== g.r2 || g.c1 !== g.c2;
      if (many && s.meta.merges.some((m) => intersects(m, g))) throw new EditError("Array formulas can't be in merged cells.");
      if (many && s.meta.tables.some((t) => intersects(t.ref, g))) throw new EditError("Array formulas for several cells can't be used in a table.");
      const f = s.wb.compile(text.slice(1), g.r1, g.c1).withCse({ rows: g.r2 - g.r1 + 1, cols: g.c2 - g.c1 + 1 });
      for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) setValue(s, r, c, null);
      setFormula(s, g.r1, g.c1, f);
      return;
    }
    let f: Formula | null = null;
    if (text.length > 1 && text[0] === '=') f = s.wb.compile(text.slice(1), active.r, active.c);
    for (const g0 of ranges) {
      const g = clipToUsed(s, g0); followKeys(s, g, () => {
      for (let r = g.r1; r <= g.r2; r++) { if (s.isRowHidden(r) && g.r1 !== g.r2) continue; for (let c = g.c1; c <= g.c2; c++) if (covered(s, r, c)) continue; else if (f && !isTextField(fieldAt(s, r, c)?.type)) setFormula(s, r, c, f, cellFormat(s, r, c) ? undefined : inferFormat(s, f, r, c)); else writeInput(s, r, c, text); } });
      afterTableEdit(s, g);
    }
  });
}
/** Hidden behind a merged cell. */
export const covered = (s: Sheet, r: number, c: number) => { if (!s.meta.merges.length) return false; const m = s.mergeAt(r, c); return !!m && (m.r1 !== r || m.c1 !== c); };
/** Visit stored cells of ranges; `visible` skips filtered rows. */
function eachCell(s: Sheet, ranges: Range[], cb: (cell: Cell, r: number, c: number) => void, visible = false) {
  for (const g of ranges) s.each(g, (x, r, c) => { if (!visible || !s.rowInfo.get(r)?.filtered) cb(x, r, c); });
}
/** Delete key. */
export function clearContents(s: Sheet, ranges: Range[]) {
  refuseParts(s, ranges, true); s.wb.transact('Clear', () => {
    dropPivots(s, ranges);
    const list: [Cell, number, number][] = [], fixed = computedCells(s); let kept: TableColumn | null = null;
    eachCell(s, ranges, (x, r, c) => { const q = fixed?.(r, c); if (q) { kept = q; return; } if (!x.p && (x.v !== null || x.f || x.x?.files || x.x?.rich || x.x?.link)) list.push([x, r, c]); }, true);
    if (kept && !list.length) throw computedError(kept);
    for (const [x, r, c] of list) {
      const { link, ...rest } = keepExtra(x.x) ?? {}; void link;
      const checkbox = rest.checkbox;
      s.wb.putCell(s, r, c, mk(s, r, c, checkbox ? false : null, undefined, x.s, Object.keys(rest).length ? rest : undefined));
    }
    for (const g of ranges) afterTableEdit(s, clipToUsed(s, g));
  });
}
export function clearFormats(s: Sheet, ranges: Range[]) {
  s.wb.transact('Clear Formats', () => {
    if (s.meta.pivots.length) formatPivots(s, ranges, null);
    for (const g of ranges) {
      if (isFullCols(g)) for (let c = g.c1; c <= g.c2; c++) if (s.colInfo.get(c)?.s) s.wb.putDim(s, 'col', c, { s: undefined });
      if (isFullRows(g)) for (let r = g.r1; r <= g.r2; r++) if (s.rowInfo.get(r)?.s) s.wb.putDim(s, 'row', r, { s: undefined });
    }
    const list: [Cell, number, number][] = [];
    eachCell(s, ranges, (x, r, c) => { if (x.s || x.x?.rich) list.push([x, r, c]); }, true);
    for (const [x, r, c] of list) { const { rich, ...xx } = x.x ?? {}; void rich; s.wb.putCell(s, r, c, x.v === null && !x.f && !Object.keys(xx).length && !x.p ? undefined : { v: x.p ? null : x.v, f: x.f, s: 0, x: Object.keys(xx).length ? xx : undefined }); }
    if (s.meta.cf.length) s.wb.setMeta(s, 'cf', withoutRules(s.wb, s.meta.cf, ranges));
  });
}
/** The top left corner of all ranges together. */
export const corner = (l: Range[]) => ({ r1: Math.min(...l.map((g) => g.r1)), c1: Math.min(...l.map((g) => g.c1)) });
/** Relative references that would leave the sheet continue at its other side, as Excel writes them in rules. */
const wrapRefs = (f: Formula, r: number, c: number) => f.mapRefs((o) => { const w = (v: number, abs: boolean, at: number, n: number) => (abs || (v + at >= 0 && v + at < n) ? v : (((v + at) % n) + n) % n - at), n = { ...o, r1: w(o.r1, o.ar1, r, MAX_ROWS), r2: w(o.r2, o.ar2, r, MAX_ROWS), c1: w(o.c1, o.ac1, c, MAX_COLS), c2: w(o.c2, o.ac2, c, MAX_COLS) }; return n.r1 === o.r1 && n.r2 === o.r2 && n.c1 === o.c1 && n.c2 === o.c2 ? o : n; });
/** The same rule with its relative formulas written for cell `b` instead of `a`. */
export function anchorRule<T extends object>(wb: Workbook, k: T, a: { r1: number; c1: number }, b: { r1: number; c1: number }): T {
  const c: any = { ...k }; if (a.r1 === b.r1 && a.c1 === b.c1) return c;
  for (const p of ['f1', 'f2', 'formula']) if (typeof c[p] === 'string') try { const eq = c[p][0] === '=' ? '=' : ''; c[p] = eq + wrapRefs(wb.compile(c[p].slice(eq.length), a.r1, a.c1), b.r1, b.c1).text({ r: b.r1, c: b.c1, sheetName: wb.sheetNameOf }); } catch { /* a list or a plain text */ }
  return c;
}
/** A conditional format or validation rule on other cells: its formulas are relative to the corner of the first range. */
export function placeRule<T extends { ranges: Range[] }>(wb: Workbook, k: T, ranges: Range[]): T {
  return anchorRule(wb, { ...k, ranges }, k.ranges[0], ranges[0]);
}
/** Rules without the parts that lie in these ranges. */
export function withoutRules<T extends { ranges: Range[] }>(wb: Workbook, l: T[], ranges: Range[]): T[] {
  return l.flatMap((k) => { if (!k.ranges.some((q) => ranges.some((g) => intersects(q, g)))) return [k]; let rs = k.ranges; for (const g of ranges) rs = rs.flatMap((q) => subtract(q, g)); return rs.length ? [placeRule(wb, k, rs)] : []; });
}
export function subtract(a: Range, b: Range): Range[] {
  const x = intersect(a, b);
  if (!x) return [a];
  const o: Range[] = [];
  if (x.r1 > a.r1) o.push({ ...a, r2: x.r1 - 1 });
  if (x.r2 < a.r2) o.push({ ...a, r1: x.r2 + 1 });
  if (x.c1 > a.c1) o.push({ r1: x.r1, r2: x.r2, c1: a.c1, c2: x.c1 - 1 });
  if (x.c2 < a.c2) o.push({ r1: x.r1, r2: x.r2, c1: x.c2 + 1, c2: a.c2 });
  return o;
}
export function clearAll(s: Sheet, ranges: Range[]) {
  refuseParts(s, ranges, true); s.wb.transact('Clear All', () => {
    dropPivots(s, ranges);
    clearFormats(s, ranges);
    const list: [number, number][] = [];
    eachCell(s, ranges, (x, r, c) => { if (!x.p) list.push([r, c]); }, true);
    for (const [r, c] of list) s.wb.putCell(s, r, c, undefined);
    if (s.meta.dv.length) s.wb.setMeta(s, 'dv', withoutRules(s.wb, s.meta.dv, ranges));
    if (s.meta.merges.length) s.wb.setMeta(s, 'merges', s.meta.merges.filter((m) => !ranges.some((g) => contains(g, m))));
    for (const g of ranges) afterTableEdit(s, clipToUsed(s, g));
  });
}

// ---- formatting --------------------------------------------------------------------------------------------------
/** Apply a style function to every cell of the ranges (whole rows/columns are stored compactly). */
export function mapStyle(s: Sheet, ranges: Range[], fn: (id: number, r: number, c: number) => number, label = 'Format Cells') {
  const { wb } = s;
  wb.transact(label, () => {
    for (const g of ranges) {
      if (isFullCols(g)) {
        const touched = new Set<number>();
        s.each(g, (_x, r, c) => { touched.add(r * MAX_COLS + c); });
        const rows = [...s.rowInfo].filter(([, d]) => d.s).map(([r]) => r);
        for (const r of rows) for (let c = g.c1; c <= Math.min(g.c2, Math.max(s.colCount, 30)); c++) touched.add(r * MAX_COLS + c);
        for (const k of touched) restyle(s, Math.floor(k / MAX_COLS), k % MAX_COLS, fn);
        for (let c = g.c1; c <= g.c2; c++) { const o = s.colInfo.get(c)?.s ?? 0, n = fn(o, 0, c); if (n !== o) wb.putDim(s, 'col', c, { s: n }); }
      } else if (isFullRows(g)) {
        for (let r = g.r1; r <= g.r2; r++) {
          if (g.r1 !== g.r2 && s.rowInfo.get(r)?.filtered) continue;
          const cs = new Set<number>();
          s.rows[r]?.forEach((x, c) => { if (x) cs.add(c); });
          if (!s.rowInfo.get(r)?.s) for (const [c, d] of s.colInfo) if (d.s) cs.add(c);
          for (const c of cs) restyle(s, r, c, fn);
          const o = s.rowInfo.get(r)?.s ?? 0, n = fn(o, r, 0);
          if (n !== o) wb.putDim(s, 'row', r, { s: n });
        }
      } else for (let r = g.r1; r <= g.r2; r++) if (g.r1 === g.r2 || !s.rowInfo.get(r)?.filtered) for (let c = g.c1; c <= g.c2; c++) restyle(s, r, c, fn);
    }
  });
}
function restyle(s: Sheet, r: number, c: number, fn: (id: number, r: number, c: number) => number) {
  const o = s.styleId(r, c), n = fn(o, r, c);
  if (n === o) return;
  const x = s.cell(r, c);
  s.wb.putCell(s, r, c, { v: x?.p ? null : x?.v ?? null, f: x?.f, s: n, x: x?.x });
}
export function setStyle(s: Sheet, ranges: Range[], patch: StylePatch, label?: string) {
  const key = JSON.stringify(patch), go = () => (s.meta.pivots.length ? s.wb.transact(label ?? 'Format Cells', () => { mapStyle(s, ranges, (id) => s.wb.styles.patch(id, patch, key), label); formatPivots(s, ranges, patch); }) : mapStyle(s, ranges, (id) => s.wb.styles.patch(id, patch, key), label));
  if (!patch.size || patch.size <= 11) { go(); return; }
  // rows without a set height grow with the font, as in Excel
  s.wb.transact(label ?? 'Format Cells', () => {
    go(); const h = Math.round(patch.size! * 1.7 + 1.5);
    for (const g of ranges) if (!isFullCols(g)) for (let r = g.r1; r <= Math.min(g.r2, g.r1 + 2000); r++) { const d = s.rowInfo.get(r); if (!d?.fixed && (d?.size ?? s.meta.defaultRowHeight) < h) s.wb.putDim(s, 'row', r, { size: h, fixed: undefined }); }
  });
}
export type BorderKind = 'none' | 'all' | 'outer' | 'inside' | 'top' | 'bottom' | 'left' | 'right' | 'insideH' | 'insideV' | 'topBottom' | 'thickOuter' | 'doubleBottom' | 'thickBottom';
export function setBorders(s: Sheet, ranges: Range[], kind: BorderKind, b: Border = { style: 'thin' }) {
  const { wb } = s;
  wb.transact('Borders', () => {
    for (const g0 of ranges) {
      const g = clipToUsed(s, g0);
      const B: Border = kind === 'thickOuter' || kind === 'thickBottom' ? { ...b, style: 'medium' } : kind === 'doubleBottom' ? { ...b, style: 'double' } : b;
      mapStyle(s, [g0], (id, r, c) => {
        if (kind === 'none') return wb.styles.patch(id, { bt: null, bb: null, bl: null, br: null, dd: null, du: null });
        const p: StylePatch = {};
        const T = r === g.r1, Bt = r === g.r2, L = c === g.c1, R = c === g.c2;
        const out = kind === 'outer' || kind === 'thickOuter' || kind === 'all', ins = kind === 'inside' || kind === 'all';
        if ((T && (out || kind === 'top' || kind === 'topBottom')) || (!T && (ins || kind === 'insideH'))) p.bt = B;
        if ((Bt && (out || kind === 'bottom' || kind === 'topBottom' || kind === 'doubleBottom' || kind === 'thickBottom')) || (!Bt && (ins || kind === 'insideH'))) p.bb = B;
        if ((L && (out || kind === 'left')) || (!L && (ins || kind === 'insideV'))) p.bl = B;
        if ((R && (out || kind === 'right')) || (!R && (ins || kind === 'insideV'))) p.br = B;
        return Object.keys(p).length ? wb.styles.patch(id, p) : id;
      });
      // neighbours share edges: clear the opposite side so the new border wins
      const edge = (cond: boolean, r1: number, c1: number, r2: number, c2: number, k: keyof Style) => {
        if (!cond || r1 < 0 || c1 < 0 || r2 >= MAX_ROWS || c2 >= MAX_COLS) return;
        for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (s.cell(r, c) && s.style(r, c)[k]) restyle(s, r, c, (id) => wb.styles.patch(id, { [k]: null }));
      };
      const out = /^(outer|thickOuter|all|none)$/.test(kind);
      edge(out || kind === 'top' || kind === 'topBottom', g.r1 - 1, g.c1, g.r1 - 1, g.c2, 'bb');
      edge(out || /ottom/.test(kind), g.r2 + 1, g.c1, g.r2 + 1, g.c2, 'bt');
      edge(out || kind === 'left', g.r1, g.c1 - 1, g.r2, g.c1 - 1, 'br');
      edge(out || kind === 'right', g.r1, g.c2 + 1, g.r2, g.c2 + 1, 'bl');
    }
  });
}

// ---- merging -----------------------------------------------------------------------------------------------------
export function mergeCells(s: Sheet, ranges: Range[], mode: 'all' | 'center' | 'across' = 'all') {
  refuseParts(s, ranges);
  s.wb.transact('Merge Cells', () => {
    const add: Range[] = [];
    for (const g0 of ranges) {
      const g = clipToUsed(s, g0);
      if (s.meta.tables.some((t) => intersects(t.ref, g))) throw new EditError("Cells inside a table can't be merged.");
      if (g.r1 !== g.r2 || g.c1 !== g.c2) s.each(g, (x) => { const k = (x.p ?? x.node)?.cell.f?.cse; if (k && k.rows * k.cols > 1) throw new EditError("Array formulas can't be in merged cells."); });
      if (mode === 'across') { for (let r = g.r1; r <= g.r2; r++) if (g.c1 < g.c2) add.push({ ...g, r1: r, r2: r }); } else if (g.r1 !== g.r2 || g.c1 !== g.c2) add.push(g);
    }
    if (!add.length) return;
    for (const g of add) {
      // keep the first non-empty value (reading order) in the top-left cell
      let first: [Cell, number, number] | null = null;
      const rest: [number, number][] = [];
      s.each(g, (x, r, c) => { if (x.v !== null || x.f) { if (!first) first = [x, r, c]; if (r !== g.r1 || c !== g.c1) rest.push([r, c]); } });
      if (first && ((first as [Cell, number, number])[1] !== g.r1 || (first as [Cell, number, number])[2] !== g.c1)) { const [x] = first as [Cell, number, number]; s.wb.putCell(s, g.r1, g.c1, { v: x.v, f: x.f, s: x.s, x: x.x }); }
      for (const [r, c] of rest) setValue(s, r, c, null);
    }
    s.wb.setMeta(s, 'merges', [...s.meta.merges.filter((m) => !add.some((g) => intersects(g, m))), ...add]);
    if (mode === 'center') setStyle(s, add.map((g) => cellRange(g.r1, g.c1)), { align: 'center' });
  });
}
export function unmergeCells(s: Sheet, ranges: Range[]) {
  const next = s.meta.merges.filter((m) => !ranges.some((g) => intersects(g, m)));
  if (next.length !== s.meta.merges.length) s.wb.transact('Unmerge Cells', () => s.wb.setMeta(s, 'merges', next));
}
/** Grow a range until it fully contains every merge it touches. */
export function expandToMerges(s: Sheet, g: Range): Range {
  if (!s.meta.merges.length) return g;
  for (let again = true; again;) {
    again = false;
    for (const m of s.meta.merges) if (intersects(m, g) && !contains(g, m)) { g = normRange(Math.min(g.r1, m.r1), Math.min(g.c1, m.c1), Math.max(g.r2, m.r2), Math.max(g.c2, m.c2)); again = true; }
  }
  return g;
}

// ---- rows, columns, cells -----------------------------------------------------------------------------------------
/** Refuse to insert or delete lines through a part of a PivotTable. */
export function splits(s: Sheet, axis: Axis, spans: [number, number][]) {
  for (const { extent: e } of s.meta.pivots) if (e) { const [a, b] = axis === 'row' ? [e.r1, e.r2] : [e.c1, e.c2]; for (const [x, y] of spans) if (x <= b && y >= a && !(x <= a && y >= b)) throw new EditError("You can't change this part of a PivotTable. Change its fields or its source data instead."); }
  const row = axis === 'row';
  for (const [x, y] of spans) { const a = Math.ceil(x), b = Math.max(a, Math.floor(y)); s.each(row ? { r1: a, r2: b, c1: 0, c2: MAX_COLS - 1 } : { r1: 0, r2: MAX_ROWS - 1, c1: a, c2: b }, (q, r, c) => { if (!q.p && !q.f?.cse) return; const g = arrayAt(s, r, c); if (!g) return; const [i, j] = row ? [g.r1, g.r2] : [g.c1, g.c2]; if (x <= j && y >= i && !(x <= i && y >= j)) throw new EditError("You can't change part of an array. Select all of it first."); }); }
}
export function insertAxis(s: Sheet, axis: Axis, at: number, n: number) {
  const last = axis === 'row' ? s.rowCount : s.colCount, max = axis === 'row' ? MAX_ROWS : MAX_COLS;
  if (last + n > max && at < last) throw new EditError("Can't insert: it would push non-empty cells off the end of the worksheet.");
  splits(s, axis, [[at - 0.5, at - 0.5]]); s.wb.transact(axis === 'row' ? 'Insert Rows' : 'Insert Columns', () => {
    s.wb.spliceAxis(s, axis, at, n);
    // inherit formatting from the row above / column to the left
    if (at > 0) {
      const src = (axis === 'row' ? s.rowInfo : s.colInfo).get(at - 1);
      for (let i = 0; i < n; i++) if (src && (src.s || src.size !== undefined || src.level)) s.wb.putDim(s, axis, at + i, { s: src.s, size: axis === 'col' || src.fixed ? src.size : undefined, fixed: src.fixed, level: src.level });
      if (axis === 'row') { const row = s.rows[at - 1]; if (row) row.forEach((x, c) => { if (x?.s) for (let i = 0; i < n; i++) s.wb.putCell(s, at + i, c, { v: null, s: x.s }); }); }
      else for (let r = 0; r < s.rows.length; r++) { const x = s.rows[r]?.[at - 1]; if (x?.s) for (let i = 0; i < n; i++) s.wb.putCell(s, r, at + i, { v: null, s: x.s }); }
    }
    if (axis === 'row') for (const t of s.meta.tables) if (at > t.ref.r1 && at <= t.ref.r2) afterTableEdit(s, { r1: at, r2: at + n - 1, c1: t.ref.c1, c2: t.ref.c2 }, false, true);
    if (axis === 'col') for (const t of s.meta.tables) if (at > t.ref.c1 && at <= t.ref.c2 && t.header) for (let i = 0; i < n; i++) setValue(s, t.ref.r1, at + i, t.columns[at + i - t.ref.c1].name);
  });
}
export function deleteAxis(s: Sheet, axis: Axis, spans: [number, number][]) {
  splits(s, axis, mergeSpans(spans)); s.wb.transact(axis === 'row' ? 'Delete Rows' : 'Delete Columns', () => {
    if (axis === 'row') unlinkRows(s, spans);
    const sorted = mergeSpans(spans).reverse(); dropPivots(s, sorted.map(([a, b]) => (axis === 'row' ? { r1: a, r2: b, c1: 0, c2: MAX_COLS - 1 } : { r1: 0, r2: MAX_ROWS - 1, c1: a, c2: b })));
    for (const [a, b] of sorted) s.wb.spliceAxis(s, axis, a, -(b - a + 1));
  });
}
export function mergeSpans(spans: [number, number][]): [number, number][] {
  const o: [number, number][] = [];
  for (const [a, b] of spans.slice().sort((x, y) => x[0] - y[0])) { const l = o[o.length - 1]; if (l && a <= l[1] + 1) l[1] = Math.max(l[1], b); else o.push([a, b]); }
  return o;
}
/** Rows/columns touched by ranges, as merged spans. */
export const spansOf = (ranges: Range[], axis: Axis): [number, number][] => mergeSpans(ranges.map((g) => (axis === 'row' ? [g.r1, g.r2] : [g.c1, g.c2])));

/** Row spans without the rows a filter hides: deleting in a filtered list leaves those alone. */
export function shownSpans(s: Sheet, spans: [number, number][]): [number, number][] {
  const hid = [...s.rowInfo].filter(([r, d]) => d.filtered && spans.some(([a, b]) => r >= a && r <= b)).map(([r]) => r).sort((a, b) => a - b); if (!hid.length) return spans;
  return mergeSpans(spans).flatMap(([a, b]) => { const o: [number, number][] = []; for (const h of hid) if (h >= a && h <= b) { if (h > a) o.push([a, h - 1]); a = h + 1; } if (a <= b) o.push([a, b]); return o; });
}
/** Insert (`dir` down/right) or delete (up/left) a block of cells, shifting its neighbours. */
export function shiftCells(s: Sheet, g: Range, dir: 'down' | 'right' | 'up' | 'left') {
  const vert = dir === 'down' || dir === 'up', ins = dir === 'down' || dir === 'right';
  const size = vert ? g.r2 - g.r1 + 1 : g.c2 - g.c1 + 1, axis: Axis = vert ? 'row' : 'col';
  const zone: Range = vert ? { ...g, r2: MAX_ROWS - 1 } : { ...g, c2: MAX_COLS - 1 };
  const at = vert ? g.r1 : g.c1, n = ins ? size : -size;
  const cut = (m: Range) => intersects(zone, m) && !contains(zone, m) && !(vert ? m.c1 >= zone.c1 && m.c2 <= zone.c2 : m.r1 >= zone.r1 && m.r2 <= zone.r2);
  if (s.meta.merges.some(cut)) throw new EditError("This won't work because it would shift part of a merged cell.");
  if (s.meta.tables.some((t) => cut(t.ref) || (intersects(t.ref, zone) && !contains(zone, t.ref) && !(vert && t.ref.c1 === g.c1 && t.ref.c2 === g.c2)))) throw new EditError("This won't work because it would move cells in a table on your worksheet.");
  refuseParts(s, ins ? [zone] : [g, vert ? { ...zone, r1: g.r2 + 1 } : { ...zone, c1: g.c2 + 1 }], true); // what moves and what goes must be whole
  s.wb.transact(ins ? 'Insert Cells' : 'Delete Cells', () => {
    if (!ins) dropPivots(s, [g]);
    const moved: [Cell, number, number][] = [];
    s.each(zone, (x, r, c) => { moved.push([x.p ? { v: null, s: x.s, x: x.x } : x, r, c]); });
    for (const [, r, c] of moved) s.wb.putCell(s, r, c, undefined);
    const map = (sid: number, q: Range): Range | null => {
      if (sid !== s.id || !(vert ? q.c1 >= g.c1 && q.c2 <= g.c2 : q.r1 >= g.r1 && q.r2 <= g.r2)) return q;
      return shiftRange(q, axis, at, n);
    };
    for (const [x, r, c] of moved) {
      if (!ins && inRange(g, r, c)) continue;
      const nr = vert ? r + n : r, nc = vert ? c : c + n;
      const f = x.f && s.wb.moveRefs(x.f, s.id, r, c, nr, nc, map);
      s.wb.putCell(s, nr, nc, { v: x.v, f, s: x.s, x: x.x });
    }
    const movedTo = new Set(moved.filter(([, r, c]) => ins || !inRange(g, r, c)).map(([, r, c]) => (vert ? r + n : r) * MAX_COLS + (vert ? c : c + n)));
    s.wb.rewriteFormulas((sh, r, c, f) => (sh === s && movedTo.has(r * MAX_COLS + c) ? f : s.wb.moveRefs(f, sh.id, r, c, r, c, map)));
    s.wb.rewriteMeta(s, map);
    s.wb.moved(s, (r, c) => { if (!inRange(zone, r, c)) return [r, c]; if (!ins && inRange(g, r, c)) return null; return vert ? [r + n, c] : [r, c + n]; });
  });
}
/** Cut/paste or drag-move: references follow the moved cells everywhere. `first` can decide for references on the sheet itself. */
export function moveRange(from: Sheet, g: Range, to: Sheet, r0: number, c0: number, first?: (g: Range) => Range | null | undefined) {
  const dr = r0 - g.r1, dc = c0 - g.c1, wb = from.wb;
  if (from === to && !dr && !dc) return;
  const dest: Range = { r1: r0, c1: c0, r2: g.r2 + dr, c2: g.c2 + dc };
  if (r0 < 0 || c0 < 0 || dest.r2 >= MAX_ROWS || dest.c2 >= MAX_COLS) throw new EditError('The selection would extend past the edge of the worksheet.');
  refuseParts(from, [g], true); if (from !== to || !to.meta.pivots.some((p) => p.extent && contains(g, p.extent))) refuseParts(to, [dest], true);
  if (from.meta.merges.some((m) => intersects(m, g) && !contains(g, m)) || to.meta.merges.some((m) => intersects(m, dest) && !contains(dest, m) && !(from === to && contains(g, m)))) throw new EditError("We can't do that to a merged cell.");
  const goes = from.meta.tables.filter((t) => contains(g, t.ref)), hit = goes.length ? to.meta.tables.filter((t) => !(from === to && goes.includes(t)) && intersects(t.ref, dest)) : [];
  if (hit.some((t) => !contains(dest, t.ref))) throw new EditError("A table can't overlap another table.");
  wb.transact('Move', () => {
    if (hit.length) wb.setMeta(to, 'tables', to.meta.tables.filter((t) => !hit.includes(t)));
    if (goes.length && to.meta.filter && intersects(to.meta.filter.ref, dest) && !(from === to && contains(g, to.meta.filter.ref))) wb.setMeta(to, 'filter', null);
    dropPivots(to, [dest], (e) => from === to && contains(g, e));
    /** Moving the end of a range further out makes the range longer, so a total keeps everything it added up. */
    const stretch = (q: Range): Range => {
      if (!dc && g.c1 <= q.c1 && g.c2 >= q.c2) { if (dr > 0 && g.r1 > q.r1 && g.r1 <= q.r2 && g.r2 >= q.r2) return { ...q, r2: q.r2 + dr }; if (dr < 0 && g.r2 < q.r2 && g.r2 >= q.r1 && g.r1 <= q.r1) return { ...q, r1: q.r1 + dr }; }
      if (!dr && g.r1 <= q.r1 && g.r2 >= q.r2) { if (dc > 0 && g.c1 > q.c1 && g.c1 <= q.c2 && g.c2 >= q.c2) return { ...q, c2: q.c2 + dc }; if (dc < 0 && g.c2 < q.c2 && g.c2 >= q.c1 && g.c1 <= q.c1) return { ...q, c1: q.c1 + dc }; }
      return q;
    }, free = new Map<string, boolean>();
    const map = (sid: number, q: Range): (Range & { sheet?: number }) | null => {
      const own = first && sid === from.id ? first(q) : undefined; if (own !== undefined) return own;
      if (sid === from.id && contains(g, q)) return { r1: q.r1 + dr, c1: q.c1 + dc, r2: q.r2 + dr, c2: q.c2 + dc, sheet: to.id };
      if (sid === to.id && contains(dest, q) && !(from === to && intersects(q, g))) return null;
      if (from !== to || sid !== from.id) return q; const n = stretch(q); if (n === q) return q;
      const gap = n.r2 > q.r2 ? { ...q, r1: q.r2 + 1, r2: dest.r1 - 1 } : n.r1 < q.r1 ? { ...q, r1: dest.r2 + 1, r2: q.r1 - 1 } : n.c2 > q.c2 ? { ...q, c1: q.c2 + 1, c2: dest.c1 - 1 } : { ...q, c1: dest.c2 + 1, c2: q.c1 - 1 }, k = `${gap.r1},${gap.c1},${gap.r2},${gap.c2}`; let ok = free.get(k);
      if (ok === undefined) { ok = true; if (gap.r1 <= gap.r2 && gap.c1 <= gap.c2) from.each(gap, (x) => { if (x.f || (x.v !== null && !x.p)) ok = false; }); free.set(k, ok); } return ok ? n : q; // not across other entries: a total would count them, or itself
    };
    const moved: [Cell, number, number][] = [];
    from.each(g, (x, r, c) => { moved.push([x.p ? { v: null, s: x.s, x: x.x } : x, r, c]); });
    for (const [, r, c] of moved) wb.putCell(from, r, c, undefined);
    const over: [number, number][] = [];
    to.each(dest, (_x, r, c) => { over.push([r, c]); });
    for (const [r, c] of over) wb.putCell(to, r, c, undefined);
    const placed = new Set<number>();
    for (const [x, r, c] of moved) {
      const f = x.f && wb.moveRefs(x.f, from.id, r, c, r + dr, c + dc, map, to.id);
      wb.putCell(to, r + dr, c + dc, { v: x.v, f, s: x.s, x: x.x });
      placed.add((r + dr) * MAX_COLS + c + dc);
    }
    wb.rewriteFormulas((sh, r, c, f) => (sh === to && placed.has(r * MAX_COLS + c) ? f : wb.moveRefs(f, sh.id, r, c, r, c, map)));
    if (from === to) {
      if (to.meta.merges.some((m) => contains(dest, m) && !contains(g, m))) wb.setMeta(to, 'merges', to.meta.merges.filter((m) => !contains(dest, m) || contains(g, m)));
      // formats and rules go with the cells: split off the part of each rule that moves, and clear what was at the destination
      for (const key of ['cf', 'dv'] as const) {
        const l = to.meta[key] as { id: string; ranges: Range[] }[], out = l.flatMap((k) => {
          const inside = k.ranges.flatMap((q) => intersect(q, g) ?? []); if (inside.length === k.ranges.length && k.ranges.every((q) => contains(g, q))) return [k];
          const rest = withoutRules(wb, [k], [g, dest]); if (rest[0] === k) return [k]; return inside.length ? [...rest, { ...placeRule(wb, k, inside), ...(rest.length ? { id: uid() } : {}) }] : rest;
        });
        if (out.length !== l.length || out.some((k, i) => k !== l[i])) wb.setMeta(to, key, out as any);
      }
      // references in rules and charts to overwritten cells stay rather than becoming #REF!
      const own = (sid: number, q: Range) => (sid === from.id && contains(g, q) ? map(sid, q) : q);
      wb.rewriteMeta(from, own, false, (sid, q) => (sid === from.id && !contains(dest, q) ? map(sid, q) : own(sid, q)));
    } else {
      const mv = (m: Range) => ({ r1: m.r1 + dr, c1: m.c1 + dc, r2: m.r2 + dr, c2: m.c2 + dc });
      const mine = from.meta.merges.filter((m) => contains(g, m));
      if (mine.length) { wb.setMeta(from, 'merges', from.meta.merges.filter((m) => !contains(g, m))); wb.setMeta(to, 'merges', [...to.meta.merges.filter((m) => !intersects(m, dest)), ...mine.map(mv)]); }
      const tabs = from.meta.tables.filter((t) => contains(g, t.ref));
      const calc = tabs.map((t) => t.columns.map((q, i) => { const r1 = t.ref.r1 + (t.header ? 1 : 0), c = t.ref.c1 + i; return q.formula ? { ...q, formula: wb.columnFormula(q.formula, from.id, { r1, r2: t.ref.r2 - (t.totals ? 1 : 0), c }, map, { r1: r1 + dr, c: c + dc, sheetId: to.id }, (r) => r + dr) } : q; }));
      if (tabs.length) { wb.setMeta(from, 'tables', from.meta.tables.filter((t) => !contains(g, t.ref))); wb.setMeta(to, 'tables', [...to.meta.tables, ...tabs.map((t) => ({ ...t, ref: mv(t.ref), filter: t.filter && { ...t.filter, ref: mv(t.filter.ref) } }))]); }
      // PivotTables, sparklines, conditional formats and validation go along; references without a sheet name still mean the old sheet
      const named = (t: string) => (/[:$\d]/.test(t) && !t.includes('!') && parseRange(t) ? `${quoteSheet(from.name)}!${t}` : t), hit = (r: number, c: number) => inRange(g, r, c);
      const pv = from.meta.pivots.filter((p) => p.extent && contains(g, p.extent)); if (pv.length) { wb.setMeta(from, 'pivots', from.meta.pivots.filter((p) => !pv.includes(p))); wb.setMeta(to, 'pivots', [...to.meta.pivots, ...pv.map((p) => ({ ...p, source: named(p.source), r: p.r + dr, c: p.c + dc, extent: mv(p.extent!) }))]); }
      const sp = from.meta.sparklines.filter((p) => hit(p.r, p.c)); if (sp.length || to.meta.sparklines.some((p) => inRange(dest, p.r, p.c))) { wb.setMeta(from, 'sparklines', from.meta.sparklines.filter((p) => !sp.includes(p))); wb.setMeta(to, 'sparklines', [...to.meta.sparklines.filter((p) => !inRange(dest, p.r, p.c)), ...sp.map((p) => ({ ...p, data: named(p.data), r: p.r + dr, c: p.c + dc }))]); }
      const rules = (['cf', 'dv'] as const).map((key) => {
        const own = from.meta[key] as { ranges: Range[] }[], go = own.flatMap((k) => { const rs = k.ranges.flatMap((q) => { const x = intersect(q, g); return x ? [mv(x)] : []; }); return rs.length ? [placeRule(wb, k, rs)] : []; }), there = to.meta[key] as { ranges: Range[] }[];
        if (go.length) wb.setMeta(from, key, withoutRules(wb, own, [g]) as any); if (there.some((k) => k.ranges.some((q) => intersects(q, dest)))) wb.setMeta(to, key, withoutRules(wb, there, [dest]) as any); return { key, go };
      });
      wb.rewriteMeta(from, map, true); if (calc.some((l) => l.some((q) => q.formula))) wb.setMeta(to, 'tables', to.meta.tables.map((t) => { const i = tabs.findIndex((x) => x.id === t.id); return i < 0 ? t : { ...t, columns: calc[i] }; })); for (const { key, go } of rules) if (go.length) wb.setMeta(to, key, [...to.meta[key], ...go] as any);
    }
    afterTableEdit(to, dest);
  });
}
export function setSize(s: Sheet, axis: Axis, spans: [number, number][], size: number | undefined) {
  s.wb.transact(axis === 'row' ? 'Row Height' : 'Column Width', () => {
    for (const [a, b] of spans) for (let i = a; i <= b; i++) s.wb.putDim(s, axis, i, { size, fixed: axis === 'row' && size !== undefined ? true : undefined, hidden: size === 0 ? true : undefined });
  });
}
export function setHidden(s: Sheet, axis: Axis, spans: [number, number][], hidden: boolean) {
  s.wb.transact(hidden ? 'Hide' : 'Unhide', () => {
    const m = axis === 'row' ? s.rowInfo : s.colInfo;
    for (const [a, b] of spans) {
      if (!hidden && b - a > 5000) { for (const [i, d] of [...m]) if (i >= a && i <= b && d.hidden) s.wb.putDim(s, axis, i, { hidden: undefined }); continue; }
      for (let i = a; i <= b; i++) if (!!m.get(i)?.hidden !== hidden) s.wb.putDim(s, axis, i, { hidden: hidden || undefined, size: !hidden && m.get(i)?.size === 0 ? undefined : m.get(i)?.size });
    }
  });
}
/** Outline grouping (Alt+Shift+Right / Left). */
export function groupAxis(s: Sheet, axis: Axis, spans: [number, number][], delta: 1 | -1) {
  s.wb.transact(delta > 0 ? 'Group' : 'Ungroup', () => {
    const m = axis === 'row' ? s.rowInfo : s.colInfo;
    for (const [a, b] of spans) for (let i = a; i <= b; i++) { const l = Math.max(0, Math.min(7, (m.get(i)?.level ?? 0) + delta)); s.wb.putDim(s, axis, i, { level: l, ...(l === 0 && m.get(i)?.hidden ? { hidden: undefined } : {}) }); }
  });
}
/** Expand/collapse the outline group whose summary line is at `i`, or everything deeper than `level`. */
export function toggleGroup(s: Sheet, axis: Axis, i: number, collapse: boolean) {
  const m = axis === 'row' ? s.rowInfo : s.colInfo, below = axis === 'row' ? s.meta.summaryBelow !== false : s.meta.summaryRight !== false;
  const d = below ? -1 : 1, base = m.get(i)?.level ?? 0;
  s.wb.transact(collapse ? 'Collapse' : 'Expand', () => {
    for (let j = i + d; j >= 0 && (m.get(j)?.level ?? 0) > base; j += d) {
      const nested = !collapse && (m.get(j)?.level ?? 0) > base + 1 && isCollapsedWithin(m, j, d, base);
      s.wb.putDim(s, axis, j, { hidden: collapse || nested || undefined });
    }
    s.wb.putDim(s, axis, i, { collapsed: collapse || undefined });
  });
}
function isCollapsedWithin(m: Map<number, any>, j: number, d: number, base: number) {
  // is row j inside a deeper group whose own summary line is collapsed?
  const lv = m.get(j)?.level ?? 0;
  for (let k = j - d; (m.get(k)?.level ?? 0) > base; k -= d) if ((m.get(k)?.level ?? 0) < lv && m.get(k)?.collapsed) return true;
  return false;
}
export function showOutlineLevel(s: Sheet, axis: Axis, level: number) {
  const m = axis === 'row' ? s.rowInfo : s.colInfo;
  s.wb.transact('Outline', () => {
    for (const [i, d] of [...m]) if (d.level) s.wb.putDim(s, axis, i, { hidden: d.level >= level || undefined, collapsed: undefined });
    for (const [i, d] of [...m]) if (d.level && d.level >= level) { let k = i; while ((m.get(k)?.level ?? 0) >= level) k++; if (!m.get(k)?.collapsed) s.wb.putDim(s, axis, k, { collapsed: true }); }
  });
}
export function setFreeze(s: Sheet, r: number, c: number) { s.wb.transact('Freeze Panes', () => s.wb.setMeta(s, 'freeze', { r, c })); }

/** Alt+=: insert SUMs below/right of the data adjoining the selection. */
/** What AutoSum adds up for a cell: the numbers above it, else those to its left, up to the nearest subtotal; right below a subtotal, the subtotals. */
export function sumGuess(s: Sheet, r: number, c: number, only?: 'up' | 'left'): string | null {
  const look = (up: boolean): { gap: number; text: string } | null => {
    const at = (i: number): [number, number] => (up ? [i, c] : [r, i]), val = (i: number) => s.value(...at(i)), num = (i: number) => { if (i < 0) return false; const v = val(i); return typeof v === 'number' || v instanceof CellError; }, L = up ? colName(c) : `[A-Z]+`;
    const sub = (i: number) => { const m = new RegExp(`^(?:SUM|SUBTOTAL)\\((?:\\d+,)?\\$?(${L})\\$?(\\d+):\\$?(${L})\\$?(\\d+)\\)$`).exec(s.cell(...at(i))?.f?.text({ r: at(i)[0], c: at(i)[1], sheetName: s.wb.sheetNameOf }) ?? ''); return !!m && (up || (m[2] === m[4] && +m[2] === r + 1)); };
    const end = (up ? r : c) - 1; let a = end; while (a >= 0 && end - a < 20 && val(a) === null) a--; if (!num(a)) return null; const gap = end - a;
    if (sub(a)) { const l: string[] = []; for (let i = a; num(i); i--) if (sub(i)) l.push(addr(...at(i))); return { gap, text: l.slice(0, 250).join(',') }; }
    let top = a; while (num(top - 1) && !sub(top - 1)) top--; return { gap, text: up ? rangeName({ r1: top, r2: end, c1: c, c2: c }) : rangeName({ r1: r, r2: r, c1: top, c2: end }) };
  };
  const up = only === 'left' ? null : look(true), left = only === 'up' ? null : look(false); return (up && (!up.gap || !left || left.gap) ? up : left)?.text ?? null;
}
/** The formula for a total. Under a filtered list only the rows shown are added up. */
export function sumText(s: Sheet, args: string, fn = 'SUM'): string {
  const q = parseRange(args), n = q && q.c1 === q.c2 && q.r1 < q.r2 ? ({ SUM: 9, AVERAGE: 1, COUNT: 2, COUNTA: 3, MAX: 4, MIN: 5 } as Record<string, number>)[fn] : 0;
  return n && [...s.rowInfo].some(([i, d]) => d.filtered && i >= q!.r1 && i <= q!.r2) ? `SUBTOTAL(${n},${args})` : `${fn}(${args})`;
}
export function autoSum(s: Sheet, sel: Range, fn = 'SUM'): Range | null {
  const isNum = (r: number, c: number) => typeof s.value(r, c) === 'number';
  const under = (r: number, c: number) => { const m = s.mergeAt(r, c); return !!m && (m.r1 !== r || m.c1 !== c); }, put = (r: number, c: number, args: string) => { if (under(r, c)) return; refuseParts(s, [cellRange(r, c)]); setFormula(s, r, c, sumText(s, args, fn), undefined); }, free = (r: number, c: number) => { const x = s.cell(r, c); return !under(r, c) && (!x || (x.v === null && !x.f && !x.p)); };
  let out: Range | null = null;
  s.wb.transact('AutoSum', () => {
    const g = clipToUsed(s, sel);
    if (g.r1 === g.r2 && g.c1 === g.c2) {
      const { r1: r, c1: c } = g;
      const t = sumGuess(s, r, c); if (t) { put(r, c, t); out = cellRange(r, c); } return;
    }
    if ((g.r1 === g.r2 || g.c1 === g.c2) && every(g.r1, g.r2, (r) => every(g.c1, g.c2, (c) => s.value(r, c) === null))) { // empty cells under or beside the numbers
      const row = g.r1 === g.r2, block = (r: number, c: number, up: boolean) => sumGuess(s, r, c, up ? 'up' : 'left');
      const cells: [number, number][] = []; for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) cells.push([r, c]);
      let todo = cells.map(([r, c]) => block(r, c, row)), some = todo.some(Boolean); if (!some) { todo = cells.map(([r, c], i) => (i ? null : block(r, c, !row))); some = !!todo[0]; }
      todo.forEach((b, i) => { if (b) put(cells[i][0], cells[i][1], b); }); if (some) out = g; return;
    }
    const lastRowEmpty = every(g.c1, g.c2, (c) => s.value(g.r2, c) === null), lastColEmpty = every(g.r1, g.r2, (r) => s.value(r, g.c2) === null);
    const across = g.r1 === g.r2 && !lastRowEmpty;
    if (!across || lastColEmpty) {
      let row = lastRowEmpty && g.r2 > g.r1 ? g.r2 : g.r2 + 1; if (row > g.r2 && !(across && lastColEmpty)) { while (row < MAX_ROWS && !every(g.c1, g.c2, (c) => free(row, c))) row++; if (row >= MAX_ROWS) throw new EditError('There is no empty cell for the total.'); } // the first empty row: what is there stays
      const last = Math.min(row - 1, g.r2);
      if (!(across && lastColEmpty)) for (let c = g.c1; c <= (lastColEmpty && g.c2 > g.c1 ? g.c2 - 1 : g.c2); c++) put(row, c, (/,|^[A-Z]+\d+$/.test(sumGuess(s, last + 1, c, 'up') ?? '') && last > g.r1 ? sumGuess(s, last + 1, c, 'up')!.split(',').filter((a) => +a.replace(/\D/g, '') > g.r1).join(',') : '') || `${addr(g.r1, c)}:${addr(last, c)}`);
      out = { r1: g.r1, c1: g.c1, r2: across ? g.r2 : row, c2: g.c2 };
      if (lastColEmpty && g.c2 > g.c1) for (let r = g.r1; r <= (across ? g.r2 : row); r++) if (r <= last || r === row || across) put(r, g.c2, `${addr(r, g.c1)}:${addr(r, g.c2 - 1)}`);
    } else { let c = g.c2 + 1; while (c < MAX_COLS && !free(g.r1, c)) c++; if (c >= MAX_COLS) throw new EditError('There is no empty cell for the total.'); put(g.r1, c, `${addr(g.r1, g.c1)}:${addr(g.r1, g.c2)}`); out = c === g.c2 + 1 ? { ...g, c2: c } : cellRange(g.r1, c); }
  });
  return out;
}
const every = (a: number, b: number, f: (i: number) => boolean) => { for (let i = a; i <= b; i++) if (!f(i)) return false; return true; };
const addr = (r: number, c: number) => { let n = c + 1, t = ''; while (n > 0) { t = String.fromCharCode(65 + ((n - 1) % 26)) + t; n = Math.floor((n - 1) / 26); } return t + (r + 1); };

/** Whether an edit to these ranges is blocked by sheet protection. */
export function isLocked(s: Sheet, ranges: Range[]): boolean {
  if (!s.meta.protection) return false;
  for (const g of ranges) {
    const q = clipToUsed(s, g);
    if ((q.r2 - q.r1 + 1) * (q.c2 - q.c1 + 1) > 200000) return true;
    for (let r = q.r1; r <= q.r2; r++) for (let c = q.c1; c <= q.c2; c++) if (s.style(r, c).locked !== false) return true;
  }
  return false;
}
export type { Workbook };
