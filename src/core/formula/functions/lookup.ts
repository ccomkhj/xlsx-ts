import { displayText } from '../../display.js';
import { colName, inRange, MAX_COLS, MAX_ROWS, normRange, parseRange, quoteSheet } from '../../address.js';
import { CellError, ERR } from '../../errors.js';
import type { Pivot, PivotAgg, PivotField } from '../../model.js';
import { serialToParts } from '../../dates.js';
import { textToNumber } from '../../parseInput.js';
import { formatValue } from '../../numfmt.js';
import type { Sheet } from '../../sheet.js';
import type { Formula } from '../formula.js';
import { bool, compare, equals, type Glob, int, matrix, num, str, textEq, wildcard } from '../coerce.js';
import type { EvalContext } from '../evaluate.js';
import { def } from '../registry.js';
import { isMatrix, isRef, RangeVal, UnionVal, type Matrix, type Scalar, type Value } from '../values.js';
import { regex } from './text.js';

/** The single area behind a value, or null when it is not a plain reference. */
export const single = (v: Value | undefined): RangeVal | null => (v instanceof RangeVal ? v : v instanceof UnionVal && v.areas.length === 1 ? v.areas[0] : null);
/** Array argument: errors propagate, references stay references, scalars become 1x1. */
export function arrayArg(v: Value | undefined): RangeVal | Matrix {
  if (v instanceof CellError) throw v;
  const r = single(v);
  if (r) return r;
  if (v instanceof UnionVal) throw ERR.VALUE;
  return matrix(v);
}
const height = (a: RangeVal | Matrix) => (isMatrix(a) ? a.length : a.rows), breadth = (a: RangeVal | Matrix) => (isMatrix(a) ? a[0].length : a.cols);
const cellAt = (a: RangeVal | Matrix, i: number, j: number): Scalar => (isMatrix(a) ? a[i][j] : a.at(i, j));

// ---- search index -----------------------------------------------------------------------------------------------
const kindOf = (v: Scalar) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : typeof v === 'boolean' ? 2 : 3);
const keyOf = (v: Scalar) => (typeof v === 'string' ? v.toLowerCase() : v);
/** Lookup equality and order are exact for numbers: 0.1+0.2 is not found as 0.3. */
const order = (a: Scalar, b: Scalar) => (typeof a === 'number' && typeof b === 'number' ? a - b : compare(a, b));
const SMALL = 24;

/** A row or column being searched. Once `hot` (searched repeatedly) it answers from hash and sort indexes. */
export class Vec {
  hot = false;
  private vals: Scalar[] | null = null;
  private maps: [Map<Scalar, number>, Map<Scalar, number>] | null = null;
  private nexts: Int32Array[] | null = null;
  private sorted: number[][] | null = null;
  private patterns: Map<string, number> | null = null;
  constructor(readonly n: number, private readonly get: (i: number) => Scalar) {}
  at(i: number): Scalar { return this.vals ? this.vals[i] : this.get(i); }
  private load(): Scalar[] {
    if (!this.vals) { const v: Scalar[] = new Array(this.n); for (let i = 0; i < this.n; i++) v[i] = this.get(i); this.vals = v; }
    return this.vals;
  }
  /** Position of the first (or last) value equal to `x`, else -1. A null `x` finds blank cells. */
  exact(x: Scalar, last = false): number {
    const k = keyOf(x);
    if (this.hot && this.n > SMALL) {
      if (!this.maps) {
        const v = this.load(), f = new Map<Scalar, number>(), l = new Map<Scalar, number>();
        for (let i = 0; i < v.length; i++) { const q = keyOf(v[i]); if (!f.has(q)) f.set(q, i); l.set(q, i); }
        this.maps = [f, l];
      }
      return this.maps[last ? 1 : 0].get(k) ?? -1;
    }
    for (let m = 0; m < this.n; m++) {
      const i = last ? this.n - 1 - m : m, v = this.at(i);
      if (v === k || (typeof v === 'string' && typeof k === 'string' && v.length === k.length && v.toLowerCase() === k)) return i;
    }
    return -1;
  }
  /** First index >= i holding the same type as `t`, or n. */
  private next(i: number, t: number): number {
    if (this.hot && this.n > SMALL) {
      if (!this.nexts) {
        const v = this.load();
        this.nexts = [0, 1, 2].map((k) => { const a = new Int32Array(this.n + 1); a[this.n] = this.n; for (let j = this.n - 1; j >= 0; j--) a[j] = kindOf(v[j]) === k ? j : a[j + 1]; return a; });
      }
      return this.nexts[t][i];
    }
    while (i < this.n && kindOf(this.at(i)) !== t) i++;
    return i;
  }
  /** Binary search as MATCH(…, 1 or -1) does: the last position whose value is <= x (>= x when `desc`), stepping over other types. */
  approx(x: Scalar, desc = false): number {
    const t = kindOf(x);
    let lo = 0, hi = this.n - 1, res = -1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1, m = this.next(mid, t);
      if (m > hi) { hi = mid - 1; continue; }
      const c = order(this.at(m), x);
      if (desc ? c >= 0 : c <= 0) { res = m; lo = m + 1; } else hi = mid - 1;
    }
    return res;
  }
  /** Binary search of XMATCH: the first position at or past `x` in sort order; `n` when none. */
  bound(x: Scalar, desc: boolean): number {
    const t = kindOf(x);
    let lo = 0, hi = this.n - 1, res = this.n;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1, m = this.next(mid, t);
      if (m > hi) { hi = mid - 1; continue; }
      const c = order(this.at(m), x);
      if (desc ? c <= 0 : c >= 0) { res = m; hi = mid - 1; } else lo = m + 1;
    }
    return res;
  }
  /** Last position before `i` with the type of `x`, or -1. */
  prev(i: number, x: Scalar): number { const t = kindOf(x); while (--i >= 0 && kindOf(this.at(i)) !== t); return i; }
  /** Closest value below (dir -1) or above (dir 1) `x` in unsorted data; the first or last of equals. */
  nearest(x: Scalar, dir: number, last: boolean): number {
    const t = kindOf(x);
    if (t === 3) return -1;
    if (this.hot && this.n > SMALL) {
      this.sorted ??= [[], [], []];
      const v = this.load(), s = this.sorted;
      if (!s[t].length) { const a: number[] = []; for (let i = 0; i < v.length; i++) if (kindOf(v[i]) === t) a.push(i); a.sort((p, q) => order(v[p], v[q]) || p - q); s[t] = a.length ? a : [-1]; }
      const a = s[t];
      if (a[0] < 0) return -1;
      const lb = (y: Scalar, strict: boolean) => { let lo = 0, hi = a.length; while (lo < hi) { const m = (lo + hi) >> 1, c = order(v[a[m]], y); if (strict ? c <= 0 : c < 0) lo = m + 1; else hi = m; } return lo; };
      const k = dir < 0 ? lb(x, false) - 1 : lb(x, true); // the neighbour in sorted order
      if (k < 0 || k >= a.length) return -1;
      const y = v[a[k]];
      return last ? a[lb(y, true) - 1] : a[lb(y, false)];
    }
    let best = -1, bv: Scalar = null;
    for (let i = 0; i < this.n; i++) {
      const v = this.at(i);
      if (kindOf(v) !== t || Math.sign(order(v, x)) !== dir) continue;
      const c = best < 0 ? 1 : order(v, bv) * -dir;
      if (c > 0 || (c === 0 && last)) { best = i; bv = v; }
    }
    return best;
  }
  /** Position of the first (last) text matching an expression. */
  pattern(re: RegExp | Glob, last = false): number {
    const key = (last ? 'l' : 'f') + re.flags + '/' + re.source, h = this.patterns?.get(key);
    if (h !== undefined) return h;
    let r = -1;
    for (let m = 0; m < this.n; m++) {
      const i = last ? this.n - 1 - m : m, v = this.at(i);
      re.lastIndex = 0;
      if (typeof v === 'string' && re.test(v)) { r = i; break; }
    }
    if (this.hot) (this.patterns ??= new Map()).set(key, r);
    return r;
  }
}
const arrayVecs = new WeakMap<Matrix, { row?: Vec; col?: Vec }>();
/** Searchable view of the first column (`down`) or first row of a range or array. Memoised for the current recalculation. */
export function vec(cx: EvalContext, a: RangeVal | Matrix, down: boolean): Vec {
  if (isMatrix(a)) {
    let e = arrayVecs.get(a);
    if (!e) arrayVecs.set(a, (e = {}));
    const k = down ? 'col' : 'row', had = e[k];
    if (had) { had.hot = true; return had; }
    return (e[k] = down ? new Vec(a.length, (i) => a[i][0]) : new Vec(a[0].length, (i) => a[0][i]));
  }
  const n = down ? a.usedRows : a.usedCols, { sheet, r1, c1 } = a;
  const e = cx.wb.cached(`vec|${cx.wb.version}|${sheet.id}|${r1}|${c1}|${n}|${down ? 1 : 0}`, () => ({ uses: 0, v: null as Vec | null }));
  // ranges seen once (e.g. growing `A$1:A5` patterns) are scanned directly, so they cost no memory
  if (e.uses++ === 0) return new Vec(n, down ? (i) => sheet.read(r1 + i, c1) : (i) => sheet.read(r1, c1 + i));
  if (!e.v) { e.v = new Vec(n, down ? (i) => sheet.read(r1 + i, c1) : (i) => sheet.read(r1, c1 + i)); e.v.hot = true; }
  return e.v;
}
/** Exact search as MATCH(…,0) and VLOOKUP(…,FALSE) do it, with wildcards for text. */
function exactWild(x: Scalar, v: Vec): number {
  if (typeof x === 'string') {
    if (x.length > 255) throw ERR.VALUE;
    const re = wildcard(x);
    if (re) return v.pattern(re);
  }
  return v.exact(x);
}

// ---- MATCH family -----------------------------------------------------------------------------------------------
def('MATCH', 'Lookup', 'lookup_value, lookup_array, [match_type]', 'Returns the position of a value in a row or column', 'sas', ([x, arr, t], cx) => {
  const a = arrayArg(arr), type = t === undefined ? 1 : num(t), down = breadth(a) === 1;
  if (!down && height(a) !== 1) throw ERR.NA;
  const v = vec(cx, a, down), k: Scalar = x ?? 0;
  const i = type === 0 ? exactWild(k, v) : v.approx(k, type < 0);
  if (i < 0) throw ERR.NA;
  return i + 1;
});
const inTable = (down: boolean) => ([x, tbl, idx, rl]: any[], cx: EvalContext): Value => {
  const a = arrayArg(tbl), k = int(idx), k0: Scalar = x ?? 0;
  if (k < 1) throw ERR.VALUE;
  if (k > (down ? breadth(a) : height(a))) throw ERR.REF;
  const v = vec(cx, a, down), i = rl === undefined || bool(rl) ? v.approx(k0) : exactWild(k0, v);
  if (i < 0) throw ERR.NA;
  return down ? cellAt(a, i, k - 1) : cellAt(a, k - 1, i);
};
def('VLOOKUP', 'Lookup', 'lookup_value, table_array, col_index_num, [range_lookup]', 'Finds a value in the first column of a table and returns a value from the same row', 'sass', inTable(true));
def('HLOOKUP', 'Lookup', 'lookup_value, table_array, row_index_num, [range_lookup]', 'Finds a value in the first row of a table and returns a value from the same column', 'sass', inTable(false));
def('LOOKUP', 'Lookup', 'lookup_value, lookup_vector, [result_vector]', 'Finds a value in a sorted row or column and returns a value from the same position of another', 'saa', ([x, lv, rv], cx) => {
  const a = arrayArg(lv), R = height(a), C = breadth(a), down = R >= C;
  const i = vec(cx, a, down).approx(x ?? 0);
  if (rv === undefined) { if (i < 0) throw ERR.NA; return down ? cellAt(a, i, C - 1) : cellAt(a, R - 1, i); }
  const b = arrayArg(rv), bd = breadth(b) === 1;
  if (!bd && height(b) !== 1) throw ERR.NA;
  if (i < 0 || i >= (bd ? height(b) : breadth(b))) throw ERR.NA;
  return bd ? cellAt(b, i, 0) : cellAt(b, 0, i);
});
/** XMATCH search; returns -1 when nothing matches. */
function xmatch(x: Scalar, a: RangeVal | Matrix, mode: number, search: number, cx: EvalContext): number {
  const down = breadth(a) === 1;
  if (!down && height(a) !== 1) throw ERR.VALUE;
  if (![-1, 0, 1, 2, 3].includes(mode) || ![1, -1, 2, -2].includes(search) || (mode >= 2 && Math.abs(search) === 2)) throw ERR.VALUE;
  const v = vec(cx, a, down), last = search === -1;
  if (mode === 3) return v.pattern(regex(str(x), false), last);
  if (mode === 2 && typeof x === 'string') { const re = wildcard(x); if (re) return v.pattern(re, last); }
  if (Math.abs(search) === 1) {
    const i = v.exact(x, last);
    return i >= 0 || mode === 0 || mode === 2 ? i : v.nearest(x, mode, last);
  }
  const desc = search === -2, i = v.bound(x ?? 0, desc);
  if (i < v.n && order(v.at(i), x) === 0) return i;
  if (mode === 0) return -1;
  return (mode === 1) !== desc ? (i < v.n ? i : -1) : v.prev(i, x);
}
const optInt = (v: Scalar | undefined, d: number) => (v === undefined || v === null ? d : int(v));
def('XMATCH', 'Lookup', 'lookup_value, lookup_array, [match_mode], [search_mode]', 'Returns the position of a value in an array, with exact, nearest, wildcard or regex matching', 'sass', ([x, arr, m, s], cx) => {
  const i = xmatch(x, arrayArg(arr), optInt(m, 0), optInt(s, 1), cx);
  if (i < 0) throw ERR.NA;
  return i + 1;
});
def('XLOOKUP', 'Lookup', 'lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode]', 'Searches a range or array and returns the matching item from another range or array', 'saaass', ([x, la, ra, nf, m, s], cx) => {
  const a = arrayArg(la), b = arrayArg(ra), down = breadth(a) === 1 && (height(a) > 1 || height(b) === 1);
  if (down ? height(a) !== height(b) : breadth(a) !== breadth(b)) throw ERR.VALUE;
  const i = xmatch(x, a, optInt(m, 0), optInt(s, 1), cx);
  if (i < 0) { if (nf === undefined || nf === null) throw ERR.NA; return nf; }
  if (b instanceof RangeVal) return down ? new RangeVal(b.sheet, b.r1 + i, b.c1, b.r1 + i, b.c2) : new RangeVal(b.sheet, b.r1, b.c1 + i, b.r2, b.c1 + i);
  return down ? [b[i]] : b.map((r) => [r[i]]);
});

// ---- references -------------------------------------------------------------------------------------------------
def('INDEX', 'Lookup', 'array, row_num, [column_num], [area_num]', 'Returns the value or reference at a row and column of a range or array', 'asss', ([arr, r, c, an]) => {
  if (arr instanceof CellError) throw arr;
  let a: RangeVal | Matrix;
  const area = optInt(an, 1);
  if (arr instanceof UnionVal) { if (area < 1) throw ERR.VALUE; if (area > arr.areas.length) throw ERR.REF; a = arr.areas[area - 1]; } else { if (area < 1) throw ERR.VALUE; if (area > 1) throw ERR.REF; a = arrayArg(arr); }
  const R = height(a), C = breadth(a);
  let i = int(r), j = c === undefined ? 0 : int(c);
  if (c === undefined && R === 1) { j = i; i = 0; }
  if (i < 0 || j < 0) throw ERR.VALUE;
  if (i > R || j > C) throw ERR.REF;
  if (a instanceof RangeVal) return new RangeVal(a.sheet, i ? a.r1 + i - 1 : a.r1, j ? a.c1 + j - 1 : a.c1, i ? a.r1 + i - 1 : a.r2, j ? a.c1 + j - 1 : a.c2);
  if (i && j) return a[i - 1][j - 1];
  const rows = i ? [a[i - 1]] : a;
  return j ? rows.map((x) => [x[j - 1]]) : rows;
});
def('OFFSET', 'Lookup', 'reference, rows, cols, [height], [width]', 'Returns a reference shifted from a starting reference', 'assss', ([ref, dr, dc, h, w]) => {
  if (ref instanceof CellError) throw ref;
  const a = single(ref);
  if (!a) throw ERR.VALUE;
  const H = optInt(h, a.rows), W = optInt(w, a.cols);
  if (!H || !W) throw ERR.REF;
  const r = a.r1 + int(dr), c = a.c1 + int(dc), g = normRange(r, c, r + H - Math.sign(H), c + W - Math.sign(W));
  if (g.r1 < 0 || g.c1 < 0 || g.r2 >= MAX_ROWS || g.c2 >= MAX_COLS) throw ERR.REF;
  return new RangeVal(a.sheet, g.r1, g.c1, g.r2, g.c2);
}, { volatile: true });

/** Rectangle of an R1C1-style reference relative to a host cell, or null. */
function parseR1C1(t: string, r: number, c: number): { r1: number; c1: number; r2: number; c2: number } | null {
  const one = (s: string) => {
    const m = /^(?:R(\d+|\[-?\d+\])?)?(?:C(\d+|\[-?\d+\])?)?$/i.exec(s);
    if (!m || !s) return null;
    const co = (x: string | undefined, host: number) => (x === undefined ? host : x[0] === '[' ? host + +x.slice(1, -1) : +x - 1);
    const hasR = /^R/i.test(s), hasC = /C/i.test(s);
    return { r1: hasR ? co(m[1], r) : 0, r2: hasR ? co(m[1], r) : MAX_ROWS - 1, c1: hasC ? co(m[2], c) : 0, c2: hasC ? co(m[2], c) : MAX_COLS - 1 };
  };
  const p = t.split(':');
  if (p.length > 2) return null;
  const a = one(p[0]), b = p.length > 1 ? one(p[1]) : a;
  return a && b && { r1: Math.min(a.r1, b.r1), c1: Math.min(a.c1, b.c1), r2: Math.max(a.r2, b.r2), c2: Math.max(a.c2, b.c2) };
}
def('INDIRECT', 'Lookup', 'ref_text, [a1]', 'Returns the reference written in a text', 'ss', ([t, a1], cx) => {
  const s = str(t).trim();
  if (!s) throw ERR.REF;
  if (a1 === undefined || bool(a1)) {
    const g = parseRange(s); // plain A1 text is by far the most common
    if (g) return new RangeVal(cx.sheet, g.r1, g.c1, g.r2, g.c2);
    let f: Formula;
    try { f = cx.wb.compile(s, cx.r, cx.c); } catch { throw ERR.REF; }
    if (!['op', 'range', 'spill', 'union'].includes(f.ast.t)) throw ERR.REF;
    const v = cx.withFormula(f, null, () => cx.eval(f.ast));
    if (!isRef(v)) throw ERR.REF;
    return v;
  }
  const m = /^(?:'((?:[^']|'')+)'!|([^!']+)!)?(.+)$/.exec(s)!;
  const nm = m[1]?.replace(/''/g, "'") ?? m[2], sheet = nm === undefined ? cx.sheet : cx.wb.sheet(nm), g = parseR1C1(m[3], cx.r, cx.c);
  if (!sheet || !g || g.r1 < 0 || g.c1 < 0 || g.r2 >= MAX_ROWS || g.c2 >= MAX_COLS) throw ERR.REF;
  return new RangeVal(sheet, g.r1, g.c1, g.r2, g.c2);
}, { volatile: true });

const refArg = (v: Value): RangeVal => { if (v instanceof CellError) throw v; const r = single(v); if (!r) throw v instanceof UnionVal ? ERR.REF : ERR.VALUE; return r; };
def('ROW', 'Lookup', '[reference]', 'Returns the row number of a reference', 'a', ([v], cx) => {
  if (v === undefined) return cx.r + 1;
  const a = refArg(v), n = a.rows === MAX_ROWS ? a.usedRows : a.rows;
  return n === 1 ? a.r1 + 1 : Array.from({ length: n }, (_, i) => [a.r1 + 1 + i]);
});
def('COLUMN', 'Lookup', '[reference]', 'Returns the column number of a reference', 'a', ([v], cx) => {
  if (v === undefined) return cx.c + 1;
  const a = refArg(v), n = a.cols === MAX_COLS ? a.usedCols : a.cols;
  return n === 1 ? a.c1 + 1 : [Array.from({ length: n }, (_, i) => a.c1 + 1 + i)];
});
def('ROWS', 'Lookup', 'array', 'Returns the number of rows in a reference or array', 'a', ([v]) => height(arrayArg(v)));
def('COLUMNS', 'Lookup', 'array', 'Returns the number of columns in a reference or array', 'a', ([v]) => breadth(arrayArg(v)));
def('AREAS', 'Lookup', 'reference', 'Returns the number of areas in a reference', 'a', ([v]) => { if (v instanceof CellError) throw v; if (!isRef(v)) throw ERR.VALUE; return v instanceof UnionVal ? v.areas.length : 1; });
def('ADDRESS', 'Lookup', 'row_num, column_num, [abs_num], [a1], [sheet_text]', 'Creates a cell address as text from a row and column number', 's', ([r, c, abs, a1, sh]) => {
  const R = int(r), C = int(c), k = optInt(abs, 1);
  if (R < 1 || C < 1 || R > MAX_ROWS || C > MAX_COLS || k < 1 || k > 4) throw ERR.VALUE;
  const ar = k === 1 || k === 2, ac = k === 1 || k === 3, a = a1 === undefined || a1 === null || bool(a1);
  const t = a ? `${ac ? '$' : ''}${colName(C - 1)}${ar ? '$' : ''}${R}` : `R${ar ? R : `[${R}]`}C${ac ? C : `[${C}]`}`;
  if (sh === undefined) return t;
  const n = str(sh);
  return n === '' ? '!' + t : `${/^\[/.test(n) ? `'${n.replace(/'/g, "''")}'` : quoteSheet(n)}!${t}`;
});
def('TRANSPOSE', 'Lookup', 'array', 'Swaps the rows and columns of an array', 'a', ([v]) => {
  const a = arrayArg(v), m = isMatrix(a) ? a : a.toMatrix(a.rows === MAX_ROWS || a.cols === MAX_COLS);
  return m[0].map((_, j) => m.map((r) => r[j]));
});
def('FORMULATEXT', 'Lookup', 'reference', 'Returns the formula of a cell as text', 'a', ([v], cx) => {
  const a = refArg(v);
  const one = (i: number, j: number): Scalar => { const r = a.r1 + i, c = a.c1 + j, f = a.sheet.cell(r, c)?.f; if (!f) return ERR.NA; const t = cx.wb.formulaText(a.sheet, r, c)!; return f.cse ? `{${t}}` : t; };
  if (a.rows === 1 && a.cols === 1) return one(0, 0);
  return Array.from({ length: a.usedRows }, (_, i) => Array.from({ length: a.usedCols }, (_, j) => one(i, j)));
});
def('HYPERLINK', 'Lookup', 'link_location, [friendly_name]', 'Creates a link that opens a document, web page or place in the workbook', 's', ([u, n]) => (n === undefined ? str(u) : n));
def('IMAGE', 'Lookup', 'source, [alt_text], [sizing], [height], [width]', 'Shows an image from a web address in the cell', 's', ([src, , z, h, w]) => {
  const s = str(src).trim(), k = optInt(z, 0), given = (v: Scalar | undefined) => v !== undefined && v !== null;
  if (!s || k < 0 || k > 3) throw ERR.VALUE;
  if (k === 3 ? !(given(h) || given(w)) : given(h) || given(w)) throw ERR.VALUE;
  if ((given(h) && num(h) < 1) || (given(w) && num(w) < 1)) throw ERR.VALUE;
  return s; // the renderer draws the picture; the value is its address
});

// ---- linked records ---------------------------------------------------------------------------------------------
const AGGS = ['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA', 'UNIQUE', 'AND', 'OR', 'JOIN'];
def('LINKLOOKUP', 'Custom', 'link_text, key_range, value_range, [aggregate]', 'Looks up each key of a comma separated list and returns or aggregates the matching values', 'aaas', ([t0, kr, vr, ag], cx) => {
  const t = t0 instanceof RangeVal ? t0.at(0, 0) : isMatrix(t0) ? t0[0][0] : (t0 as Scalar), ids = t0 instanceof RangeVal ? t0.sheet.cell(t0.r1, t0.c1)?.x?.links : undefined;
  const ka = arrayArg(kr), va = arrayArg(vr), how = ag === undefined || ag === null ? '' : str(ag).toUpperCase();
  if (how && !AGGS.includes(how)) throw ERR.VALUE;
  const kd = breadth(ka) === 1, vd = breadth(va) === 1;
  if ((!kd && height(ka) !== 1) || (!vd && height(va) !== 1) || (kd ? height(ka) : breadth(ka)) !== (vd ? height(va) : breadth(va))) throw ERR.VALUE;
  const build = () => { const m = new Map<string, number>(), v = vec(cx, ka, kd); for (let i = 0; i < v.n; i++) { const x = v.at(i); if (x === null || x instanceof CellError) continue; const k = str(x).trim().toLowerCase(); if (!m.has(k)) m.set(k, i); if (typeof x !== 'string' && ka instanceof RangeVal) { const q = displayText(ka.sheet, ka.r1 + (kd ? i : 0), ka.c1 + (kd ? 0 : i)).trim().toLowerCase(); if (q && !m.has(q)) m.set(q, i); } } if (ka instanceof RangeVal && kd) for (let i = 0; i < Math.min(ka.rows, ka.sheet.rows.length - ka.r1); i++) { const id = ka.sheet.cell(ka.r1 + i, ka.c1)?.x?.rid; if (id && !m.has('\u0001' + id)) m.set('\u0001' + id, i); } return m; };
  const keys = ka instanceof RangeVal ? cx.wb.cached(`link|${cx.wb.version}|${ka.sheet.id}|${ka.r1}|${ka.c1}|${ka.r2}|${ka.c2}`, build) : build();
  const parts = str(t).split(',').map((s) => s.trim()), vals: Scalar[] = [], shown: string[] = [];
  const found: number[] = [];
  for (let i = 0; i < parts.length; i++) {
    // keys may themselves contain commas: take the longest run of parts that is a key
    for (let j = parts.length; j > i; j--) {
      const k = parts.slice(i, j).join(', ').toLowerCase(), h = k ? keys.get(k) : undefined;
      if (h !== undefined) { found.push(h); i = j - 1; break; } if (j === i + 1) found.push(-1);
    }
  }
  // links made by choosing a record know which one is meant when names repeat
  if (ids?.length === found.length) ids.forEach((id, i) => { const h = id ? keys.get('\u0001' + id) : undefined; if (h !== undefined) found[i] = h; });
  for (const h of found) if (h >= 0) { const v = vd ? cellAt(va, h, 0) : cellAt(va, 0, h); if (v instanceof CellError) throw v; vals.push(v); if (v !== null && v !== '') shown.push(typeof v !== 'string' && va instanceof RangeVal ? displayText(va.sheet, vd ? va.r1 + h : va.r1, vd ? va.c1 : va.c1 + h) : str(v)); }
  const nums = vals.filter((v): v is number => typeof v === 'number'), filled = vals.filter((v) => v !== null && v !== '');
  const flag = (v: Scalar) => { try { return bool(v); } catch { return v !== ''; } };
  switch (how) {
    case '': return vals.length === 1 ? vals[0] ?? '' : shown.join(', ');
    case 'JOIN': return shown.join(', ');
    case 'UNIQUE': { const seen = new Set<string>(); return shown.filter((s) => { const k = s.toLowerCase(); if (seen.has(k)) return false; seen.add(k); return true; }).join(', '); }
    case 'SUM': return nums.reduce((a, b) => a + b, 0);
    case 'AVERAGE': return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : '';
    case 'MIN': return nums.length ? nums.reduce((a, b) => Math.min(a, b)) : '';
    case 'MAX': return nums.length ? nums.reduce((a, b) => Math.max(a, b)) : '';
    case 'COUNT': return nums.length;
    case 'COUNTA': return filled.length;
    case 'AND': return vals.length > 0 && vals.every(flag);
    default: return vals.some(flag);
  }
});

// ---- pivot tables -----------------------------------------------------------------------------------------------
const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
/** Does a source value fall under the pivot item the caller named? */
function underItem(v: Scalar, item: Scalar, f: PivotField | undefined): boolean {
  if (item instanceof CellError) throw item;
  const g = f?.group;
  if (g && typeof v === 'number') {
    const n = typeof item === 'number' ? item : textToNumber(str(item)), t = str(item).trim().toLowerCase();
    if (typeof g === 'object') {
      const at = Math.floor((v - (g.start ?? 0)) / g.step) * g.step + (g.start ?? 0);
      return n !== null ? n === at : +(/^-?[\d.]+/.exec(t)?.[0] ?? NaN) === at;
    }
    const p = serialToParts(v);
    if (g === 'years') return n === p.y;
    if (g === 'quarters') return +(/^(?:q|qtr\s*)?([1-4])$/.exec(t)?.[1] ?? NaN) === Math.ceil(p.m / 3);
    if (g === 'months') return n === p.m || MONTHS.indexOf(t.slice(0, 3)) === p.m - 1;
    if (n === null || n < 0) return false;
    const q = serialToParts(n); return q.m === p.m && q.d === p.d; // days are grouped as `Jan 5`, whatever the year
  }
  if (v === null || v === '') return item === null || item === '' || /^\(blank\)$/i.test(str(item));
  if (equals(v, item) || textEq(str(v), str(item))) return true;
  return typeof v === 'number' && typeof item === 'string' && textToNumber(item) === v;
}
function aggregate(l: Scalar[], agg: PivotAgg): Scalar {
  const e = l.find((v) => v instanceof CellError);
  if (e) throw e;
  const n = l.filter((v): v is number => typeof v === 'number'), sum = n.reduce((a, b) => a + b, 0), mean = sum / n.length;
  const spread = (d: number) => { if (d <= 0) throw ERR.DIV0; return n.reduce((a, b) => a + (b - mean) ** 2, 0) / d; };
  switch (agg) {
    case 'sum': return sum;
    case 'count': return l.filter((v) => v !== null && v !== '').length;
    case 'countNums': return n.length;
    case 'countUnique': return new Set(l.filter((v) => v !== null && v !== '').map(keyOf)).size;
    case 'average': if (!n.length) throw ERR.DIV0; return mean;
    case 'max': return n.length ? n.reduce((a, b) => Math.max(a, b)) : 0;
    case 'min': return n.length ? n.reduce((a, b) => Math.min(a, b)) : 0;
    case 'product': return n.length ? n.reduce((a, b) => a * b, 1) : 0;
    case 'median': { if (!n.length) throw ERR.NUM; const s = n.sort((a, b) => a - b), k = s.length >> 1; return s.length % 2 ? s[k] : (s[k - 1] + s[k]) / 2; }
    case 'var': return spread(n.length - 1);
    case 'varP': return spread(n.length);
    case 'stdDev': return Math.sqrt(spread(n.length - 1));
    case 'stdDevP': return Math.sqrt(spread(n.length));
  }
}
const AGG_NAMES: Record<PivotAgg, string> = { sum: 'sum', count: 'count', average: 'average', max: 'max', min: 'min', product: 'product', countNums: 'count numbers', stdDev: 'stddev', stdDevP: 'stddevp', var: 'var', varP: 'varp', countUnique: 'distinct count', median: 'median' };
function pivotAt(sheet: Sheet, r: number, c: number): Pivot | undefined { return sheet.meta.pivots.find((p) => (p.extent ? inRange(p.extent, r, c) : p.r === r && p.c === c)); }
def('GETPIVOTDATA', 'Lookup', 'data_field, pivot_table, [field1], [item1], ...', 'Returns a value from a pivot table', 'sas', ([df, ref, ...pairs], cx) => {
  const at = refArg(ref), p = pivotAt(at.sheet, at.r1, at.c1);
  if (!p || pairs.length % 2) throw ERR.REF;
  const t = cx.wb.tableByName(p.source);
  let src: Value = t ? new RangeVal(t.sheet, t.ref.r1, t.ref.c1, t.ref.r2 - (t.totals ? 1 : 0), t.ref.c2) : cx.wb.evaluate(p.source, at.sheet, at.r1, at.c1);
  src = single(src) ?? ERR.REF;
  if (!(src instanceof RangeVal)) throw ERR.REF;
  const m = matrix(src, true), head = m[0].map((h) => str(h instanceof CellError ? '' : h).toLowerCase()), col = (n: string) => { const i = head.indexOf(n.trim().toLowerCase()); if (i < 0) throw ERR.REF; return i; };
  const want = str(df).trim().toLowerCase();
  const val = p.values.find((v) => (v.name ?? '').toLowerCase() === want || `${AGG_NAMES[v.agg]} of ${v.field.toLowerCase()}` === want) ?? p.values.find((v) => v.field.toLowerCase() === want);
  if (!val) throw ERR.REF;
  const tests: ((r: Scalar[]) => boolean)[] = [];
  for (const f of p.filters) if (f.values) { const i = col(f.field), ok = new Set(f.values.map((x) => x.toLowerCase())); const nf = src.sheet.style(src.r1 + 1, src.c1 + i).nf; // items are listed as displayed
    tests.push((r) => { const v = r[i]; return v === null || v === '' ? ok.has('') || ok.has('(blank)') : ok.has((v instanceof CellError ? v.code : str(v)).toLowerCase()) || ok.has(formatValue(v, typeof v === 'number' ? nf : undefined, cx.wb.locale).text.trim().toLowerCase()); }); }
  for (let k = 0; k < pairs.length; k += 2) {
    const n = str(pairs[k]).toLowerCase(), f = [...p.rows, ...p.cols].find((x) => x.field.toLowerCase() === n);
    if (!f && !p.filters.some((x) => x.field.toLowerCase() === n)) throw ERR.REF;
    const i = col(n); tests.push((r) => underItem(r[i], pairs[k + 1], f));
  }
  const rows = m.slice(1).filter((r) => tests.every((q) => q(r)));
  if (!rows.length) throw ERR.REF;
  const c = col(val.field);
  return aggregate(rows.map((r) => r[c]), val.agg);
}, { volatile: true });
