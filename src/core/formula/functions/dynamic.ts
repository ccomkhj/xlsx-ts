import { MAX_COLS, MAX_ROWS } from '../../address.js';
import { CellError, ERR } from '../../errors.js';
import type { Node } from '../ast.js';
import { bool, compare, int, matrix, num, scalar, str } from '../coerce.js';
import type { EvalContext } from '../evaluate.js';
import { def } from '../registry.js';
import { isMatrix, LambdaVal, RangeVal, UnionVal, type Matrix, type Scalar, type Value } from '../values.js';
import { arrayArg, single } from './lookup.js';

const whole = (v: RangeVal) => v.rows === MAX_ROWS || v.cols === MAX_COLS;
/** Array argument as a matrix. Whole columns/rows are clipped to the used extent. */
const arr = (v: Value | undefined): Matrix => { const a = arrayArg(v); return isMatrix(a) ? a : a.toMatrix(whole(a)); };
const opt = <T>(v: Value | undefined, f: (v: Scalar) => T, d: T): T => { if (v === undefined || v === null) return d; const x = scalar(v); if (x instanceof CellError) throw x; return f(x); };
const nonEmpty = (m: Matrix): Matrix => { if (!m.length || !m[0].length) throw ERR.CALC; return m; };
const flip = (m: Matrix): Matrix => m[0].map((_, j) => m.map((r) => r[j]));
/** Identity of a value for grouping: case-insensitive text, types kept apart. */
const keyOf = (v: Scalar) => (typeof v === 'string' ? 's' + v.toLowerCase() : typeof v === 'number' ? 'n' + v : v === null ? '-' : v instanceof CellError ? 'e' + v.code : 'b' + v);

// ---- sorting ----------------------------------------------------------------------------------------------------
/** Worksheet sort order: numbers, text, logicals, errors; blanks last in both directions. */
export function sortCompare(a: Scalar, b: Scalar, desc: boolean): number {
  if (a === null || b === null) return a === b ? 0 : a === null ? 1 : -1;
  const ea = a instanceof CellError, eb = b instanceof CellError;
  const c = ea || eb ? +ea - +eb : compare(a, b);
  return desc ? -c : c;
}
const direction = (v: Scalar) => { const n = int(v ?? 1); if (n !== 1 && n !== -1) throw ERR.VALUE; return n === -1; };
def('SORT', 'Array', 'array, [sort_index], [sort_order], [by_col]', 'Sorts the rows or columns of an array', 'a', ([a, ix, ord, bc]) => {
  const byCol = opt(bc, bool, false), m = byCol ? flip(arr(a)) : arr(a);
  const keys = (ix === undefined || ix === null ? [1] : arr(ix).flat()).map((x) => int(x)), dirs = (ord === undefined || ord === null ? [1] : arr(ord).flat()).map(direction);
  if (keys.some((k) => k < 1 || k > m[0].length) || (dirs.length > 1 && dirs.length !== keys.length)) throw ERR.VALUE;
  const rows = m.map((r, i) => ({ r, i })).sort((p, q) => { for (let k = 0; k < keys.length; k++) { const c = sortCompare(p.r[keys[k] - 1], q.r[keys[k] - 1], dirs[k] ?? dirs[0]); if (c) return c; } return p.i - q.i; }).map((x) => x.r);
  return byCol ? flip(rows) : rows;
});
def('SORTBY', 'Array', 'array, by_array1, [sort_order1], [by_array2], [sort_order2], ...', 'Sorts an array by the values of other rows or columns', 'a', ([a, ...by]) => {
  const m = arr(a), keys: { v: Scalar[]; desc: boolean }[] = [];
  let down: boolean | null = null;
  for (let i = 0; i < by.length; i += 2) {
    const b = arr(by[i]), d = b[0].length === 1 && b.length === m.length ? true : b.length === 1 && b[0].length === m[0].length ? false : null;
    if (d === null || (down !== null && d !== down && b.length !== b[0].length)) throw ERR.VALUE;
    down ??= d;
    keys.push({ v: b.flat(), desc: opt(by[i + 1], direction, false) });
  }
  const idx = keys[0].v.map((_, i) => i).sort((p, q) => { for (const k of keys) { const c = sortCompare(k.v[p], k.v[q], k.desc); if (c) return c; } return p - q; });
  return down ? idx.map((i) => m[i]) : m.map((r) => idx.map((i) => r[i]));
});

// ---- selecting --------------------------------------------------------------------------------------------------
const test = (v: Scalar) => { if (v instanceof CellError) throw v; return bool(v); };
def('FILTER', 'Array', 'array, include, [if_empty]', 'Keeps the rows or columns of an array that meet a condition', 'a', ([a, inc, empty]) => {
  const src = arrayArg(a), m = arr(a), f = arr(inc), open = src instanceof RangeVal && whole(src);
  let out: Matrix;
  // conditions over whole columns may come from a sheet with another extent
  if (f[0].length === 1 && (f.length === m.length || (open && f.length > 1))) out = m.filter((_, i) => i < f.length && test(f[i][0]));
  else if (f.length === 1 && (f[0].length === m[0].length || (open && f[0].length > 1))) { const on = f[0].map(test); out = m.map((r) => r.filter((_, j) => on[j])); } else throw ERR.VALUE;
  if (out.length && out[0].length) return out;
  if (empty === undefined || empty === null) throw ERR.CALC;
  return empty;
});
def('UNIQUE', 'Array', 'array, [by_col], [exactly_once]', 'Returns the distinct rows or columns of an array', 'a', ([a, bc, once]) => {
  const src = arrayArg(a), byCol = opt(bc, bool, false), m = byCol ? flip(arr(a)) : arr(a), seen = new Map<string, { r: Scalar[]; n: number }>();
  const add = (r: Scalar[], n = 1) => { const k = r.length === 1 ? keyOf(r[0]) : r.map(keyOf).join('\u0001'), h = seen.get(k); if (h) h.n += n; else seen.set(k, { r, n }); };
  m.forEach((r) => add(r));
  // the clipped remainder of a whole column still holds blank cells
  if (src instanceof RangeVal && (byCol ? src.cols - m.length : src.rows - m.length) > 0) add(m[0].map(() => null), 2);
  const rows = [...seen.values()].filter((x) => !opt(once, bool, false) || x.n === 1).map((x) => x.r);
  nonEmpty(rows);
  return byCol ? flip(rows) : rows;
});
/** Bounds kept by TAKE (n) or DROP (n) along an axis of `len`. */
function part(len: number, n: number | null, drop: boolean): [number, number] {
  if (n === null) return [0, len];
  if (!drop) { if (n === 0) throw ERR.CALC; return n > 0 ? [0, Math.min(n, len)] : [Math.max(0, len + n), len]; }
  const g: [number, number] = n >= 0 ? [n, len] : [0, len + n];
  if (g[0] >= g[1]) throw ERR.CALC;
  return g;
}
const slicer = (drop: boolean) => ([a, r, c]: any[]): Value => {
  const src = arrayArg(a), n = (v: Scalar | undefined) => (v === undefined || v === null ? null : int(v));
  const R = isMatrix(src) ? src.length : src.rows, C = isMatrix(src) ? src[0].length : src.cols;
  const [r1, r2] = part(R, n(r), drop), [c1, c2] = part(C, n(c), drop);
  return isMatrix(src) ? src.slice(r1, r2).map((x) => x.slice(c1, c2)) : new RangeVal(src.sheet, src.r1 + r1, src.c1 + c1, src.r1 + r2 - 1, src.c1 + c2 - 1);
};
def('TAKE', 'Array', 'array, rows, [columns]', 'Returns rows or columns from the start (or, if negative, the end) of an array', 'ass', slicer(false));
def('DROP', 'Array', 'array, rows, [columns]', 'Removes rows or columns from the start (or, if negative, the end) of an array', 'ass', slicer(true));
const positions = (args: Value[], n: number) => args.flatMap((v) => arr(v).flat()).map((v) => { const k = int(v); if (k === 0 || Math.abs(k) > n) throw ERR.VALUE; return k > 0 ? k - 1 : n + k; });
def('CHOOSECOLS', 'Array', 'array, col_num1, [col_num2], ...', 'Returns the given columns of an array', 'a', ([a, ...cs]) => { const m = arr(a), ix = positions(cs, m[0].length); return m.map((r) => ix.map((j) => r[j])); });
def('CHOOSEROWS', 'Array', 'array, row_num1, [row_num2], ...', 'Returns the given rows of an array', 'a', ([a, ...rs]) => { const m = arr(a); return positions(rs, m.length).map((i) => m[i]); });
def('TRIMRANGE', 'Array', 'range, [trim_rows], [trim_cols]', 'Leaves out empty rows and columns around the edges of a range: 0 none, 1 leading, 2 trailing, 3 both', 'ass', ([a, tr, tc]) => {
  const src = arrayArg(a), R = opt(tr, int, 3), C = opt(tc, int, 3);
  if (R < 0 || R > 3 || C < 0 || C > 3) throw ERR.VALUE;
  let r1 = Infinity, r2 = -1, c1 = Infinity, c2 = -1;
  const hit = (v: Scalar, i: number, j: number) => { if (v === null) return; if (i < r1) r1 = i; if (i > r2) r2 = i; if (j < c1) c1 = j; if (j > c2) c2 = j; };
  if (isMatrix(src)) src.forEach((r, i) => r.forEach((v, j) => hit(v, i, j))); else src.each(hit);
  if (r2 < 0) throw ERR.REF;
  const H = isMatrix(src) ? src.length : src.rows, W = isMatrix(src) ? src[0].length : src.cols;
  if (!(R & 1)) r1 = 0; if (!(R & 2)) r2 = H - 1; if (!(C & 1)) c1 = 0; if (!(C & 2)) c2 = W - 1;
  return isMatrix(src) ? src.slice(r1, r2 + 1).map((x) => x.slice(c1, c2 + 1)) : new RangeVal(src.sheet, src.r1 + r1, src.c1 + c1, src.r1 + r2, src.c1 + c2);
});

// ---- reshaping --------------------------------------------------------------------------------------------------
/** Functions stacked with HSTACK/VSTACK for GROUPBY and PIVOTBY. In a cell it is an error, like any LAMBDA. */
class LambdaList extends LambdaVal {
  labels?: string[];
  constructor(readonly items: LambdaVal[], readonly vertical: boolean) { super([], { t: 'missing' }, null, null, () => ERR.VALUE); }
}
function stackLambdas(args: Value[], vertical: boolean): Value | null {
  if (!args.some((v) => v instanceof LambdaVal)) return null;
  const [f, l] = args;
  if (args.length === 2 && f instanceof LambdaList && f.vertical !== vertical && !(l instanceof LambdaVal)) { // a row of labels under a row of functions
    const t = arr(l).flat().map(str);
    if (t.length !== f.items.length) throw ERR.VALUE;
    const o = new LambdaList(f.items, f.vertical); o.labels = t; return o;
  }
  if (!args.every((v) => v instanceof LambdaVal && !(v instanceof LambdaList))) throw ERR.VALUE;
  return new LambdaList(args as LambdaVal[], vertical);
}
def('HSTACK', 'Array', 'array1, [array2], ...', 'Places arrays side by side', 'a', (args) => {
  const fs = stackLambdas(args, false);
  if (fs) return fs;
  const ms = args.map(arr), R = Math.max(...ms.map((m) => m.length));
  return Array.from({ length: R }, (_, i) => ms.flatMap((m) => m[i] ?? m[0].map(() => ERR.NA)));
});
def('VSTACK', 'Array', 'array1, [array2], ...', 'Places arrays on top of each other', 'a', (args) => {
  const fs = stackLambdas(args, true);
  if (fs) return fs;
  const ms = args.map(arr), C = Math.max(...ms.map((m) => m[0].length)), out: Matrix = [];
  for (const m of ms) for (const r of m) out.push(r.length === C ? r : [...r, ...new Array(C - r.length).fill(ERR.NA)]);
  return out;
});
const flat = (toCol: boolean) => ([a, ig, sc]: any[]): Value => {
  const m = arr(a), k = opt(ig, int, 0), by = opt(sc, bool, false);
  if (k < 0 || k > 3) throw ERR.VALUE;
  const l = (by ? flip(m) : m).flat().filter((v) => !((k & 1 && v === null) || (k & 2 && v instanceof CellError)));
  if (!l.length) throw ERR.CALC;
  return toCol ? l.map((v) => [v]) : [l];
};
def('TOCOL', 'Array', 'array, [ignore], [scan_by_column]', 'Returns an array as one column, optionally without blanks (1), errors (2) or both (3)', 'ass', flat(true));
def('TOROW', 'Array', 'array, [ignore], [scan_by_column]', 'Returns an array as one row, optionally without blanks (1), errors (2) or both (3)', 'ass', flat(false));
const wrap = (rows: boolean) => ([a, n, p]: any[]): Value => {
  const m = arr(a), k = int(n), pad = p === undefined || p === null ? ERR.NA : scalar(p);
  if (m.length !== 1 && m[0].length !== 1) throw ERR.VALUE;
  if (k < 1) throw ERR.NUM;
  const l = m.flat(), out: Matrix = [];
  for (let i = 0; i < l.length; i += k) { const r = l.slice(i, i + k); while (r.length < k && l.length > k) r.push(pad); out.push(r); }
  return rows ? out : flip(out);
};
def('WRAPROWS', 'Array', 'vector, wrap_count, [pad_with]', 'Wraps a row or column into rows of a given length', 'asa', wrap(true));
def('WRAPCOLS', 'Array', 'vector, wrap_count, [pad_with]', 'Wraps a row or column into columns of a given length', 'asa', wrap(false));
def('EXPAND', 'Array', 'array, rows, [columns], [pad_with]', 'Pads an array to the given number of rows and columns', 'assa', ([a, r, c, p]) => {
  const m = arr(a), R = opt(r, int, m.length), C = opt(c, int, m[0].length), pad = p === undefined || p === null ? ERR.NA : scalar(p);
  if (R < m.length || C < m[0].length) throw ERR.VALUE;
  if (R * C > 5e6) throw ERR.NUM;
  return Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => (i < m.length && j < m[0].length ? m[i][j] : pad)));
});

// ---- GROUPBY / PIVOTBY ------------------------------------------------------------------------------------------
interface Fn { f: LambdaVal; name: string }
interface Calc { fn: Fn; col: number }
interface Group { label: Scalar; labels: Scalar[]; level: number; rows: number[]; kids: Group[]; parent: Group | null; /** Subtotal or grand total line. */ total: boolean }

/** Name of an eta-reduced function given directly as an argument, such as the SUM in GROUPBY(a,b,SUM). */
function nodeName(n: Node, cx: EvalContext): string { const o = n.t === 'op' ? cx.formula.ops[n.i] : null; return o?.t === 'name' ? o.name.toUpperCase() : ''; }
function functions(node: Node, cx: EvalContext): { fns: Fn[]; vertical: boolean; labels?: string[] } {
  const v = cx.eval(node);
  if (v instanceof CellError) throw v;
  if (!(v instanceof LambdaVal)) throw ERR.VALUE;
  const name = (f: LambdaVal, n: Node | undefined) => (f as { name?: string }).name?.toUpperCase() || (f.native && n ? nodeName(n, cx) : '') || 'CUSTOM';
  if (!(v instanceof LambdaList)) return { fns: [{ f: v, name: name(v, node) }], vertical: false };
  let at: Node = node;
  while (at.t === 'call' && /^[HV]STACK$/.test(at.name) && at.args[0]?.t === 'call' && /^[HV]STACK$/.test(at.args[0].name)) at = at.args[0];
  const args = at.t === 'call' ? at.args : [];
  return { fns: v.items.map((f, i) => ({ f, name: name(f, args[i]) })), vertical: v.vertical, labels: v.labels };
}
/** Everything GROUPBY and PIVOTBY share: aligned data rows, calculations and header names. */
class Source {
  readonly data: number[] = [];
  readonly calcs: Calc[][]; // one list per output line of a group (several when functions are stacked vertically)
  readonly names: { rows: string[]; cols: string[]; vals: string[] };
  readonly show: boolean;
  constructor(readonly cx: EvalContext, readonly row: Matrix | null, readonly col: Matrix | null, readonly val: Matrix, readonly fx: ReturnType<typeof functions>, headers: number | null, filter: Matrix | null) {
    const n = val.length, V = val[0].length;
    if ((row && row.length !== n) || (col && col.length !== n) || (headers !== null && (headers < 0 || headers > 3))) throw ERR.VALUE;
    const has = headers === null ? typeof val[0][0] === 'string' && typeof val[1]?.[0] === 'number' : headers === 1 || headers === 3;
    this.show = headers === 2 || headers === 3;
    const title = (m: Matrix | null, kind: string) => (m ? m[0].map((v, j) => (has ? str(v instanceof CellError ? v.code : v) : `${kind} ${j + 1}`)) : []);
    this.names = { rows: title(row, 'Row Field'), cols: title(col, 'Column Field'), vals: title(val, 'Value') };
    if (filter && filter.length === 1 && filter[0].length > 1) filter = flip(filter);
    if (filter && (filter[0].length !== 1 || (filter.length !== n && filter.length !== n - +has))) throw ERR.VALUE;
    for (let i = has ? 1 : 0; i < n; i++) if (!filter || test(filter[filter.length === n ? i : i - 1][0])) this.data.push(i);
    if (!this.data.length) throw ERR.CALC;
    const all = Array.from({ length: V }, (_, j) => j), F = fx.fns;
    this.calcs = fx.vertical ? F.map((fn) => all.map((col) => ({ fn, col })))
      : [F.length > 1 && F.length === V ? F.map((fn, j) => ({ fn, col: j })) : all.flatMap((col) => F.map((fn) => ({ fn, col })))];
  }
  get multi() { return this.fx.fns.length > 1 && !this.fx.vertical; }
  /** Names over the calculated columns: functions when there are several, otherwise the value fields. */
  calcNames(): string[] {
    const F = this.fx.fns.length;
    return this.calcs[0].map((c, k) => (this.multi ? this.fx.labels?.[F === this.calcs[0].length ? k : k % F] ?? c.fn.name : this.names.vals[c.col]));
  }
  run(c: Calc, rows: number[], total: number[]): Scalar {
    const { f, name } = c.fn, col = (l: number[]): Matrix => l.map((i) => [this.val[i][c.col]]);
    const two = f.native ? name === 'PERCENTOF' : f.params.length > 1;
    const v = this.cx.call(f, two ? [col(rows), col(total)] : [col(rows)]);
    if (v instanceof LambdaVal || v instanceof UnionVal) return ERR.CALC;
    if (isMatrix(v) && (v.length > 1 || v[0].length > 1)) return ERR.CALC;
    if (v instanceof RangeVal && (v.rows > 1 || v.cols > 1)) return ERR.CALC;
    return scalar(v);
  }
  /** Lines of one axis, sorted and with totals in place. */
  axis(m: Matrix | null, depthArg: Value | undefined, sortArg: Value | undefined, flatTable: boolean): Group[] {
    const root: Group = { label: null, labels: [], level: 0, rows: this.data, kids: [], parent: null, total: true };
    if (!m) return [root];
    const K = m[0].length, depth = depthArg === undefined || depthArg === null ? 1 : opt(depthArg, int, 1), abs = Math.abs(depth);
    if (abs > Math.max(1, K) || (flatTable && abs > 1)) throw ERR.VALUE;
    const order = sortArg === undefined || sortArg === null ? [] : arr(sortArg).flat().map((v) => int(v));
    const V = this.calcs[0].length;
    if (order.some((o) => o === 0 || Math.abs(o) > K + V) || (order.length > 1 && order.some((o) => Math.abs(o) > K))) throw ERR.VALUE;
    const index = new Map<string, Group>();
    for (const i of this.data) {
      let g = root, key = '';
      for (let k = 0; k < K; k++) {
        const v = m[i][k]; key += '\u0001' + keyOf(v);
        let h = index.get(key);
        if (!h) { h = { label: v ?? '', labels: [...g.labels, v ?? ''], level: k + 1, rows: [], kids: [], parent: g, total: false }; index.set(key, h); g.kids.push(h); }
        h.rows.push(i); g = h;
      }
    }
    const byValue = order.length === 1 && Math.abs(order[0]) > K ? order[0] : 0;
    const memo = new Map<Group, Scalar>(), value = (g: Group) => { let v = memo.get(g); if (v === undefined) memo.set(g, (v = this.run(this.calcs[0][Math.abs(byValue) - K - 1], g.rows, this.data))); return v; };
    const desc = (level: number) => order.includes(-level);
    if (flatTable) {
      const leaves: Group[] = [], walk = (g: Group) => { if (g.level === K) leaves.push(g); else g.kids.forEach(walk); };
      walk(root);
      const seq = [...order.filter((o) => Math.abs(o) <= K), ...Array.from({ length: K }, (_, k) => k + 1).filter((k) => !order.some((o) => Math.abs(o) === k))];
      leaves.sort((a, b) => { if (byValue) { const c = sortCompare(value(a), value(b), byValue < 0); if (c) return c; } for (const o of seq) { const c = sortCompare(a.labels[Math.abs(o) - 1], b.labels[Math.abs(o) - 1], o < 0); if (c) return c; } return 0; });
      return depth === 0 ? leaves : depth > 0 ? [...leaves, root] : [root, ...leaves];
    }
    const out: Group[] = [], visit = (g: Group) => {
      const sub = g.level < abs && depth !== 0 && g.level < K;
      const line: Group = { ...g, total: true };
      if (sub && depth < 0) out.push(line);
      g.kids.sort((a, b) => (byValue && sortCompare(value(a), value(b), byValue < 0)) || sortCompare(a.label, b.label, desc(a.level)));
      for (const k of g.kids) if (k.level === K) out.push(k); else visit(k);
      if (sub && depth > 0) out.push(line);
    };
    visit(root);
    return out;
  }
  /** Header cells of a line, padded to the number of fields. */
  static labels(g: Group, K: number, deep: boolean): Scalar[] {
    if (!K) return [];
    const l: Scalar[] = g.level === 0 ? [deep ? 'Grand Total' : 'Total'] : [...g.labels];
    while (l.length < K) l.push('');
    return l;
  }
}
const lazyArgs = (nodes: Node[], cx: EvalContext, fnAt: number) => nodes.map((n, i) => { if (i === fnAt) return null; const v = n.t === 'missing' ? null : cx.eval(n); if (v instanceof CellError) throw v; return v; });
const never = () => ERR.VALUE;
const guard = (f: (a: Node[], cx: EvalContext) => Value) => (a: Node[], cx: EvalContext): Value => { try { return f(a, cx); } catch (e) { if (e instanceof CellError) return e; throw e; } };
const isDeep = (v: Value | undefined) => Math.abs(opt(v, int, 1)) > 1;
const fields = (v: Value | undefined) => (v === undefined || v === null ? null : arr(v));

def('GROUPBY', 'Array', 'row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array], [field_relationship]', 'Groups rows and aggregates values, like a pivot table with row fields', 'a', never, {
  lazy: guard((nodes, cx) => {
    const a = lazyArgs(nodes, cx, 2), row = arr(a[0]), rel = opt(a[7], int, 0);
    if (rel !== 0 && rel !== 1) throw ERR.VALUE;
    const s = new Source(cx, row, null, arr(a[1]), functions(nodes[2], cx), a[3] === undefined || a[3] === null ? null : opt(a[3], int, 0), fields(a[6]));
    const K = row[0].length, lines = s.axis(row, a[4], a[5], rel === 1), tall = s.fx.vertical, out: Matrix = [], deep = isDeep(a[4]);
    const mid = tall ? [''] : [];
    if (s.multi) out.push([...new Array(K).fill(''), ...mid, ...s.calcNames()]);
    if (s.show) out.push([...s.names.rows, ...mid, ...s.calcs[0].map((c) => s.names.vals[c.col])]);
    for (const g of lines) s.calcs.forEach((cs, k) => out.push([...Source.labels(g, K, deep), ...(tall ? [s.fx.labels?.[k] ?? cs[0].fn.name] : []), ...cs.map((c) => s.run(c, g.rows, s.data))]));
    return out;
  }),
});
def('PIVOTBY', 'Array', 'row_fields, col_fields, values, function, [field_headers], [row_total_depth], [row_sort_order], [col_total_depth], [col_sort_order], [filter_array], [relative_to]', 'Groups values by rows and columns and aggregates them, like a pivot table', 'a', never, {
  lazy: guard((nodes, cx) => {
    const a = lazyArgs(nodes, cx, 3), row = fields(a[0]), col = fields(a[1]), rel = opt(a[10], int, 0);
    if (rel < 0 || rel > 4) throw ERR.VALUE;
    const s = new Source(cx, row, col, arr(a[2]), functions(nodes[3], cx), a[4] === undefined || a[4] === null ? null : opt(a[4], int, 0), fields(a[9]));
    const Kr = row ? row[0].length : 0, Kc = col ? col[0].length : 0, tall = s.fx.vertical, M = s.calcs[0].length;
    const rows = s.axis(row, a[5], a[6], false), cols = s.axis(col, a[7], a[8], false);
    const sets = new Map<Group, Set<number>>(), setOf = (g: Group) => { let x = sets.get(g); if (!x) sets.set(g, (x = new Set(g.rows))); return x; };
    const both = (g: Group, h: Group) => (h.level === 0 ? g.rows : g.level === 0 ? h.rows : g.rows.filter((i) => setOf(h).has(i)));
    const lead: Scalar[] = new Array(Kr + (tall ? 1 : 0)).fill(''), out: Matrix = [];
    if (s.show && Kc) out.push([...lead, ...cols.flatMap((_, j) => Array.from({ length: M }, (_, k) => s.names.cols[j * M + k] ?? ''))]);
    for (let k = 0; k < Kc; k++) out.push([...lead, ...cols.flatMap((h) => new Array<Scalar>(M).fill(Source.labels(h, Kc, isDeep(a[7]))[k]))]);
    const title = [...s.names.rows, ...(tall ? [''] : [])];
    if (s.multi) out.push([...lead, ...cols.flatMap(() => s.calcNames())]);
    if (s.show || (!s.multi && M > 1)) out.push([...(s.show ? title : lead), ...cols.flatMap(() => s.calcs[0].map((c) => s.names.vals[c.col]))]);
    for (const g of rows) s.calcs.forEach((cs, k) => {
      const line: Scalar[] = [...Source.labels(g, Kr, isDeep(a[5])), ...(tall ? [s.fx.labels?.[k] ?? cs[0].fn.name] : [])];
      for (const h of cols) {
        const l = both(g, h);
        const base = rel === 0 ? h.rows : rel === 1 ? g.rows : rel === 2 ? s.data : rel === 3 ? both(g, h.parent ?? h) : both(g.parent ?? g, h);
        for (const c of cs) line.push(l.length ? s.run(c, l, base) : '');
      }
      out.push(line);
    });
    return out;
  }),
});
