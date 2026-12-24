import { EditError } from './edit.js';
import { cellRange, inRange, intersects, MAX_COLS, MAX_ROWS, rangeName, type Range } from './address.js';
import { serialToParts } from './dates.js';
import { CellError, ERR } from './errors.js';
import { compare } from './formula/coerce.js';
import type { Formula } from './formula/formula.js';
import { isMatrix, isScalar, RangeVal, UnionVal, type Scalar, type Scope } from './formula/values.js';
import type { Pivot, PivotAgg, PivotField, PivotValue } from './model.js';
import { formatValue, isDateFormat } from './numfmt.js';
import type { Sheet } from './sheet.js';
import type { StylePatch } from './style.js';
import type { Workbook } from './workbook.js';

export interface PivotSource { sheet: Sheet; /** Body rows only. */ body: Range; headers: string[] }
export interface PivotCell { v: Scalar; nf?: string; kind: 'header' | 'label' | 'value' | 'filter' | 'empty'; bold?: boolean; indent?: number; align?: 'left' | 'right' | 'center' }
export interface PivotLine {
  kind: 'item' | 'group' | 'subtotal' | 'grand';
  /** Item labels from the outermost field inward. */
  path: string[]; depth: number;
  /** Group rows can be toggled through `PivotField.collapsed` with `key`. */
  expandable?: boolean; collapsed?: boolean; key?: string;
  /** Index into `pivot.values` (columns only). */ value?: number;
}
export interface PivotResult {
  /** Dense grid of what is written to the sheet, from (pivot.r, pivot.c). */
  cells: PivotCell[][]; rows: number; cols: number;
  /** Offset of the first value cell. */
  bodyRow: number; bodyCol: number;
  /** One per body row / body column, starting at bodyRow / bodyCol. */
  rowLines: PivotLine[]; colLines: PivotLine[];
  /** Grid row of each page filter. */
  filterRows: number[];
  /** Source records that passed the filters. */
  records: number;
}
export interface PivotFieldInfo {
  name: string; type: 'number' | 'text' | 'date' | 'boolean' | 'mixed' | 'empty'; nf?: string;
  /** Distinct items in display order, at most 10,000. */
  items: { label: string; value: Scalar; count: number }[]; distinct: number;
}
/** Key of one group inside its parents, for `PivotField.collapsed`; a bare label collapses that item everywhere. */
export const pivotItemKey = (path: string[]) => path.join('\u001f');

const AGG_NAME: Record<PivotAgg, string> = { sum: 'Sum', count: 'Count', average: 'Average', max: 'Max', min: 'Min', product: 'Product', countNums: 'Count Numbers', stdDev: 'StdDev', stdDevP: 'StdDevp', var: 'Var', varP: 'Varp', countUnique: 'Distinct Count', median: 'Median' };
export const pivotValueName = (v: PivotValue) => v.name || `${AGG_NAME[v.agg]} of ${v.field}`;
const BLANK = '(blank)';

// ---- source -----------------------------------------------------------------------------------------------------
/** Locate the records behind a source reference, name or table name. Throws with a readable message. */
export function pivotSource(wb: Workbook, source: string, sheet: Sheet = wb.sheets[0]): PivotSource {
  const t = wb.tableByName(source.trim());
  let s: Sheet, body: Range, headers: string[] | null = null;
  if (t) {
    s = t.sheet;
    body = { ...t.ref, r1: t.ref.r1 + (t.header ? 1 : 0), r2: t.ref.r2 - (t.totals ? 1 : 0) };
    headers = t.columns.map((c) => c.name);
  } else {
    const v = wb.evaluate(source, sheet);
    const g = v instanceof UnionVal && v.areas.length === 1 ? v.areas[0] : v;
    if (!(g instanceof RangeVal)) throw new Error(`The pivot source “${source}” is not a valid range or table.`);
    s = g.sheet;
    const c2 = Math.min(g.c2, Math.max(g.c1, s.colCount - 1));
    let r2 = Math.min(g.r2, Math.max(g.r1, s.rowCount - 1));
    if (g.r2 - g.r1 > 100000 || r2 < g.r2) while (r2 > g.r1 && !(s.rows[r2]?.some((x, c) => x && c >= g.c1 && c <= c2 && x.v !== null))) r2--;
    body = { r1: g.r1 + 1, c1: g.c1, r2, c2 };
  }
  if (!headers) {
    headers = [];
    for (let c = body.c1; c <= body.c2; c++) headers.push(formatValue(read(s, body.r1 - 1, c), nfAt(s, body.r1 - 1, c), wb.locale).text.trim());
  }
  const seen = new Set<string>();
  headers = headers.map((h, i) => { const b = h || `Column${i + 1}`; let n = b; for (let k = 2; seen.has(n.toLowerCase()); k++) n = b + k; seen.add(n.toLowerCase()); return n; });
  return { sheet: s, body, headers };
}
function read(s: Sheet, r: number, c: number): Scalar {
  const x = s.rows[r]?.[c];
  if (!x) return null;
  if (!x.node && !x.p) return x.v;
  try { return s.read(r, c); } catch (e) { if (e instanceof CellError) return e; throw e; }
}
const nfAt = (s: Sheet, r: number, c: number): string | undefined => { const i = s.rows[r]?.[c]?.s; return i ? s.wb.styles.get(i).nf : undefined; };
function column(src: PivotSource, i: number): { v: Scalar[]; nf?: string } {
  const { sheet: s, body: b } = src, c = b.c1 + i, n = Math.max(0, b.r2 - b.r1 + 1), v: Scalar[] = new Array(n);
  let nf: string | undefined, found = false;
  for (let k = 0; k < n; k++) {
    const x = (v[k] = read(s, b.r1 + k, c));
    if (!found && typeof x === 'number') { found = true; nf = nfAt(s, b.r1 + k, c); }
  }
  return { v, nf };
}

// ---- items ------------------------------------------------------------------------------------------------------
interface Item { label: string; v: Scalar; nf?: string; /** Position in ascending order. */ ord: number }
/** Dictionary-encoded column. */
interface Dim { ids: Int32Array; items: Item[] }
const keyOf = (v: Scalar): string | number => (typeof v === 'number' ? v : v === null || v === '' ? 'b' : typeof v === 'string' ? 's' + v.toLowerCase() : v instanceof CellError ? 'e' + v.code : v ? 'T' : 'F');
const itemRank = (v: Scalar) => (v === null ? 2 : v instanceof CellError ? 1 : 0);
const compareItems = (a: Scalar, b: Scalar) => itemRank(a) - itemRank(b) || (itemRank(a) ? 0 : compare(a, b));

function encode(wb: Workbook, col: { v: Scalar[]; nf?: string }, group?: PivotField['group']): Dim {
  const L = wb.locale, ids = new Int32Array(col.v.length), raw: { v: Scalar; label: string; nf?: string; sort: Scalar }[] = [], ix = new Map<string | number, number>();
  let make: ((v: number) => { k: string | number; v: Scalar; label: string; sort: number; nf?: string }) | null = null;
  if (typeof group === 'string') make = (d) => {
    const p = serialToParts(d);
    if (group === 'years') return { k: 'g' + p.y, v: p.y, label: String(p.y), sort: p.y, nf: '0' };
    if (group === 'quarters') { const q = Math.floor((p.m - 1) / 3) + 1; return { k: 'g' + q, v: 'Q' + q, label: 'Q' + q, sort: q }; }
    if (group === 'months') return { k: 'g' + p.m, v: L.monthsShort[p.m - 1], label: L.monthsShort[p.m - 1], sort: p.m };
    const t = L.dateOrder === 'mdy' ? `${L.monthsShort[p.m - 1]} ${p.d}` : `${p.d} ${L.monthsShort[p.m - 1]}`;
    return { k: 'g' + (p.m * 100 + p.d), v: t, label: t, sort: p.m * 100 + p.d };
  };
  else if (group) {
    const step = group.step > 0 ? group.step : 1;
    let lo = Infinity, ints = Number.isInteger(step);
    for (const v of col.v) if (typeof v === 'number') { if (v < lo) lo = v; if (ints && !Number.isInteger(v)) ints = false; }
    const start = group.start ?? (Number.isFinite(lo) ? Math.floor(lo / step + 1e-9) * step : 0), fix = (x: number) => +x.toPrecision(12);
    const nf = col.nf && !isDateFormat(col.nf) ? col.nf : undefined, tx = (x: number) => formatValue(fix(x), nf, L).text.trim();
    make = (v) => {
      if (v < start) { const t = `<${tx(start)}`; return { k: 'g<', v: t, label: t, sort: -Infinity }; }
      const i = Math.floor((v - start) / step + 1e-9), a = start + i * step, t = `${tx(a)}${a < 0 ? ' to ' : '-'}${tx(ints ? a + step - 1 : a + step)}`;
      return { k: 'g' + i, v: ints && step === 1 ? a : t, label: ints && step === 1 ? tx(a) : t, sort: i };
    };
  }
  const memo = make ? new Map<number, number>() : null;
  for (let i = 0; i < col.v.length; i++) {
    const v = col.v[i];
    let id: number | undefined;
    if (make && typeof v === 'number') {
      id = memo!.get(v);
      if (id === undefined) {
        const m = make(v);
        id = ix.get(m.k);
        if (id === undefined) { ix.set(m.k, (id = raw.length)); raw.push(m); }
        memo!.set(v, id);
      }
    } else {
      const k = keyOf(v);
      id = ix.get(k);
      if (id === undefined) {
        ix.set(k, (id = raw.length));
        const blank = v === null || v === '';
        raw.push({ v: blank ? null : v, label: blank ? BLANK : formatValue(v, typeof v === 'number' ? col.nf : undefined, L).text.trim() || BLANK, nf: typeof v === 'number' ? col.nf : undefined, sort: blank ? null : v });
      }
    }
    ids[i] = id;
  }
  const items: Item[] = raw.map((x) => ({ label: x.label, v: x.v, nf: x.nf, ord: 0 }));
  raw.map((_, i) => i).sort((a, b) => compareItems(raw[a].sort, raw[b].sort)).forEach((i, k) => { items[i].ord = k; });
  return { ids, items };
}

/** Source columns with their detected type and distinct items, for a field list and filter menus. */
export function pivotFields(wb: Workbook, source: string, sheet?: Sheet): PivotFieldInfo[] {
  const src = pivotSource(wb, source, sheet);
  return src.headers.map((name, i) => {
    const col = column(src, i), d = encode(wb, col), n = new Int32Array(d.items.length);
    for (const id of d.ids) n[id]++;
    const kinds = new Set<string>();
    for (const x of d.items) if (x.v !== null && !(x.v instanceof CellError)) kinds.add(typeof x.v === 'number' ? (isDateFormat(x.nf) ? 'date' : 'number') : typeof x.v === 'boolean' ? 'boolean' : 'text');
    const items = d.items.map((x, k) => ({ label: x.label, value: x.v, count: n[k], ord: x.ord })).sort((a, b) => a.ord - b.ord);
    return { name, nf: col.nf, type: (kinds.size === 0 ? 'empty' : kinds.size > 1 ? 'mixed' : [...kinds][0]) as PivotFieldInfo['type'], distinct: items.length, items: items.slice(0, 10000).map(({ ord, ...x }) => x) };
  });
}

/** Lower-case labels of one field's items that still have records after the other filters. */
export function pivotItemsInUse(wb: Workbook, p: Pivot, sheet: Sheet | undefined, field: string): Set<string> {
  const src = pivotSource(wb, p.source, sheet), at = (f: string) => src.headers.findIndex((h) => h.toLowerCase() === f.toLowerCase()), dim = (f: string) => encode(wb, column(src, at(f))), me = dim(field), out = new Set<string>();
  const cuts = [...(p.slices ?? []), ...p.filters].flatMap((f) => { if (!f.values || at(f.field) < 0 || f.field.toLowerCase() === field.toLowerCase()) return []; const d = dim(f.field), want = new Set(f.values.map((x) => x.toLowerCase())); return [{ ids: d.ids, ok: d.items.map((x) => want.has(x.label.toLowerCase())) }]; });
  const seen = new Uint8Array(me.items.length);
  for (let i = 0; i < me.ids.length; i++) if (!seen[me.ids[i]] && cuts.every((c) => c.ok[c.ids[i]])) { seen[me.ids[i]] = 1; out.add(me.items[me.ids[i]].label.toLowerCase()); }
  return out;
}

// ---- aggregation ------------------------------------------------------------------------------------------------
interface TNode { id: number; depth: number; item: Item | null; parent: TNode | null; kids: Map<number, TNode>; sorted: TNode[] }
const enum Need { Sum = 1, Extremes = 2, Product = 4, Moments = 8, Unique = 16, List = 32 }
const NEED: Record<PivotAgg, number> = { sum: 1, count: 0, countNums: 0, average: 1, max: 2, min: 2, product: 4, stdDev: 8, stdDevP: 8, var: 8, varP: 8, countUnique: 16, median: 32 };
/** Accumulators for every (row group, column group) pair of one value field, in growable parallel arrays. */
class Acc {
  n: number[] = []; nums: number[] = []; sum: number[] = []; min: number[] = []; max: number[] = []; prod: number[] = []; mean: number[] = []; m2: number[] = [];
  set: Set<string | number>[] = []; list: number[][] = []; err: (CellError | undefined)[] = [];
  constructor(readonly need: number) {}
  add(size: number) {
    for (let i = this.n.length; i < size; i++) {
      this.n.push(0); this.nums.push(0);
      if (this.need & Need.Sum) this.sum.push(0);
      if (this.need & Need.Extremes) { this.min.push(Infinity); this.max.push(-Infinity); }
      if (this.need & Need.Product) this.prod.push(1);
      if (this.need & Need.Moments) { this.mean.push(0); this.m2.push(0); }
      if (this.need & Need.Unique) this.set.push(new Set());
      if (this.need & Need.List) this.list.push([]);
    }
  }
  put(v: Scalar, at: number[]) {
    if (v === null) return;
    const need = this.need, num = typeof v === 'number', err = v instanceof CellError ? v : null, key = need & Need.Unique ? keyOf(v) : '';
    for (let k = 0; k < at.length; k++) {
      const i = at[k];
      this.n[i]++;
      if (need & Need.Unique) this.set[i].add(key);
      if (err) { this.err[i] ??= err; continue; }
      if (!num) continue;
      const x = v as number, c = ++this.nums[i];
      if (need & Need.Sum) this.sum[i] += x;
      if (need & Need.Extremes) { if (x < this.min[i]) this.min[i] = x; if (x > this.max[i]) this.max[i] = x; }
      if (need & Need.Product) this.prod[i] *= x;
      if (need & Need.Moments) { const d = x - this.mean[i]; this.mean[i] += d / c; this.m2[i] += d * (x - this.mean[i]); }
      if (need & Need.List) this.list[i].push(x);
    }
  }
  get(agg: PivotAgg, i: number): Scalar {
    if (agg === 'count') return this.n[i];
    if (agg === 'countNums') return this.nums[i];
    if (agg === 'countUnique') return this.set[i].size;
    if (this.err[i]) return this.err[i]!;
    const c = this.nums[i];
    switch (agg) {
      case 'sum': return this.sum[i];
      case 'average': return c ? this.sum[i] / c : ERR.DIV0;
      case 'max': return c ? this.max[i] : 0;
      case 'min': return c ? this.min[i] : 0;
      case 'product': return c ? this.prod[i] : 0;
      case 'var': return c > 1 ? this.m2[i] / (c - 1) : ERR.DIV0;
      case 'varP': return c ? this.m2[i] / c : ERR.DIV0;
      case 'stdDev': return c > 1 ? Math.sqrt(this.m2[i] / (c - 1)) : ERR.DIV0;
      case 'stdDevP': return c ? Math.sqrt(this.m2[i] / c) : ERR.DIV0;
      case 'median': { if (!c) return ERR.NUM; const l = this.list[i].sort((a, b) => a - b), h = c >> 1; return c % 2 ? l[h] : (l[h - 1] + l[h]) / 2; }
    }
    return null;
  }
}
// ---- calculated fields ------------------------------------------------------------------------------------------
interface Calc { f: Formula; uses: { key: string; field?: string; calc?: Calc }[] }
/** Texts and field names in the formula of a calculated field. */
const CALC_NAME = /"(?:[^"]|"")*"|'((?:[^']|'')+)'(?!!)|[A-Za-z_\u0080-\uffff][\w.\u0080-\uffff]*(?![\w.\u0080-\uffff]*\s*[(!])/g;
/** Calculated fields with one of them renamed, also inside the others. */
export const renameCalc = (calcs: NonNullable<Pivot['calcs']>, was: string, now: string) => { const q = /^[A-Za-z_\u0080-\uffff][\w.\u0080-\uffff]*$/.test(now) ? now : `'${now.replace(/'/g, "''")}'`; return calcs.map((x) => ({ name: x.name === was ? now : x.name, formula: x.formula.replace(CALC_NAME, (m, t: string | undefined) => (m[0] !== '"' && (t !== undefined ? t.replace(/''/g, "'") : m).toLowerCase() === was.toLowerCase() ? q : m)) })); };
/** Compile a calculated field. Throws with a readable message. `fields` are the source headers. */
function compileCalc(wb: Workbook, name: string, calcs: NonNullable<Pivot['calcs']>, fields: string[], busy: string[] = []): Calc {
  const low = name.toLowerCase(), me = calcs.find((x) => x.name.toLowerCase() === low)!, uses: Calc['uses'] = [], is = (x: string, y: string) => x.toLowerCase() === y.toLowerCase();
  if (busy.includes(low)) throw new Error(`The calculated field “${name}” refers to itself.`);
  const take = (n: string): string | null => {
    const field = fields.find((h) => is(h, n)), other = field === undefined ? calcs.find((x) => is(x.name, n)) : undefined; if (field === undefined && !other) return null;
    const key = `_XF${uses.length}`; uses.push(other ? { key, calc: compileCalc(wb, other.name, calcs, fields, [...busy, low]) } : { key, field }); return key;
  };
  const text = me.formula.trim().replace(/^=/, '').replace(CALC_NAME, (m, q: string | undefined) => {
    if (m[0] === '"') return m;
    const k = take(q !== undefined ? q.replace(/''/g, "'") : m); if (k) return k;
    if (q !== undefined) throw new Error(`There is no field called “${q}”.`);
    return m;
  });
  if (!text) throw new Error('Type a formula, such as =Profit/Sales.');
  let f: Formula; try { f = wb.compile(text, 0, 0); } catch (e) { throw new Error(e instanceof Error ? e.message : 'The formula is not valid.'); }
  const free = /\b(?:LET|LAMBDA)\(/i.test(text);
  for (const o of f.ops) if (o.t !== 'name') throw new Error('A calculated field can use the fields of the PivotTable, but not cells.'); else if (!free && !/^_XF\d+$/i.test(o.name)) throw new Error(`There is no field called “${o.name}”.`);
  return { f, uses };
}
/** Problem with a calculated field, or null when it can be used. */
export function checkCalc(wb: Workbook, p: Pivot, name: string, sheet?: Sheet): string | null {
  try { compileCalc(wb, name, p.calcs ?? [], pivotSource(wb, p.source, sheet).headers); return null; } catch (e) { return e instanceof Error ? e.message : String(e); }
}
interface Built {
  /** Value of `pivot.values[k]` in one cell. */ value(k: number, i: number): Scalar;
  src: PivotSource; rowRoot: TNode; colRoot: TNode; cell(r: TNode, c: TNode): number | undefined; valueNf: (string | undefined)[];
  filters: { field: string; text: string }[]; records: number; /** Leaf group per source record; null when filtered out. */ leaves: ([TNode, TNode] | null)[] | null;
}
function build(wb: Workbook, p: Pivot, sheet: Sheet | undefined, keep: boolean): Built {
  const src = pivotSource(wb, p.source, sheet), n = Math.max(0, src.body.r2 - src.body.r1 + 1);
  const at = (f: string) => { const u = f.toLowerCase(), i = src.headers.findIndex((h) => h.toLowerCase() === u); if (i < 0) throw new Error(`The field “${f}” is no longer in the source of “${p.name}”.`); return i; };
  const cols = new Map<number, { v: Scalar[]; nf?: string }>();
  const col = (f: string) => { const i = at(f); let c = cols.get(i); if (!c) cols.set(i, (c = column(src, i))); return c; };
  const plain = new Map<string, Dim>(), dim = (f: string, g?: PivotField['group']) => {
    const k = f.toLowerCase() + '|' + (g ? JSON.stringify(g) : '');
    let d = plain.get(k); if (!d) plain.set(k, (d = encode(wb, col(f), g))); return d;
  };
  let pass: Uint8Array | null = null;
  const cut = (d: Dim, values: string[]) => {
    const want = new Set(values.map((x) => x.toLowerCase())), ok = d.items.map((x) => want.has(x.label.toLowerCase()));
    pass ??= new Uint8Array(n).fill(1);
    for (let i = 0; i < n; i++) if (!ok[d.ids[i]]) pass[i] = 0;
    return ok;
  };
  for (const x of p.slices ?? []) if (src.headers.some((h) => h.toLowerCase() === x.field.toLowerCase())) cut(dim(x.field), x.values);
  const filters = p.filters.map((f) => {
    const d = dim(f.field);
    if (f.values === null) return { field: f.field, text: '(All)' };
    const ok = cut(d, f.values), hit = d.items.filter((_, i) => ok[i]);
    return { field: f.field, text: hit.length === d.items.length ? '(All)' : hit.length === 1 ? hit[0].label : hit.length ? '(Multiple Items)' : '(None)' };
  });
  let nr = 0, nc = 0;
  const root = (id: number): TNode => ({ id, depth: 0, item: null, parent: null, kids: new Map(), sorted: [] });
  const rowRoot = root(nr++), colRoot = root(nc++);
  const rd = p.rows.map((f) => dim(f.field, f.group)), cd = p.cols.map((f) => dim(f.field, f.group));
  const calcs = p.calcs ?? [], isCalc = (f: string) => !src.headers.some((h) => h.toLowerCase() === f.toLowerCase()) && calcs.some((x) => x.name.toLowerCase() === f.toLowerCase());
  const calc = p.values.map((v) => (isCalc(v.field) ? compileCalc(wb, v.field, calcs, src.headers) : null)), none = { v: new Array<Scalar>(n).fill(null) };
  const vals: { v: Scalar[]; nf?: string }[] = p.values.map((v, k) => (calc[k] ? none : col(v.field))), accs = p.values.map((v, k) => new Acc(calc[k] ? 0 : NEED[v.agg]));
  // calculated fields work on the sums of the fields they use
  const sums = new Map<string, Acc>(), sumOf = (f: string) => { let a = sums.get(f); if (!a) { sums.set(f, (a = new Acc(NEED.sum))); accs.push(a); vals.push(col(f)); } return a; };
  const prepare = (x: Calc | null) => x?.uses.forEach((u) => (u.calc ? prepare(u.calc) : sumOf(u.field!))); calc.forEach(prepare);
  const run = (x: Calc, i: number): Scalar => {
    let scope: Scope | null = null; for (const u of x.uses) scope = { name: u.key, value: u.calc ? run(u.calc, i) : sums.get(u.field!)!.get('sum', i), next: scope };
    let v = wb.evalFormula(x.f, sheet ?? src.sheet, 0, 0, scope ?? undefined); if (isMatrix(v)) v = v[0]?.[0] ?? null; return isScalar(v) ? v : ERR.VALUE;
  };
  const value = (k: number, i: number): Scalar => (calc[k] ? run(calc[k]!, i) : accs[k].get(p.values[k].agg, i));
  // cells are addressed by (row node, column node); each leaf pair remembers all its ancestors' cells
  const cellIx = new Map<number, number>(), chains = new Map<number, number[]>(), K = 0x4000000;
  const cellOf = (r: TNode, c: TNode) => { const k = r.id * K + c.id; let i = cellIx.get(k); if (i === undefined) cellIx.set(k, (i = cellIx.size)); return i; };
  const leaves: ([TNode, TNode] | null)[] | null = keep ? new Array(n).fill(null) : null;
  let records = 0;
  for (let i = 0; i < n; i++) {
    if (pass && !(pass as Uint8Array)[i]) continue;
    records++;
    let r = rowRoot, c = colRoot;
    for (let k = 0; k < rd.length; k++) { const id = rd[k].ids[i]; let x = r.kids.get(id); if (!x) r.kids.set(id, (x = { id: nr++, depth: k + 1, item: rd[k].items[id], parent: r, kids: new Map(), sorted: [] })); r = x; }
    for (let k = 0; k < cd.length; k++) { const id = cd[k].ids[i]; let x = c.kids.get(id); if (!x) c.kids.set(id, (x = { id: nc++, depth: k + 1, item: cd[k].items[id], parent: c, kids: new Map(), sorted: [] })); c = x; }
    const lk = r.id * K + c.id;
    let chain = chains.get(lk);
    if (!chain) {
      chain = [];
      for (let a: TNode | null = r; a; a = a.parent) for (let b: TNode | null = c; b; b = b.parent) chain.push(cellOf(a, b));
      chains.set(lk, chain);
      for (const a of accs) a.add(cellIx.size);
    }
    for (let k = 0; k < accs.length; k++) accs[k].put(vals[k].v[i], chain);
    if (leaves) leaves[i] = [r, c];
  }
  const valueNf = p.values.map((v, k) => {
    if (v.nf) return v.nf;
    if (calc[k]) return '#,##0.00';
    if (v.agg === 'count' || v.agg === 'countNums' || v.agg === 'countUnique') return '#,##0';
    const nf = vals[k].nf;
    if (nf && nf !== 'General' && !(/^var|^stdDev/.test(v.agg) && isDateFormat(nf))) return nf;
    return v.agg !== 'average' && v.agg !== 'median' && !/^var|^stdDev/.test(v.agg) && vals[k].v.every((x) => typeof x !== 'number' || Number.isInteger(x)) ? '#,##0' : '#,##0.00';
  });
  const cell = (r: TNode, c: TNode) => cellIx.get(r.id * K + c.id);
  const sort = (t: TNode, fields: PivotField[], isRow: boolean) => {
    const s = fields[t.depth]?.sort, kids = [...t.kids.values()];
    kids.sort((a, b) => a.item!.ord - b.item!.ord);
    if (s === 'desc') kids.reverse();
    else if (s && typeof s === 'object' && p.values[s.by]) {
      const val = new Map(kids.map((k) => { const i = isRow ? cell(k, colRoot) : cell(rowRoot, k); return [k, i === undefined ? null : value(s.by, i)] as const; }));
      kids.sort((a, b) => { const x = val.get(a)!, y = val.get(b)!; const e = +(typeof x !== 'number') - +(typeof y !== 'number'); return e || (typeof x === 'number' ? (s.desc ? -1 : 1) * (x - (y as number)) : 0); });
    }
    t.sorted = kids;
    for (const k of kids) if (k.kids.size) sort(k, fields, isRow);
  };
  sort(rowRoot, p.rows, true); sort(colRoot, p.cols, false);
  return { value, src, rowRoot, colRoot, cell, valueNf, filters, records, leaves };
}

// ---- layout -----------------------------------------------------------------------------------------------------
interface Line extends PivotLine { node: TNode; blank?: boolean }
const pathOf = (t: TNode): string[] => { const o: string[] = []; for (let x: TNode | null = t; x?.item; x = x.parent) o.unshift(x.item.label); return o; };
function lines(root: TNode, fields: PivotField[], mode: 'before' | 'after', grand: boolean): Line[] {
  const out: Line[] = [], D = fields.length;
  const go = (t: TNode) => {
    for (const k of t.sorted) {
      const d = k.depth - 1, path = pathOf(k);
      if (k.depth === D) { out.push({ kind: 'item', path, depth: d, node: k }); continue; }
      const f = fields[d], key = pivotItemKey(path), collapsed = !!f.collapsed?.length && (f.collapsed.includes(path[d]) || f.collapsed.includes(key));
      const sub = f.subtotal !== false;
      if (collapsed) { out.push({ kind: 'group', path, depth: d, node: k, expandable: true, collapsed: true, key }); continue; }
      if (mode === 'before') out.push({ kind: 'group', path, depth: d, node: k, expandable: true, collapsed: false, key, blank: !sub });
      go(k);
      if (mode === 'after' && sub) out.push({ kind: 'subtotal', path, depth: d, node: k, key });
    }
  };
  if (D) go(root);
  if (grand || !D) out.push({ kind: 'grand', path: [], depth: 0, node: root });
  return out;
}
/** Names a field for `PivotValue.base`. A field used twice, such as a date by years and by months, is told apart by its grouping. */
export const pivotBaseName = (p: Pivot, f: PivotField) => ([...p.rows, ...p.cols].filter((x) => x.field === f.field).length > 1 && typeof f.group === 'string' ? `${f.field}|${f.group}` : f.field);
/** The field a running total, rank or difference goes along, or undefined when none was chosen or it is gone. */
export const pivotBase = (p: Pivot, v: PivotValue) => { const b = v.base?.toLowerCase(), l = [...p.rows, ...p.cols]; return b ? l.find((f) => pivotBaseName(p, f).toLowerCase() === b) ?? l.find((f) => f.field.toLowerCase() === b || b.startsWith(f.field.toLowerCase() + '|')) : undefined; };
/** Value of every body cell, after `showAs`. */
function evaluator(p: Pivot, b: Built) {
  const raw = (r: TNode, c: TNode, k: number): Scalar => { const i = b.cell(r, c); return i === undefined ? null : b.value(k, i); };
  const memo = p.values.map(() => new Map<string, Map<TNode, Scalar>>());
  return (r: TNode, c: TNode, k: number): Scalar => {
    const how = p.values[k].showAs ?? 'normal', v = raw(r, c, k);
    if (how === 'normal') return v;
    if (how === 'percentOfGrand' || how === 'percentOfRow' || how === 'percentOfCol') {
      if (typeof v !== 'number') return v;
      const t = how === 'percentOfGrand' ? raw(b.rowRoot, b.colRoot, k) : how === 'percentOfRow' ? raw(r, b.colRoot, k) : raw(b.rowRoot, c, k);
      return typeof t !== 'number' ? t : t === 0 ? ERR.DIV0 : v / t;
    }
    // the remaining modes walk the items of their base field; without one the items beside this one, down the rows or else across the columns
    const b0 = pivotBase(p, p.values[k]), ri = p.rows.indexOf(b0!), ci = p.cols.indexOf(b0!), based = ri >= 0 || ci >= 0;
    const down = based ? ri >= 0 : p.rows.length > 0, line = down ? r : c, below: Item[] = []; let self = line;
    if (based) { const d = (down ? ri : ci) + 1; if (self.depth < d) return null; while (self.depth > d) { below.unshift(self.item!); self = self.parent!; } }
    const up = self.parent; if (!up) return null;
    const under = (s: TNode): TNode | undefined => { let x: TNode | undefined = s; for (const i of below) x = x && [...x.kids.values()].find((q) => q.item === i); return x; };
    const key = `${up.id}|${down ? c.id : r.id}|${below.map((x) => x.ord).join()}`;
    let m = memo[k].get(key);
    if (!m) {
      memo[k].set(key, (m = new Map()));
      const sib = up.sorted.map((s) => { const x = below.length ? under(s) : s; return [s, !x ? null : down ? raw(x, c, k) : raw(r, x, k)] as const; });
      if (how === 'runningTotal') { let t = 0, e: Scalar = null; for (const [s, x] of sib) { if (typeof x === 'number') t += x; else if (x instanceof CellError) e ??= x; m.set(s, e ?? t); } }
      else if (how === 'rank') { const l = [...new Set(sib.map((x) => x[1]).filter((x): x is number => typeof x === 'number'))].sort((x, y) => y - x), at = new Map(l.map((x, i) => [x, i + 1])); for (const [s, x] of sib) m.set(s, typeof x === 'number' ? at.get(x)! : x); }
      else { let prev: Scalar = null, first = true; for (const [s, x] of sib) { m.set(s, first ? null : x instanceof CellError ? x : prev instanceof CellError ? prev : ((x as number) ?? 0) - ((prev as number) ?? 0)); prev = x; first = false; } }
    }
    return m.get(self) ?? null;
  };
}

/** Compute a pivot table without touching the sheet. Unqualified source references resolve against `sheet`. */
export function computePivot(wb: Workbook, pivot: Pivot, sheet?: Sheet): PivotResult { return layout(pivot, build(wb, pivot, sheet, false)).res; }

function layout(p: Pivot, b: Built): { res: PivotResult; rl: Line[]; cl: Line[] } {
  const tab = p.layout === 'tabular', R = p.rows.length, C = p.cols.length, V = p.values.length, val = evaluator(p, b);
  const rl = R || V || C ? lines(b.rowRoot, p.rows, tab ? 'after' : 'before', p.grandRows !== false && R > 0) : [];
  const cbase = V ? lines(b.colRoot, p.cols, 'after', p.grandCols !== false && C > 0) : C ? lines(b.colRoot, p.cols, 'after', false) : [];
  if (!R && !V && C) rl.length = 0;
  const cl: Line[] = cbase.flatMap((l) => (V > 1 ? p.values.map((_, k) => ({ ...l, value: k })) : [{ ...l, value: V ? 0 : undefined }]));
  const cells: PivotCell[][] = [], hc = tab ? Math.max(1, R) : 1, width = hc + cl.length;
  const E: PivotCell = { v: null, kind: 'empty' }, row = (kind: PivotCell['kind'] = 'empty'): PivotCell[] => { const a: PivotCell[] = new Array(width).fill(kind === 'empty' ? E : { v: null, kind }); cells.push(a); return a; };
  const filterRows: number[] = [];
  const w2 = Math.max(width, b.filters.length ? 2 : 0);
  for (const f of b.filters) { filterRows.push(cells.length); const a = row(); while (a.length < w2) a.push(E); a[0] = { v: f.field, kind: 'filter', bold: true }; a[1] = { v: f.text, kind: 'filter' }; }
  if (b.filters.length) row();
  if (!R && !C && !V) { row()[0] = { v: `${p.name}: add fields to build this pivot table`, kind: 'header' }; return { res: { cells, rows: cells.length, cols: Math.max(width, w2), bodyRow: cells.length, bodyCol: 1, rowLines: [], colLines: [], filterRows, records: b.records }, rl, cl }; }
  const names = p.values.map(pivotValueName), H = (v: Scalar, x?: Partial<PivotCell>): PivotCell => ({ v, kind: 'header', bold: true, ...x });
  // column headers
  const rowHead = (a: PivotCell[]) => { if (tab) p.rows.forEach((f, i) => { a[i] = H(f.field); }); else if (R) a[0] = H(R === 1 ? p.rows[0].field : 'Row Labels'); };
  if (!C) {
    const a = row('header');
    rowHead(a);
    cl.forEach((l, i) => { a[hc + i] = H(names[l.value!], { align: 'right' }); });
  } else {
    const top = row('header');
    if (V === 1) top[0] = H(names[0]);
    top[hc] = H(C === 1 ? p.cols[0].field : 'Column Labels');
    const last = C + (V > 1 ? 1 : 0);
    for (let d = 0; d < C; d++) {
      const a = row('header');
      if (d === last - 1) rowHead(a);
      let prev: Line | null = null;
      cl.forEach((l, i) => {
        const at = hc + i, inner = V <= 1 ? 'right' as const : undefined;
        const suffix = V > 1 ? ' ' + names[l.value!] : '';
        if (l.kind === 'grand') { if (d === 0) a[at] = H(V > 1 ? `Total${suffix}` : 'Grand Total', { align: 'right' }); }
        else if (l.kind === 'subtotal') { if (d === l.depth) a[at] = H(`${l.path[d]}${V > 1 ? suffix : ' Total'}`, { align: 'right' }); }
        else if (d < l.path.length) {
          let node = l.node; while (node.depth > d + 1) node = node.parent!;
          let pn = prev?.node ?? null; while (pn && pn.depth > d + 1) pn = pn.parent;
          if (pn !== node || prev?.kind === 'subtotal') a[at] = { v: node.item!.v ?? BLANK, nf: node.item!.nf, kind: 'header', bold: true, align: d === C - 1 || l.collapsed ? inner : undefined };
          if (typeof a[at].v === 'number' && !a[at].align) a[at] = { ...a[at], align: 'left' };
        }
        prev = l;
      });
    }
    if (V > 1) { const a = row('header'); rowHead(a); cl.forEach((l, i) => { if (l.kind === 'item' || l.kind === 'group') a[hc + i] = H(names[l.value!], { align: 'right' }); }); }
  }
  const bodyRow = cells.length;
  let prev: Line | null = null;
  for (const l of rl) {
    const a = row('value'), strong = l.kind !== 'item';
    for (let i = 0; i < hc; i++) a[i] = { v: null, kind: 'label', bold: strong };
    const label = (t: TNode): PivotCell => ({ v: t.item!.v ?? BLANK, nf: t.item!.nf, kind: 'label', bold: strong, align: typeof t.item!.v === 'number' ? 'left' : undefined });
    if (l.kind === 'grand') a[0] = { v: R ? 'Grand Total' : 'Total', kind: 'label', bold: true };
    else if (l.kind === 'subtotal') a[l.depth] = { v: `${l.path[l.depth]} Total`, kind: 'label', bold: true };
    else if (!tab) a[0] = { ...label(l.node), indent: l.depth || undefined };
    else {
      // outer labels appear once, on the first row of their group
      for (let t: TNode = l.node; t.item; t = t.parent!) {
        let pn = prev?.node ?? null; while (pn && pn.depth > t.depth) pn = pn.parent;
        if (pn !== t || prev?.kind === 'subtotal') a[t.depth - 1] = { ...label(t), bold: l.kind === 'group' && t === l.node };
        else break;
      }
    }
    if (V && !l.blank) cl.forEach((c, i) => {
      const k = c.value!, v = val(l.node, c.node, k), how = p.values[k].showAs;
      a[hc + i] = { v, kind: 'value', bold: strong || undefined, nf: p.values[k].nf ?? (how?.startsWith('percent') ? '0.00%' : how === 'rank' ? '0' : b.valueNf[k]) };
    });
    prev = l;
  }
  const strip = ({ node, blank, ...x }: Line): PivotLine => x;
  return { res: { cells, rows: cells.length, cols: Math.max(width, w2), bodyRow, bodyCol: hc, rowLines: rl.map(strip), colLines: cl.map(strip), filterRows, records: b.records }, rl, cl };
}

// ---- writing ----------------------------------------------------------------------------------------------------
const HEAD_BG = '#e6eefa', LINE = '#a9c1e4';
function stylePatch(c: PivotCell, r: number, res: PivotResult): StylePatch | null {
  const line = res.rowLines[r - res.bodyRow], p: StylePatch = {};
  if (c.nf) p.nf = c.nf;
  if (c.bold) p.bold = true;
  if (c.align) p.align = c.align;
  if (c.indent) { p.indent = c.indent; p.align = 'left'; }
  if (c.kind === 'header') { p.bg = HEAD_BG; if (r === res.bodyRow - 1) p.bb = { style: 'thin', color: LINE }; }
  if (line?.kind === 'grand') { p.bg = HEAD_BG; p.bt = { style: 'thin', color: LINE }; }
  else if (line?.kind === 'subtotal') p.bt = { style: 'hair', color: LINE };
  return Object.keys(p).length ? p : null;
}
/** Names of the rows and columns of a rendered pivot that stay the same when its data changes. `all` holds the names for every line of a kind. */
function lineNames(p: Pivot, res: PivotResult) {
  const part = (l: PivotLine) => l.kind + '\u0001' + l.path.join('\u0001'), caps = p.values.map(pivotValueName), of = (l: PivotLine) => (l.value === undefined ? '' : '\u0002' + caps[l.value] + '\u0002'.repeat(caps.slice(0, l.value).filter((x) => x === caps[l.value!]).length));
  const side = (n: number, at: number, head: string, l: PivotLine[]) => Array.from({ length: n }, (_, i) => { const x = l[i - at]; return x ? { key: part(x) + of(x), all: '*' + x.kind + x.depth + of(x) } : { key: head + i, all: '' }; });
  return { rows: side(res.rows, res.bodyRow, 'h', res.rowLines), cols: side(res.cols, res.bodyCol, 'l', res.colLines) };
}
/** Remember formatting put on the cells of PivotTables, so that a refresh keeps it. Null forgets it. */
export function formatPivots(s: Sheet, ranges: Range[], patch: StylePatch | null) {
  let any = false; const next = s.meta.pivots.map((p) => {
    const e = p.extent; if (!e || !ranges.some((g) => intersects(g, e))) return p;
    let res: PivotResult; try { res = computePivot(s.wb, p, s); } catch { return p; } if (res.rows !== e.r2 - e.r1 + 1 || res.cols !== e.c2 - e.c1 + 1) return p; // the source changed and no longer fits what is shown
    const names = lineNames(p, res), formats = [...(p.formats ?? [])];
    const pick = (l: { key: string; all: string }[], a: number, b: number) => { const on = l.slice(a, b + 1), count = (q: typeof l) => { const m = new Map<string, number>(); for (const x of q) if (x.all) m.set(x.all, (m.get(x.all) ?? 0) + 1); return m; }, have = count(on), total = count(l); return [...new Set(on.map((x) => (x.all && total.get(x.all)! > 1 && have.get(x.all) === total.get(x.all) ? x.all : x.key)))]; };
    for (const g of ranges) {
      if (!intersects(g, e)) continue;
      const rows = pick(names.rows, Math.max(g.r1, e.r1) - e.r1, Math.min(g.r2, e.r2) - e.r1), cols = pick(names.cols, Math.max(g.c1, e.c1) - e.c1, Math.min(g.c2, e.c2) - e.c1), same = (f: { rows: string[]; cols: string[] }) => f.rows.length === rows.length && f.cols.length === cols.length && f.rows.every((x, i) => x === rows[i]) && f.cols.every((x, i) => x === cols[i]);
      if (rows.length + cols.length > 5000) continue;
      if (!patch) { if (!formats.length) continue; for (let i = formats.length - 1; i >= 0; i--) if (same(formats[i])) formats.splice(i, 1); if (formats.length) formats.push({ rows, cols, style: null }); any = true; continue; }
      const last = formats[formats.length - 1]; if (last?.style && same(last)) formats[formats.length - 1] = { rows, cols, style: { ...last.style, ...patch } }; else formats.push({ rows, cols, style: patch }); any = true;
    }
    return { ...p, formats: formats.length ? formats : undefined };
  });
  if (any) s.wb.setMeta(s, 'pivots', next);
}
const sameScalar = (a: Scalar, b: Scalar) => a === b || (a instanceof CellError && b instanceof CellError && a.code === b.code);

/**
 * Write a pivot table to its sheet and return it with the new extent (store that with `setMeta`, or use `savePivot`).
 * Everything is checked before the first write, so a failure leaves the sheet untouched. Unchanged cells are not rewritten.
 */
export function renderPivot(wb: Workbook, sheet: Sheet, pivot: Pivot, opts: { /** Widen columns that are too narrow; on by default. */ autofit?: boolean; /** Other places it covered. */ over?: Range[] } = {}): Pivot {
  const res = computePivot(wb, pivot, sheet), old = pivot.extent;
  const g: Range = { r1: pivot.r, c1: pivot.c, r2: pivot.r + res.rows - 1, c2: pivot.c + res.cols - 1 };
  if (g.r2 >= MAX_ROWS || g.c2 >= MAX_COLS) throw new Error(`“${pivot.name}” does not fit on the sheet: it needs ${res.rows} rows and ${res.cols} columns.`);
  const src = pivotSource(wb, pivot.source, sheet), srcAll = { ...src.body, r1: Math.max(0, src.body.r1 - 1) };
  if (src.sheet === sheet && intersects(srcAll, g)) throw new Error(`“${pivot.name}” would overlap its source data (${rangeName(srcAll)}). Move it or place it on another sheet.`);
  const olds = [...(old ? [old] : []), ...(opts.over ?? [])], inOld = (r: number, c: number) => olds.some((q) => inRange(q, r, c));
  let hit: Range | null = null;
  sheet.each(g, (x, r, c) => { if (!hit && !inOld(r, c) && (x.v !== null || x.f || x.x)) hit = cellRange(r, c); });
  const t = sheet.meta.tables.find((x) => intersects(x.ref, g)), m = sheet.meta.merges.find((x) => intersects(x, g)), other = sheet.meta.pivots.find((x) => x.id !== pivot.id && x.extent && intersects(x.extent, g));
  if (other) throw new Error(`“${pivot.name}” would overlap the pivot table “${other.name}”. Move one of them first.`);
  if (t) throw new Error(`“${pivot.name}” would overlap the table “${t.name}”. Move one of them first.`);
  if (hit) throw new Error(`“${pivot.name}” would overwrite data in ${rangeName(hit)} (it needs ${rangeName(g)}). Clear those cells or move the pivot table.`);
  if (m) throw new Error(`“${pivot.name}” would overlap merged cells (${rangeName(m)}). Unmerge them first.`);
  wb.transact('Refresh Pivot Table', () => {
    for (const old of olds) {
      const gone: [number, number][] = [];
      sheet.each(old, (_, r, c) => { if (!inRange(g, r, c)) gone.push([r, c]); });
      for (const [r, c] of gone) wb.putCell(sheet, r, c, undefined);
    }
    const ids = new Map<string, number>(), looks = pivot.formats ?? [], names = looks.length ? lineNames(pivot, res) : null, hits = (l: { key: string; all: string }[], k: 'rows' | 'cols') => { const sets = looks.map((f) => new Set(f[k])); return l.map((x) => new Set(sets.flatMap((q, i) => (q.has(x.key) || (x.all && q.has(x.all)) ? [i] : [])))); };
    const onRow = names && hits(names.rows, 'rows'), onCol = names && hits(names.cols, 'cols');
    for (let i = 0; i < res.rows; i++) for (let j = 0; j < res.cols; j++) {
      const c = res.cells[i][j], r = g.r1 + i, k = g.c1 + j, was = sheet.cell(r, k);
      const pt = c ? stylePatch(c, i, res) : null, v = c?.v ?? null, base = inOld(r, k) || !was ? 0 : was.s;
      const own = onRow ? [...onRow[i]].filter((n) => onCol![j].has(n)) : [];
      if (v === null && !pt && !own.length) { if (was && inOld(r, k)) wb.putCell(sheet, r, k, undefined); continue; }
      let s = base;
      if (pt || own.length) { const key = base + JSON.stringify(pt) + own.join(); s = ids.get(key) ?? -1; if (s < 0) { const plain = pt ? wb.styles.patch(base, pt) : base; s = plain; for (const n of own) s = looks[n].style ? wb.styles.patch(s, looks[n].style!) : plain; ids.set(key, s); } }
      if (was && !was.f && !was.p && !was.x && was.s === s && sameScalar(was.v, v)) continue;
      wb.putCell(sheet, r, k, { v, s });
    }
    if (opts.autofit !== false && (pivot.rows.length || pivot.cols.length || pivot.values.length)) for (let j = 0; j < res.cols; j++) {
      let w = 0;
      for (let i = 0; i < Math.min(res.rows, 1000); i++) {
        const c = res.cells[i][j];
        if (!c || c.v === null || (j > 1 && c.kind === 'filter')) continue;
        w = Math.max(w, formatValue(c.v, c.nf, wb.locale).text.length * (c.bold ? 7.6 : 7) + (c.indent ?? 0) * 9 + 14);
      }
      const cur = sheet.colInfo.get(g.c1 + j)?.size ?? sheet.meta.defaultColWidth;
      if (w > cur) wb.putDim(sheet, 'col', g.c1 + j, { size: Math.min(320, Math.ceil(w)) });
    }
  });
  return { ...pivot, extent: g };
}
/** Render a pivot and record it on the sheet, adding it when new. */
export function savePivot(wb: Workbook, sheet: Sheet, pivot: Pivot): Pivot {
  wb.afterLoad(() => { refreshPivots(wb, sheet); }, sheet); // formulas in the source have no results yet while a workbook is being built
  return wb.transact('Pivot Table', () => {
    const known = sheet.meta.pivots.find((x) => x.id === pivot.id);
    if (known && known.values !== pivot.values) { // a field sorted by a value follows that value, or goes back to its own order when it is gone
      const was = new Set([...known.rows, ...known.cols].map((f) => f.sort)), at = (by: number) => { const i = pivot.values.indexOf(known.values[by]); return i >= 0 ? i : pivot.values.length === known.values.length && pivot.values[by].field === known.values[by].field ? by : -1; };
      const fix = (l: PivotField[]) => l.map((f) => { if (typeof f.sort !== 'object' || !was.has(f.sort)) return f; const by = at(f.sort.by); return by === f.sort.by ? f : { ...f, sort: by < 0 ? undefined : { ...f.sort, by } }; });
      pivot = { ...pivot, rows: fix(pivot.rows), cols: fix(pivot.cols) };
    }
    const p = renderPivot(wb, sheet, { ...pivot, extent: pivot.extent ?? known?.extent });
    wb.setMeta(sheet, 'pivots', known ? sheet.meta.pivots.map((x) => (x.id === p.id ? p : x)) : [...sheet.meta.pivots, p]);
    return p;
  });
}
/** Write a pivot again after changes by two people came together. `over`: the places it covered with either of them. */
export function mendPivot(wb: Workbook, s: Sheet, id: string, over: Range[]) {
  const p = s.meta.pivots.find((x) => x.id === id); if (!p) return; try { const now = renderPivot(wb, s, p, { over: over.filter((g) => g.r1 === p.r && g.c1 === p.c) }); if (!sameRange(now.extent, p.extent)) wb.setMeta(s, 'pivots', s.meta.pivots.map((x) => (x.id === id ? now : x))); } catch { /* it keeps its cells, as when a refresh fails */ }
}
const sameRange = (a?: Range, b?: Range) => !!a && !!b && a.r1 === b.r1 && a.c1 === b.c1 && a.r2 === b.r2 && a.c2 === b.c2;
/** The pivot with a value renamed, when `r, c` shows the caption of a value; null for other cells. An empty text brings the standard name back. */
export function pivotCaption(sheet: Sheet, r: number, c: number, text: string): Pivot | null {
  const p = sheet.meta.pivots.find((x) => x.extent && inRange(x.extent, r, c)), was = sheet.value(r, c); if (!p || typeof was !== 'string') return null;
  const i = p.values.findIndex((v) => pivotValueName(v) === was); if (i < 0) return null; const name = text.trim();
  const g = p.extent!; let first = true; for (let q = g.r1; q < r && first; q++) for (let k = g.c1; k <= g.c2; k++) if (typeof sheet.value(q, k) === 'number') { first = false; break; } if (!first) return null; // an item that happens to be called like the value
  if (name && (p.values.some((v, k) => k !== i && pivotValueName(v).toLowerCase() === name.toLowerCase()) || pivotFields(sheet.wb, p.source, sheet).some((f) => f.name.toLowerCase() === name.toLowerCase()))) throw new EditError(`The PivotTable already has a field called “${name}”.`);
  return { ...p, values: p.values.map((v, k) => (k === i ? { ...v, name: name || undefined } : v)) };
}
/** Fields of PivotTables whose source column got another name. They keep their place, filters and slicers. */
export function renamePivotField(wb: Workbook, table: { name: string; ref: Range; sheet: Sheet }, was: string, now: string) {
  const lo = was.toLowerCase(), hit = new Set<string>(), to = (f: string) => (f.toLowerCase() === lo ? now : f), on = <T extends { field: string }>(l: T[]) => l.map((x) => (to(x.field) === x.field ? x : { ...x, field: now }));
  const quoted = /^[A-Za-z_\u0080-\uffff][\w.\u0080-\uffff]*$/.test(now) ? now : `'${now.replace(/'/g, "''")}'`;
  const from = (p: Pivot, s: Sheet) => { if (p.source.trim().toLowerCase() === table.name.toLowerCase()) return true; try { const g = wb.evaluate(p.source, s); return g instanceof RangeVal && g.sheet === table.sheet && g.r1 === table.ref.r1 && g.c1 <= table.ref.c2 && g.c2 >= table.ref.c1; } catch { return false; } };
  for (const s of wb.sheets) if (s.meta.pivots.some((p) => from(p, s))) wb.setMeta(s, 'pivots', s.meta.pivots.map((p) => {
    if (!from(p, s)) return p; hit.add(p.id); const caps = p.values.map(pivotValueName), values = on(p.values).map((v) => (v.base ? { ...v, base: v.base.toLowerCase().startsWith(lo + '|') ? now + v.base.slice(lo.length) : to(v.base) } : v)), next = values.map(pivotValueName);
    const calcs = p.calcs?.map((x) => ({ ...x, formula: x.formula.replace(CALC_NAME, (m, q: string | undefined) => (m[0] !== '"' && (q !== undefined ? q.replace(/''/g, "'") : m).toLowerCase() === lo ? quoted : m)) }));
    const look = (l: string[]) => l.map((x) => { const [a, cap, ...rest] = x.split('\u0002'), i = cap === undefined ? -1 : caps.indexOf(cap); return i < 0 ? x : [a, next[i], ...rest].join('\u0002'); });
    return { ...p, rows: on(p.rows), cols: on(p.cols), filters: on(p.filters), values, ...(p.slices ? { slices: on(p.slices) } : {}), ...(calcs ? { calcs } : {}), ...(p.formats ? { formats: p.formats.map((f) => ({ ...f, rows: look(f.rows), cols: look(f.cols) })) } : {}) };
  }));
  if (hit.size) for (const s of wb.sheets) if (s.meta.drawings.some((d) => d.kind === 'slicer' && d.slicer.pivots?.some((x) => hit.has(x)) && to(d.slicer.field) !== d.slicer.field)) wb.setMeta(s, 'drawings', s.meta.drawings.map((d) => (d.kind === 'slicer' && d.slicer.pivots?.some((x) => hit.has(x)) ? { ...d, slicer: { ...d.slicer, field: to(d.slicer.field) } } : d)));
}
/** The group at a cell of a pivot table that can be opened or closed, or null. */
export function pivotGroup(sheet: Sheet, r: number, c: number): { pivot: Pivot; label: string; collapsed: boolean; toggle(): Pivot } | null {
  const p = sheet.meta.pivots.find((x) => x.extent && inRange(x.extent, r, c)); if (!p || (p.rows.length < 2 && p.cols.length < 2)) return null;
  let res: PivotResult; try { res = computePivot(sheet.wb, p, sheet); } catch { return null; }
  const i = r - p.r - res.bodyRow, j = c - p.c - res.bodyCol, side = i >= 0 && j < 0 ? 'rows' : j >= 0 && i < 0 ? 'cols' : null; if (!side || sheet.value(r, c) === null) return null;
  // a header names the group it stands on: on the row of a field, the group of that field
  const lines = side === 'rows' ? res.rowLines : res.colLines, l = lines[side === 'rows' ? i : j]; if (!l?.path.length) return null;
  const tab = p.layout === 'tabular', fields = p[side], depth = side === 'cols' ? (l.kind === 'item' || l.kind === 'subtotal' || l.kind === 'group' ? Math.min(l.depth, p.cols.length - (res.bodyRow - (r - p.r)) + (p.values.length > 1 ? 1 : 0)) : -1) : tab ? Math.min(c - p.c, l.depth) : l.depth;
  if (depth < 0 || depth >= fields.length - 1) return null; const path = l.path.slice(0, depth + 1), label = path[depth], key = pivotItemKey(path), now = fields[depth].collapsed ?? [], collapsed = now.includes(key) || now.includes(label);
  const all = (n: string[]) => ({ ...p, [side]: fields.map((f, k) => (k === depth ? { ...f, collapsed: n.length ? n : undefined } : f)) });
  return { pivot: p, label, collapsed, toggle: () => all(collapsed ? now.filter((x) => x !== key && x !== label) : [...now, key]) };
}
/** Delete a pivot table and everything it wrote. */
export function removePivot(wb: Workbook, sheet: Sheet, id: string) {
  const p = sheet.meta.pivots.find((x) => x.id === id);
  if (!p) return;
  wb.transact('Delete Pivot Table', () => {
    const cells: [number, number][] = [];
    if (p.extent) sheet.each(p.extent, (_, r, c) => { cells.push([r, c]); });
    for (const [r, c] of cells) wb.putCell(sheet, r, c, undefined);
    wb.setMeta(sheet, 'pivots', sheet.meta.pivots.filter((x) => x.id !== id));
  });
}
/** Re-render the pivots of one sheet or the whole workbook. A pivot that cannot refresh keeps its old cells and is reported. */
export function refreshPivots(wb: Workbook, sheet?: Sheet): { refreshed: number; errors: { pivot: Pivot; sheet: Sheet; message: string }[] } {
  const errors: { pivot: Pivot; sheet: Sheet; message: string }[] = [];
  let refreshed = 0;
  wb.transact('Refresh Pivot Tables', () => {
    for (const s of sheet ? [sheet] : wb.sheets) {
      if (!s.meta.pivots.length) continue;
      for (const { id } of s.meta.pivots) {
        const p = s.meta.pivots.find((x) => x.id === id)!;
        try {
          const now = renderPivot(wb, s, p), a = p.extent, b = now.extent!;
          if (!a || a.r1 !== b.r1 || a.c1 !== b.c1 || a.r2 !== b.r2 || a.c2 !== b.c2) wb.setMeta(s, 'pivots', s.meta.pivots.map((x) => (x.id === p.id ? now : x)));
          refreshed++;
        } catch (e) { errors.push({ pivot: p, sheet: s, message: e instanceof Error ? e.message : String(e) }); }
      }
    }
  });
  return { refreshed, errors };
}
/** Source rows behind one cell of a rendered pivot ("Show Details"), or null when the cell holds no value. */
export function pivotDetails(wb: Workbook, sheet: Sheet, pivot: Pivot, r: number, c: number): { source: PivotSource; rows: number[] } | null {
  const b = build(wb, pivot, sheet, true), { res, rl, cl } = layout(pivot, b), row = rl[r - pivot.r - res.bodyRow], col = cl[c - pivot.c - res.bodyCol];
  if (!row || !col) return null;
  const under = (x: TNode | null, top: TNode) => { for (; x; x = x.parent) if (x === top) return true; return false; };
  const rows: number[] = [];
  b.leaves!.forEach((l, i) => { if (l && under(l[0], row.node) && under(l[1], col.node)) rows.push(b.src.body.r1 + i); });
  return { source: b.src, rows };
}
