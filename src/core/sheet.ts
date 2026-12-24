import { inRange, MAX_COLS, MAX_ROWS, parseRange, type Range } from './address.js';
import { dateToSerial } from './dates.js';
import { displayText } from './display.js';
import { clipToUsed, setFormula, setStyle, setValue } from './edit.js';
import { CalcState, DepIndex, type CalcNode } from './graph.js';
import type { Cell, DimInfo, SheetMeta } from './model.js';
import type { Scalar } from './formula/values.js';
import type { Workbook } from './workbook.js';
import type { Style, StylePatch } from './style.js';
import { followKeys } from './tables.js';

export const defaultMeta = (name: string): SheetMeta => ({
  name, merges: [], freeze: { r: 0, c: 0 }, cf: [], dv: [], tables: [], filter: null, drawings: [], sparklines: [], pivots: [],
  gridlines: true, headings: true, zoom: 1, defaultRowHeight: 20, defaultColWidth: 64, summaryBelow: true, summaryRight: true,
});

/** Pixel geometry of one axis: O(log n) offset <-> index with sparse exceptions. */
export class AxisGeometry {
  private idx: number[] = []; private pre: number[] = []; private sizes: number[] = [];
  constructor(info: Map<number, DimInfo>, readonly def: number, readonly count: number) {
    const keys: number[] = [];
    for (const [i, d] of info) if (d.hidden || d.filtered || (d.size !== undefined && d.size !== def)) keys.push(i);
    keys.sort((a, b) => a - b);
    let extra = 0;
    for (const i of keys) {
      const d = info.get(i)!, s = d.hidden || d.filtered ? 0 : d.size!;
      this.idx.push(i); this.sizes.push(s); this.pre.push(extra); extra += s - def;
    }
    this.pre.push(extra);
  }
  private find(i: number) { let lo = 0, hi = this.idx.length; while (lo < hi) { const m = (lo + hi) >> 1; if (this.idx[m] < i) lo = m + 1; else hi = m; } return lo; }
  size(i: number): number { const k = this.find(i); return this.idx[k] === i ? this.sizes[k] : this.def; }
  /** Pixel offset of the leading edge of index `i`. */
  offset(i: number): number { return i * this.def + this.pre[this.find(i)]; }
  get total() { return this.offset(this.count); }
  /** Index whose extent contains pixel `px` (skips hidden). */
  indexAt(px: number): number {
    if (px <= 0) { let i = 0; while (i < this.count - 1 && this.size(i) === 0) i++; return i; }
    let lo = 0, hi = this.count - 1;
    while (lo < hi) { const m = (lo + hi + 1) >> 1; if (this.offset(m) <= px) lo = m; else hi = m - 1; }
    while (lo > 0 && this.size(lo) === 0) lo--;
    return lo;
  }
  /** Next visible index from `i` in direction `d` (excluding i), or i when none. */
  step(i: number, d: 1 | -1, n = 1): number {
    let at = i;
    while (n-- > 0) { let j = at + d; while (j >= 0 && j < this.count && this.size(j) === 0) j += d; if (j < 0 || j >= this.count) break; at = j; }
    return at;
  }
}

/** One worksheet. Mutate through Workbook/commands so that undo, recalculation and events work. */
export class Sheet {
  /** Sparse rows of sparse cells. Read-only outside the engine. */
  rows: (Cell | undefined)[][] = [];
  rowInfo = new Map<number, DimInfo>();
  colInfo = new Map<number, DimInfo>();
  meta: SheetMeta;
  /** @internal */ deps = new DepIndex(this);
  /** @internal */ dirty = 0;
  /** @internal Dirty formulas per column. */ dirtyCols: number[] = [];
  /** @internal */ blocked = new Set<CalcNode>();
  /** One past the last column ever populated. */
  colCount = 0;
  private rg: AxisGeometry | null = null; private cg: AxisGeometry | null = null;
  private mergeIx: { src: Range[]; map: Map<number, Range[]> } | null = null;

  constructor(readonly wb: Workbook, readonly id: number, name: string) { this.meta = defaultMeta(name); }

  get name() { return this.meta.name; }
  /** One past the last row ever populated. */
  get rowCount() { return this.rows.length; }
  cell(r: number, c: number): Cell | undefined { return this.rows[r]?.[c]; }

  /** Current value; calculates on demand. Throws #CIRC! on a circular read (inside the evaluator). */
  read(r: number, c: number): Scalar {
    const cell = this.rows[r]?.[c];
    if (!cell) return null;
    const n = cell.node ?? cell.p;
    if (n && n.state !== CalcState.Clean) {
      if (n.state === CalcState.Dirty) this.wb.ensure(n);
      else if (n.state === CalcState.Waiting && this.wb.early(n)) { /* it was only waiting for its inputs, this formula among them, and may not need them */ }
      else return this.wb.circular(n);
      return this.rows[r]?.[c]?.v ?? null;
    }
    return cell.v;
  }
  /** Value for display/API use; never throws. */
  value(r: number, c: number): Scalar { return this.rows[r]?.[c]?.v ?? null; }

  /** Spill rectangle covering a cell, if any (including at its anchor). */
  spillAt(r: number, c: number): Range | null {
    const cell = this.rows[r]?.[c], n = cell?.node?.spill ? cell.node : cell?.p;
    return n?.spill ? { r1: n.r, c1: n.c, r2: n.r + n.spill.rows - 1, c2: n.c + n.spill.cols - 1 } : null;
  }
  styleId(r: number, c: number): number {
    const cell = this.rows[r]?.[c];
    if (cell) return cell.s;
    return this.rowInfo.get(r)?.s ?? this.colInfo.get(c)?.s ?? 0;
  }
  style(r: number, c: number): Style { return this.wb.styles.get(this.styleId(r, c)); }

  /** Smallest rectangle holding all content (values, formulas, optionally formats), or null when empty. */
  usedRange(withFormats = false): Range | null {
    let r1 = -1, r2 = -1, c1 = MAX_COLS, c2 = -1;
    for (let r = 0; r < this.rows.length; r++) {
      const row = this.rows[r];
      if (!row) continue;
      let hit = false;
      for (let c = 0; c < row.length; c++) {
        const x = row[c];
        if (!x || (x.v === null && !x.f && !x.x && !(withFormats && x.s))) continue;
        hit = true; if (c < c1) c1 = c; if (c > c2) c2 = c;
      }
      if (hit) { if (r1 < 0) r1 = r; r2 = r; }
    }
    return r1 < 0 ? null : { r1, c1, r2, c2 };
  }
  /** Contiguous block of non-empty cells around a cell (Ctrl+Shift+*). */
  currentRegion(r: number, c: number): Range {
    const g = { r1: r, c1: c, r2: r, c2: c };
    const full = (r1: number, c1: number, r2: number, c2: number) => {
      for (let i = Math.max(0, r1); i <= Math.min(r2, this.rows.length - 1); i++) {
        const row = this.rows[i]; if (!row) continue;
        for (let j = Math.max(0, c1); j <= Math.min(c2, row.length - 1); j++) { const x = row[j]; if (x && (x.v !== null || x.f)) return true; }
      }
      return false;
    };
    // lines beside the block known to be empty, so that a tall or wide block isn't read again for every line it grows
    const seen = [null, null, null, null] as ({ i: number; a: number; b: number } | null)[];
    const hit = (k: number, i: number, a: number, b: number) => {
      const o = seen[k], row = k < 2, at = (p: number, q: number) => (p > q ? false : row ? full(i, p, i, q) : full(p, i, q, i));
      if (o && o.i === i && a <= o.a && b >= o.b ? at(a, o.a - 1) || at(o.b + 1, b) : at(a, b)) { seen[k] = null; return true; }
      seen[k] = { i, a, b }; return false;
    };
    for (let grew = true; grew;) {
      grew = false;
      if (g.r1 > 0 && hit(0, g.r1 - 1, g.c1 - 1, g.c2 + 1)) { g.r1--; grew = true; }
      if (g.r2 < MAX_ROWS - 1 && hit(1, g.r2 + 1, g.c1 - 1, g.c2 + 1)) { g.r2++; grew = true; }
      if (g.c1 > 0 && hit(2, g.c1 - 1, g.r1 - 1, g.r2 + 1)) { g.c1--; grew = true; }
      if (g.c2 < MAX_COLS - 1 && hit(3, g.c2 + 1, g.r1 - 1, g.r2 + 1)) { g.c2++; grew = true; }
    }
    return g;
  }
  get rowGeom() { return (this.rg ??= new AxisGeometry(this.rowInfo, this.meta.defaultRowHeight, MAX_ROWS)); }
  get colGeom() { return (this.cg ??= new AxisGeometry(this.colInfo, this.meta.defaultColWidth, MAX_COLS)); }
  /** @internal */ invalidateGeometry() { this.rg = this.cg = null; }
  isRowHidden(r: number) { const d = this.rowInfo.get(r); return !!(d && (d.hidden || d.filtered)); }

  /** Merged range containing a cell. */
  mergeAt(r: number, c: number): Range | null {
    const src = this.meta.merges;
    if (!src.length) return null;
    if (this.mergeIx?.src !== src) {
      const map = new Map<number, Range[]>();
      for (const m of src) for (let b = m.r1 >> 5; b <= m.r2 >> 5; b++) { const l = map.get(b); if (l) l.push(m); else map.set(b, [m]); }
      this.mergeIx = { src, map };
    }
    const l = this.mergeIx.map.get(r >> 5);
    if (l) for (const m of l) if (inRange(m, r, c)) return m;
    return null;
  }

  // ---- convenience API (A1 notation) ---------------------------------------------------------------------------
  private at(a: string): Range { const g = parseRange(a); if (!g) throw new Error(`Invalid reference "${a}"`); return g; }
  /** Value of a cell: number, string, boolean, null, or CellError. */
  get(a1: string): Scalar { const g = this.at(a1); return this.value(g.r1, g.c1); }
  /** Formatted text of a cell. */
  text(a1: string): string { const g = this.at(a1); return displayText(this, g.r1, g.c1); }
  /** Formula including `=`, or null. */
  formula(a1: string): string | null { const g = this.at(a1); return this.wb.formulaText(this, g.r1, g.c1); }
  /** Values of a range as rows of columns. */
  getValues(a1: string): Scalar[][] { const g = clipToUsed(this, this.at(a1)); return Array.from({ length: g.r2 - g.r1 + 1 }, (_, i) => Array.from({ length: g.c2 - g.c1 + 1 }, (_, j) => this.value(g.r1 + i, g.c1 + j))); }
  /** Set one cell (or fill a range). Strings starting with `=` are formulas; other values are stored as given. */
  set(a1: string, v: Scalar | Date): this { const g = this.at(a1); this.wb.transact('Edit', () => followKeys(this, g, () => { for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) this.put(r, c, v); })); return this; }
  /** Write a block of values with its top-left at `a1`. */
  setValues(a1: string, rows: (Scalar | Date | undefined)[][]): this { const g = this.at(a1); this.wb.transact('Edit', () => followKeys(this, { ...g, r2: g.r1 + Math.max(0, rows.length - 1), c2: g.c1 + rows.reduce((m, x) => Math.max(m, x.length - 1), 0) }, () => rows.forEach((row, i) => row.forEach((v, j) => { if (v !== undefined) this.put(g.r1 + i, g.c1 + j, v); })))); return this; }
  private put(r: number, c: number, v: Scalar | Date) {
    if (typeof v === 'string' && v.length > 1 && v[0] === '=') setFormula(this, r, c, v);
    else if (v instanceof Date) setValue(this, r, c, dateToSerial(v), this.style(r, c).nf ?? (v.getHours() || v.getMinutes() ? 'm/d/yyyy h:mm' : 'm/d/yyyy'));
    else setValue(this, r, c, v);
  }
  /** Apply formatting to a range; null clears a property. */
  format(a1: string, patch: StylePatch): this { setStyle(this, [this.at(a1)], patch); return this; }

  tableAt(r: number, c: number) { for (const t of this.meta.tables) if (inRange(t.ref, r, c)) return t; return null; }
  /** Iterate stored cells inside a range. */
  each(g: Range, cb: (cell: Cell, r: number, c: number) => void) {
    const last = Math.min(g.r2, this.rows.length - 1);
    for (let r = g.r1; r <= last; r++) {
      const row = this.rows[r]; if (!row) continue;
      const lc = Math.min(g.c2, row.length - 1);
      for (let c = g.c1; c <= lc; c++) { const x = row[c]; if (x) cb(x, r, c); }
    }
  }
}
