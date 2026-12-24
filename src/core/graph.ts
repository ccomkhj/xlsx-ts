import type { Range } from './address.js';
import type { Cell } from './model.js';
import type { Sheet } from './sheet.js';

export const enum CalcState { Clean = 0, Dirty = 1, Waiting = 2, Running = 3 }

/** One formula cell in the dependency graph. */
export interface CalcNode {
  sheet: Sheet; r: number; c: number; cell: Cell; state: CalcState;
  deps: DepEntry[];
  /** Current spill size, when larger than 1x1. */
  spill?: { rows: number; cols: number };
  /** Range the formula wants to spill into but cannot. */
  blocked?: Range;
  runs: number; /** Recalc epoch `runs` belongs to. */ ran?: number;
  /** Columns counted in the sheet's dirty tally. */
  span?: number;
}
export interface DepEntry extends Range { index: DepIndex; key: string | number; nodes: Set<CalcNode>; /** Recalc epoch in which the range was seen fully clean. */ clean: number; /** Epoch in which all dependents were already dirtied. */ marked: number }

const WIDE = 24;
/**
 * Finds the formulas that depend on a cell. Single-cell precedents are hashed. Ranges go in a hierarchical
 * grid keyed by (column, level, block) where a level's block size is at least the range height, so each range
 * occupies at most two blocks per column and a lookup touches one block per level.
 */
export class DepIndex {
  constructor(readonly owner: Sheet) {}
  private cells = new Map<number, DepEntry>();
  private ranges = new Map<string, DepEntry>();
  private blocks = new Map<number, Set<DepEntry>>();
  private levels = new Map<number, number>();
  private wide = new Set<DepEntry>();

  add(g: Range, node: CalcNode): DepEntry {
    if (g.r1 === g.r2 && g.c1 === g.c2) {
      const k = g.r1 * 16384 + g.c1;
      let e = this.cells.get(k);
      if (!e) this.cells.set(k, (e = { ...rect(g), index: this, key: k, nodes: new Set(), clean: -1, marked: -1 }));
      e.nodes.add(node);
      return e;
    }
    const k = `${g.r1},${g.c1},${g.r2},${g.c2}`;
    let e = this.ranges.get(k);
    if (!e) {
      this.ranges.set(k, (e = { ...rect(g), index: this, key: k, nodes: new Set(), clean: -1, marked: -1 }));
      if (g.c2 - g.c1 >= WIDE) this.wide.add(e);
      else this.eachBlock(e, (b) => { let s = this.blocks.get(b); if (!s) this.blocks.set(b, (s = new Set())); s.add(e!); }, 1);
    }
    e.nodes.add(node);
    return e;
  }
  remove(e: DepEntry, node: CalcNode) {
    e.nodes.delete(node);
    if (e.nodes.size) return;
    if (typeof e.key === 'number') { this.cells.delete(e.key); return; }
    this.ranges.delete(e.key);
    if (this.wide.delete(e)) return;
    this.eachBlock(e, (b) => { const s = this.blocks.get(b); if (s) { s.delete(e); if (!s.size) this.blocks.delete(b); } }, -1);
  }
  private eachBlock(g: Range, f: (b: number) => void, delta: number) {
    let lv = 0;
    while (1 << lv < g.r2 - g.r1 + 1) lv++;
    const n = (this.levels.get(lv) ?? 0) + delta;
    if (n) this.levels.set(lv, n); else this.levels.delete(lv);
    for (let c = g.c1; c <= g.c2; c++) for (let b = g.r1 >> lv; b <= g.r2 >> lv; b++) f(blockKey(c, lv, b));
  }
  /** Visit entries containing a cell. */
  query(r: number, c: number, cb: (e: DepEntry) => void) {
    const e = this.cells.get(r * 16384 + c);
    if (e) cb(e);
    if (this.levels.size) for (const lv of this.levels.keys()) {
      const s = this.blocks.get(blockKey(c, lv, r >> lv));
      if (s) for (const x of s) if (r >= x.r1 && r <= x.r2) cb(x);
    }
    if (this.wide.size) for (const x of this.wide) if (r >= x.r1 && r <= x.r2 && c >= x.c1 && c <= x.c2) cb(x);
  }
  clear() { this.cells.clear(); this.ranges.clear(); this.blocks.clear(); this.levels.clear(); this.wide.clear(); }
}
const rect = (g: Range) => ({ r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2 });
const blockKey = (c: number, lv: number, b: number) => (c * 32 + lv) * 1048576 + b;
