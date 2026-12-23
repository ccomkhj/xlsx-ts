import { CellError } from '../../errors.js';
import type { EvalContext } from '../evaluate.js';
import { RangeVal, type Value } from '../values.js';

/**
 * Totals of every prefix of one column from a fixed first row, so that `SUM(A$1:A1)` filled down reads each cell once.
 * The additions happen in the same order as in a plain loop: results are the same to the last digit.
 */
export class Running {
  uses = 0;
  /** Rows covered. */ private n = 0;
  private s = 0; private c = 0; private k = 0; private lo = Infinity; private hi = -Infinity;
  private sums: number[] = []; private counts: number[] = []; private mins: number[] = []; private maxs: number[] = [];
  private bad = Infinity; private err: CellError | null = null;
  constructor(private g: RangeVal) {}
  /** Prefix of `rows` rows. */
  at(rows: number): { sum: number; count: number; min: number; max: number; err: CellError | null } {
    const { sheet, r1, c1 } = this.g;
    while (this.n < rows) {
      const i = this.n, v = sheet.read(r1 + i, c1);
      if (this.n > i) continue; // calculating that cell asked for this prefix itself
      if (typeof v === 'number') {
        const t = this.s + v; this.c += Math.abs(this.s) >= Math.abs(v) ? this.s - t + v : v - t + this.s; this.s = t;
        this.k++; if (v < this.lo) this.lo = v; if (v > this.hi) this.hi = v;
      } else if (v instanceof CellError && !this.err) { this.err = v; this.bad = i; }
      this.sums.push(this.s + this.c); this.counts.push(this.k); this.mins.push(this.lo); this.maxs.push(this.hi); this.n++;
    }
    const i = rows - 1; return { sum: this.sums[i], count: this.counts[i], min: this.mins[i], max: this.maxs[i], err: i >= this.bad ? this.err : null };
  }
}
/** Prefix totals for a single long one-column range that starts where an earlier one started; otherwise null. */
export function running(args: (Value | undefined)[], cx: EvalContext) {
  const g = args[0]; if (args.length !== 1 || !(g instanceof RangeVal) || g.c1 !== g.c2) return null;
  const rows = g.usedRows; if (rows < 32) return null;
  const all = cx.wb.cached('running', () => new Map<number, Running>()), key = (g.sheet.id * 16384 + g.c1) * 1048576 + g.r1; let x = all.get(key);
  if (!x) all.set(key, (x = new Running(g)));
  if (++x.uses < 3) return null; // a range used once or twice is cheaper to read
  const t = x.at(rows); return Number.isFinite(t.sum) ? t : null;
}
