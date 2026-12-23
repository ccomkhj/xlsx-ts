/** Shared engine behind COUNTIF(S), SUMIF(S), AVERAGEIF(S), MAXIFS and MINIFS. */
import { MAX_COLS, MAX_ROWS } from '../../address.js';
import { CellError, ERR } from '../../errors.js';
import { textToNumber } from '../../parseInput.js';
import { criterion } from '../coerce.js';
import type { EvalContext } from '../evaluate.js';
import { RangeVal, type Scalar, type Value } from '../values.js';

type Pred = (v: Scalar) => boolean;
/** Equality lookup key: a number, `s` + lower-case text, or `b0`/`b1`; null when the criterion is not a plain equality. */
type Key = number | string | null;
const numKey = (n: number) => (Number.isInteger(n) && Math.abs(n) < 1e15 ? n : +n.toPrecision(15));

function keyOf(c: Scalar): Key {
  if (c === null) return 0;
  if (typeof c === 'number') return numKey(c);
  if (typeof c === 'boolean') return c ? 'b1' : 'b0';
  if (c instanceof CellError) return null;
  const rhs = c[0] === '=' ? c.slice(1) : c;
  if (rhs === '' || /^[<>]/.test(c) || /[*?~]/.test(rhs) || rhs[0] === '#') return null;
  const n = textToNumber(rhs);
  if (n !== null) return numKey(n);
  const u = rhs.toUpperCase();
  return u === 'TRUE' ? 'b1' : u === 'FALSE' ? 'b0' : 's' + rhs.toLowerCase();
}
/**
 * Positions (row-major, ascending) of every distinct value in a block that grows downwards, so expanding ranges
 * such as A$1:A5, A$1:A6... share one index. Only cells inside ranges actually asked for are ever read.
 */
class Index {
  uses = 0; rows = 0;
  private map = new Map<number | string, number[]>();
  constructor(private rg: RangeVal) {}
  private grow(rows: number) {
    const { sheet, r1, c1, c2 } = this.rg, W = c2 - c1 + 1;
    const fresh = () => new RangeVal(sheet, r1 + this.rows, c1, r1 + rows - 1, c2);
    fresh().each(() => {}); // settle dirty cells first: evaluating them may re-enter this index
    if (rows <= this.rows) return;
    const base = this.rows;
    const add = (k: number | string, p: number) => { const l = this.map.get(k); if (l) l.push(p); else this.map.set(k, [p]); };
    fresh().each((v, i, j) => {
      const p = (base + i) * W + j;
      if (typeof v === 'number') add(numKey(v), p);
      else if (typeof v === 'boolean') add(v ? 'b1' : 'b0', p);
      else if (typeof v === 'string' && v !== '') { const n = textToNumber(v); if (n !== null) add(numKey(n), p); else add('s' + v.toLowerCase(), p); }
    });
    this.rows = rows;
  }
  /** Positions of `k` in the first `rows` rows: [list, how many of them count]. */
  find(k: number | string, rows: number, width: number): [number[], number] {
    if (rows > this.rows) this.grow(rows);
    const l = this.map.get(k) ?? NONE;
    const end = rows * width;
    if (rows >= this.rows || !l.length || l[l.length - 1] < end) return [l, l.length];
    let lo = 0, hi = l.length;
    while (lo < hi) { const m = (lo + hi) >> 1; if (l[m] < end) lo = m + 1; else hi = m; }
    return [l, lo];
  }
}
const NONE: number[] = [];
const id = (g: RangeVal) => `${g.sheet.id},${g.r1},${g.c1},${g.r2},${g.c2}`;

/** Reference argument or #VALUE!. */
export function refArg(v: Value | undefined): RangeVal {
  if (v instanceof RangeVal) return v;
  throw v instanceof CellError ? v : ERR.VALUE;
}
/** `range` moved to the top-left of `target` keeping the shape of `shape`, as SUMIF and AVERAGEIF do. */
export function resizeLike(target: RangeVal, shape: RangeVal): RangeVal {
  return new RangeVal(target.sheet, target.r1, target.c1, Math.min(MAX_ROWS - 1, target.r1 + shape.rows - 1), Math.min(MAX_COLS - 1, target.c1 + shape.cols - 1));
}

export interface Tests { ranges: RangeVal[]; crits: Scalar[] }
/** Parse `range1, criterion1, range2, criterion2...` and check that all shapes agree. */
export function tests(args: Value[], from: number, shape?: RangeVal): Tests {
  if (args.length <= from || (args.length - from) % 2) throw ERR.VALUE;
  const ranges: RangeVal[] = [], crits: Scalar[] = [];
  for (let i = from; i < args.length; i += 2) {
    const g = refArg(args[i]);
    shape ??= g;
    if (g.rows !== shape.rows || g.cols !== shape.cols) throw ERR.VALUE;
    ranges.push(g); crits.push((args[i + 1] ?? null) as Scalar);
  }
  return { ranges, crits };
}
/** Smallest candidate list from the equality indexes, or null when nothing can be looked up. */
function candidates(t: Tests, ctx: EvalContext): { list: number[]; n: number; by: number } | null {
  let best: { list: number[]; n: number; by: number } | null = null;
  for (let k = 0; k < t.ranges.length; k++) {
    const key = keyOf(t.crits[k]);
    if (key === null) continue;
    const g = t.ranges[k], ix = ctx.wb.cached(`critix|${ctx.wb.version}|${g.sheet.id},${g.r1},${g.c1},${g.c2}`, () => new Index(new RangeVal(g.sheet, g.r1, g.c1, g.r1, g.c2)));
    if (++ix.uses < 2) continue; // a range used once is cheaper to scan
    const [list, n] = ix.find(key, g.usedRows, g.cols);
    if (!best || n < best.n) best = { list, n, by: k };
  }
  return best;
}
const passes = (t: Tests, preds: Pred[], i: number, j: number, skip = -1) => {
  for (let k = 0; k < preds.length; k++) if (k !== skip && !preds[k](t.ranges[k].at(i, j))) return false;
  return true;
};
const memo = <T>(ctx: EvalContext, kind: string, t: Tests, extra: string, f: () => T): T => {
  let key = `critval|${ctx.wb.version}|${kind}|${extra}`;
  for (let k = 0; k < t.ranges.length; k++) {
    const c = t.crits[k];
    if (c instanceof CellError) return f();
    key += `|${id(t.ranges[k])}|${typeof c}:${c}`;
  }
  return ctx.wb.cached(key, () => ({ v: f() })).v;
};

export function countWhere(t: Tests, ctx: EvalContext): number {
  const one = t.ranges.length === 1;
  if (one) {
    const n = countCompare(t.ranges[0], t.crits[0], ctx);
    if (n !== null) return n;
  }
  const c = candidates(t, ctx);
  if (c && one) return c.n;
  const go = () => {
    const preds = t.crits.map(criterion);
    let n = 0;
    if (c) {
      const W = t.ranges[0].cols;
      for (let q = 0; q < c.n; q++) { const p = c.list[q], i = Math.floor(p / W); if (passes(t, preds, i, p - i * W, c.by)) n++; }
      return n;
    }
    const strict = preds.findIndex((p) => !p(null));
    if (strict >= 0) {
      t.ranges[strict].each((v, i, j) => { if (preds[strict](v) && passes(t, preds, i, j, strict)) n++; });
      return n;
    }
    // every criterion accepts blanks: count the failures instead
    n = t.ranges[0].rows * t.ranges[0].cols;
    t.ranges.forEach((g, k) => g.each((v, i, j) => {
      if (preds[k](v)) return;
      for (let e = 0; e < k; e++) if (!preds[e](t.ranges[e].at(i, j))) return;
      n--;
    }));
    return n;
  };
  return c && c.n < 64 ? go() : memo(ctx, 'n', t, '', go);
}
/** Numbers of `target` whose row passes all tests, in sheet order. Errors in selected cells are thrown. */
export function eachWhere(target: RangeVal, t: Tests, ctx: EvalContext, cb: (n: number) => void): void {
  const c = candidates(t, ctx), preds = t.crits.map(criterion);
  const take = (v: Scalar) => { if (typeof v === 'number') cb(v); else if (v instanceof CellError) throw v; };
  if (c) {
    const W = target.cols;
    for (let q = 0; q < c.n; q++) { const p = c.list[q], i = Math.floor(p / W), j = p - i * W; if (passes(t, preds, i, j, c.by)) take(target.at(i, j)); }
  } else target.each((v, i, j) => { if (typeof v !== 'string' && typeof v !== 'boolean' && passes(t, preds, i, j)) take(v); });
}
/** `eachWhere` folded to one number and remembered, since the same few criteria tend to repeat down a column. */
export function foldWhere(kind: string, target: RangeVal, t: Tests, ctx: EvalContext, f: (each: (cb: (n: number) => void) => void) => number): number {
  const r = memo(ctx, kind, t, id(target), (): number | CellError => {
    try { return f((cb) => eachWhere(target, t, ctx, cb)); } catch (e) { if (e instanceof CellError) return e; throw e; }
  });
  if (r instanceof CellError) throw r;
  return r;
}

/** Ascending numbers of a reference, shared within a recalculation. */
export function sortedOf(g: RangeVal, ctx: EvalContext): Float64Array {
  const r = ctx.wb.cached(`sorted|${ctx.wb.version}|${id(g)}`, (): Float64Array | CellError => {
    const out: number[] = [];
    let err: CellError | null = null;
    g.each((v) => { if (typeof v === 'number') out.push(v); else if (v instanceof CellError && !err) { err = v; } });
    return err ?? Float64Array.from(out).sort();
  });
  if (r instanceof CellError) throw r;
  return r;
}
/** First index in ascending `a` whose value is >= x (or > x). */
export function bound(a: ArrayLike<number>, x: number, after = false): number {
  let lo = 0, hi = a.length;
  while (lo < hi) { const m = (lo + hi) >> 1; if (after ? a[m] <= x : a[m] < x) lo = m + 1; else hi = m; }
  return lo;
}
/** COUNTIF(range, ">5") by binary search once the same range has been asked about repeatedly. */
function countCompare(g: RangeVal, c: Scalar, ctx: EvalContext): number | null {
  if (typeof c !== 'string') return null;
  const m = /^(<=|>=|<|>)([^>=][\s\S]*)$/.exec(c), n = m && textToNumber(m[2]);
  if (!m || n === null) return null;
  const u = ctx.wb.cached(`cmpuse|${ctx.wb.version}|${id(g)}`, () => ({ n: 0, a: null as Float64Array | null }));
  if (++u.n < 3) return null;
  if (!u.a) { const out: number[] = []; g.each((v) => { if (typeof v === 'number') out.push(numKey(v)); }); u.a = Float64Array.from(out).sort(); }
  const x = numKey(n), lo = bound(u.a, x), hi = bound(u.a, x, true);
  return m[1] === '<' ? lo : m[1] === '<=' ? hi : m[1] === '>' ? u.a.length - hi : u.a.length - lo;
}
