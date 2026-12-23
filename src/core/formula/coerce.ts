import { CellError, ERR } from '../errors.js';
import { textToNumber } from '../parseInput.js';
import { RangeVal, UnionVal, LambdaVal, isMatrix, type Matrix, type Scalar, type Value } from './values.js';

/** Throwing coercions: functions may `throw ERR.X`; the evaluator converts it to the cell's value. */
export function num(v: Scalar | undefined): number {
  if (typeof v === 'number') return v;
  if (v === null || v === undefined) return 0;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (v instanceof CellError) throw v;
  const n = textToNumber(v);
  if (n === null) throw ERR.VALUE;
  return n;
}
export const int = (v: Scalar | undefined): number => Math.trunc(num(v));
export function bool(v: Scalar | undefined): boolean {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (v === null || v === undefined) return false;
  if (v instanceof CellError) throw v;
  const u = v.trim().toUpperCase();
  if (u === 'TRUE') return true;
  if (u === 'FALSE') return false;
  throw ERR.VALUE;
}
export function numToText(n: number): string {
  if (Number.isInteger(n) && Math.abs(n) < 1e15) return Object.is(n, -0) ? '0' : String(n);
  if (!Number.isFinite(n)) return '#NUM!';
  const a = Math.abs(n);
  if (a !== 0 && (a < 1e-9 || a >= 1e21)) {
    const [m, e] = n.toExponential(14).split('e');
    const ex = +e;
    return `${m.replace(/\.?0+$/, '')}E${ex < 0 ? '-' : '+'}${String(Math.abs(ex)).padStart(2, '0')}`;
  }
  const s = n.toPrecision(15);
  if (!s.includes('e')) return s.includes('.') ? s.replace(/\.?0+$/, '') : s;
  if (a >= 1) return BigInt(Math.round(+s)).toString();
  return (+s).toFixed(20).replace(/\.?0+$/, '');
}
export function str(v: Scalar | undefined): string {
  if (typeof v === 'string') return v;
  if (typeof v === 'number') return numToText(v);
  if (v === null || v === undefined) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  throw v;
}
/** Reduce any value to one scalar: top-left of arrays; implicit first cell of references. */
export function scalar(v: Value | undefined): Scalar {
  if (v === undefined || v === null || typeof v !== 'object') return v ?? null;
  if (v instanceof CellError) return v;
  if (v instanceof RangeVal) return v.at(0, 0);
  if (v instanceof UnionVal) return ERR.VALUE;
  if (v instanceof LambdaVal) return ERR.CALC;
  return v[0]?.[0] ?? null;
}
/** Any value as a matrix; references are clipped to the used extent when `clip`. */
export function matrix(v: Value | undefined, clip = false): Matrix {
  if (v instanceof RangeVal) return v.toMatrix(clip);
  if (v instanceof UnionVal) { if (v.areas.length === 1) return v.areas[0].toMatrix(clip); throw ERR.VALUE; }
  if (v instanceof LambdaVal) throw ERR.CALC;
  if (isMatrix(v)) return v;
  return [[v ?? null]];
}
/**
 * Visit every scalar in the arguments. `direct` is true for literals/computed scalars typed straight into the
 * argument list (Excel coerces those), false for members of ranges and arrays (Excel skips non-numbers there).
 * Blank cells are not visited in ranges; blank array members are visited as null.
 */
export function eachValue(args: (Value | undefined)[], cb: (v: Scalar, direct: boolean) => void): void {
  for (const a of args) {
    if (a === undefined) continue;
    if (a instanceof RangeVal) a.each((v) => cb(v, false));
    else if (a instanceof UnionVal) for (const x of a.areas) x.each((v) => cb(v, false));
    else if (isMatrix(a)) { for (const row of a) for (const v of row) cb(v, false); }
    else if (a instanceof LambdaVal) throw ERR.CALC;
    else cb(a, true);
  }
}
/** Numbers as SUM/AVERAGE see them: throws on errors, coerces direct args, ignores text/bools/blanks in ranges. */
export function eachNumber(args: (Value | undefined)[], cb: (n: number) => void): void {
  eachValue(args, (v, direct) => {
    if (typeof v === 'number') cb(v);
    else if (v instanceof CellError) throw v;
    else if (direct) cb(num(v));
  });
}
export function numbers(args: (Value | undefined)[]): number[] {
  const out: number[] = [];
  eachNumber(args, (n) => { out.push(n); });
  return out;
}
/** Numbers as the "A" variants (AVERAGEA, MAXA...) see them: text = 0, TRUE = 1. */
export function numbersA(args: (Value | undefined)[]): number[] {
  const out: number[] = [];
  eachValue(args, (v, direct) => {
    if (typeof v === 'number') out.push(v);
    else if (v instanceof CellError) throw v;
    else if (typeof v === 'boolean') out.push(v ? 1 : 0);
    else if (typeof v === 'string') out.push(direct ? num(v) : 0);
    else if (direct) out.push(0);
  });
  return out;
}
/** Return a finite number or throw #NUM!. */
export function finite(n: number): number { if (!Number.isFinite(n)) throw ERR.NUM; return n; }

const collator = new Intl.Collator('en', { sensitivity: 'accent' });
const collatorCase = new Intl.Collator('en', { sensitivity: 'variant' });
const rank = (v: Scalar) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : typeof v === 'boolean' ? 2 : 3);
export const numEq = (a: number, b: number) => a === b || (Math.abs(a - b) <= Math.abs(a) * 4e-15 && +a.toPrecision(15) === +b.toPrecision(15));
export const textEq = (a: string, b: string) => a === b || (a.length === b.length && a.toLowerCase() === b.toLowerCase());
/** Excel ordering: numbers < text < logicals; text is case-insensitive. Blank adopts the other side's type. Errors must be handled first. */
export function compare(a: Scalar, b: Scalar, caseSensitive = false): number {
  if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  if (typeof a === 'number' && typeof b === 'number') return numEq(a, b) ? 0 : a < b ? -1 : 1;
  if (typeof a === 'string' && typeof b === 'string') {
    if (a === b) return 0;
    return caseSensitive ? collatorCase.compare(a, b) : textEq(a, b) ? 0 : collator.compare(a, b);
  }
  if (typeof a === 'boolean' && typeof b === 'boolean') return +a - +b;
  return rank(a) - rank(b);
}
export const equals = (a: Scalar, b: Scalar) => typeof a === 'number' && typeof b === 'number' ? numEq(a, b)
  : typeof a === 'string' && typeof b === 'string' ? textEq(a, b) : compare(a, b) === 0;

const low = (s: string) => { const l = s.toLowerCase(); return l.length === s.length ? l : s.replace(/[^]/g, (c) => { const x = c.toLowerCase(); return x.length === 1 ? x : c; }); };
/** Excel wildcard pattern (`*`, `?`, `~` escape), ignoring case. Never backtracks, so no pattern is slow. */
export class Glob {
  readonly flags = 'glob'; lastIndex = 0; private seg: (string | null)[][] = [[]];
  constructor(readonly source: string) {
    const p = low(source);
    for (let i = 0; i < p.length; i++) { const ch = p[i], l = this.seg[this.seg.length - 1]; if (ch === '~' && i + 1 < p.length && '*?~'.includes(p[i + 1])) l.push(p[++i]); else if (ch === '*') this.seg.push([]); else l.push(ch === '?' ? null : ch); }
  }
  private at(l: (string | null)[], t: string, i: number) { if (i < 0 || i + l.length > t.length) return false; for (let k = 0; k < l.length; k++) if (l[k] !== null && l[k] !== t[i + k]) return false; return true; }
  private next(l: (string | null)[], t: string, i: number, end = t.length) { for (; i + l.length <= end; i++) if (this.at(l, t, i)) return i; return -1; }
  /** The whole text matches. */
  test(text: string): boolean {
    const t = low(text), q = this.seg, a = q[0], z = q[q.length - 1]; if (q.length === 1) return t.length === a.length && this.at(a, t, 0); if (a.length + z.length > t.length || !this.at(a, t, 0) || !this.at(z, t, t.length - z.length)) return false;
    let i = a.length; for (let k = 1; k < q.length - 1; k++) { i = this.next(q[k], t, i, t.length - z.length); if (i < 0) return false; i += q[k].length; } return true;
  }
  /** Where the first match inside a text starts, or -1. */
  find(text: string, from = 0): number { const t = low(text), s = this.next(this.seg[0], t, from); let i = s; if (s < 0) return -1; i += this.seg[0].length; for (const l of this.seg.slice(1)) { i = this.next(l, t, i); if (i < 0) return -1; i += l.length; } return s; }
}
/** A pattern, or null when the text has no wildcards. */
export const wildcard = (p: string): Glob | null => (/[*?~]/.test(p) ? new Glob(p) : null);
/** Compile a COUNTIF-style criterion (`">=10"`, `"a*"`, `5`, `"<>"`) to a predicate over cell values (null = blank). */
export function criterion(c: Scalar): (v: Scalar) => boolean {
  if (c instanceof CellError) { const code = c.code; return (v) => v instanceof CellError && v.code === code; }
  if (c === null) c = 0;
  if (typeof c === 'number') { const n = c; return (v) => typeof v === 'number' ? numEq(v, n) : typeof v === 'string' && v !== '' && textToNumber(v) === n; }
  if (typeof c === 'boolean') { const b = c; return (v) => v === b; }
  const m = /^(<>|<=|>=|=|<|>)?([\s\S]*)$/.exec(c)!;
  const op = m[1] ?? '', rhs = m[2];
  if (rhs === '') {
    if (op === '=') return (v) => v === null;
    if (op === '<>') return (v) => v !== null;
    if (op === '') return (v) => v === null || v === '';
    return () => false;
  }
  const n = textToNumber(rhs);
  const up = rhs.toUpperCase();
  const b = up === 'TRUE' ? true : up === 'FALSE' ? false : null;
  if (op === '' || op === '=' || op === '<>') {
    let eq: (v: Scalar) => boolean;
    if (n !== null) eq = (v) => typeof v === 'number' ? numEq(v, n) : typeof v === 'string' && v !== '' && textToNumber(v) === n;
    else if (b !== null) eq = (v) => v === b;
    else {
      const e = rhs[0] === '#' ? rhs.toUpperCase() : '';
      const re = wildcard(rhs);
      eq = re ? (v) => typeof v === 'string' && re.test(v) : (v) => typeof v === 'string' ? textEq(v, rhs) : e !== '' && v instanceof CellError && v.code === e;
    }
    return op === '<>' ? (v) => !eq(v) : eq;
  }
  const test = op === '<' ? (x: number) => x < 0 : op === '>' ? (x: number) => x > 0 : op === '<=' ? (x: number) => x <= 0 : (x: number) => x >= 0;
  if (n !== null) return (v) => typeof v === 'number' && test(numEq(v, n) ? 0 : v - n);
  if (b !== null) return (v) => typeof v === 'boolean' && test(+v - +b);
  return (v) => typeof v === 'string' && test(compare(v, rhs));
}
