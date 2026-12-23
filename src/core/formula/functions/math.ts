import { MAX_COLS, MAX_ROWS } from '../../address.js';
import { CellError, ERR } from '../../errors.js';
import { running } from './running.js';
import { bool, eachNumber, eachValue, finite, int, num, numbers, str } from '../coerce.js';
import type { EvalContext } from '../evaluate.js';
import { def } from '../registry.js';
import { isMatrix, isRef, LambdaVal, RangeVal, UnionVal, type Matrix, type Scalar, type Value } from '../values.js';
import { foldWhere, refArg, resizeLike, tests } from './criteria.js';
import { choose, factorial } from './special.js';
import * as st from './stat.js';

/** Neumaier-compensated sum. */
export function ksum(add: (cb: (n: number) => void) => void): number {
  let s = 0, c = 0;
  add((n) => { const t = s + n; c += Math.abs(s) >= Math.abs(n) ? s - t + n : n - t + s; s = t; });
  const r = s + c;
  return Number.isFinite(r) ? r : finite(s);
}
export const sumOf = (a: ArrayLike<number>) => ksum((cb) => { for (let i = 0; i < a.length; i++) cb(a[i]); });
/** Optional argument: the default applies when it is absent or left empty (`f(a,,b)`). */
export const opt = (v: Scalar | undefined, d: number) => (v === undefined || v === null ? d : num(v));
/** Coercion used by the former Analysis ToolPak functions, which reject logical values. */
export function numT(v: Scalar | undefined): number { if (typeof v === 'boolean') throw ERR.VALUE; return num(v); }
export const intT = (v: Scalar | undefined) => Math.trunc(numT(v));
/** Drop binary noise beyond the 15 significant digits Excel keeps. */
export const tidy = (n: number) => (Number.isFinite(n) ? +n.toPrecision(15) : finite(n));

def('SUM', 'Math', 'number1, [number2], ...', 'Adds its arguments', 'a', (args, cx) => { const q = running(args, cx); if (q) { if (q.err) throw q.err; return q.sum; } return ksum((cb) => eachNumber(args, cb)); });
def('SEQUENCE', 'Array', 'rows, [columns], [start], [step]', 'Generates a list of sequential numbers in an array', 's', ([r, c, s, st]) => {
  const R = r === null ? 1 : int(r), C = c === undefined || c === null ? 1 : int(c), a = s === undefined || s === null ? 1 : num(s), d = st === undefined || st === null ? 1 : num(st);
  if (R < 1 || C < 1) throw ERR.CALC;
  if (R * C > 5e6) throw ERR.NUM;
  return Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => a + (i * C + j) * d));
});

// ---- elementary ------------------------------------------------------------------------------------------------
const f1 = (name: string, sig: string, desc: string, f: (x: number) => number) => def(name, 'Math', sig, desc, 's', ([x]) => finite(f(num(x))));
/** Excel refuses angles of 2^27 radians and more. */
const angle = (x: number) => { if (Math.abs(x) >= 134217728) throw ERR.NUM; return x; };
const inv = (x: number) => { if (x === 0) throw ERR.DIV0; return 1 / x; };
f1('ABS', 'number', 'Returns the absolute value of a number', Math.abs);
f1('ACOS', 'number', 'Returns the arccosine of a number, in radians', Math.acos);
f1('ACOSH', 'number', 'Returns the inverse hyperbolic cosine of a number', (x) => { if (x < 1) throw ERR.NUM; const t = x - 1; return x > 1e8 ? Math.log(x) + Math.LN2 : Math.log1p(t + Math.sqrt(2 * t + t * t)); });
f1('ACOT', 'number', 'Returns the arccotangent of a number, between 0 and pi', (x) => (x === 0 ? Math.PI / 2 : x > 0 ? Math.atan(1 / x) : Math.PI + Math.atan(1 / x)));
f1('ACOTH', 'number', 'Returns the inverse hyperbolic cotangent of a number', (x) => { if (Math.abs(x) <= 1) throw ERR.NUM; return Math.atanh(1 / x); });
f1('ASIN', 'number', 'Returns the arcsine of a number, in radians', Math.asin);
f1('ASINH', 'number', 'Returns the inverse hyperbolic sine of a number', Math.asinh);
f1('ATAN', 'number', 'Returns the arctangent of a number, in radians', Math.atan);
def('ATAN2', 'Math', 'x_num, y_num', 'Returns the arctangent of x and y coordinates', 's', ([x, y]) => { const a = num(x), b = num(y); if (a === 0 && b === 0) throw ERR.DIV0; return Math.atan2(b, a); });
f1('ATANH', 'number', 'Returns the inverse hyperbolic tangent of a number', (x) => { if (Math.abs(x) >= 1) throw ERR.NUM; return Math.atanh(x); });
f1('COS', 'number', 'Returns the cosine of an angle in radians', (x) => Math.cos(angle(x)));
f1('COSH', 'number', 'Returns the hyperbolic cosine of a number', Math.cosh);
f1('COT', 'number', 'Returns the cotangent of an angle in radians', (x) => inv(Math.tan(angle(x))));
f1('COTH', 'number', 'Returns the hyperbolic cotangent of a number', (x) => { angle(x); return inv(Math.tanh(x)); });
f1('CSC', 'number', 'Returns the cosecant of an angle in radians', (x) => inv(Math.sin(angle(x))));
f1('CSCH', 'number', 'Returns the hyperbolic cosecant of a number', (x) => { angle(x); return inv(Math.sinh(x)); });
f1('DEGREES', 'angle', 'Converts radians to degrees', (x) => (x / Math.PI) * 180);
f1('EXP', 'number', 'Returns e raised to a power', Math.exp);
f1('INT', 'number', 'Rounds a number down to the nearest integer', Math.floor);
f1('LN', 'number', 'Returns the natural logarithm of a number', (x) => { if (x <= 0) throw ERR.NUM; return Math.log(x); });
f1('LOG10', 'number', 'Returns the base-10 logarithm of a number', (x) => { if (x <= 0) throw ERR.NUM; return Math.log10(x); });
def('LOG', 'Math', 'number, [base]', 'Returns the logarithm of a number to the base you specify', 's', ([n, b]) => {
  const x = num(n), base = b === undefined ? 10 : num(b);
  if (x <= 0 || base <= 0) throw ERR.NUM;
  if (base === 1) throw ERR.DIV0;
  if (base === 10) return Math.log10(x);
  if (base === 2) return Math.log2(x);
  const r = Math.log(x) / Math.log(base), k = Math.round(r);
  return Math.abs(r - k) < 1e-12 && Math.pow(base, k) === x ? k : r;
});
def('PI', 'Math', '', 'Returns the value of pi', 's', () => Math.PI);
def('POWER', 'Math', 'number, power', 'Returns a number raised to a power', 's', ([a, b]) => {
  const x = num(a), y = num(b);
  if (x === 0 && y === 0) throw ERR.NUM;
  if (x === 0 && y < 0) throw ERR.DIV0;
  return finite(Math.pow(x, y));
});
f1('RADIANS', 'angle', 'Converts degrees to radians', (x) => (x / 180) * Math.PI);
f1('SEC', 'number', 'Returns the secant of an angle in radians', (x) => inv(Math.cos(angle(x))));
f1('SECH', 'number', 'Returns the hyperbolic secant of a number', (x) => { angle(x); return 1 / Math.cosh(x); });
f1('SIGN', 'number', 'Returns the sign of a number: 1, 0 or -1', Math.sign);
f1('SIN', 'number', 'Returns the sine of an angle in radians', (x) => Math.sin(angle(x)));
f1('SINH', 'number', 'Returns the hyperbolic sine of a number', Math.sinh);
f1('SQRT', 'number', 'Returns the positive square root of a number', Math.sqrt);
def('SQRTPI', 'Math', 'number', 'Returns the square root of a number multiplied by pi', 's', ([v]) => finite(Math.sqrt(numT(v) * Math.PI)));
f1('TAN', 'number', 'Returns the tangent of an angle in radians', (x) => Math.tan(angle(x)));
f1('TANH', 'number', 'Returns the hyperbolic tangent of a number', Math.tanh);

// ---- rounding --------------------------------------------------------------------------------------------------
/** Shift the decimal point exactly, by editing the exponent of the decimal text. */
const shift = (s: string, d: number) => { const [m, e] = s.split('e'); return +`${m}e${(e ? +e : 0) + d}`; };
type Mode = 'half' | 'up' | 'down';
/** Round on the 15-significant-digit decimal value, as Excel does. */
export function roundTo(x: number, digits: number, mode: Mode = 'half'): number {
  const d = Math.trunc(digits), a = Math.abs(x);
  if (x === 0 || !Number.isFinite(x)) return x;
  if (d >= 0 && Number.isInteger(x)) return x;
  if (d > 330) return x;
  if (d < -309) return mode === 'up' ? finite(Infinity) : 0;
  const y = shift(a.toExponential(14), d);
  if (y >= 1e15) return x;
  const n = mode === 'half' ? Math.floor(y + 0.5) : mode === 'up' ? Math.ceil(y) : Math.floor(y);
  const r = finite(shift(String(n), -d));
  return x < 0 ? (r === 0 ? 0 : -r) : r;
}
def('ROUND', 'Math', 'number, num_digits', 'Rounds a number to a specified number of digits', 's', ([x, d]) => roundTo(num(x), num(d)));
def('ROUNDDOWN', 'Math', 'number, num_digits', 'Rounds a number toward zero', 's', ([x, d]) => roundTo(num(x), num(d), 'down'));
def('ROUNDUP', 'Math', 'number, num_digits', 'Rounds a number away from zero', 's', ([x, d]) => roundTo(num(x), num(d), 'up'));
def('TRUNC', 'Math', 'number, [num_digits]', 'Truncates a number to an integer or to a number of digits', 's', ([x, d]) => { const v = num(x), k = d === undefined ? 0 : int(d); return k === 0 ? Math.trunc(v) + 0 : roundTo(v, k, 'down'); });
/** Whole number of multiples of `s` in `x`, snapping quotients that miss an integer only by rounding error. */
const multiples = (x: number, s: number, f: (q: number) => number) => { const q = x / s, r = Math.round(q); return Math.abs(q - r) <= Math.abs(q) * 5e-16 * 4 ? r : f(q); };
const ceilTo = (x: number, s: number) => (s === 0 || x === 0 ? 0 : tidy(multiples(x, s, Math.ceil) * s) + 0);
const floorTo = (x: number, s: number) => (s === 0 || x === 0 ? 0 : tidy(multiples(x, s, Math.floor) * s) + 0);
def('CEILING', 'Compatibility', 'number, significance', 'Rounds a number away from zero to the nearest multiple of significance', 's', ([n, s]) => {
  const x = num(n), g = num(s);
  if (x > 0 && g < 0) throw ERR.NUM;
  return ceilTo(x, g);
});
def('FLOOR', 'Compatibility', 'number, significance', 'Rounds a number down, toward zero, to the nearest multiple of significance', 's', ([n, s]) => {
  const x = num(n), g = num(s);
  if (x > 0 && g < 0) throw ERR.NUM;
  if (g === 0 && x !== 0) throw ERR.DIV0;
  return floorTo(x, g);
});
def('CEILING.MATH', 'Math', 'number, [significance], [mode]', 'Rounds a number up to the nearest integer or multiple of significance', 's', ([n, s, m]) => {
  const x = num(n), g = Math.abs(s === undefined || s === null ? 1 : num(s));
  return x < 0 && m !== undefined && num(m) !== 0 ? floorTo(x, g) : ceilTo(x, g);
});
def('FLOOR.MATH', 'Math', 'number, [significance], [mode]', 'Rounds a number down to the nearest integer or multiple of significance', 's', ([n, s, m]) => {
  const x = num(n), g = Math.abs(s === undefined || s === null ? 1 : num(s));
  return x < 0 && m !== undefined && num(m) !== 0 ? ceilTo(x, g) : floorTo(x, g);
});
for (const name of ['CEILING.PRECISE', 'ISO.CEILING']) def(name, 'Math', 'number, [significance]', 'Rounds a number up to the nearest multiple of significance, whatever its sign', 's', ([n, s]) => ceilTo(num(n), Math.abs(s === undefined ? 1 : num(s))));
def('FLOOR.PRECISE', 'Math', 'number, [significance]', 'Rounds a number down to the nearest multiple of significance, whatever its sign', 's', ([n, s]) => floorTo(num(n), Math.abs(s === undefined ? 1 : num(s))));
def('MROUND', 'Math', 'number, multiple', 'Rounds a number to the desired multiple', 's', ([n, m]) => {
  const x = numT(n), g = numT(m);
  if (x === 0 || g === 0) return 0;
  if (x < 0 !== g < 0) throw ERR.NUM;
  return tidy(Math.floor(x / g + 0.5) * g);
});
f1('EVEN', 'number', 'Rounds a number away from zero to the nearest even integer', (x) => (x < 0 ? -1 : 1) * 2 * Math.ceil(Math.abs(x) / 2) + 0);
f1('ODD', 'number', 'Rounds a number away from zero to the nearest odd integer', (x) => (x < 0 ? -1 : 1) * (2 * Math.ceil((Math.max(Math.abs(x), 1) - 1) / 2) + 1));
def('MOD', 'Math', 'number, divisor', 'Returns the remainder from division, with the sign of the divisor', 's', ([n, d]) => {
  const x = num(n), y = num(d);
  if (y === 0) throw ERR.DIV0;
  const q = x / y;
  if (Math.abs(q) >= 1125900000000) throw ERR.NUM;
  if (Number.isInteger(x) && Number.isInteger(y)) { const r = x % y; return r !== 0 && r < 0 !== y < 0 ? r + y : r + 0; }
  const r = x - y * Math.floor(q);
  return Math.abs(r) < Math.abs(x) * 1e-15 ? 0 : r;
});
def('QUOTIENT', 'Math', 'numerator, denominator', 'Returns the integer portion of a division', 's', ([n, d]) => { const x = numT(n), y = numT(d); if (y === 0) throw ERR.DIV0; return finite(Math.trunc(x / y)) + 0; });

// ---- combinatorics and number theory ---------------------------------------------------------------------------
export const combin = (n: number, k: number) => { if (n < 0 || k < 0 || n < k) throw ERR.NUM; return finite(choose(n, k)); };
def('COMBIN', 'Math', 'number, number_chosen', 'Returns the number of combinations for a given number of objects', 's', ([n, k]) => combin(int(n), int(k)));
def('COMBINA', 'Math', 'number, number_chosen', 'Returns the number of combinations with repetitions', 's', ([a, b]) => { const n = int(a), k = int(b); if (n < 0 || k < 0) throw ERR.NUM; if (n === 0) { if (k) throw ERR.NUM; return 1; } return combin(n + k - 1, k); });
const fact = (n: number) => { if (n < 0 || n > 170) throw ERR.NUM; return factorial(n); };
def('FACT', 'Math', 'number', 'Returns the factorial of a number', 's', ([n]) => { const x = num(n); if (x < 0) throw ERR.NUM; return fact(Math.trunc(x)); });
def('FACTDOUBLE', 'Math', 'number', 'Returns the double factorial of a number', 's', ([v]) => { const n = intT(v); if (n < -1 || n > 300) throw ERR.NUM; let r = 1; for (let i = n; i > 1; i -= 2) r *= i; return tidyInt(r); });
const tidyInt = (r: number) => (Math.abs(r) < 9007199254740992 ? r : +r.toPrecision(16));
/** Numbers for the former ToolPak list functions: anything that is not a number is #VALUE!. */
function strict(args: Value[], cb: (n: number) => void) {
  eachValue(args, (v, direct) => {
    if (v instanceof CellError) throw v;
    if (typeof v === 'boolean') throw ERR.VALUE;
    if (typeof v === 'string' && v === '' && !direct) throw ERR.VALUE;
    cb(num(v));
  });
}
const natural = (n: number) => { n = Math.trunc(n); if (n < 0 || n >= 9007199254740992) throw ERR.NUM; return n; };
const gcd = (a: number, b: number) => { while (b) [a, b] = [b, a % b]; return a; };
def('GCD', 'Math', 'number1, [number2], ...', 'Returns the greatest common divisor', 'a', (args) => { let g = 0; strict(args, (n) => { g = gcd(natural(n), g); }); return g; });
def('LCM', 'Math', 'number1, [number2], ...', 'Returns the least common multiple', 'a', (args) => {
  let l = 1;
  strict(args, (n) => { n = natural(n); l = n === 0 || l === 0 ? 0 : (l / gcd(l, n)) * n; });
  if (l >= 9007199254740992) throw ERR.NUM;
  return l;
});
def('MULTINOMIAL', 'Math', 'number1, [number2], ...', 'Returns the multinomial of a set of numbers', 'a', (args) => {
  let s = 0, r = 1;
  strict(args, (n) => { n = Math.trunc(n); if (n < 0) throw ERR.NUM; s += n; r *= choose(s, n); });
  return finite(r);
});
def('BASE', 'Math', 'number, radix, [min_length]', 'Converts a number into text with the given radix', 's', ([n, r, m]) => {
  const x = int(n), b = int(r), len = m === undefined ? 0 : int(m);
  if (x < 0 || x >= 9007199254740992 || b < 2 || b > 36 || len < 0 || len > 255) throw ERR.NUM;
  return x.toString(b).toUpperCase().padStart(len, '0');
});
def('DECIMAL', 'Math', 'text, radix', 'Converts a text representation of a number in a given base to decimal', 's', ([t, r]) => {
  const s = str(t).trim().toUpperCase(), b = int(r);
  if (s.length > 255) throw ERR.VALUE;
  if (b < 2 || b > 36) throw ERR.NUM;
  let v = 0;
  for (const ch of s) { const d = parseInt(ch, 36); if (!(d < b)) throw ERR.NUM; v = v * b + d; }
  return finite(v);
});
const ROMAN: Record<string, number> = { M: 1000, D: 500, C: 100, L: 50, X: 10, V: 5, I: 1 };
def('ARABIC', 'Math', 'text', 'Converts a Roman numeral to an Arabic numeral', 's', ([t]) => {
  let s = str(t).trim().toUpperCase(), sign = 1;
  if (s.length > 255) throw ERR.VALUE;
  if (s[0] === '-') { sign = -1; s = s.slice(1); if (!s) throw ERR.VALUE; }
  let v = 0, max = 0;
  for (let i = s.length - 1; i >= 0; i--) { const d = ROMAN[s[i]]; if (!d) throw ERR.VALUE; if (d >= max) { v += d; max = d; } else v -= d; }
  return sign * v + 0;
});
/** Subtractive pairs that become available at each level of conciseness. */
const PAIRS: [string, number][][] = [
  [['CM', 900], ['CD', 400], ['XC', 90], ['XL', 40], ['IX', 9], ['IV', 4]],
  [['LM', 950], ['LD', 450], ['VC', 95], ['VL', 45]],
  [['XM', 990], ['XD', 490], ['IC', 99], ['IL', 49]],
  [['VM', 995], ['VD', 495]],
  [['IM', 999], ['ID', 499]],
];
def('ROMAN', 'Math', 'number, [form]', 'Converts an Arabic numeral to Roman, as text', 's', ([n, f]) => {
  let x = int(n);
  const form = f === undefined || f === true ? 0 : f === false ? 4 : int(f);
  if (x < 0 || x > 3999 || form < 0 || form > 4) throw ERR.VALUE;
  const tokens: [string, number][] = [...Object.entries(ROMAN), ...PAIRS.slice(0, form + 1).flat()].sort((a, b) => b[1] - a[1]);
  let s = '';
  for (const [t, v] of tokens) while (x >= v) { s += t; x -= v; }
  return s;
});

// ---- random ----------------------------------------------------------------------------------------------------
def('RAND', 'Math', '', 'Returns a random number between 0 and 1', 's', () => Math.random(), { volatile: true });
def('RANDBETWEEN', 'Math', 'bottom, top', 'Returns a random integer between two numbers', 's', ([a, b]) => { const lo = Math.ceil(numT(a)), hi = Math.floor(numT(b)); if (lo > hi) throw ERR.NUM; return lo + Math.floor(Math.random() * (hi - lo + 1)); }, { volatile: true });
def('RANDARRAY', 'Array', '[rows], [columns], [min], [max], [whole_number]', 'Returns an array of random numbers', 's', ([r, c, a, b, w]) => {
  const R = Math.trunc(opt(r, 1)), C = Math.trunc(opt(c, 1)), lo = opt(a, 0), hi = opt(b, 1), whole = bool(w);
  if (R < 1 || C < 1) throw ERR.CALC;
  if (lo > hi || R > MAX_ROWS || C > MAX_COLS || (whole && !(Number.isInteger(lo) && Number.isInteger(hi)))) throw ERR.VALUE;
  if (R * C > 5e6) throw ERR.NUM;
  const one = whole ? () => lo + Math.floor(Math.random() * (hi - lo + 1)) : () => lo + Math.random() * (hi - lo);
  return Array.from({ length: R }, () => Array.from({ length: C }, one));
}, { volatile: true });

// ---- sums ------------------------------------------------------------------------------------------------------
def('PRODUCT', 'Math', 'number1, [number2], ...', 'Multiplies its arguments', 'a', (args) => { let p = 1, n = 0; eachNumber(args, (x) => { p *= x; n++; }); return n ? finite(p) : 0; });
def('SUMSQ', 'Math', 'number1, [number2], ...', 'Returns the sum of the squares of its arguments', 'a', (args) => ksum((cb) => eachNumber(args, (n) => cb(n * n))));
def('PERCENTOF', 'Math', 'data_subset, data_all', 'Returns the share that a subset makes up of all data', 'a', ([a, b]) => { const d = ksum((cb) => eachNumber([b], cb)); if (d === 0) throw ERR.DIV0; return ksum((cb) => eachNumber([a], cb)) / d; });
def('SUMIF', 'Math', 'range, criteria, [sum_range]', 'Adds the cells specified by a given criterion', 'aea', ([g, c, s], ctx) => {
  const rg = refArg(g), target = s === undefined || s === null ? rg : resizeLike(refArg(s), rg);
  return foldWhere('sum', target, { ranges: [rg], crits: [c] }, ctx, ksum);
});
def('SUMIFS', 'Math', 'sum_range, criteria_range1, criteria1, [criteria_range2], [criteria2], ...', 'Adds the cells that meet multiple criteria', 'aaeae', (args, ctx) => {
  const g = refArg(args[0]);
  return foldWhere('sum', g, tests(args, 1, g), ctx, ksum);
});

/** Uniform random access to a reference, array or scalar; reads are clipped, never copied. */
export interface Grid { rows: number; cols: number; usedRows: number; usedCols: number; at(i: number, j: number): Scalar }
export function gridOf(v: Value | undefined): Grid {
  if (v instanceof UnionVal && v.areas.length === 1) v = v.areas[0];
  if (v instanceof RangeVal) return v;
  if (v instanceof UnionVal) throw ERR.VALUE;
  if (v instanceof LambdaVal) throw ERR.CALC;
  if (v instanceof CellError) throw v;
  const m: Matrix = isMatrix(v) ? v : [[v ?? null]];
  return { rows: m.length, cols: m[0].length, usedRows: m.length, usedCols: m[0].length, at: (i, j) => m[i][j] };
}
def('SUMPRODUCT', 'Math', 'array1, [array2], ...', 'Returns the sum of the products of corresponding array components', 'a', (args) => {
  const gs = args.map(gridOf), { rows, cols } = gs[0];
  if (gs.some((g) => g.rows !== rows || g.cols !== cols)) throw ERR.VALUE;
  const R = Math.min(...gs.map((g) => g.usedRows)), C = Math.min(...gs.map((g) => g.usedCols));
  return ksum((cb) => {
    for (let i = 0; i < R; i++) for (let j = 0; j < C; j++) {
      let p = 1;
      for (const g of gs) { const v = g.at(i, j); if (typeof v === 'number') p *= v; else if (v instanceof CellError) throw v; else p = 0; }
      cb(p);
    }
  });
});
const pairSum = (name: string, desc: string, f: (x: number, y: number) => number) => def(name, 'Math', 'array_x, array_y', desc, 'a', ([a, b]) => {
  const x = gridOf(a), y = gridOf(b);
  if (x.rows * x.cols !== y.rows * y.cols) throw ERR.NA;
  let n = 0;
  const s = ksum((cb) => st.eachPair(x, y, (p, q) => { n++; cb(f(p, q)); }));
  if (!n) throw ERR.DIV0;
  return s;
});
pairSum('SUMX2MY2', 'Returns the sum of the difference of squares of corresponding values', (x, y) => x * x - y * y);
pairSum('SUMX2PY2', 'Returns the sum of the sum of squares of corresponding values', (x, y) => x * x + y * y);
pairSum('SUMXMY2', 'Returns the sum of squares of differences of corresponding values', (x, y) => (x - y) * (x - y));
def('SERIESSUM', 'Math', 'x, n, m, coefficients', 'Returns the sum of a power series', 'sssa', ([x, n, m, a]) => {
  const b = numT(x), p = numT(n), s = numT(m);
  let i = 0;
  return finite(ksum((cb) => strict([a], (c) => { const e = p + i++ * s; if (b === 0 && e <= 0) throw e === 0 ? ERR.NUM : ERR.DIV0; cb(c * Math.pow(b, e)); })));
});

// ---- matrices --------------------------------------------------------------------------------------------------
export function numeric(m: Matrix): number[][] {
  return m.map((r) => r.map((v) => { if (typeof v === 'number') return v; throw v instanceof CellError ? v : ERR.VALUE; }));
}
const square = (m: Value) => { const a = numeric(isMatrix(m) ? m : [[m as Scalar]]); if (a.length !== a[0].length) throw ERR.VALUE; return a; };
def('MDETERM', 'Math', 'array', 'Returns the matrix determinant of an array', 'm', ([m]) => {
  const a = square(m), n = a.length, whole = a.every((r) => r.every(Number.isInteger));
  let d = 1;
  for (let k = 0; k < n; k++) {
    let p = k;
    for (let i = k + 1; i < n; i++) if (Math.abs(a[i][k]) > Math.abs(a[p][k])) p = i;
    if (a[p][k] === 0) return 0;
    if (p !== k) { [a[p], a[k]] = [a[k], a[p]]; d = -d; }
    d *= a[k][k];
    for (let i = k + 1; i < n; i++) { const f = a[i][k] / a[k][k]; if (f) for (let j = k + 1; j < n; j++) a[i][j] -= f * a[k][j]; }
  }
  return whole && Math.abs(d) < 1e14 ? Math.round(d) + 0 : finite(d);
});
def('MINVERSE', 'Math', 'array', 'Returns the matrix inverse of an array', 'm', ([m]) => {
  const a = square(m), n = a.length;
  const scale = Math.max(...a.map((r) => Math.max(...r.map(Math.abs))));
  a.forEach((r, i) => { for (let j = 0; j < n; j++) r.push(i === j ? 1 : 0); });
  for (let k = 0; k < n; k++) {
    let p = k;
    for (let i = k + 1; i < n; i++) if (Math.abs(a[i][k]) > Math.abs(a[p][k])) p = i;
    if (Math.abs(a[p][k]) <= scale * n * 1.2e-16) throw ERR.NUM;
    if (p !== k) [a[p], a[k]] = [a[k], a[p]];
    const f = a[k][k];
    for (let j = k; j < 2 * n; j++) a[k][j] /= f;
    for (let i = 0; i < n; i++) if (i !== k) { const g = a[i][k]; if (g) for (let j = k; j < 2 * n; j++) a[i][j] -= g * a[k][j]; }
  }
  return a.map((r) => r.slice(n).map((v) => v + 0));
});
def('MMULT', 'Math', 'array1, array2', 'Returns the matrix product of two arrays', 'm', ([x, y]) => {
  const a = numeric(isMatrix(x) ? x : [[x]]), b = numeric(isMatrix(y) ? y : [[y]]);
  if (a[0].length !== b.length) throw ERR.VALUE;
  return a.map((r) => b[0].map((_, j) => { let s = 0; for (let k = 0; k < r.length; k++) s += r[k] * b[k][j]; return finite(s); }));
});
def('MUNIT', 'Math', 'dimension', 'Returns the unit matrix for the specified dimension', 's', ([d]) => {
  const n = int(d);
  if (n < 1 || n > 2000) throw ERR.VALUE;
  return Array.from({ length: n }, (_, i) => Array.from({ length: n }, (_, j) => (i === j ? 1 : 0)));
});

// ---- SUBTOTAL / AGGREGATE --------------------------------------------------------------------------------------
const nested = (g: RangeVal, i: number, j: number) => { const a = g.sheet.cell(g.r1 + i, g.c1 + j)?.f?.ast; return a?.t === 'call' && (a.name === 'SUBTOTAL' || a.name === 'AGGREGATE'); };
/** Cells of the references that survive the ignore rules, blanks excluded. */
function visible(args: Value[], skip: { filtered: boolean; hidden: boolean; errors: boolean; nested: boolean }): Scalar[] {
  const out: Scalar[] = [];
  for (const a of args) {
    if (a instanceof CellError) throw a;
    if (!isRef(a)) throw ERR.VALUE;
    if (a instanceof UnionVal && a.areas.some((x) => x.sheet !== a.areas[0].sheet)) throw ERR.VALUE;
    for (const g of a instanceof UnionVal ? a.areas : [a]) {
      let row = -1, off = false;
      const info = g.sheet.rowInfo;
      g.each((v, i, j) => {
        if (i !== row) { row = i; const d = info.size ? info.get(g.r1 + i) : undefined; off = !!d && ((skip.filtered && !!d.filtered) || (skip.hidden && !!(d.hidden || d.filtered))); }
        if (off || (skip.errors && v instanceof CellError) || (skip.nested && nested(g, i, j))) return;
        out.push(v);
      });
    }
  }
  return out;
}
function summarize(fn: number, vals: Scalar[]): number {
  if (fn === 3) return vals.length;
  const n: number[] = [];
  for (const v of vals) if (typeof v === 'number') n.push(v); else if (v instanceof CellError && fn !== 2) throw v;
  switch (fn) {
    case 1: return st.mean(n);
    case 2: return n.length;
    case 4: return st.maxOf(n);
    case 5: return st.minOf(n);
    case 6: return n.length ? finite(n.reduce((a, b) => a * b, 1)) : 0;
    case 7: return Math.sqrt(st.varS(n));
    case 8: return Math.sqrt(st.varP(n));
    case 9: return sumOf(n);
    case 10: return st.varS(n);
    case 11: return st.varP(n);
    case 12: return st.median(n);
    case 13: return st.mode(n);
  }
  throw ERR.VALUE;
}
def('SUBTOTAL', 'Math', 'function_num, ref1, [ref2], ...', 'Returns a subtotal in a list or database', 'sa', ([f, ...refs]) => {
  let fn = int(f);
  const hidden = fn > 100;
  if (hidden) fn -= 100;
  if (fn < 1 || fn > 11) throw ERR.VALUE;
  return summarize(fn, visible(refs, { filtered: true, hidden, errors: false, nested: true }));
});
def('AGGREGATE', 'Math', 'function_num, options, ref1, [ref2], ...', 'Returns an aggregate in a list or database, optionally ignoring hidden rows and errors', 'ssa', ([f, o, ...rest]: any[]): Value => {
  const fn = int(f), opt = int(o);
  if (fn < 1 || fn > 19 || opt < 0 || opt > 7) throw ERR.VALUE;
  const hidden = opt % 2 === 1, errors = [2, 3, 6, 7].includes(opt), skip = { filtered: hidden, hidden, errors, nested: opt < 4 };
  if (fn < 14) return summarize(fn, visible(rest, skip));
  if (rest.length !== 2) throw ERR.VALUE;
  let src: Value = rest[0];
  if (!isRef(src)) src = isMatrix(src) ? src : [[src as Scalar]];
  const vals = isRef(src) ? visible([src], skip) : (src as Matrix).flat();
  const n: number[] = [];
  for (const v of vals) if (typeof v === 'number') n.push(v); else if (v instanceof CellError && !errors) throw v;
  n.sort((a, b) => a - b);
  const pick = (kv: Scalar): number => {
    const k = num(kv);
    switch (fn) {
      case 14: return st.nth(n, k, true);
      case 15: return st.nth(n, k, false);
      case 16: return st.percentileInc(n, k);
      case 17: return st.quartile(n, k, true);
      case 18: return st.percentileExc(n, k);
      default: return st.quartile(n, k, false);
    }
  };
  const k: Value = rest[1];
  if (k instanceof RangeVal && k.rows * k.cols === 1) return pick(k.at(0, 0));
  const m = k instanceof RangeVal ? k.toMatrix(true) : k;
  if (isMatrix(m)) return m.map((r) => r.map((x) => { try { return pick(x); } catch (e) { if (e instanceof CellError) return e; throw e; } }));
  if (m instanceof LambdaVal || m instanceof UnionVal) throw ERR.VALUE;
  return pick(m);
});
export type { EvalContext };
export { numbers };
