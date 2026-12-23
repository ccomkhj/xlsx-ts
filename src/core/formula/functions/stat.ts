import { serialToParts } from '../../dates.js';
import { CellError, ERR } from '../../errors.js';
import { running } from './running.js';
import { bool, eachNumber, eachValue, finite, int, num, numbers, numbersA } from '../coerce.js';
import type { EvalContext } from '../evaluate.js';
import { alias, def } from '../registry.js';
import { isMatrix, RangeVal, type Matrix, type Scalar, type Value } from '../values.js';
import { textToNumber } from '../../parseInput.js';
import { bound, countWhere, foldWhere, refArg, resizeLike, sortedOf, tests } from './criteria.js';
import { gridOf, ksum, numeric, sumOf, type Grid } from './math.js';
import * as sp from './special.js';

type Nums = ArrayLike<number>;
// ---- numeric kernels (shared with SUBTOTAL, AGGREGATE and the database functions) -------------------------------
export function mean(a: Nums): number { if (!a.length) throw ERR.DIV0; return sumOf(a) / a.length; }
/** Sum of (x - m)^2 with the first-order rounding correction. */
export function sumSq(a: Nums, m = mean(a)): number {
  let c = 0;
  const s = ksum((cb) => { for (let i = 0; i < a.length; i++) { const d = a[i] - m; c += d; cb(d * d); } });
  return Math.max(0, s - (c * c) / a.length);
}
export function varS(a: Nums): number { if (a.length < 2) throw ERR.DIV0; return sumSq(a) / (a.length - 1); }
export function varP(a: Nums): number { if (!a.length) throw ERR.DIV0; return sumSq(a) / a.length; }
export function maxOf(a: Nums): number { let m = -Infinity; for (let i = 0; i < a.length; i++) if (a[i] > m) m = a[i]; return a.length ? m : 0; }
export function minOf(a: Nums): number { let m = Infinity; for (let i = 0; i < a.length; i++) if (a[i] < m) m = a[i]; return a.length ? m : 0; }
const asc = (a: number[]) => Float64Array.from(a).sort();
export function median(a: Nums): number {
  const n = a.length;
  if (!n) throw ERR.NUM;
  const s = Float64Array.from(a).sort();
  return n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2;
}
function modes(a: number[]): number[] {
  const c = new Map<number, number>();
  let top = 1;
  for (const x of a) { const n = (c.get(x) ?? 0) + 1; c.set(x, n); if (n > top) top = n; }
  if (top < 2) throw ERR.NA;
  return [...c].filter(([, n]) => n === top).map(([x]) => x);
}
export const mode = (a: number[]) => modes(a)[0];
/** k-th smallest/largest of ascending data. */
export function nth(s: Nums, k: number, largest: boolean): number {
  if (!(k >= 1)) throw ERR.NUM;
  k = Math.ceil(k);
  if (k > s.length) throw ERR.NUM;
  return largest ? s[s.length - k] : s[k - 1];
}
const lerp = (s: Nums, p: number) => { const i = Math.floor(p), f = p - i; return f === 0 || i + 1 >= s.length ? s[i] : s[i] + f * (s[i + 1] - s[i]); };
export function percentileInc(s: Nums, k: number): number { if (!s.length || !(k >= 0 && k <= 1)) throw ERR.NUM; return lerp(s, k * (s.length - 1)); }
export function percentileExc(s: Nums, k: number): number {
  const p = k * (s.length + 1) - 1;
  if (!s.length || !(k > 0 && k < 1) || p < -1e-12 || p > s.length - 1 + 1e-12) throw ERR.NUM;
  return lerp(s, Math.min(Math.max(p, 0), s.length - 1));
}
export function quartile(s: Nums, q: number, inc: boolean): number {
  q = Math.trunc(q);
  if (q < 0 || q > 4) throw ERR.NUM;
  return inc ? percentileInc(s, q / 4) : percentileExc(s, q / 4);
}
/** Visit positions where both grids hold numbers; pairs with text, logicals or blanks are skipped. */
export function eachPair(x: Grid, y: Grid, cb: (a: number, b: number) => void): void {
  const visit = (a: Scalar, b: Scalar) => {
    if (a instanceof CellError) throw a;
    if (b instanceof CellError) throw b;
    if (typeof a === 'number' && typeof b === 'number') cb(a, b);
  };
  if (x.rows === y.rows && x.cols === y.cols) {
    const R = Math.min(x.usedRows, y.usedRows), C = Math.min(x.usedCols, y.usedCols);
    for (let i = 0; i < R; i++) for (let j = 0; j < C; j++) visit(x.at(i, j), y.at(i, j));
  } else {
    const n = Math.min(x.rows * x.cols, y.rows * y.cols);
    for (let k = 0; k < n; k++) visit(x.at(Math.floor(k / x.cols), k % x.cols), y.at(Math.floor(k / y.cols), k % y.cols));
  }
}
/** Paired samples; #N/A when the arguments have different sizes. */
function pairs(a: Value, b: Value): { x: number[]; y: number[]; n: number; mx: number; my: number; sxx: number; syy: number; sxy: number } {
  const g = gridOf(a), h = gridOf(b);
  if (g.rows * g.cols !== h.rows * h.cols) throw ERR.NA;
  const x: number[] = [], y: number[] = [];
  eachPair(g, h, (p, q) => { x.push(p); y.push(q); });
  const n = x.length, mx = n ? mean(x) : 0, my = n ? mean(y) : 0;
  return { x, y, n, mx, my, sxx: n ? sumSq(x, mx) : 0, syy: n ? sumSq(y, my) : 0, sxy: ksum((cb) => { for (let i = 0; i < n; i++) cb((x[i] - mx) * (y[i] - my)); }) };
}
const sorted = (v: Value, ctx: EvalContext): Float64Array => (v instanceof RangeVal ? sortedOf(v, ctx) : asc(numbers([v])));
const inUnit = (p: number) => { if (!(p >= 0 && p <= 1)) throw ERR.NUM; return p; };
const positive = (x: number) => { if (!(x > 0)) throw ERR.NUM; return x; };
const nonNeg = (x: number) => { if (!(x >= 0)) throw ERR.NUM; return x; };
const df = (v: Scalar) => { const n = int(v); if (n < 1 || n > 1e10) throw ERR.NUM; return n; };

// ---- descriptive -----------------------------------------------------------------------------------------------
const LIST = 'number1, [number2], ...', LISTA = 'value1, [value2], ...';
const agg = (name: string, desc: string, f: (a: number[]) => number, sig = LIST, get = numbers) => def(name, 'Statistical', sig, desc, 'a', (args) => finite(f(get(args))));
agg('AVEDEV', 'Returns the average of the absolute deviations of data points from their mean', (a) => { if (!a.length) throw ERR.NUM; const m = mean(a); return sumOf(a.map((x) => Math.abs(x - m))) / a.length; });
def('AVERAGE', 'Statistical', LIST, 'Returns the average (arithmetic mean) of its arguments', 'a', (args, cx) => { const q = running(args, cx); if (q) { if (q.err) throw q.err; if (!q.count) throw ERR.DIV0; return q.sum / q.count; } let n = 0; const s = ksum((cb) => eachNumber(args, (x) => { n++; cb(x); })); if (!n) throw ERR.DIV0; return s / n; });
agg('AVERAGEA', 'Returns the average of its arguments, counting text as 0 and TRUE as 1', mean, LISTA, numbersA);
def('COUNT', 'Statistical', LISTA, 'Counts the cells that contain numbers', 'a', (args, cx) => { const q = running(args, cx); if (q) { return q.count; }
  let n = 0;
  eachValue(args, (v, direct) => { if (typeof v === 'number' || (direct && (v === null || typeof v === 'boolean' || (typeof v === 'string' && textToNumber(v) !== null)))) n++; });
  return n;
});
def('COUNTA', 'Statistical', LISTA, 'Counts the cells that are not empty', 'a', (args) => { let n = 0; eachValue(args, (v, direct) => { if (v !== null || direct) n++; }); return n; });
def('COUNTBLANK', 'Statistical', 'range', 'Counts the empty cells in a range', 'a', ([v]) => { const g = refArg(v); let n = g.rows * g.cols; g.each((x) => { if (x !== '') n--; }); return n; });
def('MAX', 'Statistical', LIST, 'Returns the largest value in a set of values', 'a', (args, cx) => { const q = running(args, cx); if (q) { if (q.err) throw q.err; return q.count ? q.max : 0; } let m = -Infinity; eachNumber(args, (x) => { if (x > m) m = x; }); return m === -Infinity ? 0 : m; });
def('MIN', 'Statistical', LIST, 'Returns the smallest value in a set of values', 'a', (args, cx) => { const q = running(args, cx); if (q) { if (q.err) throw q.err; return q.count ? q.min : 0; } let m = Infinity; eachNumber(args, (x) => { if (x < m) m = x; }); return m === Infinity ? 0 : m; });
agg('MAXA', 'Returns the largest value, counting text as 0 and TRUE as 1', maxOf, LISTA, numbersA);
agg('MINA', 'Returns the smallest value, counting text as 0 and TRUE as 1', minOf, LISTA, numbersA);
agg('MEDIAN', 'Returns the median, the number in the middle of the set', median);
agg('MODE.SNGL', 'Returns the most frequently occurring value', mode);
def('MODE.MULT', 'Statistical', LIST, 'Returns a vertical array of the most frequently occurring values', 'a', (args) => modes(numbers(args)).map((x) => [x]));
agg('DEVSQ', 'Returns the sum of squares of deviations from the mean', (a) => { if (!a.length) throw ERR.NUM; return sumSq(a); });
agg('GEOMEAN', 'Returns the geometric mean of positive data', (a) => { if (!a.length || a.some((x) => x <= 0)) throw ERR.NUM; return Math.exp(sumOf(a.map(Math.log)) / a.length); });
agg('HARMEAN', 'Returns the harmonic mean of positive data', (a) => { if (!a.length || a.some((x) => x <= 0)) throw ERR.NUM; return a.length / sumOf(a.map((x) => 1 / x)); });
agg('VAR.S', 'Estimates variance based on a sample', varS);
agg('VAR.P', 'Calculates variance based on the entire population', varP);
agg('STDEV.S', 'Estimates standard deviation based on a sample', (a) => Math.sqrt(varS(a)));
agg('STDEV.P', 'Calculates standard deviation based on the entire population', (a) => Math.sqrt(varP(a)));
agg('VARA', 'Estimates variance from a sample, including text and logical values', varS, LISTA, numbersA);
agg('VARPA', 'Calculates population variance, including text and logical values', varP, LISTA, numbersA);
agg('STDEVA', 'Estimates standard deviation from a sample, including text and logical values', (a) => Math.sqrt(varS(a)), LISTA, numbersA);
agg('STDEVPA', 'Calculates population standard deviation, including text and logical values', (a) => Math.sqrt(varP(a)), LISTA, numbersA);
const moment = (a: number[], sd: number, k: number) => { if (!(sd > 0)) throw ERR.DIV0; const m = mean(a); return sumOf(a.map((x) => ((x - m) / sd) ** k)); };
agg('SKEW', 'Returns the skewness of a distribution based on a sample', (a) => { const n = a.length; if (n < 3) throw ERR.DIV0; return (moment(a, Math.sqrt(varS(a)), 3) * n) / ((n - 1) * (n - 2)); });
agg('SKEW.P', 'Returns the skewness of a distribution based on a population', (a) => { const n = a.length; if (n < 3) throw ERR.DIV0; return moment(a, Math.sqrt(varP(a)), 3) / n; });
agg('KURT', 'Returns the kurtosis of a data set', (a) => { const n = a.length; if (n < 4) throw ERR.DIV0; return (moment(a, Math.sqrt(varS(a)), 4) * n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3)) - (3 * (n - 1) ** 2) / ((n - 2) * (n - 3)); });
def('TRIMMEAN', 'Statistical', 'array, percent', 'Returns the mean of the interior of a data set', 'as', ([a, p], cx) => {
  const s = sorted(a, cx), q = num(p);
  if (!s.length || !(q >= 0 && q < 1)) throw ERR.NUM;
  const k = Math.floor((s.length * q) / 2 + 1e-12);
  return mean(s.subarray(k, s.length - k));
});

// ---- conditional -----------------------------------------------------------------------------------------------
def('COUNTIF', 'Statistical', 'range, criteria', 'Counts the cells that meet a criterion', 'ae', ([g, c], cx) => countWhere({ ranges: [refArg(g)], crits: [c] }, cx));
def('COUNTIFS', 'Statistical', 'criteria_range1, criteria1, [criteria_range2], [criteria2], ...', 'Counts the cells that meet multiple criteria', 'aeae', (args, cx) => countWhere(tests(args, 0), cx));
const average = (each: (cb: (n: number) => void) => void) => { let n = 0; const s = ksum((cb) => each((x) => { n++; cb(x); })); if (!n) throw ERR.DIV0; return s / n; };
def('AVERAGEIF', 'Statistical', 'range, criteria, [average_range]', 'Returns the average of the cells that meet a criterion', 'aea', ([g, c, s], cx) => {
  const rg = refArg(g);
  return foldWhere('avg', s === undefined || s === null ? rg : resizeLike(refArg(s), rg), { ranges: [rg], crits: [c] }, cx, average);
});
def('AVERAGEIFS', 'Statistical', 'average_range, criteria_range1, criteria1, [criteria_range2], [criteria2], ...', 'Returns the average of the cells that meet multiple criteria', 'aaeae', (args, cx) => { const g = refArg(args[0]); return foldWhere('avg', g, tests(args, 1, g), cx, average); });
def('MAXIFS', 'Statistical', 'max_range, criteria_range1, criteria1, [criteria_range2], [criteria2], ...', 'Returns the largest value among cells that meet the criteria', 'aaeae', (args, cx) => { const g = refArg(args[0]); return foldWhere('max', g, tests(args, 1, g), cx, (each) => { let m = -Infinity; each((x) => { if (x > m) m = x; }); return m === -Infinity ? 0 : m; }); });
def('MINIFS', 'Statistical', 'min_range, criteria_range1, criteria1, [criteria_range2], [criteria2], ...', 'Returns the smallest value among cells that meet the criteria', 'aaeae', (args, cx) => { const g = refArg(args[0]); return foldWhere('min', g, tests(args, 1, g), cx, (each) => { let m = Infinity; each((x) => { if (x < m) m = x; }); return m === Infinity ? 0 : m; }); });

// ---- order statistics ------------------------------------------------------------------------------------------
def('LARGE', 'Statistical', 'array, k', 'Returns the k-th largest value in a data set', 'as', ([a, k], cx) => nth(sorted(a, cx), num(k), true));
def('SMALL', 'Statistical', 'array, k', 'Returns the k-th smallest value in a data set', 'as', ([a, k], cx) => nth(sorted(a, cx), num(k), false));
def('PERCENTILE.INC', 'Statistical', 'array, k', 'Returns the k-th percentile of values, where k is from 0 to 1 inclusive', 'as', ([a, k], cx) => percentileInc(sorted(a, cx), num(k)));
def('PERCENTILE.EXC', 'Statistical', 'array, k', 'Returns the k-th percentile of values, where k is between 0 and 1 exclusive', 'as', ([a, k], cx) => percentileExc(sorted(a, cx), num(k)));
def('QUARTILE.INC', 'Statistical', 'array, quart', 'Returns the quartile of a data set, based on percentiles from 0 to 1 inclusive', 'as', ([a, q], cx) => quartile(sorted(a, cx), num(q), true));
def('QUARTILE.EXC', 'Statistical', 'array, quart', 'Returns the quartile of a data set, based on percentiles between 0 and 1 exclusive', 'as', ([a, q], cx) => quartile(sorted(a, cx), num(q), false));
const percentrank = (inc: boolean) => ([a, xv, sg]: Value[], cx: EvalContext): number => {
  const s = sorted(a, cx), x = num(xv as Scalar), n = s.length, sig = sg === undefined ? 3 : int(sg as Scalar);
  if (!n || sig < 1) throw ERR.NUM;
  if (x < s[0] || x > s[n - 1]) throw ERR.NA;
  const lo = bound(s, x), p = s[lo] === x ? lo : lo - 1 + (x - s[lo - 1]) / (s[lo] - s[lo - 1]), r = inc ? (n === 1 ? 1 : p / (n - 1)) : (p + 1) / (n + 1);
  const m = Math.pow(10, sig);
  return Math.floor(+(r * m).toPrecision(15)) / m;
};
def('PERCENTRANK.INC', 'Statistical', 'array, x, [significance]', 'Returns the percentage rank of a value in a data set, from 0 to 1 inclusive', 'ass', percentrank(true));
def('PERCENTRANK.EXC', 'Statistical', 'array, x, [significance]', 'Returns the percentage rank of a value in a data set, between 0 and 1 exclusive', 'ass', percentrank(false));
const ranker = (avg: boolean) => ([x, ref, order]: Value[], cx: EvalContext): number => {
  if (ref === null || (typeof ref !== 'object')) throw ERR.VALUE;
  const s = sorted(ref, cx), v = num(x as Scalar), up = order !== undefined && num(order as Scalar) !== 0;
  const lo = bound(s, v), hi = bound(s, v, true);
  if (lo === hi) throw ERR.NA;
  return (up ? lo : s.length - hi) + 1 + (avg ? (hi - lo - 1) / 2 : 0);
};
def('RANK.EQ', 'Statistical', 'number, ref, [order]', 'Returns the rank of a number in a list; ties share the top rank', 'sas', ranker(false));
def('RANK.AVG', 'Statistical', 'number, ref, [order]', 'Returns the rank of a number in a list; ties share the average rank', 'sas', ranker(true));
def('FREQUENCY', 'Statistical', 'data_array, bins_array', 'Returns a frequency distribution as a vertical array', 'a', ([d, b], cx) => {
  const s = sorted(d, cx), bins = numbers([b]);
  if (!bins.length) return s.length;
  const order = bins.map((v, i) => ({ v, i })).sort((p, q) => p.v - q.v || p.i - q.i), out: number[] = new Array(bins.length + 1).fill(0);
  let prev = 0;
  for (const { v, i } of order) { const k = bound(s, v, true); out[i] = k - prev; prev = k; }
  out[bins.length] = s.length - prev;
  return out.map((x) => [x]);
});

// ---- two samples -----------------------------------------------------------------------------------------------
const duo = (name: string, sig: string, desc: string, f: (p: ReturnType<typeof pairs>) => number) => def(name, 'Statistical', sig, desc, 'a', ([a, b]) => finite(f(pairs(a, b))));
const div = (a: number, b: number) => { if (b === 0) throw ERR.DIV0; return a / b; };
const clamp1 = (r: number) => Math.max(-1, Math.min(1, r));
const correl = (p: ReturnType<typeof pairs>) => { if (!p.n || p.sxx === 0 || p.syy === 0) throw ERR.DIV0; return clamp1(p.sxy / (Math.sqrt(p.sxx) * Math.sqrt(p.syy))); };
duo('CORREL', 'array1, array2', 'Returns the correlation coefficient between two data sets', correl);
duo('PEARSON', 'array1, array2', 'Returns the Pearson product moment correlation coefficient', correl);
duo('RSQ', 'known_ys, known_xs', 'Returns the square of the Pearson correlation coefficient', (p) => { if (p.n < 2) throw ERR.DIV0; return correl(p) ** 2; });
duo('COVARIANCE.P', 'array1, array2', 'Returns population covariance, the average of products of paired deviations', (p) => div(p.sxy, p.n));
duo('COVARIANCE.S', 'array1, array2', 'Returns sample covariance', (p) => { if (p.n < 2) throw ERR.DIV0; return p.sxy / (p.n - 1); });
duo('SLOPE', 'known_ys, known_xs', 'Returns the slope of the linear regression line', (p) => { if (!p.n) throw ERR.DIV0; return div(p.sxy, p.syy); });
duo('INTERCEPT', 'known_ys, known_xs', 'Returns the intercept of the linear regression line', (p) => { if (!p.n) throw ERR.DIV0; return p.mx - div(p.sxy, p.syy) * p.my; });
duo('STEYX', 'known_ys, known_xs', 'Returns the standard error of the predicted y-value for each x in the regression', (p) => { if (p.n < 3) throw ERR.DIV0; return Math.sqrt(Math.max(0, p.sxx - div(p.sxy * p.sxy, p.syy)) / (p.n - 2)); });
def('FORECAST.LINEAR', 'Statistical', 'x, known_ys, known_xs', 'Returns a future value along a linear trend', 'saa', ([x, ys, xs]) => { const v = num(x), p = pairs(ys, xs); if (!p.n) throw ERR.DIV0; return p.mx + div(p.sxy, p.syy) * (v - p.my); });
def('PROB', 'Statistical', 'x_range, prob_range, lower_limit, [upper_limit]', 'Returns the probability that values in a range are between two limits', 'aass', ([a, b, lo, hi]) => {
  const g = gridOf(a), h = gridOf(b), l = num(lo), u = hi === undefined ? l : num(hi);
  if (g.rows * g.cols !== h.rows * h.cols) throw ERR.NA;
  const all: number[] = [], sel: number[] = [];
  eachPair(g, h, (x, p) => { if (p <= 0 || p > 1) throw ERR.NUM; all.push(p); if (x >= l && x <= u) sel.push(p); });
  if (Math.abs(sumOf(all) - 1) > 1e-7) throw ERR.NUM;
  return sumOf(sel);
});

// ---- hypothesis tests ------------------------------------------------------------------------------------------
def('CHISQ.TEST', 'Statistical', 'actual_range, expected_range', 'Returns the test for independence', 'a', ([a, e]) => {
  const g = gridOf(a), h = gridOf(e);
  if (g.rows !== h.rows || g.cols !== h.cols || g.rows * g.cols === 1) throw ERR.NA;
  const s = ksum((cb) => eachPair(g, h, (o, x) => { if (x === 0) throw ERR.DIV0; if (x < 0) throw ERR.NUM; cb(((o - x) * (o - x)) / x); }));
  const n = g.rows === 1 ? g.cols - 1 : g.cols === 1 ? g.rows - 1 : (g.rows - 1) * (g.cols - 1);
  return sp.pgammaBoth(s / 2, n / 2)[1];
});
def('F.TEST', 'Statistical', 'array1, array2', 'Returns the two-tailed probability that two variances are not significantly different', 'a', ([a, b]) => {
  const x = numbers([a]), y = numbers([b]);
  if (x.length < 2 || y.length < 2) throw ERR.DIV0;
  const u = varS(x), v = varS(y);
  if (u === 0 || v === 0) throw ERR.DIV0;
  return Math.min(1, 2 * Math.min(...sp.pfBoth(u / v, x.length - 1, y.length - 1)));
});
def('T.TEST', 'Statistical', 'array1, array2, tails, type', "Returns the probability associated with a Student's t-Test", 'aass', ([a, b, tl, ty]) => {
  const tails = int(tl), type = int(ty);
  if ((tails !== 1 && tails !== 2) || type < 1 || type > 3) throw ERR.NUM;
  let t: number, n: number;
  if (type === 1) {
    const p = pairs(a, b), d = p.x.map((x, i) => x - p.y[i]);
    if (d.length < 2) throw ERR.DIV0;
    n = d.length - 1; t = div(mean(d), Math.sqrt(varS(d) / d.length));
  } else {
    const x = numbers([a]), y = numbers([b]), n1 = x.length, n2 = y.length;
    if (n1 < 2 || n2 < 2) throw ERR.DIV0;
    if (type === 2) { n = n1 + n2 - 2; t = div(mean(x) - mean(y), Math.sqrt(((sumSq(x) + sumSq(y)) / n) * (1 / n1 + 1 / n2))); }
    else { const u = varS(x) / n1, v = varS(y) / n2; t = div(mean(x) - mean(y), Math.sqrt(u + v)); n = (u + v) ** 2 / (u ** 2 / (n1 - 1) + v ** 2 / (n2 - 1)); }
  }
  return tails * sp.ptBoth(Math.abs(t), n)[1];
});
def('Z.TEST', 'Statistical', 'array, x, [sigma]', 'Returns the one-tailed probability value of a z-test', 'ass', ([a, x, s]) => {
  const v = numbers([a]);
  if (!v.length) throw ERR.NA;
  const sd = s === undefined || s === null ? Math.sqrt(varS(v)) : num(s);
  if (s !== undefined && s !== null && sd <= 0) throw ERR.NUM;
  return sp.pnormBoth(div(mean(v) - num(x), sd / Math.sqrt(v.length)))[1];
});
def('CONFIDENCE.NORM', 'Statistical', 'alpha, standard_dev, size', 'Returns the confidence interval for a population mean, using a normal distribution', 's', ([a, s, n]) => { const p = num(a), sd = num(s), k = int(n); if (!(p > 0 && p < 1) || sd <= 0 || k < 1) throw ERR.NUM; return (-sp.qnorm(p / 2) * sd) / Math.sqrt(k); });
def('CONFIDENCE.T', 'Statistical', 'alpha, standard_dev, size', "Returns the confidence interval for a population mean, using Student's t distribution", 's', ([a, s, n]) => { const p = num(a), sd = num(s), k = int(n); if (!(p > 0 && p < 1) || sd <= 0 || k < 1) throw ERR.NUM; if (k === 1) throw ERR.DIV0; return (sp.qt2(p, k - 1) * sd) / Math.sqrt(k); });

// ---- continuous distributions ----------------------------------------------------------------------------------
const dist = (name: string, sig: string, desc: string, f: (...a: Scalar[]) => number) => def(name, 'Statistical', sig, desc, 's', (a) => finite(f(...a)));
const legacy = (name: string, sig: string, desc: string, f: (...a: Scalar[]) => number) => def(name, 'Compatibility', sig, desc, 's', (a) => finite(f(...a)));
/** Quantile argument check: 0 <= p <= 1. */
const prob = (v: Scalar) => inUnit(num(v));

function beta(x: Scalar, a: Scalar, b: Scalar, cum: boolean, lo?: Scalar, hi?: Scalar): number {
  const v = num(x), al = positive(num(a)), be = positive(num(b)), A = lo === undefined || lo === null ? 0 : num(lo), B = hi === undefined || hi === null ? 1 : num(hi);
  if (v < A || v > B || A === B) throw ERR.NUM;
  const w = B - A, u = (v - A) / w, y = (B - v) / w;
  return cum ? sp.pbetaBoth(u, al, be, y)[0] : sp.dbeta(u, al, be, y) / w;
}
const betaInv = (p: Scalar, a: Scalar, b: Scalar, lo?: Scalar, hi?: Scalar) => {
  const q = num(p), al = positive(num(a)), be = positive(num(b)), A = lo === undefined || lo === null ? 0 : num(lo), B = hi === undefined || hi === null ? 1 : num(hi);
  if (!(q > 0 && q <= 1) || A >= B) throw ERR.NUM;
  return A + sp.qbeta(q, al, be)[0] * (B - A);
};
dist('BETA.DIST', 'x, alpha, beta, cumulative, [A], [B]', 'Returns the beta distribution', (x, a, b, c, lo, hi) => beta(x, a, b, bool(c), lo, hi));
legacy('BETADIST', 'x, alpha, beta, [A], [B]', 'Returns the cumulative beta distribution', (x, a, b, lo, hi) => beta(x, a, b, true, lo, hi));
dist('BETA.INV', 'probability, alpha, beta, [A], [B]', 'Returns the inverse of the cumulative beta distribution', betaInv);

dist('CHISQ.DIST', 'x, deg_freedom, cumulative', 'Returns the left-tailed chi-squared distribution', (x, d, c) => { const v = nonNeg(num(x)), n = df(d); return bool(c) ? sp.pgammaBoth(v / 2, n / 2)[0] : sp.dgamma(v / 2, n / 2) / 2; });
dist('CHISQ.DIST.RT', 'x, deg_freedom', 'Returns the right-tailed probability of the chi-squared distribution', (x, d) => { const v = nonNeg(num(x)); return sp.pgammaBoth(v / 2, df(d) / 2)[1]; });
dist('CHISQ.INV', 'probability, deg_freedom', 'Returns the inverse of the left-tailed chi-squared distribution', (p, d) => 2 * sp.qgamma(prob(p), df(d) / 2));
dist('CHISQ.INV.RT', 'probability, deg_freedom', 'Returns the inverse of the right-tailed chi-squared distribution', (p, d) => { const q = prob(p); return 2 * sp.qgamma(1 - q, df(d) / 2, q); });
dist('EXPON.DIST', 'x, lambda, cumulative', 'Returns the exponential distribution', (x, l, c) => { const v = nonNeg(num(x)), r = positive(num(l)); return bool(c) ? -Math.expm1(-r * v) : r * Math.exp(-r * v); });
dist('F.DIST', 'x, deg_freedom1, deg_freedom2, cumulative', 'Returns the left-tailed F probability distribution', (x, a, b, c) => { const v = nonNeg(num(x)), m = df(a), n = df(b); return bool(c) ? sp.pfBoth(v, m, n)[0] : sp.df(v, m, n); });
dist('F.DIST.RT', 'x, deg_freedom1, deg_freedom2', 'Returns the right-tailed F probability distribution', (x, a, b) => sp.pfBoth(nonNeg(num(x)), df(a), df(b))[1]);
dist('F.INV', 'probability, deg_freedom1, deg_freedom2', 'Returns the inverse of the left-tailed F probability distribution', (p, a, b) => sp.qf(prob(p), df(a), df(b)));
dist('F.INV.RT', 'probability, deg_freedom1, deg_freedom2', 'Returns the inverse of the right-tailed F probability distribution', (p, a, b) => { const q = prob(p); return sp.qf(1 - q, df(a), df(b), q); });
dist('FISHER', 'x', 'Returns the Fisher transformation', (x) => { const v = num(x); if (Math.abs(v) >= 1) throw ERR.NUM; return Math.atanh(v); });
dist('FISHERINV', 'y', 'Returns the inverse of the Fisher transformation', (y) => Math.tanh(num(y)));
dist('GAMMA', 'number', 'Returns the gamma function value', (x) => { const v = num(x); if (v <= 0 && Number.isInteger(v)) throw ERR.NUM; return sp.gamma(v); });
for (const name of ['GAMMALN', 'GAMMALN.PRECISE']) dist(name, 'x', 'Returns the natural logarithm of the gamma function', (x) => sp.lgamma(positive(num(x))));
dist('GAMMA.DIST', 'x, alpha, beta, cumulative', 'Returns the gamma distribution', (x, a, b, c) => { const v = nonNeg(num(x)), al = positive(num(a)), be = positive(num(b)); return bool(c) ? sp.pgammaBoth(v / be, al)[0] : sp.dgamma(v / be, al) / be; });
dist('GAMMA.INV', 'probability, alpha, beta', 'Returns the inverse of the cumulative gamma distribution', (p, a, b) => { const q = prob(p), al = positive(num(a)), be = positive(num(b)); return sp.qgamma(q, al) * be; });
dist('GAUSS', 'z', 'Returns 0.5 less than the standard normal cumulative distribution', (z) => sp.pnormCentered(num(z)));
dist('PHI', 'x', 'Returns the density of the standard normal distribution', (x) => sp.dnorm(num(x)));
dist('NORM.DIST', 'x, mean, standard_dev, cumulative', 'Returns the normal cumulative distribution or density', (x, m, s, c) => { const sd = positive(num(s)), z = (num(x) - num(m)) / sd; return bool(c) ? sp.pnorm(z) : sp.dnorm(z) / sd; });
dist('NORM.S.DIST', 'z, cumulative', 'Returns the standard normal distribution', (z, c) => (bool(c) ? sp.pnorm(num(z)) : sp.dnorm(num(z))));
legacy('NORMSDIST', 'z', 'Returns the standard normal cumulative distribution', (z) => sp.pnorm(num(z)));
const qn = (p: Scalar) => { const q = num(p); if (!(q > 0 && q < 1)) throw ERR.NUM; return sp.qnorm(q); };
dist('NORM.INV', 'probability, mean, standard_dev', 'Returns the inverse of the normal cumulative distribution', (p, m, s) => { const sd = positive(num(s)); return num(m) + sd * qn(p); });
dist('NORM.S.INV', 'probability', 'Returns the inverse of the standard normal cumulative distribution', qn);
const lognorm = (x: Scalar, m: Scalar, s: Scalar, cum: boolean) => { const v = positive(num(x)), sd = positive(num(s)), z = (Math.log(v) - num(m)) / sd; return cum ? sp.pnorm(z) : sp.dnorm(z) / (sd * v); };
dist('LOGNORM.DIST', 'x, mean, standard_dev, cumulative', 'Returns the lognormal distribution of x', (x, m, s, c) => lognorm(x, m, s, bool(c)));
legacy('LOGNORMDIST', 'x, mean, standard_dev', 'Returns the cumulative lognormal distribution', (x, m, s) => lognorm(x, m, s, true));
dist('LOGNORM.INV', 'probability, mean, standard_dev', 'Returns the inverse of the lognormal cumulative distribution', (p, m, s) => { const sd = positive(num(s)); return Math.exp(num(m) + sd * qn(p)); });
dist('STANDARDIZE', 'x, mean, standard_dev', 'Returns a normalized value', (x, m, s) => { const sd = positive(num(s)); return (num(x) - num(m)) / sd; });
dist('T.DIST', 'x, deg_freedom, cumulative', "Returns the left-tailed Student's t-distribution", (x, d, c) => (bool(c) ? sp.ptBoth(num(x), df(d))[0] : sp.dt(num(x), df(d))));
dist('T.DIST.2T', 'x, deg_freedom', "Returns the two-tailed Student's t-distribution", (x, d) => 2 * sp.ptBoth(nonNeg(num(x)), df(d))[1]);
dist('T.DIST.RT', 'x, deg_freedom', "Returns the right-tailed Student's t-distribution", (x, d) => sp.ptBoth(num(x), df(d))[1]);
legacy('TDIST', 'x, deg_freedom, tails', "Returns Student's t-distribution", (x, d, t) => { const k = int(t), v = nonNeg(num(x)); if (k !== 1 && k !== 2) throw ERR.NUM; return k * sp.ptBoth(v, df(d))[1]; });
dist('T.INV', 'probability, deg_freedom', "Returns the left-tailed inverse of Student's t-distribution", (p, d) => { const q = num(p), n = df(d); if (!(q > 0 && q < 1)) throw ERR.NUM; return q < 0.5 ? -sp.qt2(2 * q, n) : sp.qt2(2 * (1 - q), n); });
dist('T.INV.2T', 'probability, deg_freedom', "Returns the two-tailed inverse of Student's t-distribution", (p, d) => { const q = num(p); if (!(q > 0 && q <= 1)) throw ERR.NUM; return sp.qt2(q, df(d)); });
dist('WEIBULL.DIST', 'x, alpha, beta, cumulative', 'Returns the Weibull distribution', (x, a, b, c) => { const v = nonNeg(num(x)), k = positive(num(a)), l = positive(num(b)), t = Math.pow(v / l, k); return bool(c) ? -Math.expm1(-t) : (k / l) * Math.pow(v / l, k - 1) * Math.exp(-t); });

// ---- discrete distributions ------------------------------------------------------------------------------------
const binomCdf = (k: number, n: number, p: number) => (k < 0 ? 0 : k >= n ? 1 : p === 0 ? 1 : p === 1 ? 0 : sp.pbetaBoth(p, k + 1, n - k)[1]);
dist('BINOM.DIST', 'number_s, trials, probability_s, cumulative', 'Returns the individual term binomial distribution probability', (s, t, p, c) => { const k = int(s), n = int(t), q = prob(p); if (k < 0 || k > n) throw ERR.NUM; return bool(c) ? binomCdf(k, n, q) : sp.dbinomRaw(k, n, q, 1 - q); });
dist('BINOM.DIST.RANGE', 'trials, probability_s, number_s, [number_s2]', 'Returns the probability of a trial result using a binomial distribution', (t, p, a, b) => {
  const n = int(t), q = prob(p), lo = int(a), hi = b === undefined || b === null ? lo : int(b);
  if (n < 0 || lo < 0 || lo > n || hi < lo || hi > n) throw ERR.NUM;
  if (hi - lo < 100) return sumOf(Array.from({ length: hi - lo + 1 }, (_, i) => sp.dbinomRaw(lo + i, n, q, 1 - q)));
  return binomCdf(hi, n, q) - binomCdf(lo - 1, n, q);
});
dist('BINOM.INV', 'trials, probability_s, alpha', 'Returns the smallest value for which the cumulative binomial distribution reaches a criterion', (t, p, a) => {
  const n = int(t), q = prob(p), al = prob(a);
  if (n < 0) throw ERR.NUM;
  let lo = 0, hi = n;
  while (lo < hi) { const m = Math.floor((lo + hi) / 2); if (binomCdf(m, n, q) >= al * (1 - 1e-14)) hi = m; else lo = m + 1; }
  return lo;
});
const hyper = (x: number, n: number, r: number, N: number) => { const p = n / N, q = (N - n) / N; return (sp.dbinomRaw(x, r, p, q) * sp.dbinomRaw(n - x, N - r, p, q)) / sp.dbinomRaw(n, N, p, q); };
function hypgeom(s: Scalar, ns: Scalar, ps: Scalar, np: Scalar, cum: boolean): number {
  const x = int(s), n = int(ns), r = int(ps), N = int(np), b = N - r;
  if (x < 0 || N <= 0 || n <= 0 || n > N || r <= 0 || r > N || x > Math.min(n, r) || x < n - b) throw ERR.NUM;
  if (!cum) return hyper(x, n, r, N);
  const lower = x < (n * r) / N, terms: number[] = [];
  let i = lower ? x : x + 1, t = i > Math.min(n, r) ? 0 : hyper(i, n, r, N);
  while (t > 0) {
    terms.push(t);
    if (lower) { t *= (i * (b - n + i)) / ((r - i + 1) * (n - i + 1)); i--; } else { t *= ((r - i) * (n - i)) / ((i + 1) * (b - n + i + 1)); i++; }
    if (t < terms[0] * 1e-20) break;
  }
  const p = sumOf(terms);
  return lower ? p : 1 - p;
}
dist('HYPGEOM.DIST', 'sample_s, number_sample, population_s, number_pop, cumulative', 'Returns the hypergeometric distribution', (s, n, r, N, c) => hypgeom(s, n, r, N, bool(c)));
legacy('HYPGEOMDIST', 'sample_s, number_sample, population_s, number_pop', 'Returns the hypergeometric distribution', (s, n, r, N) => hypgeom(s, n, r, N, false));
const negbinom = (fv: Scalar, sv: Scalar, pv: Scalar, cum: boolean) => { const f = int(fv), s = int(sv), p = prob(pv); if (f < 0 || s < 1) throw ERR.NUM; return cum ? sp.pbetaBoth(p, s, f + 1)[0] : p === 0 ? 0 : (s / (s + f)) * sp.dbinomRaw(s, s + f, p, 1 - p); };
dist('NEGBINOM.DIST', 'number_f, number_s, probability_s, cumulative', 'Returns the negative binomial distribution', (f, s, p, c) => negbinom(f, s, p, bool(c)));
legacy('NEGBINOMDIST', 'number_f, number_s, probability_s', 'Returns the negative binomial distribution', (f, s, p) => negbinom(f, s, p, false));
dist('POISSON.DIST', 'x, mean, cumulative', 'Returns the Poisson distribution', (x, m, c) => { const k = int(x), l = num(m); if (k < 0 || l < 0) throw ERR.NUM; return bool(c) ? sp.pgammaBoth(l, k + 1)[1] : sp.dpoisRaw(k, l); });
dist('PERMUT', 'number, number_chosen', 'Returns the number of permutations for a given number of objects', (a, b) => { const n = int(a), k = int(b); if (n <= 0 || k < 0 || k > n) throw ERR.NUM; let r = 1; for (let i = 0; i < k && r < Infinity; i++) r *= n - i; return r; });
dist('PERMUTATIONA', 'number, number_chosen', 'Returns the number of permutations with repetitions', (a, b) => { const n = int(a), k = int(b); if (n < 0 || k < 0 || (n === 0 && k > 0)) throw ERR.NUM; return Math.pow(n, k); });

// ---- regression ------------------------------------------------------------------------------------------------
interface Fit { m: number[]; b: number; seM: number[]; seB: number; r2: number; seY: number; F: number; dof: number; ssreg: number; ssres: number }
/** Least squares by orthogonalising the (centred) columns; columns that are linear combinations of earlier ones get 0. */
function regress(y: number[], X: number[][], intercept: boolean): Fit {
  const n = y.length, k = X.length, mx = X.map((c) => (intercept ? mean(c) : 0)), my = intercept ? mean(y) : 0;
  const Q = X.map((c, j) => Float64Array.from(c, (v) => v - mx[j])), e = Float64Array.from(y, (v) => v - my);
  const dot = (a: Nums, b: Nums) => ksum((cb) => { for (let i = 0; i < n; i++) cb(a[i] * b[i]); });
  const R = X.map(() => new Array<number>(k).fill(0)), use: boolean[] = [], qy = new Array<number>(k).fill(0), sst = dot(e, e);
  for (let j = 0; j < k; j++) {
    const q = Q[j], len = Math.sqrt(dot(q, q));
    for (let pass = 0; pass < 2; pass++) for (let i = 0; i < j; i++) if (use[i]) { const r = dot(Q[i], q); R[i][j] += r; for (let t = 0; t < n; t++) q[t] -= r * Q[i][t]; }
    const l = Math.sqrt(dot(q, q));
    use[j] = l > len * 1e-10 && l > 0;
    if (!use[j]) continue;
    R[j][j] = l;
    for (let t = 0; t < n; t++) q[t] /= l;
    for (let pass = 0; pass < 2; pass++) { const c = dot(q, e); qy[j] += c; for (let t = 0; t < n; t++) e[t] -= c * q[t]; }
  }
  const back = (rhs: number[]) => { const v = new Array<number>(k).fill(0); for (let j = k - 1; j >= 0; j--) if (use[j]) { let s = rhs[j]; for (let i = j + 1; i < k; i++) if (use[i]) s -= R[j][i] * v[i]; v[j] = s / R[j][j]; } return v; };
  const m = back(qy), rank = use.filter(Boolean).length, dof = n - rank - (intercept ? 1 : 0);
  let ssres = dot(e, e);
  if (ssres < sst * 1e-30 || dof <= 0) ssres = 0;
  const ssreg = sst - ssres, s2 = dof > 0 ? ssres / dof : 0;
  // rows of the inverse of R give (X'X)^-1 = R^-1 R^-T
  const inv = X.map((_, j) => back(X.map((__, i) => (i === j ? 1 : 0)))); // inv[j] = column j of R^-1
  const seM = X.map((_, i) => (use[i] ? Math.sqrt(s2 * sumOf(inv.map((c, j) => (use[j] ? c[i] * c[i] : 0)))) : 0));
  const h = inv.map((c, j) => (use[j] ? sumOf(c.map((v, i) => v * mx[i])) : 0));
  return { m, b: intercept ? my - sumOf(m.map((v, j) => v * mx[j])) : 0, seM, seB: Math.sqrt(s2 * (1 / n + sumOf(h.map((v) => v * v)))), r2: sst === 0 ? 1 : ssreg / sst, seY: Math.sqrt(s2), F: rank && dof > 0 ? ssreg / rank / (ssres / dof) : NaN, dof: Math.max(0, dof), ssreg, ssres };
}
type Shape = 'same' | 'cols' | 'rows';
const toM = (v: Value): Matrix => { if (v instanceof CellError) throw v; return isMatrix(v) ? v : [[v as Scalar]]; };
/** Known y's and x's as regression input. `shape` says how variables are laid out in the x block. */
function design(ys: Value, xs: Value | undefined): { y: number[]; X: number[][]; shape: Shape; my: number[][] } {
  const my = numeric(toM(ys)), y = my.flat();
  if (xs === undefined || xs === null) return { y, X: [y.map((_, i) => i + 1)], shape: 'same', my };
  const mx = numeric(toM(xs)), R = my.length, C = my[0].length;
  if (mx.length === R && mx[0].length === C) return { y, X: [mx.flat()], shape: 'same', my };
  if (C === 1 && mx.length === R) return { y, X: mx[0].map((_, j) => mx.map((r) => r[j])), shape: 'cols', my };
  if (R === 1 && mx[0].length === C) return { y, X: mx, shape: 'rows', my };
  throw ERR.REF;
}
const flag = (v: Scalar | undefined, d: boolean) => (v === undefined || v === null ? d : bool(v));
const lnAll = (ys: Value): Matrix => numeric(toM(ys)).map((r) => r.map((v) => Math.log(positive(v))));
const linest = (log: boolean) => ([ys, xs, c, s]: any[]): Value => {
  const { y, X } = design(log ? lnAll(ys) : ys, xs), con = flag(c, true), f = regress(y, X, con), out = log ? Math.exp : (v: number) => v;
  const first: Scalar[] = [...f.m.map(out).reverse(), out(f.b)];
  if (!flag(s, false)) return [first];
  const row = (a: Scalar, b: Scalar): Scalar[] => [a, b, ...new Array<Scalar>(Math.max(0, X.length - 1)).fill(ERR.NA)];
  return [first, [...[...f.seM].reverse(), con ? f.seB : ERR.NA], row(f.r2, f.seY), row(Number.isFinite(f.F) ? f.F : ERR.NUM, f.dof), row(f.ssreg, f.ssres)];
};
def('LINEST', 'Statistical', 'known_ys, [known_xs], [const], [stats]', 'Returns the parameters of a linear trend', 'mmss', linest(false));
def('LOGEST', 'Statistical', 'known_ys, [known_xs], [const], [stats]', 'Returns the parameters of an exponential trend', 'mmss', linest(true));
const trend = (log: boolean) => ([ys, xs, nx, c]: any[]): Value => {
  const d = design(log ? lnAll(ys) : ys, xs), f = regress(d.y, d.X, flag(c, true)), out = (v: number) => finite(log ? Math.exp(v) : v);
  const at = (x: number[]) => out(f.b + sumOf(f.m.map((v, j) => v * x[j])));
  if (nx === undefined || nx === null) { const C = d.my[0].length; return d.my.map((r, i) => r.map((_, j) => at(d.X.map((col) => col[i * C + j])))); }
  const m = numeric(toM(nx));
  if (d.shape === 'same') return m.map((r) => r.map((v) => at([v])));
  if (d.shape === 'cols') { if (m[0].length !== d.X.length) throw ERR.REF; return m.map((r) => [at(r)]); }
  if (m.length !== d.X.length) throw ERR.REF;
  return [m[0].map((_, j) => at(m.map((r) => r[j])))];
};
def('TREND', 'Statistical', 'known_ys, [known_xs], [new_xs], [const]', 'Returns values along a linear trend', 'mmms', trend(false));
def('GROWTH', 'Statistical', 'known_ys, [known_xs], [new_xs], [const]', 'Returns values along an exponential trend', 'mmms', trend(true));

// ---- exponential smoothing (additive Holt-Winters) -------------------------------------------------------------
interface Series { v: number[]; last: number; step: number; index(t: number): number }
function series(vals: Value, times: Value, completion: number, method: number): Series {
  const v = numeric(toM(vals)).flat(), t = numeric(toM(times)).flat();
  if (v.length !== t.length) throw ERR.NA;
  if (method < 1 || method > 7 || (completion !== 0 && completion !== 1)) throw ERR.NUM;
  const by = new Map<number, number[]>();
  t.forEach((x, i) => { const l = by.get(x); if (l) l.push(v[i]); else by.set(x, [v[i]]); });
  const fold = (a: number[]) => [mean, (x: number[]) => x.length, (x: number[]) => x.length, maxOf, median, minOf, sumOf][method - 1](a);
  const pts = [...by].sort((a, b) => a[0] - b[0]).map(([x, a]) => [x, fold(a)] as [number, number]);
  if (pts.length < 3) throw ERR.NUM;
  // months are a constant step when every date falls on the same day of the month
  const parts = pts.map(([x]) => serialToParts(x)), monthly = pts[0][0] >= 1 && pts.every(([x]) => Number.isInteger(x)) && parts.every((p) => p.d === parts[0].d);
  const month = (x: number) => { const p = serialToParts(x), dim = new Date(Date.UTC(p.y, p.m, 0)).getUTCDate(); return p.y * 12 + p.m + (p.d - parts[0].d) / dim; };
  const pos = monthly ? month : (x: number) => x;
  const at = pts.map(([x]) => pos(x));
  let step = Infinity;
  for (let i = 1; i < at.length; i++) step = Math.min(step, at[i] - at[i - 1]);
  const idx = at.map((x) => (x - at[0]) / step);
  if (idx.some((x) => Math.abs(x - Math.round(x)) > 1e-6)) throw ERR.NUM;
  const n = Math.round(idx[idx.length - 1]) + 1;
  if (n - pts.length > n * 0.3) throw ERR.NUM;
  const out = new Array<number>(n).fill(0);
  idx.forEach((x, i) => {
    const k = Math.round(x);
    out[k] = pts[i][1];
    if (i && completion === 1) { const j = Math.round(idx[i - 1]); for (let q = j + 1; q < k; q++) out[q] = pts[i - 1][1] + ((pts[i][1] - pts[i - 1][1]) * (q - j)) / (k - j); }
  });
  return { v: out, last: n - 1, step: monthly ? Math.round(step) : step, index: (x) => (pos(x) - at[0]) / step };
}
interface Model { a: number; b: number; g: number; m: number; l: number; t: number; s: number[]; fit: number[]; sse: number }
function smooth(y: number[], m: number, a: number, b: number, g: number): Model {
  const n = y.length;
  let l: number, t: number, s: number[];
  if (m > 1) {
    const cycles = Math.max(2, Math.min(4, Math.floor(n / m))), avg = Array.from({ length: cycles }, (_, c) => mean(y.slice(c * m, Math.min(n, (c + 1) * m))));
    t = (avg[cycles - 1] - avg[0]) / ((cycles - 1) * m);
    l = avg[0] - (t * (m + 1)) / 2;
    s = Array.from({ length: m }, (_, i) => { const d: number[] = []; for (let c = 0; c < cycles; c++) if (c * m + i < n) d.push(y[c * m + i] - (l + t * (c * m + i + 1))); return mean(d); });
    const off = mean(s); s = s.map((x) => x - off); l += off;
  } else {
    const k = Math.min(n, 10), f = regress(y.slice(0, k), [Array.from({ length: k }, (_, i) => i + 1)], true);
    l = f.b; t = f.m[0]; s = [0];
  }
  const fit: number[] = [], S = [...s];
  let sse = 0;
  for (let i = 0; i < n; i++) {
    const p = i % S.length, yh = l + t + S[p], e = y[i] - yh;
    fit.push(yh); sse += e * e;
    l += t + a * e; t += a * b * e; S[p] += g * e;
  }
  return { a, b, g, m, l, t, s: S, fit, sse };
}
/** Nelder-Mead over the smoothing parameters, clipped to the admissible region. */
function fitModel(y: number[], m: number): Model {
  const dims = m > 1 ? 3 : 2, lim = (x: number, hi: number) => Math.min(hi, Math.max(0.001, x));
  const run = (p: number[]) => { const a = lim(p[0], 0.999), b = lim(p[1], 0.999); return smooth(y, m, a, b, dims > 2 ? lim(p[2], Math.max(0.001, 1 - a)) : 0); };
  let best: Model | null = null;
  for (const start of [[0.3, 0.1, 0.1], [0.8, 0.1, 0.1], [0.1, 0.01, 0.3], [0.5, 0.5, 0.1]]) {
    let pts = [start.slice(0, dims), ...Array.from({ length: dims }, (_, i) => start.slice(0, dims).map((x, j) => (i === j ? x + 0.15 : x)))].map((p) => ({ p, f: run(p).sse }));
    for (let it = 0; it < 250; it++) {
      pts.sort((u, v) => u.f - v.f);
      const w = pts[dims], c = w.p.map((_, j) => pts.slice(0, dims).reduce((q, r) => q + r.p[j], 0) / dims);
      if (Math.abs(w.f - pts[0].f) <= 1e-13 * Math.abs(w.f)) break;
      const go = (k: number) => { const p = c.map((x, j) => x + k * (x - w.p[j])); return { p, f: run(p).sse }; };
      const r = go(1);
      if (r.f < pts[0].f) { const e = go(2); pts[dims] = e.f < r.f ? e : r; }
      else if (r.f < pts[dims - 1].f) pts[dims] = r;
      else { const k = go(r.f < w.f ? 0.5 : -0.5); if (k.f < Math.min(r.f, w.f)) pts[dims] = k; else pts = pts.map((q, i) => (i ? { p: q.p.map((x, j) => (x + pts[0].p[j]) / 2), f: 0 } : q)).map((q, i) => (i ? { p: q.p, f: run(q.p).sse } : q)); }
    }
    pts.sort((u, v) => u.f - v.f);
    const model = run(pts[0].p);
    if (!best || model.sse < best.sse) best = model;
  }
  return best!;
}
/** Season length with the strongest autocorrelation of the detrended data; 1 when there is no convincing one. */
function detectSeason(y: number[]): number {
  const n = y.length, f = regress(y, [y.map((_, i) => i)], true), e = y.map((v, i) => v - f.b - f.m[0] * i), d = e.reduce((s, x) => s + x * x, 0);
  if (n < 6 || d <= 1e-20 * y.reduce((s, x) => s + x * x, 0)) return 1;
  const ac = Array.from({ length: Math.floor(n / 2) + 1 }, (_, k) => { let s = 0; for (let i = k; i < n; i++) s += e[i] * e[i - k]; return s / d / ((n - k) / n); });
  let top = 1;
  for (let k = 2; k < ac.length; k++) if (ac[k] > ac[k - 1] && (k + 1 >= ac.length || ac[k] >= ac[k + 1]) && ac[k] > (top === 1 ? 0.3 : ac[top] * 1.05)) top = k;
  if (top === 1) return 1;
  return fitModel(y, top).sse < fitModel(y, 1).sse ? top : 1;
}
function season(v: Scalar | undefined, s: Series): number {
  const k = v === undefined || v === null ? 1 : num(v);
  if (k < 0 || k > 8760 || !Number.isInteger(k)) throw ERR.NUM;
  return k === 0 ? 1 : k === 1 ? detectSeason(s.v) : k;
}
const dflt = (v: Scalar | undefined) => (v === undefined || v === null ? 1 : int(v));
/** Fit once per recalculation: a forecast column calls this with the same history on every row. */
function etsFit(vals: Value, times: Value, sv: Scalar | undefined, comp: Scalar | undefined, method: Scalar | undefined, cx: EvalContext): { s: Series; m: Model } {
  const make = () => { const s = series(matrixOf(vals), matrixOf(times), dflt(comp), dflt(method)); return { s, m: fitModel(s.v, season(sv, s)) }; };
  if (!(vals instanceof RangeVal && times instanceof RangeVal)) return make();
  const id = (g: RangeVal) => `${g.sheet.id},${g.r1},${g.c1},${g.r2},${g.c2}`;
  return cx.wb.cached(`ets|${cx.wb.version}|${id(vals)}|${id(times)}|${sv}|${comp}|${method}`, make);
}
const matrixOf = (v: Value): Value => (v instanceof RangeVal ? v.toMatrix(true) : v);
const horizon = (x: Scalar, s: Series) => { const h = s.index(num(x)) - s.last; if (h < -1e-9) throw ERR.NUM; return Math.max(0, h); };
const ahead = (m: Model, n: number, h: number) => { const f = (k: number) => m.l + k * m.t + m.s[(n + k - 1 + m.s.length) % m.s.length], k = Math.floor(h + 1e-9), r = h - k; return r > 1e-9 ? f(k) + r * (f(k + 1) - f(k)) : f(k); };
const ETS = 'target_date, values, timeline, ';
def('FORECAST.ETS', 'Statistical', ETS + '[seasonality], [data_completion], [aggregation]', 'Returns a future value based on exponential smoothing', 'saasss', ([x, v, t, s, c, a], cx) => { const { s: d, m } = etsFit(v, t, s, c, a, cx); return ahead(m, d.v.length, horizon(x, d)); });
def('FORECAST.ETS.CONFINT', 'Statistical', ETS + '[confidence_level], [seasonality], [data_completion], [aggregation]', 'Returns a confidence interval for the forecast at a target date', 'saassss', ([x, v, t, l, s, c, a], cx) => {
  const lv = l === undefined || l === null ? 0.95 : num(l);
  if (!(lv > 0 && lv < 1)) throw ERR.NUM;
  const { s: d, m } = etsFit(v, t, s, c, a, cx), h = Math.max(1, Math.round(horizon(x, d))), n = d.v.length;
  let k = 1;
  for (let j = 1; j < h; j++) k += (m.a * (1 + j * m.b) + (m.m > 1 && j % m.m === 0 ? m.g : 0)) ** 2;
  return sp.qnorm((1 + lv) / 2) * Math.sqrt((m.sse / n) * k);
});
def('FORECAST.ETS.SEASONALITY', 'Statistical', 'values, timeline, [data_completion], [aggregation]', 'Returns the length of the repetitive pattern detected in a time series', 'aass', ([v, t, c, a]) => detectSeason(series(matrixOf(v), matrixOf(t), dflt(c), dflt(a)).v));
def('FORECAST.ETS.STAT', 'Statistical', 'values, timeline, statistic_type, [seasonality], [data_completion], [aggregation]', 'Returns a statistic of the exponential smoothing forecast', 'aassss', ([v, t, k, s, c, a], cx) => {
  const ty = int(k);
  if (ty < 1 || ty > 8) throw ERR.NUM;
  const { s: d, m } = etsFit(v, t, s, c, a, cx), y = d.v, n = y.length, err = y.map((x, i) => Math.abs(x - m.fit[i])), mae = mean(err);
  switch (ty) {
    case 1: return m.a;
    case 2: return m.b;
    case 3: return m.g;
    case 4: { const q = m.m, naive: number[] = []; for (let i = q; i < n; i++) naive.push(Math.abs(y[i] - y[i - q])); return div(mae, mean(naive)); }
    case 5: return mean(err.map((e, i) => (e === 0 ? 0 : (2 * e) / (Math.abs(y[i]) + Math.abs(m.fit[i])))));
    case 6: return mae;
    case 7: return Math.sqrt(m.sse / n);
    default: return d.step;
  }
});

// ---- names kept for compatibility ------------------------------------------------------------------------------
for (const [old, now] of Object.entries({
  BETAINV: 'BETA.INV', BINOMDIST: 'BINOM.DIST', CHIDIST: 'CHISQ.DIST.RT', CHIINV: 'CHISQ.INV.RT', CHITEST: 'CHISQ.TEST', CONFIDENCE: 'CONFIDENCE.NORM', COVAR: 'COVARIANCE.P', CRITBINOM: 'BINOM.INV',
  EXPONDIST: 'EXPON.DIST', FDIST: 'F.DIST.RT', FINV: 'F.INV.RT', FTEST: 'F.TEST', FORECAST: 'FORECAST.LINEAR', GAMMADIST: 'GAMMA.DIST', GAMMAINV: 'GAMMA.INV', LOGINV: 'LOGNORM.INV', MODE: 'MODE.SNGL',
  NORMDIST: 'NORM.DIST', NORMINV: 'NORM.INV', NORMSINV: 'NORM.S.INV', PERCENTILE: 'PERCENTILE.INC', PERCENTRANK: 'PERCENTRANK.INC', POISSON: 'POISSON.DIST', QUARTILE: 'QUARTILE.INC', RANK: 'RANK.EQ',
  STDEV: 'STDEV.S', STDEVP: 'STDEV.P', TINV: 'T.INV.2T', TTEST: 'T.TEST', VAR: 'VAR.S', VARP: 'VAR.P', WEIBULL: 'WEIBULL.DIST', ZTEST: 'Z.TEST',
})) alias(old, now);
