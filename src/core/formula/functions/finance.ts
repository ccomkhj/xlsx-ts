import { daysInMonth, isLeap, serialToParts, ymdToSerial } from '../../dates.js';
import { CellError, ERR } from '../../errors.js';
import { bool, eachValue, finite, int, num, numbers } from '../coerce.js';
import { def } from '../registry.js';
import type { Scalar, Value } from '../values.js';
import { intT, ksum, numT, roundTo } from './math.js';

const fin = (name: string, sig: string, desc: string, f: (...a: Scalar[]) => number, kinds = 's') => def(name, 'Financial', sig, desc, kinds, (a) => finite((f as (...x: any[]) => number)(...a)));
/** Argument check: anything but a true condition is #NUM!. */
const need = (ok: boolean) => { if (!ok) throw ERR.NUM; };
const or = (v: Scalar | undefined, d: number) => (v === undefined || v === null ? d : num(v));

// ---- day counts ------------------------------------------------------------------------------------------------
type YMD = { y: number; m: number; d: number };
const eom = (p: YMD) => p.d === daysInMonth(p.y, p.m);
const febEnd = (p: YMD) => p.m === 2 && eom(p);
/** 30/360 day difference, US (NASD) or European. */
function days360(a: YMD, b: YMD, eu: boolean): number {
  let d1 = a.d, d2 = b.d;
  if (eu) { d1 = Math.min(d1, 30); d2 = Math.min(d2, 30); }
  else {
    // after the end of February a closing 31st stays 31, unlike in DAYS360()
    if (febEnd(a)) { d1 = 30; if (febEnd(b)) d2 = 30; }
    else if (d1 >= 30) { d1 = 30; if (d2 === 31) d2 = 30; }
  }
  return (b.y - a.y) * 360 + (b.m - a.m) * 30 + d2 - d1;
}
/** Days between two serials under a day-count basis (0 US 30/360, 1 actual/actual, 2 actual/360, 3 actual/365, 4 EU 30/360). */
const between = (s: number, e: number, basis: number) => (basis === 0 || basis === 4 ? days360(serialToParts(s), serialToParts(e), basis === 4) : e - s);
/** YEARFRAC on integer serials. */
export function yearfrac(start: number, end: number, basis = 0): number {
  if (start > end) [start, end] = [end, start];
  if (start === end) return 0;
  if (basis !== 1) return between(start, end, basis) / (basis === 3 ? 365 : 360);
  const a = serialToParts(start), b = serialToParts(end);
  if (a.y === b.y || (a.y + 1 === b.y && (a.m > b.m || (a.m === b.m && a.d >= b.d)))) {
    const mar1 = (y: number) => isLeap(y) && start < ymdToSerial(y, 3, 1) && end >= ymdToSerial(y, 3, 1);
    const long = a.y === b.y ? isLeap(a.y) : mar1(a.y) || mar1(b.y) || (b.m === 2 && b.d === 29);
    return (end - start) / (long ? 366 : 365);
  }
  return (end - start) / ((ymdToSerial(b.y + 1, 1, 1) - ymdToSerial(a.y, 1, 1)) / (b.y - a.y + 1));
}
const day = (v: Scalar) => { const d = Math.floor(numT(v)); need(d >= 0 && d < 2958466); return d; };
const basisOf = (v: Scalar | undefined) => { const b = v === undefined ? 0 : intT(v); need(b >= 0 && b <= 4); return b; };
const freqOf = (v: Scalar) => { const f = intT(v); need(f === 1 || f === 2 || f === 4); return f; };
/** Date `n` months from an anchor, keeping month ends at month ends. */
function shiftMonths(anchor: number, n: number): number {
  const p = serialToParts(anchor), k = p.y * 12 + p.m - 1 + n, y = Math.floor(k / 12), m = k - y * 12 + 1, last = daysInMonth(y, m);
  return ymdToSerial(y, m, eom(p) ? last : Math.min(p.d, last));
}
/** Nominal length of a coupon period. */
const period = (from: number, to: number, f: number, basis: number) => (basis === 1 ? to - from : (basis === 3 ? 365 : 360) / f);

// ---- coupon schedule -------------------------------------------------------------------------------------------
interface Coupons { pcd: number; ncd: number; n: number; E: number; A: number; DSC: number }
function coupons(s: number, m: number, f: number, basis: number): Coupons {
  const step = 12 / f, a = serialToParts(s), b = serialToParts(m);
  let n = Math.max(1, Math.floor(((b.y - a.y) * 12 + b.m - a.m) / step));
  while (shiftMonths(m, -n * step) > s) n++;
  while (n > 1 && shiftMonths(m, -(n - 1) * step) <= s) n--;
  const pcd = shiftMonths(m, -n * step), ncd = shiftMonths(m, -(n - 1) * step), E = period(pcd, ncd, f, basis), A = between(pcd, s, basis);
  return { pcd, ncd, n, E, A, DSC: basis === 0 || basis === 4 ? E - A : ncd - s };
}
const coup = (name: string, desc: string, f: (c: Coupons) => number) => fin(name, 'settlement, maturity, frequency, [basis]', desc, (s, m, fr, b) => {
  const x = day(s), y = day(m), q = freqOf(fr), basis = basisOf(b);
  need(x < y);
  return f(coupons(x, y, q, basis));
});
coup('COUPDAYBS', 'Returns the number of days from the beginning of the coupon period to the settlement date', (c) => c.A);
coup('COUPDAYS', 'Returns the number of days in the coupon period that contains the settlement date', (c) => c.E);
coup('COUPDAYSNC', 'Returns the number of days from the settlement date to the next coupon date', (c) => c.DSC);
coup('COUPNCD', 'Returns the next coupon date after the settlement date', (c) => c.ncd);
coup('COUPNUM', 'Returns the number of coupons payable between the settlement and maturity dates', (c) => c.n);
coup('COUPPCD', 'Returns the previous coupon date before the settlement date', (c) => c.pcd);

// ---- root finding ----------------------------------------------------------------------------------------------
/** Root of a smooth function on (lo, inf): Newton from a guess, then a bracketing scan around it. */
function solve(f: (x: number) => number, guess: number, lo: number): number {
  const slope = (x: number) => { const h = Math.max(1e-6, Math.abs(x) * 1e-6); return (f(x + h) - f(Math.max(x - h, lo + (x - lo) / 2))) / (x + h - Math.max(x - h, lo + (x - lo) / 2)); };
  let x = guess;
  for (let i = 0; i < 60; i++) {
    const y = f(x);
    if (y === 0) return x;
    const dx = y / slope(x), nx = x - dx;
    if (!Number.isFinite(nx) || nx <= lo) break;
    if (Math.abs(dx) <= 1e-14 * Math.max(1e-3, Math.abs(nx))) return polish(f, nx, lo);
    if (i === 59 && Math.abs(dx) < 1e-9) return polish(f, nx, lo);
    x = nx;
  }
  let best: [number, number] | null = null;
  const pts: number[] = [];
  for (let k = -40; k <= 60; k++) pts.push(lo + Math.pow(10, k / 6)); // from lo + 2e-7 to lo + 1e10
  for (let k = 0; k <= 80; k++) pts.push(lo + 0.025 * (k + 1));
  pts.sort((a, b) => a - b);
  for (let i = 1; i < pts.length; i++) {
    const a = f(pts[i - 1]), b = f(pts[i]);
    if (Number.isFinite(a) && Number.isFinite(b) && a > 0 !== b > 0 && (!best || Math.abs(pts[i] - guess) < Math.abs(best[1] - guess))) best = [pts[i - 1], pts[i]];
  }
  if (!best) throw ERR.NUM;
  let [a, b] = best;
  const up = f(b) > 0;
  for (let i = 0; i < 200 && Math.abs(b - a) > 1e-16 * Math.abs(a); i++) { const m = (a + b) / 2; if (m === a || m === b) break; if (f(m) > 0 === up) b = m; else a = m; }
  return (a + b) / 2;
}
/** Secant refinement to the last digits. */
function polish(f: (x: number) => number, x: number, lo: number): number {
  let bx = x, by = Math.abs(f(x));
  for (const h of [1e-15, -1e-15, 1e-16, -1e-16]) { const t = x + h * Math.max(Math.abs(x), 1e-3), y = Math.abs(f(t)); if (t > lo && y < by) { by = y; bx = t; } }
  return bx;
}

// ---- bonds with regular coupons --------------------------------------------------------------------------------
function price(c: Coupons, rate: number, y: number, red: number, f: number): number {
  const cp = (100 * rate) / f, w = c.DSC / c.E, ai = (cp * c.A) / c.E;
  if (c.n === 1) return (cp + red) / ((y / f) * w + 1) - ai;
  const v = 1 + y / f;
  return red * Math.pow(v, -(c.n - 1 + w)) + cp * ksum((cb) => { for (let k = 0; k < c.n; k++) cb(Math.pow(v, -(k + w))); }) - ai;
}
fin('PRICE', 'settlement, maturity, rate, yld, redemption, frequency, [basis]', 'Returns the price per $100 face value of a security that pays periodic interest', (s, m, r, y, red, f, b) => {
  const a = day(s), z = day(m), rt = numT(r), yl = numT(y), rd = numT(red), fr = freqOf(f), basis = basisOf(b);
  need(a < z && rt >= 0 && yl >= 0 && rd > 0);
  return price(coupons(a, z, fr, basis), rt, yl, rd, fr);
});
fin('YIELD', 'settlement, maturity, rate, pr, redemption, frequency, [basis]', 'Returns the yield on a security that pays periodic interest', (s, m, r, p, red, f, b) => {
  const a = day(s), z = day(m), rt = numT(r), pr = numT(p), rd = numT(red), fr = freqOf(f), basis = basisOf(b);
  need(a < z && rt >= 0 && pr > 0 && rd > 0);
  const c = coupons(a, z, fr, basis);
  if (c.n === 1) { const ai = (c.A / c.E) * (rt / fr), d = pr / 100 + ai; return ((rd / 100 + rt / fr - d) / d) * ((fr * c.E) / c.DSC); }
  return solve((y) => price(c, rt, y, rd, fr) - pr, rt || 0.05, -fr);
});
const duration = (s: Scalar, m: Scalar, r: Scalar, y: Scalar, f: Scalar, b: Scalar): [number, number] => {
  const a = day(s), z = day(m), rt = numT(r), yl = numT(y), fr = freqOf(f), basis = basisOf(b);
  need(a < z && rt >= 0 && yl >= 0);
  const c = coupons(a, z, fr, basis), w = c.DSC / c.E, v = 1 + yl / fr, cp = (100 * rt) / fr;
  let p = 0, t = 0;
  for (let k = 0; k < c.n; k++) { const e = k + w, pv = (cp + (k === c.n - 1 ? 100 : 0)) * Math.pow(v, -e); p += pv; t += e * pv; }
  return [t / p / fr, v];
};
fin('DURATION', 'settlement, maturity, coupon, yld, frequency, [basis]', 'Returns the annual (Macaulay) duration of a security with periodic interest payments', (s, m, r, y, f, b) => duration(s, m, r, y, f, b)[0]);
fin('MDURATION', 'settlement, maturity, coupon, yld, frequency, [basis]', 'Returns the modified Macaulay duration for a security with an assumed par value of $100', (s, m, r, y, f, b) => { const [d, v] = duration(s, m, r, y, f, b); return d / v; });

// ---- odd first and last periods --------------------------------------------------------------------------------
/** Sum over quasi-coupon periods of (days of [from, to] in the period) / (length of the period). */
function quasi(anchor: number, from: number, to: number, f: number, basis: number): number {
  const step = 12 / f;
  let k = 0, s = 0;
  while (shiftMonths(anchor, k * step) > from) k--;
  while (shiftMonths(anchor, (k + 1) * step) <= from) k++;
  for (; ; k++) {
    const a = shiftMonths(anchor, k * step), b = shiftMonths(anchor, (k + 1) * step);
    if (a >= to) return s;
    s += from <= a && to >= b ? 1 : between(Math.max(a, from), Math.min(b, to), basis) / period(a, b, f, basis);
  }
}
interface OddFirst { first: number; accrued: number; t1: number; n: number }
function oddFirst(s: number, m: number, is: number, fc: number, f: number, basis: number): OddFirst {
  const step = 12 / f;
  let k = 0;
  while (shiftMonths(fc, k * step) > s) k--;
  const a = shiftMonths(fc, k * step), b = shiftMonths(fc, (k + 1) * step), E = period(a, b, f, basis);
  const dsc = basis === 0 || basis === 4 ? E - between(a, s, basis) : b - s;
  return { first: quasi(fc, is, fc, f, basis), accrued: quasi(fc, is, s, f, basis), t1: -k - 1 + dsc / E, n: coupons(fc, m, f, basis).n };
}
const oddFirstPrice = (o: OddFirst, r: number, y: number, red: number, f: number) => {
  const cp = (100 * r) / f, v = 1 + y / f;
  return red * Math.pow(v, -(o.n + o.t1)) + cp * (o.first * Math.pow(v, -o.t1) + ksum((cb) => { for (let k = 1; k <= o.n; k++) cb(Math.pow(v, -(k + o.t1))); }) - o.accrued);
};
const oddf = (a: Scalar[]) => {
  const s = day(a[0]), m = day(a[1]), is = day(a[2]), fc = day(a[3]), r = numT(a[4]), p = numT(a[5]), red = numT(a[6]), f = freqOf(a[7]), basis = basisOf(a[8]);
  need(m > fc && fc > s && s > is && r >= 0 && p >= 0 && red > 0);
  return { o: oddFirst(s, m, is, fc, f, basis), r, p, red, f };
};
fin('ODDFPRICE', 'settlement, maturity, issue, first_coupon, rate, yld, redemption, frequency, [basis]', 'Returns the price per $100 face value of a security with an odd first period', (...a) => { const { o, r, p, red, f } = oddf(a); return oddFirstPrice(o, r, p, red, f); });
fin('ODDFYIELD', 'settlement, maturity, issue, first_coupon, rate, pr, redemption, frequency, [basis]', 'Returns the yield of a security with an odd first period', (...a) => { const { o, r, p, red, f } = oddf(a); need(p > 0); return solve((y) => oddFirstPrice(o, r, y, red, f) - p, r || 0.05, -f); });
const oddl = (a: Scalar[]) => {
  const s = day(a[0]), m = day(a[1]), li = day(a[2]), r = numT(a[3]), p = numT(a[4]), red = numT(a[5]), f = freqOf(a[6]), basis = basisOf(a[7]);
  need(m > s && s > li && r >= 0 && p >= 0 && red > 0);
  const dc = quasi(li, li, m, f, basis), ac = quasi(li, li, s, f, basis);
  return { dc, ac, ds: dc - ac, cp: (100 * r) / f, p, red, f };
};
fin('ODDLPRICE', 'settlement, maturity, last_interest, rate, yld, redemption, frequency, [basis]', 'Returns the price per $100 face value of a security with an odd last period', (...a) => { const o = oddl(a); return (o.red + o.dc * o.cp) / ((o.ds * o.p) / o.f + 1) - o.ac * o.cp; });
fin('ODDLYIELD', 'settlement, maturity, last_interest, rate, pr, redemption, frequency, [basis]', 'Returns the yield of a security with an odd last period', (...a) => { const o = oddl(a), d = o.p + o.ac * o.cp; need(o.p > 0); return ((o.red + o.dc * o.cp - d) / d) * (o.f / o.ds); });

// ---- accrued interest, discounted and at-maturity securities ---------------------------------------------------
fin('ACCRINT', 'issue, first_interest, settlement, rate, par, frequency, [basis], [calc_method]', 'Returns the accrued interest for a security that pays periodic interest', (i, fi, s, r, p, f, b, c) => {
  const is = day(i), first = day(fi), st = day(s), rt = numT(r), par = p === null ? 1000 : numT(p), fr = freqOf(f), basis = basisOf(b), all = c === undefined || c === null || bool(c);
  need(rt > 0 && par > 0 && is < st);
  return ((par * rt) / fr) * quasi(first, all || st <= first ? is : first, st, fr, basis);
});
fin('ACCRINTM', 'issue, settlement, rate, [par], [basis]', 'Returns the accrued interest for a security that pays interest at maturity', (i, s, r, p, b) => { const is = day(i), st = day(s), rt = numT(r), par = p === undefined || p === null ? 1000 : numT(p), basis = basisOf(b); need(rt > 0 && par > 0 && is < st); return par * rt * yearfrac(is, st, basis); });
/** Year fraction from settlement to maturity plus two positive amounts. */
const simple = (s: Scalar, m: Scalar, x: Scalar, y: Scalar, b: Scalar | undefined): [number, number, number] => { const a = day(s), z = day(m), p = numT(x), q = numT(y), basis = basisOf(b); need(a < z && p > 0 && q > 0); return [yearfrac(a, z, basis), p, q]; };
fin('DISC', 'settlement, maturity, pr, redemption, [basis]', 'Returns the discount rate for a security', (s, m, p, r, b) => { const [t, pr, red] = simple(s, m, p, r, b); return (red - pr) / red / t; });
fin('INTRATE', 'settlement, maturity, investment, redemption, [basis]', 'Returns the interest rate for a fully invested security', (s, m, i, r, b) => { const [t, iv, red] = simple(s, m, i, r, b); return (red - iv) / iv / t; });
fin('RECEIVED', 'settlement, maturity, investment, discount, [basis]', 'Returns the amount received at maturity for a fully invested security', (s, m, i, d, b) => { const [t, iv, di] = simple(s, m, i, d, b); need(di * t < 1); return iv / (1 - di * t); });
fin('PRICEDISC', 'settlement, maturity, discount, redemption, [basis]', 'Returns the price per $100 face value of a discounted security', (s, m, d, r, b) => { const [t, di, red] = simple(s, m, d, r, b); return red - di * red * t; });
fin('YIELDDISC', 'settlement, maturity, pr, redemption, [basis]', 'Returns the annual yield for a discounted security such as a Treasury bill', (s, m, p, r, b) => { const [t, pr, red] = simple(s, m, p, r, b); return (red / pr - 1) / t; });
const atMaturity = (s: Scalar, m: Scalar, i: Scalar, r: Scalar, x: Scalar, b: Scalar | undefined) => { const a = day(s), z = day(m), is = day(i), rate = numT(r), v = numT(x), basis = basisOf(b); need(a < z && is <= a && rate >= 0 && v >= 0); return { dim: yearfrac(is, z, basis), dsm: yearfrac(a, z, basis), acc: yearfrac(is, a, basis), rate, v }; };
fin('PRICEMAT', 'settlement, maturity, issue, rate, yld, [basis]', 'Returns the price per $100 face value of a security that pays interest at maturity', (s, m, i, r, y, b) => { const o = atMaturity(s, m, i, r, y, b); return 100 * ((1 + o.dim * o.rate) / (1 + o.dsm * o.v) - o.acc * o.rate); });
fin('YIELDMAT', 'settlement, maturity, issue, rate, pr, [basis]', 'Returns the annual yield of a security that pays interest at maturity', (s, m, i, r, p, b) => { const o = atMaturity(s, m, i, r, p, b); need(o.v > 0); return ((1 + o.dim * o.rate) / (o.v / 100 + o.acc * o.rate) - 1) / o.dsm; });
const tbill = (s: Scalar, m: Scalar, x: Scalar): [number, number] => { const a = day(s), z = day(m), v = numT(x), p = serialToParts(a); need(a < z && v > 0 && z <= ymdToSerial(p.y + 1, p.m, p.d)); return [z - a, v]; };
fin('TBILLEQ', 'settlement, maturity, discount', 'Returns the bond-equivalent yield for a Treasury bill', (s, m, x) => {
  const [n, d] = tbill(s, m, x);
  if (n <= 182) { need(360 - d * n > 0); return (365 * d) / (360 - d * n); }
  const p = 1 - (d * n) / 360, t = n / (n === 366 ? 366 : 365);
  need(p > 0);
  return (-2 * t + 2 * Math.sqrt(t * t - (2 * t - 1) * (1 - 1 / p))) / (2 * t - 1);
});
fin('TBILLPRICE', 'settlement, maturity, discount', 'Returns the price per $100 face value for a Treasury bill', (s, m, x) => { const [n, d] = tbill(s, m, x), p = 100 * (1 - (d * n) / 360); need(p >= 0); return p; });
fin('TBILLYIELD', 'settlement, maturity, pr', 'Returns the yield for a Treasury bill', (s, m, x) => { const [n, p] = tbill(s, m, x); return ((100 - p) / p) * (360 / n); });

// ---- annuities -------------------------------------------------------------------------------------------------
/** (1 + r)^n - 1 */
const growth = (r: number, n: number) => (r > -1 ? Math.expm1(n * Math.log1p(r)) : Math.pow(1 + r, n) - 1);
const due = (t: Scalar | undefined) => (t !== undefined && num(t) !== 0 ? 1 : 0);
/** Value of an annuity of 1 per period. */
const annuity = (r: number, n: number, t: number) => (r === 0 ? n : (growth(r, n) / r) * (1 + r * t));
const fv = (r: number, n: number, p: number, pv: number, t: number) => -(pv * (1 + growth(r, n)) + p * annuity(r, n, t));
const pmt = (r: number, n: number, pv: number, f: number, t: number) => { need(n !== 0); return -(pv * (1 + growth(r, n)) + f) / annuity(r, n, t); };
const ipmt = (r: number, per: number, n: number, pv: number, f: number, t: number) => {
  if (t && per === 1) return 0;
  const p = pmt(r, n, pv, f, t);
  return t ? (fv(r, per - 2, p, pv, 1) - p) * r : fv(r, per - 1, p, pv, 0) * r;
};
fin('FV', 'rate, nper, pmt, [pv], [type]', 'Returns the future value of an investment', (r, n, p, pv, t) => fv(num(r), num(n), num(p), or(pv, 0), due(t)));
fin('PV', 'rate, nper, pmt, [fv], [type]', 'Returns the present value of an investment', (r, n, p, f, t) => { const i = num(r), k = num(n), g = 1 + growth(i, k); if (g === 0) throw ERR.DIV0; return -(or(f, 0) + num(p) * annuity(i, k, due(t))) / g; });
fin('PMT', 'rate, nper, pv, [fv], [type]', 'Returns the periodic payment for an annuity', (r, n, pv, f, t) => pmt(num(r), num(n), num(pv), or(f, 0), due(t)));
fin('IPMT', 'rate, per, nper, pv, [fv], [type]', 'Returns the interest payment for an investment for a given period', (r, k, n, pv, f, t) => { const per = num(k), m = num(n); need(per >= 1 && per < m + 1); return ipmt(num(r), per, m, num(pv), or(f, 0), due(t)); });
fin('PPMT', 'rate, per, nper, pv, [fv], [type]', 'Returns the payment on the principal for an investment for a given period', (r, k, n, pv, f, t) => { const i = num(r), per = num(k), m = num(n), p = num(pv), v = or(f, 0), d = due(t); need(per >= 1 && per < m + 1); return pmt(i, m, p, v, d) - ipmt(i, per, m, p, v, d); });
fin('ISPMT', 'rate, per, nper, pv', 'Returns the interest paid during a period of an investment with equal principal payments', (r, k, n, pv) => { const m = num(n); if (m === 0) throw ERR.DIV0; return num(pv) * num(r) * (num(k) / m - 1); });
fin('NPER', 'rate, pmt, pv, [fv], [type]', 'Returns the number of periods for an investment', (r, p, pv, f, t) => {
  const i = num(r), a = num(p), v = num(pv), z = or(f, 0);
  if (i === 0) { need(a !== 0); return -(v + z) / a; }
  need(i > -1);
  const q = a * (1 + i * due(t)), x = q - z * i, y = q + v * i;
  need(x / y > 0);
  return Math.log(x / y) / Math.log1p(i);
});
fin('RATE', 'nper, pmt, pv, [fv], [type], [guess]', 'Returns the interest rate per period of an annuity', (n, p, pv, f, t, g) => {
  const k = num(n), a = num(p), v = num(pv), z = or(f, 0), d = due(t);
  need(k > 0);
  const h = (r: number) => (r === 0 ? v + z + a * k : (fv(r, k, a, v, d) - z) * -1 * (r > 0 ? Math.exp(-k * Math.log1p(r)) : 1));
  need(Math.sign(a) !== Math.sign(v) || Math.sign(z) !== Math.sign(v) || v === 0);
  if (Math.abs(h(0)) <= 1e-13 * Math.max(Math.abs(v), Math.abs(z), Math.abs(a * k))) return 0;
  const r = solve(h, or(g, 0.1), -1);
  return Math.abs(r) < 1e-14 ? 0 : r;
});
const cum = (principal: boolean) => (r: Scalar, n: Scalar, p: Scalar, s: Scalar, e: Scalar, t: Scalar) => {
  const i = numT(r), k = numT(n), pv = numT(p), a = intT(s), z = intT(e), d = numT(t);
  need(i > 0 && k > 0 && pv > 0 && a >= 1 && z >= a && z <= k && (d === 0 || d === 1));
  const pay = pmt(i, k, pv, 0, d);
  return ksum((cb) => { for (let q = a; q <= z; q++) { const x = ipmt(i, q, k, pv, 0, d); cb(principal ? pay - x : x); } });
};
fin('CUMIPMT', 'rate, nper, pv, start_period, end_period, type', 'Returns the cumulative interest paid between two periods', cum(false));
fin('CUMPRINC', 'rate, nper, pv, start_period, end_period, type', 'Returns the cumulative principal paid on a loan between two periods', cum(true));
fin('EFFECT', 'nominal_rate, npery', 'Returns the effective annual interest rate', (r, n) => { const a = numT(r), k = intT(n); need(a > 0 && k >= 1); return growth(a / k, k); });
fin('NOMINAL', 'effect_rate, npery', 'Returns the annual nominal interest rate', (r, n) => { const a = numT(r), k = intT(n); need(a > 0 && k >= 1); return k * Math.expm1(Math.log1p(a) / k); });
fin('PDURATION', 'rate, pv, fv', 'Returns the number of periods required by an investment to reach a specified value', (r, p, f) => { const i = num(r), a = num(p), b = num(f); need(i > 0 && a > 0 && b > 0); return Math.log(b / a) / Math.log1p(i); });
fin('RRI', 'nper, pv, fv', 'Returns an equivalent interest rate for the growth of an investment', (n, p, f) => { const k = num(n), a = num(p), b = num(f); need(k > 0 && a !== 0 && b / a >= 0); return Math.pow(b / a, 1 / k) - 1; });
def('FVSCHEDULE', 'Financial', 'principal, schedule', 'Returns the future value of an initial principal after applying a series of compound interest rates', 'sa', ([p, s]) => {
  let v = numT(p);
  eachValue([s], (x) => { if (x instanceof CellError) throw x; if (typeof x === 'string' || typeof x === 'boolean') throw ERR.VALUE; v *= 1 + (x ?? 0); });
  return finite(v);
});
fin('DOLLARDE', 'fractional_dollar, fraction', 'Converts a dollar price expressed as a fraction into a decimal number', (d, f) => { const x = numT(d), k = intT(f); need(k >= 0); if (k === 0) throw ERR.DIV0; const w = Math.trunc(x); return w + ((x - w) * Math.pow(10, Math.ceil(Math.log10(k)))) / k; });
fin('DOLLARFR', 'decimal_dollar, fraction', 'Converts a dollar price expressed as a decimal number into a fraction', (d, f) => { const x = numT(d), k = intT(f); need(k >= 0); if (k === 0) throw ERR.DIV0; const w = Math.trunc(x); return w + ((x - w) * k) / Math.pow(10, Math.ceil(Math.log10(k))); });

// ---- cash flows ------------------------------------------------------------------------------------------------
const npv = (r: number, v: number[]) => { let d = 1; return ksum((cb) => { for (const x of v) { d *= 1 + r; cb(x / d); } }); };
def('NPV', 'Financial', 'rate, value1, [value2], ...', 'Returns the net present value of an investment based on periodic cash flows and a discount rate', 'sa', ([r, ...v]) => { const i = num(r); if (i === -1) throw ERR.DIV0; return finite(npv(i, numbers(v))); });
const signs = (v: number[]) => v.some((x) => x > 0) && v.some((x) => x < 0);
def('IRR', 'Financial', 'values, [guess]', 'Returns the internal rate of return for a series of cash flows', 'as', ([v, g]) => {
  const c = numbers([v]), guess = or(g, 0.1);
  need(signs(c) && guess > -1);
  const f = (r: number) => { const q = 1 / (1 + r); let s = 0; for (let i = c.length - 1; i >= 0; i--) s = s * q + c[i]; return s; };
  const r = solve(f, guess, -1);
  return Math.abs(r) < 1e-14 ? 0 : r;
});
def('MIRR', 'Financial', 'values, finance_rate, reinvest_rate', 'Returns the internal rate of return where positive and negative cash flows are financed at different rates', 'ass', ([v, a, b]) => {
  const c = numbers([v]), fr = num(a), rr = num(b), n = c.length;
  if (!signs(c) || fr === -1 || rr === -1) throw ERR.DIV0;
  const pos = npv(rr, c.map((x) => Math.max(x, 0))), neg = npv(fr, c.map((x) => Math.min(x, 0)));
  return finite(Math.pow((-pos * Math.pow(1 + rr, n)) / (neg * (1 + fr)), 1 / (n - 1)) - 1);
});
/** Values and day offsets for XNPV and XIRR. */
function flows(v: Value, d: Value): { c: number[]; t: number[] } {
  const list = (x: Value) => { const out: number[] = []; eachValue([x], (y) => { if (y instanceof CellError) throw y; if (typeof y !== 'number') throw ERR.VALUE; out.push(y); }); return out; };
  const c = list(v), t = list(d).map(Math.floor);
  need(c.length === t.length && c.length > 0 && t.every((x) => x >= t[0] && x >= 0));
  return { c, t: t.map((x) => (x - t[0]) / 365) };
}
const xnpv = (r: number, c: number[], t: number[]) => ksum((cb) => { for (let i = 0; i < c.length; i++) cb(c[i] * Math.pow(1 + r, -t[i])); });
def('XNPV', 'Financial', 'rate, values, dates', 'Returns the net present value for a schedule of cash flows that is not necessarily periodic', 'saa', ([r, v, d]) => { const i = numT(r), { c, t } = flows(v, d); need(i >= 0); return finite(xnpv(i, c, t)); });
def('XIRR', 'Financial', 'values, dates, [guess]', 'Returns the internal rate of return for a schedule of cash flows that is not necessarily periodic', 'aas', ([v, d, g]) => {
  const { c, t } = flows(v, d), guess = g === undefined || g === null ? 0.1 : numT(g);
  need(signs(c) && guess > -1);
  const r = solve((x) => xnpv(x, c, t), guess, -1);
  return Math.abs(r) < 1e-14 ? 0 : r;
});

// ---- depreciation ----------------------------------------------------------------------------------------------
fin('SLN', 'cost, salvage, life', 'Returns the straight-line depreciation of an asset for one period', (c, s, l) => { const n = num(l); if (n === 0) throw ERR.DIV0; return (num(c) - num(s)) / n; });
fin('SYD', 'cost, salvage, life, per', "Returns the sum-of-years' digits depreciation of an asset for a specified period", (c, s, l, p) => { const n = num(l), k = num(p); need(num(s) >= 0 && n > 0 && k > 0 && k <= n); return ((num(c) - num(s)) * (n - k + 1) * 2) / (n * (n + 1)); });
fin('DB', 'cost, salvage, life, period, [month]', 'Returns the depreciation of an asset for a period using the fixed-declining balance method', (c, s, l, p, m) => {
  const cost = num(c), sal = num(s), life = int(l), per = int(p), mon = m === undefined || m === null ? 12 : int(m);
  need(cost >= 0 && sal >= 0 && life > 0 && per > 0 && mon >= 1 && mon <= 12 && per <= life + (mon < 12 ? 1 : 0));
  if (cost === 0) return 0;
  const r = roundTo(1 - Math.pow(sal / cost, 1 / life), 3);
  let total = (cost * r * mon) / 12, d = total;
  for (let k = 2; k <= per; k++) { d = k === life + 1 ? ((cost - total) * r * (12 - mon)) / 12 : (cost - total) * r; total += d; }
  return d;
});
fin('DDB', 'cost, salvage, life, period, [factor]', 'Returns the depreciation of an asset for a period using the double-declining balance method', (c, s, l, p, f) => {
  const cost = num(c), sal = num(s), life = num(l), per = num(p), k = f === undefined || f === null ? 2 : num(f);
  need(cost >= 0 && sal >= 0 && life > 0 && per > 0 && k > 0 && per <= life);
  const r = Math.min(1, k / life), old = r === 1 ? (per === 1 ? cost : 0) : cost * Math.pow(1 - r, per - 1), now = r === 1 ? 0 : cost * Math.pow(1 - r, per);
  return Math.max(0, now < sal ? old - sal : old - now);
});
fin('VDB', 'cost, salvage, life, start_period, end_period, [factor], [no_switch]', 'Returns the depreciation of an asset for any period using the declining balance method', (c, s, l, a, z, f, sw) => {
  const cost = num(c), sal = num(s), life = num(l), from = num(a), to = num(z), k = f === undefined || f === null ? 2 : num(f), stay = sw !== undefined && bool(sw);
  need(cost >= 0 && sal >= 0 && life > 0 && from >= 0 && to >= from && to <= life && k >= 0);
  let book = cost, sum = 0, line = false;
  for (let i = 0; i < to; i++) {
    const rest = Math.max(0, book - sal);
    let d = Math.min(rest, book * Math.min(1, k / life));
    if (!stay) { const sl = life - i <= 1 ? rest : rest / (life - i); if (line || sl > d) { line = true; d = sl; } }
    sum += d * Math.max(0, Math.min(to, i + 1) - Math.max(from, i));
    book -= d;
  }
  return sum;
});
const amor = (c: Scalar, d: Scalar, f: Scalar, s: Scalar, p: Scalar, r: Scalar, b: Scalar | undefined) => { const cost = numT(c), a = day(d), z = day(f), sal = numT(s), per = intT(p), rate = numT(r), basis = basisOf(b); need(a <= z && rate > 0 && per >= 0 && sal >= 0 && cost >= sal && basis !== 2); return { cost, sal, per, rate, part: yearfrac(a, z, basis) }; };
const AMOR = 'cost, date_purchased, first_period, salvage, period, rate, [basis]';
fin('AMORDEGRC', AMOR, 'Returns the depreciation for each accounting period by using a depreciation coefficient (French system)', (c, d, f, s, p, r, b) => {
  const o = amor(c, d, f, s, p, r, b), life = 1 / o.rate;
  need(life >= 3 && !(life > 4 && life < 5));
  const rate = o.rate * (life < 5 ? 1.5 : life <= 6 ? 2 : 2.5);
  let cost = o.cost, x = roundTo(o.part * rate * cost, 0);
  cost -= x;
  let rest = cost - o.sal;
  for (let n = 0; n < o.per; n++) {
    x = roundTo(rate * cost, 0);
    rest -= x;
    if (rest < 0) return o.per - n <= 1 ? roundTo(cost * 0.5, 0) : 0;
    cost -= x;
  }
  return x;
});
fin('AMORLINC', AMOR, 'Returns the depreciation for each accounting period (French linear system)', (c, d, f, s, p, r, b) => {
  const o = amor(c, d, f, s, p, r, b), one = o.cost * o.rate, delta = o.cost - o.sal, first = o.part * one, full = Math.trunc((delta - first) / one);
  return o.per === 0 ? Math.min(first, delta) : o.per <= full ? one : o.per === full + 1 ? delta - one * full - first : 0;
});
