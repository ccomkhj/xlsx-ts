import { CellError, ERR } from '../../errors.js';
import { eachValue, finite, numToText, str } from '../coerce.js';
import { alias, def } from '../registry.js';
import type { Scalar, Value } from '../values.js';
import { intT, numT } from './math.js';
import * as sp from './special.js';

const eng = (name: string, sig: string, desc: string, f: (...a: Scalar[]) => Scalar) => def(name, 'Engineering', sig, desc, 's', (a) => { const r = f(...a); return typeof r === 'number' ? finite(r) : r; });

// ---- number bases ----------------------------------------------------------------------------------------------
const NAMES: Record<number, [string, string]> = { 2: ['BIN', 'binary'], 8: ['OCT', 'octal'], 10: ['DEC', 'decimal'], 16: ['HEX', 'hexadecimal'] };
/** Values of 10-digit two's complement text: 2^10, 2^30 and 2^40 states. */
const STATES: Record<number, number> = { 2: 2 ** 10, 8: 2 ** 30, 16: 2 ** 40 };
function readBase(v: Scalar, base: number): number {
  if (typeof v === 'boolean') throw ERR.VALUE;
  if (base === 10) return Math.trunc(numT(v));
  const s = str(v).trim();
  if (s.length > 10 || !(base === 2 ? /^[01]*$/ : base === 8 ? /^[0-7]*$/ : /^[0-9a-f]*$/i).test(s)) throw ERR.NUM;
  const n = s === '' ? 0 : parseInt(s, base);
  return n >= STATES[base] / 2 ? n - STATES[base] : n;
}
function writeBase(n: number, base: number, places: Scalar | undefined): Scalar {
  if (base === 10) return n;
  const half = STATES[base] / 2;
  if (n < -half || n >= half) throw ERR.NUM;
  const s = (n < 0 ? n + STATES[base] : n).toString(base).toUpperCase();
  if (places === undefined || places === null) return s;
  const p = intT(places);
  if (p < 1 || p > 10) throw ERR.NUM;
  if (n < 0) return s;
  if (s.length > p) throw ERR.NUM;
  return s.padStart(p, '0');
}
for (const from of [2, 8, 10, 16]) for (const to of [2, 8, 10, 16]) {
  if (from === to) continue;
  eng(`${NAMES[from][0]}2${NAMES[to][0]}`, to === 10 ? 'number' : 'number, [places]', `Converts a ${NAMES[from][1]} number to ${NAMES[to][1]}`, (v, p) => writeBase(readBase(v, from), to, p));
}

// ---- bitwise ---------------------------------------------------------------------------------------------------
const B48 = 2 ** 48, B24 = 2 ** 24;
const word = (v: Scalar) => { const n = numT(v); if (n < 0 || n >= B48 || !Number.isInteger(n)) throw ERR.NUM; return n; };
const bits = (name: string, desc: string, f: (a: number, b: number) => number) => eng(name, 'number1, number2', desc, (x, y) => { const a = word(x), b = word(y); return f(Math.floor(a / B24), Math.floor(b / B24)) * B24 + f(a % B24, b % B24); });
bits('BITAND', "Returns a bitwise 'And' of two numbers", (a, b) => a & b);
bits('BITOR', "Returns a bitwise 'Or' of two numbers", (a, b) => a | b);
bits('BITXOR', "Returns a bitwise 'Exclusive Or' of two numbers", (a, b) => a ^ b);
const shiftBits = (v: Scalar, by: Scalar, dir: 1 | -1) => { const n = word(v), s = intT(by) * dir; if (Math.abs(s) > 53) throw ERR.NUM; const r = Math.floor(n * 2 ** s); if (r >= B48) throw ERR.NUM; return r; };
eng('BITLSHIFT', 'number, shift_amount', 'Returns a number shifted left by a number of bits', (n, s) => shiftBits(n, s, 1));
eng('BITRSHIFT', 'number, shift_amount', 'Returns a number shifted right by a number of bits', (n, s) => shiftBits(n, s, -1));

// ---- comparison, error function, Bessel ------------------------------------------------------------------------
eng('DELTA', 'number1, [number2]', 'Tests whether two numbers are equal', (a, b) => +(numT(a) === numT(b)));
eng('GESTEP', 'number, [step]', 'Tests whether a number is greater than or equal to a threshold', (a, b) => +(numT(a) >= numT(b)));
eng('ERF', 'lower_limit, [upper_limit]', 'Returns the error function integrated between limits', (a, b) => {
  const lo = numT(a);
  if (b === undefined || b === null) return sp.erf(lo);
  const hi = numT(b);
  return lo > 0.5 && hi > 0.5 ? sp.erfc(lo) - sp.erfc(hi) : lo < -0.5 && hi < -0.5 ? sp.erfc(-hi) - sp.erfc(-lo) : sp.erf(hi) - sp.erf(lo);
});
eng('ERF.PRECISE', 'x', 'Returns the error function integrated from 0 to x', (x) => sp.erf(numT(x)));
eng('ERFC', 'x', 'Returns the complementary error function integrated from x to infinity', (x) => sp.erfc(numT(x)));
alias('ERFC.PRECISE', 'ERFC', 'Engineering');
const bessel = (name: string, desc: string, f: (n: number, x: number) => number, positive: boolean) => eng(name, 'x, n', desc, (a, b) => {
  const x = numT(a), n = intT(b);
  if (n < 0 || (positive && x <= 0) || n > 1e6 || Math.abs(x) > 1e8) throw ERR.NUM;
  return f(n, x);
});
bessel('BESSELI', 'Returns the modified Bessel function In(x)', sp.besselI, false);
bessel('BESSELJ', 'Returns the Bessel function Jn(x)', sp.besselJ, false);
bessel('BESSELK', 'Returns the modified Bessel function Kn(x)', sp.besselK, true);
bessel('BESSELY', 'Returns the Bessel function Yn(x)', sp.besselY, true);

// ---- complex numbers -------------------------------------------------------------------------------------------
interface Cx { re: number; im: number; u: string }
const NUMBER = '(?:\\d+\\.?\\d*|\\.\\d+)(?:[eE][+-]?\\d+)?';
const COMPLEX = new RegExp(`^(?:([+-]?${NUMBER})(?![ij\\d.]))?(?:([+-]?(?:${NUMBER})?)([ij]))?$`);
function parseCx(v: Scalar): Cx {
  if (typeof v === 'number') return { re: v, im: 0, u: '' };
  if (typeof v === 'boolean') throw ERR.VALUE;
  const s = str(v).trim();
  if (s === '') return { re: 0, im: 0, u: '' };
  const m = COMPLEX.exec(s);
  if (!m || (m[1] !== undefined && m[3] && !/^[+-]/.test(m[2]))) throw ERR.NUM;
  const im = m[3] ? (/^[+-]?$/.test(m[2]) ? +(m[2] + '1') : +m[2]) : 0, re = m[1] === undefined ? 0 : +m[1];
  if (!Number.isFinite(re) || !Number.isFinite(im)) throw ERR.NUM;
  return { re, im, u: m[3] ?? '' };
}
function showCx(re: number, im: number, u = 'i'): string {
  finite(re); finite(im);
  const a = numToText(re), b = numToText(im), i = b === '1' ? '' : b === '-1' ? '-' : b;
  if (b === '0') return a;
  return (a === '0' ? '' : a + (b[0] === '-' ? '' : '+')) + i + (u || 'i');
}
type C2 = [number, number];
const mul = (a: C2, b: C2): C2 => [a[0] * b[0] - a[1] * b[1], a[0] * b[1] + a[1] * b[0]];
const quo = (a: C2, b: C2): C2 => {
  if (b[0] === 0 && b[1] === 0) throw ERR.NUM;
  if (Math.abs(b[0]) >= Math.abs(b[1])) { const r = b[1] / b[0], d = b[0] + b[1] * r; return [(a[0] + a[1] * r) / d, (a[1] - a[0] * r) / d]; }
  const r = b[0] / b[1], d = b[0] * r + b[1];
  return [(a[0] * r + a[1]) / d, (a[1] * r - a[0]) / d];
};
const cos = (x: number, y: number): C2 => [Math.cos(x) * Math.cosh(y), -Math.sin(x) * Math.sinh(y)];
const sin = (x: number, y: number): C2 => [Math.sin(x) * Math.cosh(y), Math.cos(x) * Math.sinh(y)];
const cosh = (x: number, y: number): C2 => [Math.cosh(x) * Math.cos(y), Math.sinh(x) * Math.sin(y)];
const sinh = (x: number, y: number): C2 => [Math.sinh(x) * Math.cos(y), Math.cosh(x) * Math.sin(y)];
const ln = (x: number, y: number): C2 => { if (x === 0 && y === 0) throw ERR.NUM; return [Math.log(Math.hypot(x, y)), Math.atan2(y, x)]; };
const sqrt = (x: number, y: number): C2 => {
  if (x === 0 && y === 0) return [0, 0];
  const r = Math.hypot(x, y), t = Math.sqrt((r + Math.abs(x)) / 2), o = Math.abs(y) / (2 * t);
  return x >= 0 ? [t, y < 0 ? -o : o] : [o, y < 0 ? -t : t];
};
const tan = (x: number, y: number): C2 => { if (Math.abs(y) > 300) return [0, Math.sign(y)]; const d = Math.cos(x) ** 2 + Math.sinh(y) ** 2; return [(Math.sin(x) * Math.cos(x)) / d, (Math.sinh(y) * Math.cosh(y)) / d]; };
const ONE: C2 = [1, 0];
eng('COMPLEX', 'real_num, i_num, [suffix]', 'Converts real and imaginary coefficients into a complex number', (a, b, s) => { const u = s === undefined || s === null || s === '' ? 'i' : str(s); if (u !== 'i' && u !== 'j') throw ERR.VALUE; return showCx(numT(a), numT(b), u); });
const real = (name: string, desc: string, f: (z: Cx) => number) => eng(name, 'inumber', desc, (v) => f(parseCx(v)));
real('IMABS', 'Returns the absolute value (modulus) of a complex number', (z) => Math.hypot(z.re, z.im));
real('IMAGINARY', 'Returns the imaginary coefficient of a complex number', (z) => z.im);
real('IMARGUMENT', 'Returns the argument theta, an angle expressed in radians', (z) => { if (z.re === 0 && z.im === 0) throw ERR.DIV0; return Math.atan2(z.im, z.re); });
real('IMREAL', 'Returns the real coefficient of a complex number', (z) => z.re);
const im1 = (name: string, desc: string, f: (x: number, y: number) => C2) => eng(name, 'inumber', desc, (v) => { const z = parseCx(v), [a, b] = f(z.re, z.im); return showCx(a, b, z.u); });
im1('IMCONJUGATE', 'Returns the complex conjugate of a complex number', (x, y) => [x, -y]);
im1('IMCOS', 'Returns the cosine of a complex number', cos);
im1('IMCOSH', 'Returns the hyperbolic cosine of a complex number', cosh);
im1('IMCOT', 'Returns the cotangent of a complex number', (x, y) => { if (x === 0 && y === 0) throw ERR.NUM; if (Math.abs(y) > 300) return [0, -Math.sign(y)]; const d = Math.sin(x) ** 2 + Math.sinh(y) ** 2; return [(Math.sin(x) * Math.cos(x)) / d, (-Math.sinh(y) * Math.cosh(y)) / d]; });
im1('IMCSC', 'Returns the cosecant of a complex number', (x, y) => quo(ONE, sin(x, y)));
im1('IMCSCH', 'Returns the hyperbolic cosecant of a complex number', (x, y) => quo(ONE, sinh(x, y)));
im1('IMEXP', 'Returns the exponential of a complex number', (x, y) => [Math.exp(x) * Math.cos(y), Math.exp(x) * Math.sin(y)]);
im1('IMLN', 'Returns the natural logarithm of a complex number', ln);
im1('IMLOG10', 'Returns the base-10 logarithm of a complex number', (x, y) => { const [a, b] = ln(x, y); return [Math.log10(Math.hypot(x, y)) || a * Math.LOG10E, b * Math.LOG10E]; });
im1('IMLOG2', 'Returns the base-2 logarithm of a complex number', (x, y) => { const [a, b] = ln(x, y); return [Math.log2(Math.hypot(x, y)) || a * Math.LOG2E, b * Math.LOG2E]; });
im1('IMSEC', 'Returns the secant of a complex number', (x, y) => quo(ONE, cos(x, y)));
im1('IMSECH', 'Returns the hyperbolic secant of a complex number', (x, y) => quo(ONE, cosh(x, y)));
im1('IMSIN', 'Returns the sine of a complex number', sin);
im1('IMSINH', 'Returns the hyperbolic sine of a complex number', sinh);
im1('IMSQRT', 'Returns the square root of a complex number', sqrt);
im1('IMTAN', 'Returns the tangent of a complex number', tan);
eng('IMPOWER', 'inumber, number', 'Returns a complex number raised to a power', (v, p) => {
  const z = parseCx(v), n = numT(p);
  if (z.re === 0 && z.im === 0) { if (n <= 0) throw ERR.NUM; return '0'; }
  if (Number.isInteger(n) && Math.abs(n) <= 64) {
    let r: C2 = ONE;
    for (let i = 0; i < Math.abs(n); i++) r = mul(r, [z.re, z.im]);
    return showCx(...(n < 0 ? quo(ONE, r) : r), z.u);
  }
  const r = Math.pow(Math.hypot(z.re, z.im), n), t = Math.atan2(z.im, z.re) * n;
  return showCx(r * Math.cos(t), r * Math.sin(t), z.u);
});
const unit = (a: string, b: string) => { if (a && b && a !== b) throw ERR.VALUE; return a || b; };
const im2 = (name: string, desc: string, f: (a: C2, b: C2) => C2) => eng(name, 'inumber1, inumber2', desc, (x, y) => { const a = parseCx(x), b = parseCx(y); return showCx(...f([a.re, a.im], [b.re, b.im]), unit(a.u, b.u)); });
im2('IMDIV', 'Returns the quotient of two complex numbers', quo);
im2('IMSUB', 'Returns the difference between two complex numbers', (a, b) => [a[0] - b[0], a[1] - b[1]]);
const imN = (name: string, desc: string, f: (a: C2, b: C2) => C2, zero: C2) => def(name, 'Engineering', 'inumber1, [inumber2], ...', desc, 'a', (args: Value[]) => {
  let r = zero, u = '';
  eachValue(args, (v) => { if (v instanceof CellError) throw v; if (v === null) return; const z = parseCx(v); u = unit(u, z.u); r = f(r, [z.re, z.im]); });
  return showCx(r[0], r[1], u);
});
imN('IMSUM', 'Returns the sum of complex numbers', (a, b) => [a[0] + b[0], a[1] + b[1]], [0, 0]);
imN('IMPRODUCT', 'Returns the product of complex numbers', mul, ONE);

// ---- CONVERT ---------------------------------------------------------------------------------------------------
interface Unit { kind: string; k: number; /** Power applied to a metric prefix; 0 when prefixes are not allowed. */ p: number; bin?: boolean }
const UNITS = new Map<string, Unit>();
/** `names` separated by spaces; a trailing `*` marks a metric unit. */
const units = (kind: string, table: [string, number][], power = 1) => { for (const [names, k] of table) for (const n of names.replace('*', '').trim().split(/\s+/)) UNITS.set(n, { kind, k, p: names.includes('*') ? power : 0, bin: kind === 'info' }); };
const IN = 0.0254, FT = 0.3048, YD = 0.9144, MI = 1609.344, LY = 9460730472580800, PT = IN / 72;
units('mass', [['g *', 1], ['sg', 14593.9029372064], ['lbm', 453.59237], ['u *', 1.66053100460465e-24], ['ozm', 28.349523125], ['grain', 0.06479891], ['cwt shweight', 45359.237], ['uk_cwt lcwt hweight', 50802.34544], ['stone', 6350.29318], ['ton', 907184.74], ['uk_ton LTON brton', 1016046.9088]]);
units('length', [['m *', 1], ['mi', MI], ['Nmi', 1852], ['in', IN], ['ft', FT], ['yd', YD], ['ang *', 1e-10], ['ell', 1.143], ['ly *', LY], ['parsec pc *', 3.08567758128155e16], ['Picapt Pica', PT], ['pica', IN / 6], ['survey_mi', 6336000 / 3937]]);
units('time', [['yr', 31557600], ['day d', 86400], ['hr', 3600], ['mn min', 60], ['sec s *', 1]]);
units('pressure', [['Pa p *', 1], ['atm at *', 101325], ['mmHg *', 133.322], ['psi', 6894.75729316836], ['Torr *', 101325 / 760]]);
units('force', [['N *', 1], ['dyn dy *', 1e-5], ['lbf', 4.4482216152605], ['pond *', 0.00980665]]);
units('energy', [['J *', 1], ['e *', 1e-7], ['c *', 4.184], ['cal *', 4.1868], ['eV ev *', 1.602176487e-19], ['HPh hh', 2684519.53769617], ['Wh wh *', 3600], ['flb', 1.3558179483314], ['BTU btu', 1055.05585262]]);
units('power', [['HP h', 745.69987158227], ['W w *', 1], ['PS', 735.49875]]);
units('magnetism', [['T *', 1], ['ga *', 1e-4]]);
units('temperature', [['C cel', 1], ['F fah', 1], ['K kel *', 1], ['Rank', 1], ['Reau', 1]]);
units('volume', [['tsp', 4.92892159375e-6], ['tspm', 5e-6], ['tbs', 1.478676478125e-5], ['oz', 2.95735295625e-5], ['cup', 2.365882365e-4], ['pt us_pt', 4.73176473e-4], ['uk_pt', 5.6826125e-4], ['qt', 9.46352946e-4], ['uk_qt', 1.1365225e-3], ['gal', 3.785411784e-3], ['uk_gal', 4.54609e-3], ['l L lt *', 1e-3], ['barrel', 0.158987294928], ['bushel', 0.03523907016688], ['GRT regton', 2.8316846592], ['MTON', 1.13267386368]]);
units('area', [['uk_acre', 4046.8564224], ['us_acre', (43560 * 1200 * 1200) / (3937 * 3937)], ['ar *', 100], ['ha', 10000], ['Morgen', 2500]]);
for (const [p, kind] of [[2, 'area'], [3, 'volume']] as const) units(kind, ([['ang#', 1e-10, 1], ['ft#', FT, 0], ['in#', IN, 0], ['ly#', LY, 0], ['m#', 1, 1], ['mi#', MI, 0], ['Nmi#', 1852, 0], ['Picapt# Pica#', PT, 0], ['yd#', YD, 0]] as [string, number, number][])
  .map(([n, k, metric]) => [n.split(' ').flatMap((x) => [x.replace('#', String(p)), x.replace('#', '^' + p)]).join(' ') + (metric ? ' *' : ''), k ** p]), p);
units('info', [['bit *', 1], ['byte *', 8]]);
units('speed', [['admkn', 0.514773333333333], ['kn', 1852 / 3600], ['m/h m/hr *', 1 / 3600], ['m/s m/sec *', 1], ['mph', 0.44704]]);
const PREFIX: Record<string, number> = { Y: 24, Z: 21, E: 18, P: 15, T: 12, G: 9, M: 6, k: 3, h: 2, da: 1, e: 1, d: -1, c: -2, m: -3, u: -6, n: -9, p: -12, f: -15, a: -18, z: -21, y: -24 };
const BINARY = ['ki', 'Mi', 'Gi', 'Ti', 'Pi', 'Ei', 'Zi', 'Yi'];
function lookupUnit(s: string): { u: Unit; name: string; e: number; b: number } {
  const u = UNITS.get(s);
  if (u) return { u, name: s, e: 0, b: 1 };
  for (const n of [2, 1]) {
    const pre = s.slice(0, n), name = s.slice(n), v = UNITS.get(name);
    if (!v || !v.p) continue;
    if (n === 2 && v.bin && BINARY.includes(pre)) return { u: v, name, e: 0, b: 1024 ** (BINARY.indexOf(pre) + 1) };
    if (pre in PREFIX) return { u: v, name, e: PREFIX[pre] * v.p, b: 1 };
  }
  throw ERR.NA;
}
const toKelvin = (x: number, u: string) => { switch (u) { case 'C': case 'cel': return x + 273.15; case 'F': case 'fah': return ((x + 459.67) * 5) / 9; case 'Rank': return (x * 5) / 9; case 'Reau': return x * 1.25 + 273.15; default: return x; } };
const fromKelvin = (x: number, u: string) => { switch (u) { case 'C': case 'cel': return x - 273.15; case 'F': case 'fah': return (x * 9) / 5 - 459.67; case 'Rank': return (x * 9) / 5; case 'Reau': return (x - 273.15) * 0.8; default: return x; } };
eng('CONVERT', 'number, from_unit, to_unit', 'Converts a number from one measurement system to another', (v, f, t) => {
  const x = numT(v), a = lookupUnit(str(f)), b = lookupUnit(str(t));
  if (a.u.kind !== b.u.kind) throw ERR.NA;
  if (a.u.kind === 'temperature') return a.name === b.name && a.e === b.e ? x : +(fromKelvin(toKelvin(x * 10 ** a.e, a.name), b.name) / 10 ** b.e).toPrecision(15);
  const e = a.e - b.e, r = (a.u.k === b.u.k ? x : (x * a.u.k) / b.u.k) * (a.b / b.b);
  return +(e < 0 ? r / 10 ** -e : r * 10 ** e).toPrecision(15);
});
