/**
 * Special functions and probability distributions as plain numeric helpers (no spreadsheet types).
 * Densities follow Loader's saddle-point scheme, tails are computed directly rather than as 1 - p,
 * so relative accuracy stays near 1e-14 far into both tails.
 */
const LN_2PI = 1.8378770664093454836, HALF_LN_2PI = LN_2PI / 2, SQRT_2PI = 2.5066282746310005024;
export const EULER = 0.57721566490153286061;
const TINY = 1e-300, EPS = 1.2e-16;

// ---- gamma family ----------------------------------------------------------------------------------------------
/** zeta(k) - 1 by Euler-Maclaurin. */
const ZM1: number[] = [0, 0];
for (let k = 2; k < 60; k++) {
  const N = 12;
  let s = 0;
  for (let n = N - 1; n >= 2; n--) s += Math.pow(n, -k);
  const t = Math.pow(N, -k);
  s += (t * N) / (k - 1) + t / 2 + (t * k) / (12 * N) - (t * k * (k + 1) * (k + 2)) / (720 * N ** 3)
    + (t * k * (k + 1) * (k + 2) * (k + 3) * (k + 4)) / (30240 * N ** 5) - (t * k * (k + 1) * (k + 2) * (k + 3) * (k + 4) * (k + 5) * (k + 6)) / (1209600 * N ** 7)
    + (t * k * (k + 1) * (k + 2) * (k + 3) * (k + 4) * (k + 5) * (k + 6) * (k + 7) * (k + 8)) / (47900160 * N ** 9);
  ZM1.push(s);
}
/** ln Gamma(2 + x), |x| <= 0.5. */
function lgamma2p(x: number): number {
  let s = 0, p = x;
  for (let k = 2; k < 60; k++) {
    p *= -x;
    const t = (-p * ZM1[k]) / k;
    s += t;
    if (Math.abs(t) < 1e-18 * Math.abs(s)) break;
  }
  return x * (1 - EULER) + s;
}
/** Stirling correction ln Gamma(x+1) - (x+1/2) ln x + x - ln(2 pi)/2. */
export function stirlerr(x: number): number {
  if (x >= 15) {
    const y = 1 / (x * x);
    return (1 / 12 - (1 / 360 - (1 / 1260 - (1 / 1680 - (1 / 1188 - (691 / 360360 - (1 / 156) * y) * y) * y) * y) * y) * y) / x;
  }
  return lgamma(x + 1) - (x + 0.5) * Math.log(x) + x - HALF_LN_2PI;
}
/** ln |Gamma(x)|. */
export function lgamma(x: number): number {
  if (x <= 0) {
    if (Number.isInteger(x)) return Infinity;
    return Math.log(Math.PI / Math.abs(sinpi(x))) - lgamma(1 - x);
  }
  if (x < 0.5) return lgamma2p(x) - Math.log1p(x) - Math.log(x);
  if (x < 1.5) return lgamma2p(x - 1) - Math.log1p(x - 1);
  if (x <= 2.5) return lgamma2p(x - 2);
  if (x < 16) {
    let p = 1;
    while (x > 2.5) { x -= 1; p *= x; }
    return Math.log(p) + lgamma2p(x - 2);
  }
  const z = x - 1;
  return (z + 0.5) * Math.log(z) - z + HALF_LN_2PI + stirlerr(z);
}
export function sinpi(x: number): number {
  let r = x % 2;
  if (r < 0) r += 2;
  if (r === 0 || r === 1) return 0;
  const s = r > 1 ? -1 : 1;
  if (r > 1) r -= 1;
  return s * (r <= 0.25 ? Math.sin(Math.PI * r) : r < 0.75 ? Math.cos(Math.PI * (0.5 - r)) : Math.sin(Math.PI * (1 - r)));
}
export function gamma(x: number): number {
  if (Number.isInteger(x)) {
    if (x <= 0) return NaN;
    if (x > 171) return Infinity;
    let p = 1;
    for (let i = 2; i < x; i++) p *= i;
    return p;
  }
  if (x < 0.5) return Math.PI / (sinpi(x) * gamma(1 - x));
  if (x > 171.7) return Infinity;
  let d = 1;
  while (x < 16) { d *= x; x += 1; }
  const z = x - 1, w = Math.pow(z, z / 2 + 0.25);
  return ((w * Math.exp(-z)) * w * SQRT_2PI * Math.exp(stirlerr(z))) / d;
}
const FACT: number[] = [1];
for (let i = 1; i <= 170; i++) FACT.push(FACT[i - 1] * i);
for (let i = 23; i <= 170; i++) { let p = 1n; for (let k = 2n; k <= BigInt(i); k++) p *= k; FACT[i] = Number(p); }
export const factorial = (n: number) => FACT[n];
export const lbeta = (a: number, b: number): number => {
  if (Math.min(a, b) < 15) return lgamma(a) + lgamma(b) - lgamma(a + b);
  return HALF_LN_2PI + stirlerr(a) + stirlerr(b) - stirlerr(a + b) + (a - 0.5) * Math.log(a / (a + b)) + b * Math.log(b / (a + b)) - 0.5 * Math.log(b);
};
/** Exact binomial coefficient when it fits in 53 bits, otherwise accurate to rounding. */
export function choose(n: number, k: number): number {
  if (k < 0 || k > n) return 0;
  k = Math.min(k, n - k);
  if (k > 1e5) return Math.exp(-Math.log(n + 1) - lbeta(n - k + 1, k + 1));
  let r = 1, big: bigint | null = null, den = 1n;
  for (let i = 1; i <= k; i++) {
    if (big === null) {
      const p = r * (n - k + i);
      if (p < 9007199254740992) { r = p / i; continue; }
      if (k > 600) { // plain floating product from here on
        for (; i <= k; i++) r = (r * (n - k + i)) / i;
        return r;
      }
      big = BigInt(r);
    }
    big *= BigInt(n - k + i); den *= BigInt(i);
  }
  return big === null ? r : ratio(big, den);
}
const ratio = (a: bigint, b: bigint) => Number(a / b);

// ---- error function --------------------------------------------------------------------------------------------
export function erf(x: number): number {
  const a = Math.abs(x);
  if (a > 2) return x > 0 ? 1 - erfc(x) : erfc(-x) - 1;
  let t = a, s = a;
  const z = 2 * a * a;
  for (let n = 1; n < 200; n++) { t *= z / (2 * n + 1); s += t; if (t < s * 1e-17) break; }
  s *= (2 / Math.sqrt(Math.PI)) * expm2(a);
  return x < 0 ? -s : s;
}
/** exp(-x*x) without the rounding error of x*x. */
function expm2(x: number): number {
  const h = Math.trunc(x * 16) / 16;
  return Math.exp(-h * h) * Math.exp(-(x - h) * (x + h));
}
export function erfc(x: number): number {
  if (x < 0.5) return 1 - erf(x);
  if (x > 27.3) return 0;
  if (x < 1.5) { // Taylor series around 1.0 keeps relative accuracy where neither expansion is good
    return erfcTaylor(x);
  }
  let f = 0;
  const n = Math.ceil(20 + 220 / (x * x));
  for (let k = n; k > 0; k--) f = k / 2 / (x + f);
  return expm2(x) / Math.sqrt(Math.PI) / (x + f);
}
const ERFC1 = 0.15729920705028513066;
function erfcTaylor(x: number): number {
  // erfc(1+h) = erfc(1) - 2/sqrt(pi) e^-1 sum_n (-1)^n H_n(1) h^(n+1)/(n+1)!
  const h = x - 1;
  let H0 = 1, H1 = 2, p = h, s = h;
  p = (-p * h) / 2; s += H1 * p;
  for (let n = 2; n < 80; n++) {
    const H = 2 * H1 - 2 * (n - 1) * H0; H0 = H1; H1 = H;
    p = (-p * h) / (n + 1);
    s += H * p;
    if (Math.abs(p) * Math.max(Math.abs(H0), Math.abs(H1)) < 1e-19) break;
  }
  return ERFC1 - (2 / Math.sqrt(Math.PI)) * Math.exp(-1) * s;
}

// ---- normal ----------------------------------------------------------------------------------------------------
export const dnorm = (x: number) => (x === 0 ? 1 / SQRT_2PI : expHalf(Math.abs(x)) / SQRT_2PI);
function expHalf(x: number): number { const h = Math.trunc(x * 16) / 16; return Math.exp(-0.5 * h * h) * Math.exp(-0.5 * (x - h) * (x + h)); }
const PA = [2.2352520354606839287, 161.02823106855587881, 1067.6894854603709582, 18154.981253343561249, 0.065682337918207449113];
const PB = [47.20258190468824187, 976.09855173777669322, 10260.932208618978205, 45507.789335026729956];
const PC = [0.39894151208813466764, 8.8831497943883759412, 93.506656132177855979, 597.27027639480026226, 2494.5375852903726711, 6848.1904505362823326, 11602.651437647350124, 9842.7148383839780218, 1.0765576773720192317e-8];
const PD = [22.266688044328115691, 235.38790178262499861, 1519.377599407554805, 6485.558298266760755, 18615.571640885098091, 34900.952721145977266, 38912.003286093271411, 19685.429676859990727];
const PP = [0.21589853405795699, 0.1274011611602473639, 0.022235277870649807, 0.001421619193227893466, 2.9112874951168792e-5, 0.02307344176494017303];
const PQ = [1.28426009614491121, 0.468238212480865118, 0.0659881378689285515, 0.00378239633202758244, 7.29751555083966205e-5];
/** Standard normal [lower, upper] tail areas (Cody's rational approximations). */
export function pnormBoth(x: number): [number, number] {
  const y = Math.abs(x);
  if (y <= 0.67448975) {
    const q = y > 1.11e-16 ? x * x : 0;
    let n = PA[4] * q, d = q;
    for (let i = 0; i < 3; i++) { n = (n + PA[i]) * q; d = (d + PB[i]) * q; }
    const t = (x * (n + PA[3])) / (d + PB[3]);
    return [0.5 + t, 0.5 - t];
  }
  let t: number;
  if (y <= 5.656854249492381) {
    let n = PC[8] * y, d = y;
    for (let i = 0; i < 7; i++) { n = (n + PC[i]) * y; d = (d + PD[i]) * y; }
    t = (n + PC[7]) / (d + PD[7]);
  } else {
    const q = 1 / (x * x);
    let n = PP[5] * q, d = q;
    for (let i = 0; i < 4; i++) { n = (n + PP[i]) * q; d = (d + PQ[i]) * q; }
    t = (1 / SQRT_2PI - (q * (n + PP[4])) / (d + PQ[4])) / y;
  }
  t *= expHalf(y);
  return x > 0 ? [1 - t, t] : [t, 1 - t];
}
export const pnorm = (x: number) => pnormBoth(x)[0];
/** Phi(x) - 1/2, accurate near zero. */
export const pnormCentered = (x: number) => 0.5 * erf(x / Math.SQRT2);
/** Inverse standard normal for a lower-tail probability; `upper` is 1 - p when known more precisely. */
export function qnorm(p: number, upper = 1 - p): number {
  if (p <= 0) return -Infinity;
  if (upper <= 0) return Infinity;
  if (p > 0.5) return -qnorm(upper, p);
  if (p === 0.5) return 0;
  const t = Math.sqrt(-2 * Math.log(p));
  let x = -(t - (2.515517 + 0.802853 * t + 0.010328 * t * t) / (1 + 1.432788 * t + 0.189269 * t * t + 0.001308 * t * t * t));
  for (let i = 0; i < 6; i++) {
    const e = (x > -0.6 ? pnormCentered(x) + (0.5 - p) : pnormBoth(x)[0] - p) / dnorm(x), dx = e / (1 + (x * e) / 2);
    x -= dx;
    if (Math.abs(dx) <= 1e-15 * Math.abs(x) + 1e-300) break;
  }
  return x;
}

// ---- densities -------------------------------------------------------------------------------------------------
/** x ln(x/np) + np - x without cancellation. */
function bd0(x: number, np: number): number {
  if (Math.abs(x - np) < 0.1 * (x + np)) {
    let v = (x - np) / (x + np), s = (x - np) * v;
    let ej = 2 * x * v;
    v *= v;
    for (let j = 1; j < 1000; j++) { ej *= v; const s1 = s + ej / (2 * j + 1); if (s1 === s) return s1; s = s1; }
    return s;
  }
  return x * Math.log(x / np) + np - x;
}
/** m^x e^-m / Gamma(x+1) for real x >= 0. */
export function dpoisRaw(x: number, m: number): number {
  if (m === 0) return x === 0 ? 1 : 0;
  if (x < 0) return 0;
  if (x === 0) return Math.exp(-m);
  if (x < 1e-290) return Math.exp(-m + x * Math.log(m));
  return Math.exp(-stirlerr(x) - bd0(x, m)) / Math.sqrt(2 * Math.PI * x);
}
/** n!/(x!(n-x)!) p^x q^(n-x) for real 0 <= x <= n. */
export function dbinomRaw(x: number, n: number, p: number, q: number): number {
  if (p === 0) return x === 0 ? 1 : 0;
  if (q === 0) return x === n ? 1 : 0;
  if (x < 0 || x > n) return 0;
  if (x === 0) return n === 0 ? 1 : Math.exp(p < 0.5 ? n * Math.log1p(-p) : n * Math.log(q));
  if (x === n) return Math.exp(q < 0.5 ? n * Math.log1p(-q) : n * Math.log(p));
  const lc = stirlerr(n) - stirlerr(x) - stirlerr(n - x) - bd0(x, n * p) - bd0(n - x, n * q);
  return Math.exp(lc - 0.5 * (LN_2PI + Math.log(x) + Math.log1p(-x / n)));
}
/** Unit-scale gamma density. */
export function dgamma(x: number, a: number): number {
  if (x < 0) return 0;
  if (x === 0) return a < 1 ? Infinity : a === 1 ? 1 : 0;
  return a < 1 ? (dpoisRaw(a, x) * a) / x : dpoisRaw(a - 1, x);
}
export function dbeta(x: number, a: number, b: number, y = 1 - x): number {
  if (x < 0 || y < 0) return 0;
  if (x === 0) return a > 1 ? 0 : a < 1 ? Infinity : b;
  if (y === 0) return b > 1 ? 0 : b < 1 ? Infinity : a;
  if (a >= 1 && b >= 1) return (a + b - 1) * dbinomRaw(a - 1, a + b - 2, x, y);
  return ((a * b) / (a + b)) * dbinomRaw(a, a + b, x, y) / x / y;
}
export function dt(x: number, n: number): number {
  const t = -bd0(n / 2, (n + 1) / 2) + stirlerr((n + 1) / 2) - stirlerr(n / 2), x2n = (x * x) / n;
  const u = x2n > 0.2 ? (Math.log1p(x2n) * n) / 2 : -bd0(n / 2, (n + x * x) / 2) + (x * x) / 2;
  return Math.exp(t - u) / Math.sqrt(2 * Math.PI * (1 + x2n));
}
export function df(x: number, m: number, n: number): number {
  if (x < 0) return 0;
  if (x === 0) return m > 2 ? 0 : m === 2 ? 1 : Infinity;
  const f = 1 / (n + x * m), q = n * f, p = x * m * f;
  if (m >= 2) return ((m * q) / 2) * dbinomRaw((m - 2) / 2, (m + n - 2) / 2, p, q);
  return ((m * m * q) / (2 * p * (m + n))) * dbinomRaw(m / 2, (m + n) / 2, p, q);
}

// ---- incomplete gamma / beta -----------------------------------------------------------------------------------
/** Regularised incomplete gamma: [P(a,x), Q(a,x)]. */
export function pgammaBoth(x: number, a: number): [number, number] {
  if (x <= 0) return [0, 1];
  if (x === Infinity) return [1, 0];
  const d = dpoisRaw(a, x);
  if (x < a + 1 || x < 1) {
    let t = 1, s = 1;
    for (let n = 1; n < 1e6; n++) { t *= x / (a + n); s += t; if (t < s * EPS / 4) break; }
    const p = Math.min(1, d * s);
    return [p, 1 - p];
  }
  let b = x + 1 - a, c = 1 / TINY, e = 1 / b, h = e;
  for (let i = 1; i < 1e6; i++) {
    const an = -i * (i - a);
    b += 2;
    e = an * e + b; if (Math.abs(e) < TINY) e = TINY;
    c = b + an / c; if (Math.abs(c) < TINY) c = TINY;
    e = 1 / e;
    const del = e * c;
    h *= del;
    if (Math.abs(del - 1) < EPS * 2) break;
  }
  const q = Math.min(1, d * a * h);
  return [1 - q, q];
}
function betacf(x: number, a: number, b: number): number {
  const s = a + b;
  let c = 1, d = 1 - (s * x) / (a + 1);
  if (Math.abs(d) < TINY) d = TINY;
  d = 1 / d;
  let h = d;
  for (let m = 1; m < 1e6; m++) {
    const m2 = 2 * m;
    let aa = (m * (b - m) * x) / ((a - 1 + m2) * (a + m2));
    d = 1 + aa * d; if (Math.abs(d) < TINY) d = TINY;
    c = 1 + aa / c; if (Math.abs(c) < TINY) c = TINY;
    d = 1 / d; h *= d * c;
    aa = (-(a + m) * (s + m) * x) / ((a + m2) * (a + 1 + m2));
    d = 1 + aa * d; if (Math.abs(d) < TINY) d = TINY;
    c = 1 + aa / c; if (Math.abs(c) < TINY) c = TINY;
    d = 1 / d;
    const del = d * c;
    h *= del;
    if (Math.abs(del - 1) < EPS * 2) break;
  }
  return h;
}
/** Regularised incomplete beta [I_x(a,b), 1 - I_x(a,b)]; pass y = 1 - x when it is known more precisely. */
export function pbetaBoth(x: number, a: number, b: number, y = 1 - x): [number, number] {
  if (x <= 0) return [0, 1];
  if (y <= 0) return [1, 0];
  const w = (a * b) / (a + b) * dbinomRaw(a, a + b, x, y);
  if (x < (a + 1) / (a + b + 2)) { const p = Math.min(1, (w * betacf(x, a, b)) / a); return [p, 1 - p]; }
  const q = Math.min(1, (w * betacf(y, b, a)) / b);
  return [1 - q, q];
}
/** Student t: [P(T <= t), P(T > t)]. */
export function ptBoth(t: number, n: number): [number, number] {
  if (t === 0) return [0.5, 0.5];
  const d = n + t * t, tail = 0.5 * pbetaBoth(n / d, n / 2, 0.5, (t * t) / d)[0];
  return t > 0 ? [1 - tail, tail] : [tail, 1 - tail];
}
/** F distribution: [P(X <= x), P(X > x)]. */
export function pfBoth(x: number, m: number, n: number): [number, number] {
  if (x <= 0) return [0, 1];
  const d = m * x + n;
  return pbetaBoth((m * x) / d, m / 2, n / 2, n / d);
}

// ---- inverses --------------------------------------------------------------------------------------------------
/** Bracketed Newton for a monotone function given as [value, derivative]. */
function newton(f: (u: number) => [number, number], u: number, lo: number, hi: number, increasing: boolean): number {
  let step = 1;
  for (let i = 0; i < 300; i++) {
    const [v, d] = f(u);
    if (v === 0) return u;
    if (v > 0 === increasing) hi = u; else lo = u;
    let n = u - v / d;
    if (!(n > lo && n < hi)) {
      if (Number.isFinite(lo) && Number.isFinite(hi)) n = (lo + hi) / 2;
      else { n = Number.isFinite(lo) ? u + step : u - step; step *= 2; }
    }
    if (Math.abs(n - u) <= 2e-16 * Math.abs(n) || n === u) return n;
    u = n;
  }
  return u;
}
/** Inverse of the unit-scale gamma distribution. */
export function qgamma(p: number, a: number, q = 1 - p): number {
  if (p <= 0) return 0;
  if (q <= 0) return Infinity;
  const small = (Math.log(p) + lgamma(a + 1)) / a, z = qnorm(p, q), wh = a * Math.pow(1 - 1 / (9 * a) + z / (3 * Math.sqrt(a)), 3);
  if (small < -745) return 0;
  const u0 = a < 1 || !(wh > 0) || p < 0.01 ? (p > 0.5 ? Math.log(Math.max(wh, a, 1e-3)) : small) : Math.log(wh);
  const lower = p <= 0.5, target = Math.log(lower ? p : q);
  const u = newton((v) => {
    const x = Math.exp(v), t = pgammaBoth(x, a)[lower ? 0 : 1], g = (a * dpoisRaw(a, x)) / t;
    return [Math.log(t) - target, lower ? g : -g];
  }, u0, -Infinity, Infinity, lower);
  let x = Math.exp(u);
  const t = pgammaBoth(x, a), e = (lower ? t[0] - p : q - t[1]) / ((a * dpoisRaw(a, x)) / x);
  if (Number.isFinite(e) && Math.abs(e) < x * 1e-6) x -= e;
  return x;
}
/** Inverse of the beta distribution as [x, 1 - x]. */
export function qbeta(p: number, a: number, b: number, q = 1 - p): [number, number] {
  if (p <= 0) return [0, 1];
  if (q <= 0) return [1, 0];
  const mid = pbetaBoth(0.5, a, b, 0.5)[0];
  if (p > mid) { const [y, x] = qbeta(q, b, a, p); return [x, y]; }
  if (p === mid) return [0.5, 0.5];
  const lower = p <= 0.5, target = Math.log(lower ? p : q), k = (a * b) / (a + b);
  let u0 = (Math.log(p) + Math.log(a) + lbeta(a, b)) / a;
  if (u0 < -745) return [0, 1];
  if (!(u0 < -0.7)) u0 = -0.7;
  const u = newton((v) => {
    const x = Math.exp(v), y = -Math.expm1(v), t = pbetaBoth(x, a, b, y)[lower ? 0 : 1], g = (k * dbinomRaw(a, a + b, x, y)) / y / t;
    return [Math.log(t) - target, lower ? g : -g];
  }, u0, -Infinity, 0, lower);
  let x = Math.exp(u);
  const t = pbetaBoth(x, a, b), e = (lower ? t[0] - p : q - t[1]) / ((k * dbinomRaw(a, a + b, x, 1 - x)) / x / (1 - x));
  if (Number.isFinite(e) && Math.abs(e) < x * 1e-6) x -= e;
  return [x, 1 - x];
}
/** Positive t with P(|T| > t) = p. */
export function qt2(p: number, n: number): number {
  if (p >= 1) return 0;
  const [x, y] = qbeta(p, n / 2, 0.5);
  return Math.sqrt((n * y) / x);
}
export function qf(p: number, m: number, n: number, q = 1 - p): number {
  const [x, y] = qbeta(p, m / 2, n / 2, q);
  return (n * x) / (m * y);
}

// ---- Bessel functions ------------------------------------------------------------------------------------------
/** Hankel asymptotic amplitude/phase series for order nu at x: [P, Q]. */
function hankel(nu: number, x: number): [number, number] {
  const mu = 4 * nu * nu;
  let t = 1, P = 1, Q = 0;
  for (let k = 1; k < 60; k++) {
    const n = (t * (mu - (2 * k - 1) ** 2)) / (k * 8 * x);
    if (Math.abs(n) > Math.abs(t) && k > nu) break;
    t = n;
    if (k % 2) Q += k % 4 === 1 ? t : -t; else P += k % 4 === 2 ? -t : t;
    if (Math.abs(t) < 1e-18) break;
  }
  return [P, Q];
}
/** J_n(x) and, for the Neumann series, all lower orders by Miller's backward recurrence. */
function millerJ(n: number, x: number): number[] {
  const top = 2 * Math.ceil((Math.max(n, x) + 20 + 12 * Math.cbrt(Math.max(n, x)) + Math.sqrt(60 * Math.max(n, 1))) / 2);
  const j = new Array<number>(top + 2).fill(0);
  j[top] = 1e-280;
  let s = 0;
  for (let k = top; k > 0; k--) {
    j[k - 1] = ((2 * k) / x) * j[k] - j[k + 1];
    if (Math.abs(j[k - 1]) > 1e200) for (let i = k - 1; i <= top; i++) j[i] *= 1e-200;
  }
  for (let k = 2; k <= top; k += 2) s += 2 * j[k];
  s += j[0];
  for (let k = 0; k <= top; k++) j[k] /= s;
  return j;
}
const HANKEL_X = 30;
function jy01(x: number): [number, number, number, number] {
  const c = Math.sqrt(2 / (Math.PI * x)), [p0, q0] = hankel(0, x), [p1, q1] = hankel(1, x);
  // cos(x - pi/4) etc. expanded so that only sin x and cos x are rounded
  const s = Math.sin(x), k = Math.cos(x), a = (k + s) * Math.SQRT1_2, b = (s - k) * Math.SQRT1_2;
  return [c * (p0 * a - q0 * b), c * (p1 * b + q1 * a), c * (p0 * b + q0 * a), c * (-p1 * a + q1 * b)];
}
export function besselJ(n: number, x: number): number {
  const sign = x < 0 && n % 2 ? -1 : 1;
  x = Math.abs(x);
  if (x === 0) return n === 0 ? 1 : 0;
  if (x < 1e-3 || x * x < n / 4) { // leading series
    let t = Math.exp(n * Math.log(x / 2) - lgamma(n + 1)), s = 0;
    if (n < 20) t = Math.pow(x / 2, n) / FACT[n];
    for (let k = 1; k < 100; k++) { s += t; t *= (-x * x) / 4 / (k * (n + k)); if (Math.abs(t) < 1e-18 * Math.abs(s)) break; }
    return sign * s;
  }
  if (x > HANKEL_X && n <= x) {
    let [a, b] = jy01(x);
    if (n === 0) return a;
    for (let k = 1; k < n; k++) [a, b] = [b, ((2 * k) / x) * b - a];
    return sign * b;
  }
  return sign * millerJ(n, x)[n];
}
export function besselY(n: number, x: number): number {
  let y0: number, y1: number;
  if (x > HANKEL_X) [, , y0, y1] = jy01(x);
  else if (x < 1e-8) { y0 = (2 / Math.PI) * (Math.log(x / 2) + EULER); y1 = -2 / (Math.PI * x); }
  else {
    const j = millerJ(2, x), l = Math.log(x / 2) + EULER;
    let a = 0, b = 0;
    for (let k = 1; 2 * k + 1 < j.length; k++) { const s = k % 2 ? -1 : 1; a += (s * j[2 * k]) / k; b += (s * (2 * k + 1) * j[2 * k + 1]) / (k * (k + 1)); }
    y0 = (2 / Math.PI) * l * j[0] - (4 / Math.PI) * a;
    y1 = (-2 / (Math.PI * x)) * j[0] + (2 / Math.PI) * (l - 1) * j[1] - (2 / Math.PI) * b;
  }
  if (n === 0) return y0;
  for (let k = 1; k < n; k++) [y0, y1] = [y1, ((2 * k) / x) * y1 - y0];
  return y1;
}
export function besselI(n: number, x: number): number {
  const sign = x < 0 && n % 2 ? -1 : 1;
  x = Math.abs(x);
  if (x === 0) return n === 0 ? 1 : 0;
  if (x > 700) return sign * Infinity;
  // start at the leading term, scaled to avoid overflow for large x
  let t = n < 20 ? Math.pow(x / 2, n) / FACT[n] : Math.exp(n * Math.log(x / 2) - lgamma(n + 1)), s = t;
  for (let k = 1; k < 5000; k++) { t *= (x * x) / 4 / (k * (n + k)); s += t; if (t < s * 1e-17) break; }
  return sign * s;
}
export function besselK(n: number, x: number): number {
  // trapezoidal rule on the integral of exp(-x cosh t) cosh(nu t): double-exponential convergence
  const k = (nu: number) => {
    const h = 1 / 16;
    let s = 0.5 * 1;
    for (let i = 1; i < 2000; i++) {
      const t = i * h, sh = Math.sinh(t / 2), v = Math.exp(-2 * x * sh * sh) * (nu ? Math.cosh(t) : 1);
      s += v;
      if (v < s * 1e-18) break;
    }
    return s * h * Math.exp(-x);
  };
  let a = k(0);
  if (n === 0) return a;
  let b = k(1);
  for (let i = 1; i < n; i++) [a, b] = [b, ((2 * i) / x) * b + a];
  return b;
}
