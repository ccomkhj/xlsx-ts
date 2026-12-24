import { blendHex, contrast } from '../../core/themes.js';
import { serialToParts, ymdToSerial } from '../../core/dates.js';
import type { Locale } from '../../core/locale.js';
import type { AxisOptions, ChartSeries } from '../../core/model.js';
import { formatKind, formatValue } from '../../core/numfmt.js';

// ---- colour -----------------------------------------------------------------------------------------------------
/** Eight hues in an order whose neighbours stay distinguishable with colour-vision deficiency, stepped per surface. */
const LIGHT = ['#257de0', '#f47230', '#00b894', '#f2a600', '#ee7fac', '#008a17', '#6a4ce2', '#ec4647'];
const DARK = ['#338ced', '#e76624', '#00a888', '#d28e05', '#e24d8b', '#0aac23', '#9887ef', '#eb6263'];
export interface Theme {
  dark: boolean; surface: string; ink: string; muted: string; grid: string; axis: string; palette: string[]; mid: string;
  up: string; down: string; neutral: string; tip: string; tipLine: string; ramp: string[];
}
const RAMP = ['#e3f0fe', '#cce3fd', '#9dc8f7', '#6aabf1', '#338ced', '#2370cd', '#1757ac', '#0e3d7e'];
const THEMES: Record<'light' | 'dark', Theme> = {
  light: { dark: false, surface: '#ffffff', ink: '#191919', muted: '#666666', grid: '#ebebeb', axis: '#bdbdbd', palette: LIGHT, mid: '#efefef', up: '#00a383', down: '#e5484d', neutral: '#8a94a3', tip: '#ffffff', tipLine: 'rgba(11,11,11,0.12)', ramp: RAMP },
  dark: { dark: true, surface: '#191919', ink: '#efefef', muted: '#9c9c9c', grid: '#2c2c2c', axis: '#4d4d4d', palette: DARK, mid: '#383838', up: '#0fb395', down: '#eb6263', neutral: '#7d8794', tip: '#262626', tipLine: 'rgba(255,255,255,0.14)', ramp: ['#14263d', '#123559', '#0f4a96', '#1b64be', '#338ced', '#6aabf1', '#9dc8f7', '#cce3fd'] },
};
const rgb = (c: string): [number, number, number] => {
  let h = c.replace('#', '');
  if (h.length === 3 || h.length === 4) h = [...h].map((x) => x + x).join('');
  const n = parseInt(h.slice(0, 6), 16);
  return Number.isNaN(n) ? [128, 128, 128] : [n >> 16, (n >> 8) & 255, n & 255];
};
export const mix = (a: string, b: string, t: number) => { const x = rgb(a), y = rgb(b); return '#' + x.map((v, i) => Math.round(v + (y[i] - v) * t).toString(16).padStart(2, '0')).join(''); };
const lum = (c: string) => { const [r, g, b] = rgb(c).map((v) => { const x = v / 255; return x <= 0.03928 ? x / 12.92 : ((x + 0.055) / 1.055) ** 2.4; }); return 0.2126 * r + 0.7152 * g + 0.0722 * b; };
/** Text colour for a label set inside a coloured mark. */
export const inkOn = (fill: string) => (1.05 / (lum(fill) + 0.05) >= 2.35 ? '#ffffff' : '#0b0b0b');
const hex = (c: string | undefined): c is string => !!c && /^#([0-9a-f]{3,4}|[0-9a-f]{6}|[0-9a-f]{8})$/i.test(c);
/** `light`, `dark`, or colours of your own. */
export type ChartTheme = 'light' | 'dark' | { dark: boolean; paper: string; ink: string; line: string; palette: string[] };
const made = new WeakMap<object, Theme>();
function ofSkin(k: Exclude<ChartTheme, string>): Theme {
  let t = made.get(k); if (t) return t; const { dark, paper, ink } = k, on = (x: number) => blendHex(paper, ink, x), base = THEMES[dark ? 'dark' : 'light'], clear = (c: string, min: number) => { for (let i = 0; i < 9 && contrast(c, paper) < min; i++) c = blendHex(c, ink, 0.14); return c; }, pal = k.palette.slice(4, 10).map((c) => clear(c, 3)), a = pal[0];
  t = { ...base, dark, surface: paper, ink, muted: clear(on(0.66), 4.5), grid: on(0.09), axis: on(0.3), palette: [...pal, ...pal.map((c, i) => blendHex(c, i % 2 ? ink : paper, 0.4))], mid: on(0.08), up: clear(base.up, 3), down: clear(base.down, 3), neutral: on(0.5), tip: dark ? on(0.09) : paper, tipLine: on(0.16), ramp: [0.12, 0.24, 0.4, 0.58, 0.78, 1].map((x) => blendHex(paper, a, x)).concat(blendHex(a, ink, 0.25), blendHex(a, ink, 0.5)) };
  made.set(k, t); return t;
}
/** Theme for a chart; a custom background decides whether light or dark inks are used on it. */
export function themeFor(mode: ChartTheme, background?: string): Theme {
  if (typeof mode !== 'string') {
    const T = ofSkin(mode); if (!background || !hex(background) || background.length < 7) return T; return contrast(background, T.ink) > 5 ? { ...T, surface: background } : { ...THEMES[lum(background) < 0.25 ? 'dark' : 'light'], surface: background, palette: T.palette };
  }
  const clear = !background || background === 'transparent' || background === 'none';
  if (clear || !hex(background)) return THEMES[mode];
  return { ...THEMES[lum(background) < 0.25 ? 'dark' : 'light'], surface: background };
}
/** Colour of the i-th entity. Beyond the palette, hues repeat in a clearly lighter or darker step. */
export function colorAt(T: Theme, palette: string[] | undefined, i: number, own?: string): string {
  const pal = palette?.length ? palette : T.palette;
  if (own) { const k = T.dark ? LIGHT.indexOf(own.toLowerCase()) : -1; return k >= 0 ? DARK[k] : own.startsWith('theme:') ? pal[i % pal.length] : own; }
  const base = pal[i % pal.length], k = Math.floor(i / pal.length);
  return !k || !hex(base) ? base : k % 2 ? mix(base, T.dark ? '#ffffff' : '#000000', 0.35) : mix(base, T.surface, 0.45);
}
export function rampAt(stops: string[], t: number): string {
  const x = Math.max(0, Math.min(1, t)) * (stops.length - 1), i = Math.min(stops.length - 2, Math.floor(x));
  return mix(stops[i], stops[i + 1], x - i);
}

// ---- text -------------------------------------------------------------------------------------------------------
export const FONT = 'system-ui, -apple-system, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif';
/** Advance widths of ASCII 32-126 in 1/100 em, from a wide UI sans so that estimates err on the safe side. */
const W = [28, 29, 47, 63, 64, 98, 64, 30, 36, 36, 50, 66, 29, 46, 29, 36, 63, 41, 61, 62, 65, 61, 62, 57, 62, 62, 29, 30, 66, 66, 66, 51, 97, 69, 65, 73, 72, 60, 59, 75, 74, 27, 57, 67, 57, 90, 75, 76, 64, 76, 64, 64, 65, 74, 69, 99, 68, 68, 63, 36, 36, 36, 47, 46, 32, 56, 61, 57, 61, 58, 37, 61, 59, 24, 24, 55, 24, 88, 59, 60, 61, 61, 38, 53, 33, 59, 56, 82, 55, 56, 55, 43, 33, 43, 66];
export function textW(s: string, size: number, bold = false): number {
  let n = 0;
  for (const ch of s) { const c = ch.codePointAt(0)!; n += c >= 32 && c < 127 ? (c >= 48 && c <= 57 ? 63 : W[c - 32]) : c >= 0x2e80 ? 102 : c >= 0x400 && c < 0x530 ? 68 : 62; }
  return (n * size * (bold ? 1.04 : 1)) / 100;
}
export function fit(s: string, max: number, size: number, bold = false): string {
  if (textW(s, size, bold) <= max) return s;
  let lo = 0, hi = s.length;
  while (lo < hi) { const m = (lo + hi + 1) >> 1; if (textW(s.slice(0, m).trimEnd() + '…', size, bold) <= max) lo = m; else hi = m - 1; }
  return lo > 0 ? s.slice(0, lo).trimEnd() + '…' : '';
}
/** Word wrap; the last line is ellipsised. `whole` is false when text had to be cut. */
export function wrap(s: string, max: number, lines: number, size: number, bold = false): { lines: string[]; whole: boolean } {
  const out: string[] = [], words = s.split(/\s+/);
  let cur = '';
  for (let i = 0; i < words.length; i++) {
    const next = cur ? cur + ' ' + words[i] : words[i];
    if (textW(next, size, bold) <= max) { cur = next; continue; }
    if (cur && out.length < lines - 1 && textW(words[i], size, bold) <= max) { out.push(cur); cur = words[i]; continue; }
    if (cur && out.length < lines - 1) { out.push(cur); cur = ''; } // a word wider than the line
    return { lines: [...out, fit([cur, ...words.slice(i)].filter(Boolean).join(' '), max, size, bold)], whole: false };
  }
  if (cur) out.push(cur);
  return { lines: out, whole: true };
}

// ---- number display ---------------------------------------------------------------------------------------------
const general = (nf?: string) => !nf || /^general$/i.test(nf);
export function fmtValue(v: number, nf: string | undefined, L: Locale): string {
  if (!general(nf)) return formatValue(v, nf, L).text.trim();
  const a = Math.abs(v);
  if (a !== 0 && (a < 1e-4 || a >= 1e15)) return formatValue(v, undefined, L).text;
  const d = Number.isInteger(v) ? 0 : a >= 1000 ? 1 : a >= 1 ? 2 : 4, t = formatValue(v, d ? '#,##0.' + '0'.repeat(d) : '#,##0', L).text;
  if (!d) return t;
  const cut = t.replace(/0+$/, '');
  return cut.endsWith(L.decimal) ? cut.slice(0, -1) : cut;
}
/** Currency or unit text around the digits of a number format. */
function affix(nf: string | undefined, L: Locale): [string, string] {
  if (general(nf)) return ['', ''];
  const m = /^(\D*)[\d.,\s\u00a0'’]*\d(\D*)$/.exec(formatValue(1, nf, L).text.trim());
  return m ? [m[1], m[2]] : ['', ''];
}
const UNITS: [number, string][] = [[1e12, 'T'], [1e9, 'B'], [1e6, 'M'], [1e3, 'K']];
export function compact(v: number, nf: string | undefined, L: Locale): string {
  const k = formatKind(nf);
  if (k === 'percent' || k === 'date' || k === 'time' || k === 'datetime') return fmtValue(v, nf, L);
  const a = Math.abs(v), u = UNITS.find(([x]) => a >= x * 0.9995), [p, q] = affix(nf, L);
  if (!u) return fmtValue(v, nf, L);
  const x = a / u[0], d = x < 10 ? 1 : 0;
  return (v < 0 ? '-' : '') + p + formatValue(x, d ? '0.0' : '0', L).text.replace(/[.,]0$/, '') + u[1] + q;
}
/** One consistent style for all ticks of an axis: decimals from the step, K/M/B once the axis reaches 10,000. */
export function axisFormat(ticks: number[], step: number, nf: string | undefined, custom: string | undefined, L: Locale): (v: number) => string {
  if (custom) return (v) => fmtValue(v, custom, L);
  const kind = formatKind(nf), dec = (s: number) => { let d = 0; while (d < 8 && Math.abs(s * 10 ** d - Math.round(s * 10 ** d)) > 1e-6 * 10 ** d * s) d++; return d; };
  if (kind === 'date' || kind === 'time' || kind === 'datetime') return (v) => fmtValue(v, nf, L);
  if (kind === 'percent') { const d = dec(step * 100); return (v) => formatValue(v, d ? '0.' + '0'.repeat(d) + '%' : '0%', L).text; }
  const max = Math.max(...ticks.map(Math.abs)), min = Math.min(...ticks.filter((t) => t).map(Math.abs));
  if (max > 0 && (max < 1e-4 || max >= 1e16)) return (v) => (v === 0 ? '0' : formatValue(v, '0.#E+0', L).text.replace(/[.,]E/, 'E'));
  const [p, q] = affix(nf, L), wide = max >= 10000, log = min > 0 && max / min > 1000;
  const u = wide ? UNITS.find(([x]) => max >= x)! : null;
  return (v) => {
    if (v === 0) return p + '0' + (u ? '' : q);
    const w = log ? (wide ? UNITS.find(([x]) => Math.abs(v) >= x) ?? null : null) : u, a = Math.abs(v) / (w ? w[0] : 1), d = log ? dec(a) : dec(step / (w ? w[0] : 1));
    return (v < 0 ? '-' : '') + p + formatValue(a, d ? '#,##0.' + '0'.repeat(d) : '#,##0', L).text + (w ? w[1] : '') + q;
  };
}

// ---- scales -----------------------------------------------------------------------------------------------------
export interface Scale { (v: number): number; lo: number; hi: number; step: number; ticks: number[]; log: boolean; /** Pixel of zero, or of the nearest edge. */ zero: number }
const nice = (x: number) => { const e = 10 ** Math.floor(Math.log10(x)), f = x / e; return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10) * e; };
const nextNice = (s: number) => nice(s * 1.0001);
const clean = (x: number) => (Math.abs(x) < 1e-300 ? 0 : +x.toPrecision(12));
export interface Domain { lo: number; hi: number; step: number; ticks: number[]; log: boolean }
/** Round axis limits. `n` forces an exact number of intervals so two axes can share gridlines. */
export function niceDomain(min: number, max: number, want: number, o: AxisOptions = {}, exact?: number, whole = false, most = 0): Domain {
  if (o.log) {
    let lo = o.min && o.min > 0 ? o.min : 10 ** Math.floor(Math.log10(min > 0 ? min : 1) + 1e-9), hi = o.max && o.max > 0 ? o.max : 10 ** Math.ceil(Math.log10(max > 0 ? max : 10) - 1e-9);
    if (hi <= lo) hi = lo * 10;
    const a = Math.ceil(Math.log10(lo) - 1e-9), b = Math.floor(Math.log10(hi) + 1e-9), k = Math.max(1, Math.ceil((b - a) / Math.max(want, 2))), ticks: number[] = [];
    for (let e = a; e <= b; e += k) ticks.push(clean(10 ** e));
    if (ticks.length < 3) { ticks.length = 0; for (let e = a - 1; e <= b; e++) for (const f of [1, 2, 5]) { const t = clean(f * 10 ** e); if (t >= lo * 0.9999 && t <= hi * 1.0001) ticks.push(t); } }
    return { lo, hi, step: lo, ticks, log: true };
  }
  if (!Number.isFinite(min) || !Number.isFinite(max)) { min = 0; max = 1; }
  if (o.min !== undefined) min = o.min;
  if (o.max !== undefined) max = o.max;
  if (max <= min) { if (o.min !== undefined && o.max === undefined) max = min + (Math.abs(min) || 1); else if (o.max !== undefined && o.min === undefined) min = max - (Math.abs(max) || 1); else { const d = Math.abs(min) * 0.1 || 1; max = min + d; min = min === 0 ? 0 : min - d; } }
  let step = nice((max - min) / (exact ?? Math.max(1, want)));
  if (whole && step < 1) step = 1;
  const span = () => { const lo = o.min ?? clean(Math.floor(min / step + 1e-9) * step); return { lo, hi: o.max ?? clean(Math.ceil((max) / step - 1e-9) * step) }; };
  let d = span();
  // a finer step when the round limits would leave much of the axis empty
  if (!exact && most) for (const f of [0.5, 0.4, 0.2]) {
    if ((d.hi - d.lo) * 0.72 < max - min) break;
    const old = step, was = d; step = clean(old * f);
    if (nice(step) !== step && Math.abs(nice(step) / step - 1) > 1e-9 || (whole && step < 1)) { step = old; continue; }
    d = span();
    if ((d.hi - d.lo) / step > most || d.hi - d.lo >= was.hi - was.lo) { step = old; d = was; } else break;
  }
  if (exact) { for (let i = 0; i < 12 && Math.round((d.hi - d.lo) / step) > exact; i++) { step = nextNice(step); d = span(); } if (o.max === undefined) d.hi = clean(d.lo + step * exact); }
  const ticks: number[] = [];
  for (let k = Math.ceil(d.lo / step - 1e-9); k * step <= d.hi + step * 1e-9 && ticks.length < 200; k++) ticks.push(clean(k * step));
  return { ...d, step, ticks, log: false };
}
export function scale(d: Domain, a: number, b: number): Scale {
  const f = d.log ? Math.log10 : (x: number) => x, lo = f(d.lo), k = (b - a) / (f(d.hi) - lo || 1);
  const s = ((v: number) => a + (f(d.log ? Math.max(v, d.lo * 1e-6) : v) - lo) * k) as Scale;
  return Object.assign(s, { ...d, zero: d.log ? a : s(Math.max(d.lo, Math.min(d.hi, 0))) });
}

export interface TimeTick { v: number; label: string; sub?: string }
const dayLabel = (v: number, L: Locale) => formatValue(v, L.dateOrder === 'mdy' ? 'mmm d' : 'd mmm', L).text;
/** Calendar-aligned ticks; the enclosing year or day is given once in `sub`. */
export function timeTicks(a: number, b: number, width: number, L: Locale, fs: number, custom?: string, unit: 'time' | 'day' | 'month' | 'year' = 'time'): TimeTick[] {
  const span = Math.max(b - a, 1e-6), P = serialToParts, out: number[] = [];
  const fits = (w: number) => Math.max(2, width / (w + (fs * 14) / 11)), max = fits(custom ? textW(formatValue(b, custom, L).text, fs) : textW('Mar 28', fs)), maxM = custom ? max : fits(textW('Mar', fs)), maxY = custom ? max : fits(textW('2024', fs));
  let kind: 'm' | 'd' | 'M' | 'y';
  const mins = unit === 'time' && [1, 2, 5, 10, 15, 30, 60, 120, 180, 360, 720].find((m) => (span * 1440) / m <= max);
  // never finer than the data: monthly figures get no ticks inside a month
  const days = (unit === 'time' || unit === 'day') && [1, 2, 7, 14].find((d) => span / d <= max), months = unit !== 'year' && [1, 2, 3, 6].find((m) => span / 30.44 / m <= maxM);
  if (mins && span < 3) { kind = 'm'; for (let k = Math.ceil((a * 1440) / mins - 1e-6); k * mins <= b * 1440 + 1e-6; k++) out.push((k * mins) / 1440); }
  else if (days) { kind = 'd'; const o = days >= 7 ? 2 : 0; for (let k = Math.ceil((a - o) / days - 1e-9); k * days + o <= b + 1e-9; k++) out.push(k * days + o); }
  else if (months) { kind = 'M'; const p = P(a); for (let k = Math.ceil((p.y * 12 + p.m - 1 + (p.d > 1 ? 0.5 : 0)) / months) * months; ; k += months) { const v = ymdToSerial(Math.floor(k / 12), (k % 12) + 1, 1); if (v > b + 1e-9) break; out.push(v); } }
  else {
    kind = 'y'; const st = [1, 2, 5, 10, 20, 25, 50, 100, 200, 500].find((y) => span / 365.25 / y <= maxY) ?? 1000, p = P(a);
    for (let y = Math.ceil((p.y + (p.m > 1 || p.d > 1 ? 0.5 : 0)) / st) * st; ; y += st) { const v = ymdToSerial(y, 1, 1); if (v > b + 1e-9) break; out.push(v); }
  }
  let prev = '';
  return out.map((v) => {
    if (custom) return { v, label: formatValue(v, custom, L).text };
    const label = kind === 'y' ? formatValue(v, 'yyyy', L).text : kind === 'M' ? formatValue(v, 'mmm', L).text : kind === 'd' ? dayLabel(v, L) : formatValue(v, L.id.startsWith('en-US') ? 'h:mm AM/PM' : 'h:mm', L).text.replace(':00 ', ' ');
    const s = kind === 'y' ? '' : kind === 'm' ? dayLabel(v + 1e-9, L) : formatValue(v, 'yyyy', L).text;
    const sub = s !== prev ? s : undefined; prev = s;
    return { v, label, sub };
  });
}
export const dateLabel = (v: number, unit: 'day' | 'month' | 'year', L: Locale) => (unit === 'year' ? formatValue(v, 'yyyy', L).text : unit === 'month' ? formatValue(v, 'mmm', L).text : dayLabel(v, L));

// ---- statistics -------------------------------------------------------------------------------------------------
type Pt = readonly [number, number, ...unknown[]];
/** Largest-triangle-three-buckets down-sampling: keeps the visual shape of a long line. */
export function decimate<T extends Pt>(p: T[], n: number): T[] {
  if (p.length <= n || n < 3) return p;
  const out: T[] = [p[0]], every = (p.length - 2) / (n - 2);
  let a = 0;
  for (let i = 0; i < n - 2; i++) {
    const s = Math.floor(i * every) + 1, e = Math.floor((i + 1) * every) + 1, e2 = Math.min(p.length, Math.floor((i + 2) * every) + 1);
    let mx = 0, my = 0;
    for (let k = e; k < e2; k++) { mx += p[k][0]; my += p[k][1]; }
    mx /= e2 - e || 1; my /= e2 - e || 1;
    let best = -1, at = s;
    for (let k = s; k < e; k++) { const ar = Math.abs((p[a][0] - mx) * (p[k][1] - p[a][1]) - (p[a][0] - p[k][0]) * (my - p[a][1])); if (ar > best) { best = ar; at = k; } }
    out.push(p[at]); a = at;
  }
  out.push(p[p.length - 1]);
  return out;
}
function solve(m: number[][]): number[] | null {
  const n = m.length;
  for (let i = 0; i < n; i++) {
    let p = i; for (let k = i + 1; k < n; k++) if (Math.abs(m[k][i]) > Math.abs(m[p][i])) p = k;
    if (Math.abs(m[p][i]) < 1e-14) return null;
    [m[i], m[p]] = [m[p], m[i]];
    for (let k = 0; k < n; k++) if (k !== i) { const f = m[k][i] / m[i][i]; for (let j = i; j <= n; j++) m[k][j] -= f * m[i][j]; }
  }
  return m.map((r, i) => r[n] / r[i]);
}
function poly(p: Pt[], deg: number): ((x: number) => number) | null {
  // centre and scale x so that dates (45000+) stay well conditioned
  const xs = p.map((q) => q[0]), m = xs.reduce((a, b) => a + b, 0) / xs.length, s = Math.max(...xs.map((x) => Math.abs(x - m))) || 1;
  const A = Array.from({ length: deg + 1 }, (_, i) => Array.from({ length: deg + 2 }, (_, j) => p.reduce((a, [x, y]) => { const u = (x - m) / s; return a + u ** i * (j <= deg ? u ** j : y); }, 0)));
  const c = solve(A);
  return c && ((x) => { const u = (x - m) / s; return c.reduce((a, k, i) => a + k * u ** i, 0); });
}
export type TrendKind = NonNullable<ChartSeries['trendline']>;
export const TREND_NAME: Record<TrendKind, string> = { linear: 'Linear', exponential: 'Exponential', polynomial: 'Polynomial', movingAverage: 'Moving average', logarithmic: 'Logarithmic', power: 'Power' };
export const trendName = (s: ChartSeries) => (s.trendline === 'movingAverage' ? `${trendSize(s.trendline, s.trendN)}-period average` : TREND_NAME[s.trendline!]);
export const trendSize = (kind: TrendKind, n: number | undefined) => Math.max(2, Math.min(kind === 'polynomial' ? 6 : 255, Math.round(n ?? 2) || 2));
/** Least-squares trendlines with Excel's transformations. `size` is the order of `polynomial` or the periods of `movingAverage`. */
export function trend(kind: TrendKind, pts: Pt[], size?: number, samples = 60): [number, number][] {
  if (pts.length < 2) return [];
  const w = trendSize(kind, size);
  if (kind === 'movingAverage') return pts.slice(w - 1).map((p, i) => [p[0], pts.slice(i, i + w).reduce((a, q) => a + q[1], 0) / w]);
  const logX = kind === 'logarithmic' || kind === 'power', logY = kind === 'exponential' || kind === 'power';
  const use = pts.filter((p) => (!logX || p[0] > 0) && (!logY || p[1] > 0));
  if (use.length < 2) return [];
  const f = poly(use.map(([x, y]) => [logX ? Math.log(x) : x, logY ? Math.log(y) : y]), kind === 'polynomial' ? Math.min(w, use.length - 1) : 1);
  if (!f) return [];
  const a = Math.min(...use.map((p) => p[0])), b = Math.max(...use.map((p) => p[0])), n = kind === 'linear' ? 1 : samples;
  return Array.from({ length: n + 1 }, (_, i) => { const x = a + ((b - a) * i) / n, y = f(logX ? Math.log(x) : x); return [x, logY ? Math.exp(y) : y]; });
}
/** QUARTILE.EXC-style quantile, as in Excel's box plots, clamped for tiny samples. `s` is sorted. */
export function quantile(s: number[], q: number): number {
  const k = Math.max(0, Math.min(s.length - 1, q * (s.length + 1) - 1)), i = Math.floor(k);
  return i + 1 < s.length ? s[i] + (k - i) * (s[i + 1] - s[i]) : s[i];
}
export interface Bin { a: number; b: number; n: number }
/** Bins from Scott's normal reference rule (Excel's default), snapped to a round width. */
export function histogram(v: number[]): { bins: Bin[]; width: number } {
  if (!v.length) return { bins: [], width: 1 };
  let lo = Infinity, hi = -Infinity, sum = 0, ints = true;
  for (const x of v) { if (x < lo) lo = x; if (x > hi) hi = x; sum += x; if (!Number.isInteger(x)) ints = false; }
  const m = sum / v.length, sd = Math.sqrt(v.reduce((a, x) => a + (x - m) ** 2, 0) / Math.max(1, v.length - 1));
  let w = nice(((3.49 * sd) / Math.cbrt(v.length)) * 0.8 || Math.abs(lo) * 0.1 || 1);
  while ((hi - lo) / w > 60) w = nextNice(w);
  if (ints && w < 1) w = 1;
  const a0 = Math.floor(lo / w + 1e-9) * w, n = Math.max(1, Math.floor((hi - a0) / w + 1e-9) + 1), bins = Array.from({ length: n }, (_, i) => ({ a: clean(a0 + i * w), b: clean(a0 + (i + 1) * w), n: 0 }));
  for (const x of v) bins[Math.min(n - 1, Math.floor((x - a0) / w + 1e-9))].n++;
  if (n > 1 && hi === bins[n - 1].a && bins[n - 1].n <= v.length * 0.02 && !ints) { bins[n - 2].n += bins[n - 1].n; bins.pop(); }
  return { bins, width: w };
}

// ---- paths ------------------------------------------------------------------------------------------------------
export const F = (n: number) => { const x = Math.round(n * 100) / 100; return Object.is(x, -0) || !Number.isFinite(x) ? 0 : x; };
export type XY = readonly [number, number, ...unknown[]];
export function linePath(p: XY[], curve: 'line' | 'mono' | 'free' = 'line'): string {
  if (!p.length) return '';
  let d = `M${F(p[0][0])},${F(p[0][1])}`;
  if (curve === 'line' || p.length < 3) { for (let i = 1; i < p.length; i++) d += `L${F(p[i][0])},${F(p[i][1])}`; return d; }
  const n = p.length, tx: number[] = [], ty: number[] = [];
  if (curve === 'free') for (let i = 0; i < n; i++) { const a = p[Math.max(0, i - 1)], b = p[Math.min(n - 1, i + 1)]; tx.push((b[0] - a[0]) / 6); ty.push((b[1] - a[1]) / 6); }
  else { // monotone cubic: never overshoots the data
    const dx = p.slice(1).map((q, i) => q[0] - p[i][0]), sl = dx.map((x, i) => (x ? (p[i + 1][1] - p[i][1]) / x : 0));
    for (let i = 0; i < n; i++) {
      const a = sl[i - 1], b = sl[i];
      const m = i === 0 ? b : i === n - 1 ? a : a * b <= 0 ? 0 : (3 * (dx[i - 1] + dx[i])) / ((2 * dx[i] + dx[i - 1]) / a + (dx[i] + 2 * dx[i - 1]) / b);
      ty.push(m);
    }
    for (let i = 1; i < n; i++) { const h = dx[i - 1] / 3; d += `C${F(p[i - 1][0] + h)},${F(p[i - 1][1] + ty[i - 1] * h)} ${F(p[i][0] - h)},${F(p[i][1] - ty[i] * h)} ${F(p[i][0])},${F(p[i][1])}`; }
    return d;
  }
  for (let i = 1; i < n; i++) d += `C${F(p[i - 1][0] + tx[i - 1])},${F(p[i - 1][1] + ty[i - 1])} ${F(p[i][0] - tx[i])},${F(p[i][1] - ty[i])} ${F(p[i][0])},${F(p[i][1])}`;
  return d;
}
/** Rectangle with only the data end rounded. */
export function barPath(x: number, y: number, w: number, h: number, end: 'top' | 'bottom' | 'left' | 'right' | 'none', r = 4): string {
  r = end === 'none' ? 0 : Math.min(r, end === 'top' || end === 'bottom' ? w / 2 : h / 2, end === 'top' || end === 'bottom' ? h : w);
  if (r < 0.5) return `M${F(x)},${F(y)}h${F(w)}v${F(h)}h${F(-w)}z`;
  const R = F(r), q = (dx: number, dy: number) => `a${R},${R} 0 0 1 ${F(dx)},${F(dy)}`;
  if (end === 'top') return `M${F(x)},${F(y + h)}v${F(r - h)}${q(r, -r)}h${F(w - 2 * r)}${q(r, r)}v${F(h - r)}z`;
  if (end === 'bottom') return `M${F(x + w)},${F(y)}v${F(h - r)}${q(-r, r)}h${F(2 * r - w)}${q(-r, -r)}v${F(r - h)}z`;
  if (end === 'right') return `M${F(x)},${F(y)}h${F(w - r)}${q(r, r)}v${F(h - 2 * r)}${q(-r, r)}h${F(r - w)}z`;
  return `M${F(x + w)},${F(y + h)}h${F(r - w)}${q(-r, -r)}v${F(2 * r - h)}${q(r, -r)}h${F(w - r)}z`;
}
export function arcPath(cx: number, cy: number, r0: number, r1: number, a: number, b: number): string {
  if (b - a >= Math.PI * 2 - 1e-6) { const c = (r: number, s: 0 | 1) => `M${F(cx)},${F(cy - r)}A${F(r)},${F(r)} 0 1 ${s} ${F(cx)},${F(cy + r)}A${F(r)},${F(r)} 0 1 ${s} ${F(cx)},${F(cy - r)}z`; return c(r1, 1) + (r0 > 0 ? c(r0, 0) : ''); }
  const P = (r: number, t: number) => `${F(cx + r * Math.sin(t))},${F(cy - r * Math.cos(t))}`, big = b - a > Math.PI ? 1 : 0;
  return `M${P(r1, a)}A${F(r1)},${F(r1)} 0 ${big} 1 ${P(r1, b)}` + (r0 > 0 ? `L${P(r0, b)}A${F(r0)},${F(r0)} 0 ${big} 0 ${P(r0, a)}z` : `L${F(cx)},${F(cy)}z`);
}

export interface Box { x: number; y: number; w: number; h: number }
/** Greedy label placement: a label goes to the first candidate spot that is inside `bounds` and free. */
export class Placer {
  private taken: Box[] = [];
  constructor(readonly bounds: Box) {}
  block(b: Box) { this.taken.push(b); }
  free(b: Box) {
    const g = this.bounds;
    if (b.x < g.x - 0.5 || b.y < g.y - 0.5 || b.x + b.w > g.x + g.w + 0.5 || b.y + b.h > g.y + g.h + 0.5) return false;
    for (const t of this.taken) if (b.x < t.x + t.w && t.x < b.x + b.w && b.y < t.y + t.h && t.y < b.y + b.h) return false;
    return true;
  }
  place(spots: Box[]): Box | null { for (const s of spots) if (this.free(s)) { this.taken.push(s); return s; } return null; }
}
