import type { ReactNode } from 'react';
import type { DateUnit, ResolvedChart } from '../../core/chartData.js';
import type { Locale } from '../../core/locale.js';
import type { ChartSpec } from '../../core/model.js';
import { axisFormat, dateLabel, F, fit, fmtValue, niceDomain, scale, textW, timeTicks, wrap, type Box, type Scale, type Theme } from './util.js';

export interface Env {
  chart: ResolvedChart; spec: ChartSpec; w: number; h: number; T: Theme; L: Locale;
  /** Keys of legend entries switched off. */ hidden: ReadonlySet<string>;
  /** Unique prefix for ids and animation classes. */ id: string;
  /** Font size of axis text. */ fs: number;
  color(i: number, own?: string): string;
}
export interface TipRow { color?: string; name: string; value: string; strong?: boolean; dash?: boolean }
/** What the pointer is on: tooltip content, its anchor, and an overlay highlighting the mark. */
export interface Hit { key: string; title?: string; rows: TipRow[]; x: number; y: number; mark?: ReactNode }
export interface LegendItem { key: string; label: string; color: string; shape: 'rect' | 'line' | 'dash' | 'dot'; off: boolean }
export interface Plot { body: ReactNode; hit?(x: number, y: number): Hit | null; stops?: number; stop?(i: number): Hit | null }

export type Anchor = 'start' | 'middle' | 'end';
export function Txt(key: string | number, x: number, y: number, s: string, size: number, fill: string, o: { a?: Anchor; b?: boolean; halo?: string; rot?: number; num?: boolean; o?: number } = {}): ReactNode {
  return <text key={key} x={F(x)} y={F(y)} fontSize={size} fill={fill} textAnchor={o.a === 'start' ? undefined : o.a} fontWeight={o.b ? 600 : undefined} opacity={o.o}
    transform={o.rot ? `rotate(${o.rot} ${F(x)} ${F(y)})` : undefined} stroke={o.halo} strokeWidth={o.halo ? 3 : undefined} strokeLinejoin={o.halo ? 'round' : undefined} paintOrder={o.halo ? 'stroke' : undefined}
    style={o.num ? NUM : undefined}>{s}</text>;
}
const NUM = { fontVariantNumeric: 'tabular-nums' };

export interface ValueAxis { min: number; max: number; nf?: string; /** Integers only. */ whole?: boolean; /** Extra pixels above the largest value, for labels. */ room?: number; /** Pixels below the smallest. */ below?: number; /** Data limits are exact (100% charts). */ exact?: boolean }
export type CatAxis =
  | { kind: 'band'; labels: string[]; dates?: number[] | null; unit?: DateUnit; levels?: string[][]; /** First and last point sit on the plot edges. */ edge?: boolean }
  | { kind: 'time'; lo: number; hi: number; inset: number; unit?: DateUnit }
  | { kind: 'num'; min: number; max: number; nf?: string; ticks?: number[]; tight?: boolean; /** Pixels kept free inside both ends. */ inset?: number };
export interface Frame { P: Box; Y: Scale; Y2: Scale | null; X: Scale | null; px(i: number): number; bw: number; grid: ReactNode; axes: ReactNode }

const TILT = Math.SQRT1_2;
interface CatText { x: number; lines: string[]; tilt?: boolean }
const SEQ = /^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)|^\W?\d|^(q|qtr|w|wk|week|day|fy|h) ?\d/i;

/** Decide between flat, wrapped, thinned and tilted category labels. */
function catLabels(env: Env, ax: Extract<CatAxis, { kind: 'band' }>, px: (i: number) => number, bw: number, box: Box, custom?: string): { items: CatText[]; h: number } {
  const { L, fs } = env, n = ax.labels.length, lh = fs + 3;
  if (!n) return { items: [], h: 4 };
  const fast = n > 2000 ? ax.labels.filter((_, i) => i % Math.ceil(n / 2000) === 0) : ax.labels;
  if (ax.dates && ax.unit && ax.unit !== 'time' && !custom) {
    const lab = (i: number) => dateLabel(ax.dates![i], ax.unit as 'day', L), w = ax.unit === 'year' ? textW('2024', fs) : ax.unit === 'month' ? Math.max(...L.monthsShort.map((m) => textW(m, fs))) : textW('Mar 28', fs);
    const min = Math.ceil((w + (ax.unit === 'day' ? 14 : 6)) / bw), k = (ax.unit === 'month' ? [1, 2, 3, 4, 6, 12, 24, 36, 60, 120] : ax.unit === 'day' ? [1, 2] : [1, 2, 5, 10, 20, 25, 50, 100]).find((x) => x >= min) ?? min;
    if (ax.unit === 'day' && k > 2) { // calendar-aligned ticks, placed on the first slot at or after each date
      let j = 0;
      return { h: 6 + lh * 2, items: timeTicks(ax.dates[0], ax.dates[n - 1], bw * n, L, fs).map((t) => { while (j < n - 1 && ax.dates![j] < t.v) j++; return { x: px(j), lines: t.sub ? [t.label, t.sub] : [t.label] }; }) };
    }
    const items: CatText[] = []; let prev = '';
    for (let i = 0; i < n; i += k) { const y = ax.unit === 'year' ? '' : dateLabel(ax.dates[i], 'year', L); items.push({ x: px(i), lines: y !== prev ? [lab(i), y] : [lab(i)] }); prev = y; }
    return { items, h: 6 + lh * (ax.unit === 'year' ? 1 : 2) };
  }
  const texts = custom && ax.dates ? ax.dates.map((d) => fmtValue(d, custom, L)) : ax.labels;
  let widest = 0; for (const t of fast) widest = Math.max(widest, textW(t, fs));
  const flat = (k: number) => { const items: CatText[] = []; for (let i = 0; i < n; i += k) if (texts[i]) items.push({ x: px(i), lines: [texts[i]] }); return { items, h: 6 + lh }; };
  if (widest + 8 <= bw) return flat(1);
  const seq = n > 6 && fast.every((t) => !t || SEQ.test(t));
  if (seq || n > Math.max(24, box.w / 16)) { const need = Math.ceil((Math.min(widest, 160) + 12) / bw), k = [1, 2, 3, 4, 5, 6, 10, 12, 15, 20, 25, 30, 50].find((x) => x >= need) ?? Math.ceil(need / 50) * 50; if (widest <= 160 || n > 60) { const f = flat(k); f.items = f.items.map((x) => ({ ...x, lines: [fit(x.lines[0], 160, fs)] })); return f; } }
  if (bw >= 34) {
    const max = env.h > 260 ? 3 : 2, w = texts.map((t) => wrap(t, bw - 4, max, fs));
    if (w.every((x) => x.whole)) return { items: w.map((x, i) => ({ x: px(i), lines: x.lines })), h: 6 + lh * Math.max(...w.map((x) => x.lines.length)) };
  }
  const k = Math.max(1, Math.ceil(15 / bw)), cap = Math.min(widest, 130, (box.h * 0.3) / TILT), items: CatText[] = [];
  for (let i = 0; i < n; i += k) items.push({ x: px(i), tilt: true, lines: [fit(texts[i], Math.max(18, Math.min(cap, (px(i) - box.x) / TILT + 2)), fs)] });
  return { items, h: 8 + Math.max(...items.map((x) => textW(x.lines[0], fs))) * TILT + fs * 0.6 };
}

/** Lay out axes inside `box` and return the plot rectangle, scales and axis artwork. */
export function frame(env: Env, box: Box, y: ValueAxis, x: CatAxis, o: { y2?: ValueAxis; horizontal?: boolean } = {}): Frame {
  const { spec, T, L, fs } = env, xo = spec.xAxis ?? {}, yo = spec.yAxis ?? {}, y2o = spec.y2Axis ?? {}, lh = fs + 3;
  const gridOn = yo.gridlines !== false, titleSize = fs, n = x.kind === 'band' ? x.labels.length : 0;
  const grid: ReactNode[] = [], axes: ReactNode[] = [], small = env.h < 200;
  const dom = (a: ValueAxis, ao: typeof yo, px: number, want: number, exact?: number, per = fs + 9) => {
    let { min, max } = a;
    const s = max - min || Math.abs(max) || 1;
    if (!ao.log) { if (a.room && ao.max === undefined && max > 0) max += (s * a.room) / Math.max(40, px - a.room); if (a.below && ao.min === undefined && min < 0) min -= (s * a.below) / Math.max(40, px - a.below); }
    return a.exact ? niceDomain(min, max, want, { ...ao, min: ao.min ?? min, max: ao.max ?? max }) : niceDomain(min, max, want, ao, exact, a.whole, Math.floor(px / per));
  };
  const flipX = !!xo.reverse;

  if (o.horizontal && x.kind === 'band') {
    let widest = 0; for (const t of x.labels) widest = Math.max(widest, textW(t, fs));
    const lev = xo.hidden ? [] : x.levels ?? [], levW = lev.map((l) => Math.min(90, Math.max(...l.map((t) => textW(t, fs))) + 12));
    const tY = yo.title ? lh + 6 : 0, tX = xo.title ? lh + 4 : 0, bottom = (yo.hidden ? 4 : lh + 6) + tY, H = Math.max(10, box.h - bottom - 4), bh = H / Math.max(1, n);
    const two = bh >= 2 * lh + 2, cap = box.w * (two ? 0.3 : 0.36), catW = xo.hidden ? 0 : Math.min(widest, cap) + 2;
    const left = tX + levW.reduce((a, b) => a + b, 0) + (xo.hidden ? 2 : catW + 8);
    let W = Math.max(10, box.w - left - 10), d = dom(y, yo, W, 5, undefined, 60), f = axisFormat(d.ticks, d.step, y.nf, yo.format, L);
    for (let k = 0; k < 2; k++) {
      const lw = Math.max(...d.ticks.map((t) => textW(f(t), fs)), 8);
      W = Math.max(10, box.w - left - Math.max(6, lw / 2));
      d = dom(y, yo, W, Math.max(2, Math.min(8, Math.floor(W / (lw + 28)))), undefined, lw + 14); f = axisFormat(d.ticks, d.step, y.nf, yo.format, L);
    }
    const P = { x: box.x + left, y: box.y + 4, w: W, h: H }, Y = yo.reverse ? scale(d, P.x + P.w, P.x) : scale(d, P.x, P.x + P.w);
    const px = (i: number) => P.y + ((flipX ? n - 1 - i : i) + 0.5) * bh;
    if (gridOn) for (const t of d.ticks) if (Math.abs(Y(t) - Y.zero) > 0.5) grid.push(<path key={'g' + t} d={`M${F(Y(t))},${F(P.y)}v${F(P.h)}`} stroke={T.grid} />);
    if (!yo.hidden) d.ticks.forEach((t) => axes.push(Txt('y' + t, Y(t), P.y + P.h + lh + 1, f(t), fs, T.muted, { a: 'middle', num: true })));
    axes.push(<path key="base" d={`M${F(Y.zero)},${F(P.y)}v${F(P.h)}`} stroke={T.axis} />);
    if (!xo.hidden) {
      const k = Math.max(1, Math.ceil((fs + 2) / bh));
      for (let i = 0; i < n; i += k) {
        const l = two ? wrap(x.labels[i], catW, 2, fs).lines : [fit(x.labels[i], catW, fs)];
        l.forEach((t, j) => axes.push(Txt(`c${i}-${j}`, P.x - 8, px(i) + fs * 0.35 + (j - (l.length - 1) / 2) * lh, t, fs, T.muted, { a: 'end' })));
      }
      let at = box.x + tX;
      lev.forEach((l, j) => { groups(l).forEach(([a, b, t], g) => { const m = (px(a) + px(b)) / 2, e = Math.min(px(a), px(b)) - bh / 2; axes.push(Txt(`l${j}-${g}`, at, m + fs * 0.35, fit(t, levW[j] - 8, fs, true), fs, T.ink, { b: true })); if (g) axes.push(<path key={`lg${j}-${g}`} d={`M${F(at)},${F(flipX ? e + (b - a + 1) * bh : e)}H${F(P.x)}`} stroke={T.grid} />); }); at += levW[j]; });
    }
    if (yo.title) axes.push(Txt('yt', P.x + P.w / 2, box.y + box.h - 3, fit(yo.title, P.w, titleSize), titleSize, T.muted, { a: 'middle' }));
    if (xo.title) axes.push(Txt('xt', box.x + fs, P.y + P.h / 2, fit(xo.title, P.h, titleSize), titleSize, T.muted, { a: 'middle', rot: -90 }));
    return { P, Y, Y2: null, X: null, px, bw: bh, grid, axes };
  }

  const tY = yo.title && !yo.hidden ? lh + 4 : 0, tY2 = o.y2 && y2o.title && !y2o.hidden ? lh + 4 : 0, tX = xo.title ? lh + 5 : 0;
  const lev = x.kind === 'band' && !xo.hidden ? x.levels ?? [] : [];
  let bottom = xo.hidden ? 4 : lh + 6, P: Box = box, d = niceDomain(0, 1, 4), d2: typeof d | null = null, f: (v: number) => string = String, f2 = f, cl: { items: CatText[]; h: number } = { items: [], h: 0 };
  let px = (_i: number) => 0, bw = 1, X: Scale | null = null, fx: (v: number) => string = String, tt: ReturnType<typeof timeTicks> = [];
  for (let k = 0; k < 3; k++) {
    const H = Math.max(10, box.h - bottom - tX - lev.length * (lh + 5) - 6), want = Math.max(2, Math.min(8, Math.floor(H / (small ? 32 : 46))));
    d = dom(y, yo, H, want); f = axisFormat(d.ticks, d.step, y.nf, yo.format, L);
    const lw = yo.hidden ? 0 : Math.max(...d.ticks.map((t) => textW(f(t), fs)), 0) + 8;
    let rw = 0;
    if (o.y2) { d2 = dom(o.y2, y2o, H, want, d.log || y2o.log || y2o.min !== undefined || y2o.max !== undefined ? undefined : Math.max(1, d.ticks.length - 1)); f2 = axisFormat(d2.ticks, d2.step, o.y2.nf, y2o.format, L); rw = y2o.hidden ? 0 : Math.max(...d2.ticks.map((t) => textW(f2(t), fs)), 0) + 8; }
    const left = tY + lw, right = tY2 + rw || (x.kind === 'band' && !x.edge ? 2 : 10);
    P = { x: box.x + left, y: box.y + 6, w: Math.max(10, box.w - left - right), h: H };
    if (x.kind === 'band') {
      const edge = x.edge && n > 1, Q = P;
      bw = edge ? P.w / (n - 1) : P.w / Math.max(1, n);
      const step = bw, off = edge ? 0 : 0.5; px = (i) => Q.x + ((flipX ? n - 1 - i : i) + off) * step;
      if (!xo.hidden) { cl = catLabels(env, x, px, bw, { ...box, x: box.x }, xo.format); bottom = cl.h; }
    } else if (x.kind === 'time') {
      const a = P.x + x.inset, b = P.x + P.w - x.inset, dd = { lo: x.lo, hi: x.hi, step: 1, ticks: [], log: false };
      X = flipX ? scale(dd, b, a) : scale(dd, a, b);
      tt = timeTicks(xo.min ?? x.lo, xo.max ?? x.hi, P.w - 2 * x.inset, L, fs, xo.format, x.unit);
      bottom = xo.hidden ? 4 : 6 + lh * (tt.some((t) => t.sub) ? 2 : 1);
    } else {
      let q = niceDomain(x.min, x.max, Math.max(2, Math.min(10, Math.floor(P.w / 80))), x.tight ? { ...xo, min: xo.min ?? x.min, max: xo.max ?? x.max } : xo);
      if (x.ticks) q = { ...q, ticks: x.ticks, step: x.ticks.length > 1 ? x.ticks[1] - x.ticks[0] : 1 };
      fx = axisFormat(q.ticks, q.step, x.nf, xo.format, L);
      const tw = Math.max(...q.ticks.map((t) => textW(fx(t), fs)), 1), every = Math.max(1, Math.ceil((tw + 10) / (P.w / Math.max(1, q.ticks.length - 1))));
      if (every > 1) q = { ...q, ticks: q.ticks.filter((_, i) => i % every === 0) };
      const e = x.inset ?? 0;
      X = flipX ? scale(q, P.x + P.w - e, P.x + e) : scale(q, P.x + e, P.x + P.w - e);
    }
  }
  const Y = yo.reverse ? scale(d, P.y, P.y + P.h) : scale(d, P.y + P.h, P.y), Y2 = d2 && (y2o.reverse ? scale(d2, P.y, P.y + P.h) : scale(d2, P.y + P.h, P.y));
  const floor = P.y + P.h;
  if (gridOn) for (const t of d.ticks) if (Math.abs(Y(t) - Y.zero) > 0.5) grid.push(<path key={'g' + t} d={`M${F(P.x)},${F(Y(t))}h${F(P.w)}`} stroke={T.grid} />);
  if (!yo.hidden) d.ticks.forEach((t) => axes.push(Txt('y' + t, P.x - 8, Y(t) + fs * 0.35, f(t), fs, T.muted, { a: 'end', num: true })));
  if (Y2 && !y2o.hidden) Y2.ticks.forEach((t) => axes.push(Txt('z' + t, P.x + P.w + 8, Y2(t) + fs * 0.35, f2(t), fs, T.muted, { num: true })));
  const clampX = (c: number, w: number) => Math.max(box.x + w / 2, Math.min(box.x + box.w - w / 2, c));
  if (X) {
    const at = X, list = x.kind === 'time' ? tt.map((t) => ({ v: t.v, lines: t.sub ? [t.label, t.sub] : [t.label] })) : at.ticks.map((v) => ({ v, lines: [fx(v)] }));
    for (const { v, lines } of list) {
      const p = at(v);
      if (p < P.x - 1 || p > P.x + P.w + 1) continue;
      if (xo.gridlines ?? (x.kind === 'num' && !x.ticks)) grid.push(<path key={'v' + v} d={`M${F(p)},${F(P.y)}v${F(P.h)}`} stroke={T.grid} />);
      else if (!xo.hidden) axes.push(<path key={'k' + v} d={`M${F(p)},${F(floor)}v4`} stroke={T.axis} />);
      if (!xo.hidden) lines.forEach((t, j) => axes.push(Txt(`x${v}-${j}`, clampX(p, textW(t, fs)), floor + 5 + fs + j * lh, t, fs, T.muted, { a: 'middle', num: true, o: j ? 0.8 : undefined })));
    }
  } else if (!xo.hidden) {
    if (xo.gridlines) for (let i = 1; i < n && n < 400; i++) grid.push(<path key={'v' + i} d={`M${F(px(i) - (flipX ? -bw : bw) / 2)},${F(P.y)}v${F(P.h)}`} stroke={T.grid} />);
    cl.items.forEach((t, i) => t.lines.forEach((s, j) => axes.push(t.tilt
      ? Txt(`x${i}`, t.x + fs * 0.35, floor + 8 + fs * 0.35, s, fs, T.muted, { a: 'end', rot: -45 })
      : Txt(`x${i}-${j}`, clampX(t.x, textW(s, fs)), floor + 5 + fs + j * lh, s, fs, T.muted, { a: 'middle' }))));
    let at = floor + bottom + 2;
    [...lev].reverse().forEach((l, j) => {
      groups(l).forEach(([a, b, t], g) => {
        const c = (px(a) + px(b)) / 2, w = (b - a + 1) * bw, e = Math.max(px(a), px(b)) + bw / 2;
        axes.push(Txt(`l${j}-${g}`, c, at + fs, fit(t, w - 6, fs, true), fs, T.ink, { a: 'middle', b: true }));
        if (e < P.x + P.w - 1) axes.push(<path key={`lg${j}-${g}`} d={`M${F(e)},${F(floor)}V${F(at + lh)}`} stroke={T.grid} />);
      });
      at += lh + 5;
    });
  }
  axes.push(<path key="base" d={`M${F(P.x)},${F(Y.zero)}h${F(P.w)}`} stroke={T.axis} />);
  if (tY) axes.push(Txt('yt', box.x + fs, P.y + P.h / 2, fit(yo.title!, P.h, titleSize), titleSize, T.muted, { a: 'middle', rot: -90 }));
  if (tY2) axes.push(Txt('y2t', box.x + box.w - fs * 0.4, P.y + P.h / 2, fit(y2o.title!, P.h, titleSize), titleSize, T.muted, { a: 'middle', rot: -90 }));
  if (xo.title) axes.push(Txt('xt', P.x + P.w / 2, box.y + box.h - 3, fit(xo.title, P.w, titleSize), titleSize, T.muted, { a: 'middle' }));
  return { P, Y, Y2, X, px, bw, grid, axes };
}
/** Runs of equal labels as [first, last, label]. */
function groups(l: string[]): [number, number, string][] {
  const out: [number, number, string][] = [];
  l.forEach((t, i) => { const g = out[out.length - 1]; if (g && g[2] === t) g[1] = i; else out.push([i, i, t]); });
  return out;
}
