import type { ReactNode } from 'react';
import type { ResolvedSeries } from '../../core/chartData.js';
import { isDateFormat } from '../../core/numfmt.js';
import { frame, Txt, type CatAxis, type Env, type Frame, type Hit, type LegendItem, type Plot, type TipRow, type ValueAxis } from './frame.js';
import { arcPath, barPath, compact, decimate, F, fmtValue, histogram, inkOn, linePath, mix, Placer, quantile, textW, trend, trendName, type Box, type XY } from './util.js';

type Mark = 'column' | 'line' | 'area';
interface Lane { s: ResolvedSeries; mark: Mark; y2: boolean; color: string; stacked: boolean; /** Plotted span per category. */ a: number[]; b: (number | null)[] }
export const labelTextSize = 11;
const LB = labelTextSize;

export const seriesColor = (env: Env, s: ResolvedSeries) => env.color(s.index, env.spec.series[s.index]?.color);
export const visible = (env: Env) => env.chart.series.filter((s) => !env.hidden.has('s' + s.index));
export function markOf(env: Env, k: number): Mark {
  const { spec } = env, t = spec.type, own = spec.series[env.chart.series[k].index]?.type;
  if (t.startsWith('bar')) return 'column';
  if (own) return own === 'scatter' ? 'line' : own;
  if (t.startsWith('line')) return 'line';
  if (t.startsWith('area')) return 'area';
  return t === 'combo' && k > 0 && k === env.chart.series.length - 1 && !spec.series.some((q) => q.type) ? 'line' : 'column';
}
export function seriesLegend(env: Env): LegendItem[] {
  const { chart, spec } = env, dots = /^(scatter|bubble)/.test(spec.type), out: LegendItem[] = [];
  chart.series.forEach((s, k) => {
    const color = seriesColor(env, s), off = env.hidden.has('s' + s.index);
    out.push({ key: 's' + s.index, label: s.name, color, off, shape: dots ? 'dot' : /^radar/.test(spec.type) || markOf(env, k) === 'line' ? 'line' : 'rect' });
    const own = spec.series[s.index];
    if (own?.trendline && !/^(radar|bar)/.test(spec.type)) out.push({ key: 't' + s.index, label: `${trendName(own)} (${s.name})`, color, off: off || env.hidden.has('t' + s.index), shape: 'dash' });
  });
  return out;
}
const labelsOn = (env: Env, s: ResolvedSeries) => env.spec.series[s.index]?.labels ?? !!env.spec.labels;
/** Label text for a run of marks: full numbers when all fit in `max`, otherwise K/M/B for every one of them. */
function labeller(env: Env, vals: (number | null)[], nf: string | undefined, max: number): (v: number) => string {
  for (const v of vals) if (v !== null && textW(fmtValue(v, nf, env.L), LB) > max) return (x) => compact(x, nf, env.L);
  return (v) => fmtValue(v, nf, env.L);
}
const short = (env: Env, v: number, nf: string | undefined, max: number) => { const t = fmtValue(v, nf, env.L); return textW(t, LB) <= max ? t : compact(v, nf, env.L); };
const labelBox = (cx: number, cy: number, w: number): Box => ({ x: cx - w / 2 - 2, y: cy - LB * 0.62, w: w + 4, h: LB * 1.25 });
const clipOf = (env: Env, P: Box) => <clipPath key="clip" id={env.id + 'c'}><rect x={F(P.x - 1)} y={F(P.y - 6)} width={F(P.w + 2)} height={F(P.h + 12)} /></clipPath>;
const fixedRange = (env: Env) => [env.spec.yAxis, env.spec.y2Axis, env.spec.xAxis].some((a) => a && (a.min !== undefined || a.max !== undefined));
/** Automatic limits as in Excel: start at zero unless the values vary by less than a sixth of their size. */
function autoLimits(lo: number, hi: number, zero: boolean): [number, number] {
  if (!Number.isFinite(lo)) return [0, 1];
  if (zero || (lo > 0 && hi - lo > hi / 6)) lo = Math.min(lo, 0);
  if (zero || (hi < 0 && hi - lo > -lo / 6)) hi = Math.max(hi, 0);
  return [lo, hi];
}
function dots(pts: XY[], color: string, T: Env['T'], key: string, r = 4): ReactNode {
  return <path key={key} d={pts.map(([x, y]) => arcPath(x, y, 0, r, 0, Math.PI * 2)).join('')} fill={color} stroke={T.surface} strokeWidth={2} paintOrder="stroke" />;
}
const ring = (x: number, y: number, color: string, T: Env['T'], key: string | number, r = 4.5) => <circle key={key} cx={F(x)} cy={F(y)} r={r} fill={color} stroke={T.surface} strokeWidth={2} />;

// ---- column, bar, line, area, combo -------------------------------------------------------------------------------
export function cartesian(env: Env, box: Box): Plot {
  const { chart, spec, T, L } = env, type = spec.type, n = chart.categories.length, horizontal = type.startsWith('bar');
  const pile = type === 'combo' ? spec.stack : undefined, mode = /100$/.test(type) || pile === 'percent' ? 'pct' : /Stacked$/.test(type) || pile ? 'stack' : 'none', base: Mark = type.startsWith('line') ? 'line' : type.startsWith('area') || (pile && !chart.series.some((_, k) => markOf(env, k) === 'column')) ? 'area' : 'column';
  const lanes: Lane[] = [];
  chart.series.forEach((s, k) => { if (!env.hidden.has('s' + s.index)) { const mark = markOf(env, k); lanes.push({ s, mark, color: seriesColor(env, s), y2: !horizontal && !!spec.series[s.index]?.secondary, stacked: mode !== 'none' && mark === base, a: [], b: [] }); } });
  const pctTotal = mode === 'pct' ? chart.categories.map((_, i) => lanes.reduce((t, l) => t + (l.stacked ? Math.abs(l.s.values[i] ?? 0) : 0), 0)) : [];
  for (const y2 of [false, true]) {
    const pos = new Float64Array(n), neg = new Float64Array(n);
    for (const l of lanes) if (l.y2 === y2) for (let i = 0; i < n; i++) {
      const v = l.s.values[i];
      if (!l.stacked) { l.a.push(0); l.b.push(v); continue; }
      if (v === null && base === 'column') { l.a.push(0); l.b.push(null); continue; }
      const x = mode === 'pct' ? (pctTotal[i] ? (v ?? 0) / pctTotal[i] : 0) : v ?? 0, acc = base === 'column' && x < 0 ? neg : pos;
      l.a.push(acc[i]); acc[i] += x; l.b.push(acc[i]);
    }
  }
  const cols = lanes.filter((l) => l.mark === 'column'), hasCols = cols.length > 0;
  const axisOf = (y2: boolean): ValueAxis | undefined => {
    const ls = lanes.filter((l) => l.y2 === y2);
    if (!ls.length) return undefined;
    let lo = Infinity, hi = -Infinity; const log = (y2 ? spec.y2Axis : spec.yAxis)?.log;
    for (const l of ls) for (let i = 0; i < n; i++) { const b = l.b[i]; if (b === null || (log && b <= 0)) continue; if (b < lo) lo = b; if (b > hi) hi = b; if (l.stacked) { if (l.a[i] < lo) lo = l.a[i]; if (l.a[i] > hi) hi = l.a[i]; } }
    if (mode === 'pct' && ls.every((l) => l.stacked)) return { min: lo < -1e-9 ? -1 : 0, max: hi > 1e-9 ? 1 : 0, nf: '0%', exact: true };
    if (!log) [lo, hi] = autoLimits(lo, hi, ls.some((l) => l.mark !== 'line' || l.stacked)); else if (!Number.isFinite(lo)) [lo, hi] = [1, 10];
    const lab = ls.some((l) => labelsOn(env, l.s) && !l.stacked), room = lab ? (horizontal ? Math.max(...ls.map((l) => Math.max(0, ...l.s.values.slice(0, 200).map((v) => (v === null ? 0 : textW(short(env, v, l.s.nf, 60), LB)))))) + 8 : 18) : 0;
    return { min: lo, max: hi, nf: ls[0].s.nf, room, below: room };
  };
  const one = axisOf(false) ?? axisOf(true) ?? { min: 0, max: 1 }, two = axisOf(false) ? axisOf(true) : undefined;
  if (!two) for (const l of lanes) l.y2 = false;
  const time = !hasCols && !!chart.dates && chart.dates.length > 1 && chart.dates[n - 1] > chart.dates[0];
  const ax: CatAxis = time ? { kind: 'time', lo: chart.dates![0], hi: chart.dates![n - 1], inset: lanes.every((l) => l.mark === 'area') ? 0 : 6, unit: chart.dateUnit }
    : { kind: 'band', labels: chart.categories, dates: hasCols ? chart.dates : null, unit: chart.dateUnit, levels: chart.levels, edge: !hasCols && lanes.length > 0 && lanes.every((l) => l.mark === 'area') };
  const fr = frame(env, box, one, ax, { y2: two, horizontal }), { P } = fr;
  const pos = time ? (i: number) => fr.X!(chart.dates![i]) : fr.px, Yof = (l: Lane) => (l.y2 && fr.Y2 ? fr.Y2 : fr.Y);
  const log = (l: Lane) => Yof(l).log, body: ReactNode[] = [], over: ReactNode[] = [], lines: ReactNode[] = [], areas: ReactNode[] = [], defs: ReactNode[] = [];
  const placer = new Placer({ x: P.x, y: box.y - 2, w: horizontal ? box.x + box.w - P.x : P.w, h: P.h + (P.y - box.y) + 2 }), texts: ReactNode[] = [];
  const say = (key: string, t: string, spots: [number, number][], fill = T.ink, halo: string | undefined = T.surface) => {
    const w = textW(t, LB), at = placer.place(spots.map(([x, y]) => labelBox(x, y, w)));
    if (at) texts.push(Txt(key, at.x + at.w / 2, at.y + at.h - LB * 0.27, t, LB, fill, { a: 'middle', halo }));
    return !!at;
  };

  // bars: one path per series
  if (hasCols) {
    const slots = new Map<Lane, number>(), keys: string[] = [];
    cols.forEach((l, i) => { const k = l.stacked ? 'st' + l.y2 : 'x' + i; let at = keys.indexOf(k); if (at < 0) { at = keys.length; keys.push(k); } slots.set(l, at); });
    const k = keys.length, slot = (fr.bw * (k === 1 ? 0.64 : 0.78)) / k, gap = k === 1 ? 0 : slot > 7 ? 2 : slot > 3 ? 1 : 0, bar = fr.bw < 3.2 && k === 1 ? Math.max(1.4, fr.bw + 0.4) : Math.max(0.75, Math.min(k === 1 ? 52 : 40, slot - gap)), wide = k * (bar + gap) - gap;
    // labels that cannot all fit would show in an arbitrary pattern: name the extremes and the latest instead
    const crowded = (l: Lane, txt: (v: number) => string) => !l.stacked && n > 4 && (horizontal ? slot < LB + 1 : k === 1 && Math.max(...l.s.values.map((v) => (v === null ? 0 : textW(txt(v), LB)))) > fr.bw + 2);
    const keyIdx = (l: Lane) => { const o = l.s.values.map((v, i) => [v, i] as const).filter((x) => x[0] !== null).sort((a, b) => a[0]! - b[0]!); return new Set([o[0]?.[1], o[o.length - 1]?.[1], horizontal ? undefined : Math.max(...o.map((x) => x[1]))]); };
    const zero = (l: Lane) => Yof(l).zero, flip = !!spec.xAxis?.reverse;
    const tipOf = cols.map((l) => (l.stacked ? cols.filter((x) => x.stacked && x.y2 === l.y2) : [l]));
    // more bars than pixels: keep the tallest one in each pixel column
    let idx = chart.categories.map((_, i) => i);
    if (fr.bw < 0.7) { const best = new Map<number, number>(), mag = (i: number) => cols.reduce((m, l) => Math.max(m, Math.abs(l.b[i] ?? 0)), 0); for (const i of idx) { const p = Math.round(pos(i)), q = best.get(p); if (q === undefined || mag(i) > mag(q)) best.set(p, i); } idx = [...best.values()]; }
    cols.forEach((l, li) => {
      const Y = Yof(l), at = flip ? k - 1 - slots.get(l)! : slots.get(l)!, on = labelsOn(env, l.s) && idx.length <= 400, txt = on ? labeller(env, l.s.values, l.s.nf, horizontal ? (l.stacked ? 60 : 90) : l.stacked ? bar - 4 : k === 1 ? fr.bw - 2 : Math.max(bar + gap, 44)) : null;
      const only = txt && crowded(l, txt) ? keyIdx(l) : null;
      let d = '';
      for (const i of idx) {
        const v = l.b[i], raw = l.s.values[i];
        if (v === null || raw === null || (log(l) && v <= 0)) continue;
        const x = pos(i) - wide / 2 + at * (bar + gap), a = l.stacked && !(log(l) && l.a[i] <= 0) ? Y(l.a[i]) : zero(l), b = Y(v);
        let p = Math.min(a, b), q = Math.max(a, b);
        const up = horizontal ? b > a : b < a, last = !l.stacked || !tipOf[li].slice(tipOf[li].indexOf(l) + 1).some((m) => (m.s.values[i] ?? 0) * raw > 0);
        if (q - p < 0.01) continue;
        if (!last && q - p > 4) { if (horizontal ? up : !up) q -= 2; else p += 2; } // surface gap between stacked segments
        const end = !last ? 'none' : horizontal ? (up ? 'right' : 'left') : up ? 'top' : 'bottom';
        d += horizontal ? barPath(p, x, q - p, bar, end) : barPath(x, p, bar, q - p, end);
        if (txt && (!only || only.has(i))) {
          const t = mode === 'pct' && l.stacked ? fmtValue(raw / pctTotal[i], '0%', L)  : txt(raw), w = textW(t, LB), c = x + bar / 2;
          if (l.stacked) { if (horizontal ? q - p > w + 8 && bar >= LB + 3 : q - p > LB + 5 && bar > w + 2) say(`b${li}-${i}`, t, [horizontal ? [(p + q) / 2, c] : [c, (p + q) / 2]], inkOn(l.color), 'none'); }
          else say(`b${li}-${i}`, t, [horizontal ? [up ? q + 6 + w / 2 : p - 6 - w / 2, c] : [c, up ? p - 9 : q + 10]]);
        }
      }
      body.push(<path key={'b' + l.s.index} d={d} fill={l.color} />);
    });
  }

  // lines and areas
  const free = lanes.filter((l) => l.mark !== 'column'), curveOf = (l: Lane) => (spec.type === 'lineSmooth' || spec.series[l.s.index]?.smooth ? 'mono' as const : 'line' as const);
  const max = Math.max(200, Math.floor(P.w * 1.5));
  for (const l of free) {
    const Y = Yof(l), runs: [number, number, number][][] = [];
    let cur: [number, number, number][] = [];
    for (let i = 0; i < n; i++) { const v = l.b[i]; if (v === null || (log(l) && v <= 0)) { if (cur.length) runs.push(cur); cur = []; } else cur.push([pos(i), Y(v), i]); }
    if (cur.length) runs.push(cur);
    const curve = curveOf(l), key = l.s.index;
    if (l.mark === 'area') {
      const g = env.id + 'g' + key;
      if (!l.stacked) defs.push(<linearGradient key={g} id={g} x1="0" y1={F(P.y)} x2="0" y2={F(P.y + P.h)} gradientUnits="userSpaceOnUse"><stop offset="0" stopColor={l.color} stopOpacity={0.3} /><stop offset="1" stopColor={l.color} stopOpacity={0.05} /></linearGradient>);
      for (const [k, r0] of runs.entries()) {
        const r = decimate(r0, max), top = linePath(r, curve), under = l.stacked ? r.map((p) => [p[0], Y(l.a[p[2]])] as const).reverse() : null;
        const d = under ? top + 'L' + linePath(under, curve).slice(1) + 'z' : `${top}L${F(r[r.length - 1][0])},${F(Y.zero)}L${F(r[0][0])},${F(Y.zero)}z`;
        areas.push(<path key={`a${key}-${k}`} d={d} fill={l.stacked ? l.color : `url(#${g})`} fillOpacity={l.stacked ? 0.88 : undefined} />);
        if (l.stacked) lines.push(<path key={`e${key}-${k}`} d={top} fill="none" stroke={T.surface} strokeWidth={1.5} strokeLinejoin="round" />);
        else lines.push(<path key={`l${key}-${k}`} d={top} fill="none" stroke={l.color} strokeWidth={2} strokeLinejoin="round" strokeLinecap="round" />);
      }
    } else {
      const halo = hasCols ? <path key={`h${key}`} d={runs.map((r) => linePath(decimate(r, max), curve)).join('')} fill="none" stroke={T.surface} strokeWidth={5} strokeLinejoin="round" strokeLinecap="round" /> : null;
      lines.push(halo, <path key={`l${key}`} d={runs.map((r) => linePath(decimate(r, max), curve)).join('')} fill="none" stroke={l.color} strokeWidth={n > 500 ? 1.5 : 2} strokeLinejoin="round" strokeLinecap="round" />);
    }
    const mk = spec.series[l.s.index]?.marker ?? (l.mark === 'line' && hasCols && n <= 24), all = runs.flat(), solo = runs.filter((r) => r.length === 1).map((r) => r[0]);
    if (mk && all.length * 9 < P.w) lines.push(dots(all, l.color, T, 'm' + key)); else if (solo.length && solo.length < 300) lines.push(dots(solo, l.color, T, 'm' + key, n > 60 ? 2.5 : 4));
  }
  if (n * free.length <= 200) for (const l of free) for (let i = 0; i < n; i++) if (l.b[i] !== null) placer.block({ x: pos(i) - 3, y: Yof(l)(l.b[i]!) - 3, w: 6, h: 6 });
  for (const l of free) if (labelsOn(env, l.s) && n <= 400) {
    // ends and extremes first, the rest only where there is room
    const Y = Yof(l), ok = chart.categories.map((_, i) => i).filter((i) => l.b[i] !== null && l.s.values[i] !== null), by = ok.slice().sort((a, b) => l.b[b]! - l.b[a]!);
    for (const i of new Set([ok[ok.length - 1], ok[0], by[0], by[by.length - 1], ...ok])) if (i !== undefined) {
      const v = l.s.values[i]!, t = mode === 'pct' && l.stacked ? fmtValue(v / (pctTotal[i] || 1), '0%', L) : short(env, v, l.s.nf, 60), w = textW(t, LB), y = Y(l.b[i]!), x = Math.max(P.x + w / 2 + 2, Math.min(P.x + P.w - w / 2 - 2, pos(i)));
      const dn = (l.b[i - 1] ?? l.b[i]!) > l.b[i]! && (l.b[i + 1] ?? l.b[i]!) > l.b[i]!;
      say(`p${l.s.index}-${i}`, t, dn ? [[x, y + 13], [x, y - 11]] : [[x, y - 11], [x, y + 13]]);
    }
  }
  let clip = fixedRange(env);
  if (!horizontal) for (const l of lanes) {
    const tr = spec.series[l.s.index]?.trendline;
    if (!tr || env.hidden.has('t' + l.s.index)) continue;
    const pts: [number, number][] = []; const ix = (i: number) => (time ? chart.dates![i] - chart.dates![0] + 1 : i + 1);
    for (let i = 0; i < n; i++) if (l.b[i] !== null) pts.push([ix(i), l.b[i]!]);
    const at = (x: number) => (time ? fr.X!(x - 1 + chart.dates![0]) : pos(0) + (x - 1) * (n > 1 ? pos(1) - pos(0) : 0)), Y = Yof(l);
    const q = trend(tr, pts, spec.series[l.s.index]?.trendN).filter((p) => !log(l) || p[1] > 0).map(([x, y]) => [at(x), Y(y)] as const);
    clip = true;
    if (q.length > 1) over.push(<path key={'t' + l.s.index} d={linePath(decimate(q, max))} fill="none" stroke={hasCols ? mix(l.color, T.ink, 0.35) : l.color} strokeWidth={1.5} strokeDasharray="6 4" strokeLinecap="round" />);
  }

  const stop = (i: number): Hit | null => {
    if (i < 0 || i >= n) return null;
    const rows: TipRow[] = [], marks: ReactNode[] = [], c = pos(i);
    let top = P.y + P.h;
    for (const l of lanes) {
      const v = l.s.values[i];
      if (v === null) continue;
      const text = fmtValue(v, l.s.nf, L);
      rows.push({ color: l.color, name: l.s.name, value: mode === 'pct' && l.stacked && pctTotal[i] ? `${text} (${fmtValue(v / pctTotal[i], '0.0%', L)})` : text });
      const b = l.b[i]!, y = Yof(l)(b);
      if (l.mark !== 'column' && !(log(l) && b <= 0)) marks.push(ring(c, y, l.color, T, 'r' + l.s.index));
      if (!horizontal) top = Math.min(top, y);
    }
    if (!rows.length) return null;
    if (mode !== 'none' && !horizontal) rows.reverse(); // same order as the stack on screen
    if (mode === 'stack' && rows.length > 1) { const st = lanes.filter((l) => l.stacked); if (st.length > 1) rows.push({ name: 'Total', value: fmtValue(st.reduce((a, l) => a + (l.s.values[i] ?? 0), 0), st[0].s.nf, L), strong: true }); }
    const lv = chart.levels.map((x) => x[i]).filter(Boolean), title = [...lv, chart.categories[i]].filter(Boolean).join(' · ');
    const mark = hasCols ? <g>{horizontal ? <rect x={F(P.x)} y={F(c - fr.bw / 2)} width={F(P.w)} height={F(fr.bw)} fill={T.ink} opacity={0.055} /> : <rect x={F(c - fr.bw / 2)} y={F(P.y)} width={F(Math.max(1, fr.bw))} height={F(P.h)} fill={T.ink} opacity={0.055} />}{marks}</g>
      : <g><path d={`M${F(c)},${F(P.y)}v${F(P.h)}`} stroke={T.muted} opacity={0.6} />{marks}</g>;
    return { key: String(i), title, rows, mark, x: horizontal ? P.x + P.w * 0.5 : c, y: horizontal ? c : Math.min(top, P.y + P.h * 0.4) };
  };
  const hit = (x: number, y: number): Hit | null => {
    if (!n || x < P.x - 8 || x > P.x + P.w + 8 || y < P.y - 8 || y > P.y + P.h + 8) return null;
    const c = horizontal ? y : x;
    let lo = 0, hi = n - 1; const asc = pos(n - 1) >= pos(0);
    while (hi - lo > 1) { const m = (lo + hi) >> 1; if (pos(m) <= c === asc) lo = m; else hi = m; }
    const h = stop(Math.abs(pos(lo) - c) <= Math.abs(pos(hi) - c) ? lo : hi);
    return h && { ...h, x: horizontal ? x : h.x, y: horizontal ? h.y : y };
  };
  const cp = clip ? `url(#${env.id}c)` : undefined, Z = fr.Y.zero;
  return {
    hit, stops: n, stop,
    body: <>
      {defs.length || clip ? <defs>{clip && clipOf(env, P)}{defs}</defs> : null}
      {fr.grid}
      <g clipPath={cp}>
        {areas.length ? <g className={env.id + 'wipe'}>{areas}</g> : null}
        {body.length ? <g className={env.id + (horizontal ? 'grow' : 'rise')} style={{ transformOrigin: horizontal ? `${F(Z)}px 0px` : `0px ${F(Z)}px` }}>{body}</g> : null}
        {lines.length ? <g className={env.id + 'wipe'}>{lines}</g> : null}
        {over.length ? <g className={env.id + 'late'}>{over}</g> : null}
      </g>
      {fr.axes}
      {texts.length ? <g className={env.id + 'late'}>{texts}</g> : null}
    </>,
  };
}

// ---- scatter and bubble -----------------------------------------------------------------------------------------
export function scatter(env: Env, box: Box): Plot {
  const { chart, spec, T, L } = env, bubble = spec.type === 'bubble', join = spec.type === 'scatterLine', xo = spec.xAxis ?? {}, yo = spec.yAxis ?? {};
  interface P2 { x: number; y: number; z: number; i: number }
  const sets = visible(env).map((s) => {
    const pts: P2[] = [];
    s.values.forEach((y, i) => { const x = s.x ? s.x[i] : i + 1, z = bubble ? (s.sizes ? s.sizes[i] : 1) : 1; if (y !== null && x !== null && z !== null && z > 0 && !(xo.log && x <= 0) && !(yo.log && y <= 0)) pts.push({ x, y, z, i }); });
    return { s, pts, color: seriesColor(env, s), own: spec.series[s.index] };
  });
  let x0 = Infinity, x1 = -Infinity, y0 = Infinity, y1 = -Infinity, z1 = 0, total = 0;
  for (const q of sets) for (const p of q.pts) { x0 = Math.min(x0, p.x); x1 = Math.max(x1, p.x); y0 = Math.min(y0, p.y); y1 = Math.max(y1, p.y); z1 = Math.max(z1, p.z); total++; }
  const near = (lo: number, hi: number): [number, number] => (!Number.isFinite(lo) ? [0, 1] : [lo > 0 && lo < hi * 0.35 ? 0 : lo, hi < 0 && hi > lo * 0.35 ? 0 : hi]);
  const rMax = bubble ? Math.max(5, Math.min(42, Math.min(box.w, box.h) * 0.11)) : 0, first = sets[0]?.s, dated = !!first?.x && isDateFormat(first.xNf);
  const [xa, xb] = near(x0, x1); let [ya, yb] = near(y0, y1);
  if (bubble && !yo.log) { const py = ((yb - ya) * rMax) / Math.max(60, box.h); if (ya !== 0) ya -= py * 1.4; yb += py * 1.4; }
  const fr = frame(env, box, { min: ya, max: yb, nf: first?.nf, room: spec.labels ? 16 : 0 }, dated ? { kind: 'time', lo: x0, hi: x1, inset: 10 + rMax } : { kind: 'num', min: xa, max: xb, nf: first?.xNf, inset: rMax }), { P, Y } = fr, X = fr.X!;
  const r = total > 2000 ? 2 : total > 300 ? 3 : total > 80 || env.fs < 11 ? 4 : 5, rOf = (z: number) => (bubble ? Math.max(3, Math.sqrt(z / z1) * rMax) : r);
  const nodes: ReactNode[] = [], texts: ReactNode[] = [], place = new Placer({ x: P.x, y: box.y, w: P.w, h: P.h + 6 });
  for (const { s, pts, color, own } of sets) {
    if (join && pts.length > 1) nodes.push(<path key={'l' + s.index} d={linePath(decimate(pts.map((p) => [X(p.x), Y(p.y)] as const), 4000), own?.smooth ? 'free' : 'line')} fill="none" stroke={color} strokeWidth={2} strokeLinejoin="round" strokeLinecap="round" />);
    if (join && !(own?.marker ?? pts.length <= 60)) continue;
    let list = pts;
    if (bubble) list = [...pts].sort((a, b) => b.z - a.z);
    else if (total > 3000) { const seen = new Set<number>(); list = pts.filter((p) => { const k = Math.round(X(p.x) / 1.5) * 1e5 + Math.round(Y(p.y) / 1.5); return !seen.has(k) && !!seen.add(k); }); }
    if (total <= 300) nodes.push(<g key={'d' + s.index}>{list.map((p) => <circle key={p.i} cx={F(X(p.x))} cy={F(Y(p.y))} r={F(rOf(p.z))} fill={color} fillOpacity={bubble ? 0.62 : 0.9} stroke={T.surface} strokeWidth={total > 80 ? 1 : 1.5} />)}</g>);
    else { // a few overlapping layers, so that density still builds up
      const layers = Math.min(8, Math.ceil(list.length / 200)), d: string[] = new Array(layers).fill('');
      list.forEach((p, i) => { d[i % layers] += arcPath(X(p.x), Y(p.y), 0, r, 0, Math.PI * 2); });
      d.forEach((x, i) => nodes.push(<path key={`d${s.index}-${i}`} d={x} fill={color} fillOpacity={total > 2000 ? 0.4 : 0.55} />));
    }
  }
  if (total <= 400) for (const { s, pts } of sets) if (labelsOn(env, s)) for (const p of pts) {
    const t = bubble && !s.x ? chart.categories[p.i] : short(env, bubble && s.sizes ? p.z : p.y, bubble && s.sizes ? s.sizeNf : s.nf, 60), w = textW(t, LB), x = X(p.x), y = Y(p.y), q = rOf(p.z) + 9, inside = bubble && rOf(p.z) * 2 > w + 6;
    const at = place.place((inside ? [[x, y]] : [[x, y - q], [x, y + q], [x + q + w / 2, y], [x - q - w / 2, y]]).map(([a, b]) => labelBox(a, b, w)));
    if (at) texts.push(Txt(`p${s.index}-${p.i}`, at.x + at.w / 2, at.y + at.h - LB * 0.27, t, LB, T.ink, { a: 'middle', halo: inside ? undefined : T.surface }));
  }
  let clip = fixedRange(env);
  for (const { s, pts, color, own } of sets) if (own?.trendline && !env.hidden.has('t' + s.index)) {
    const q = trend(own.trendline, pts.map((p) => [p.x, p.y] as [number, number]).sort((a, b) => a[0] - b[0]), own.trendN).filter((p) => !Y.log || p[1] > 0).map(([a, b]) => [X(a), Y(b)] as const);
    clip = true;
    if (q.length > 1) nodes.push(<path key={'t' + s.index} d={linePath(q)} fill="none" stroke={mix(color, T.ink, 0.25)} strokeWidth={1.5} strokeDasharray="6 4" strokeLinecap="round" />);
  }
  const flat = sets.flatMap((q) => q.pts.map((p) => ({ ...p, q })));
  const show = ({ q, ...p }: (typeof flat)[number]): Hit => {
    const cat = chart.categories[p.i], name = q.s.x ? undefined : cat, x = X(p.x), y = Y(p.y), rows: TipRow[] = [];
    if (q.s.x) rows.push({ name: spec.xAxis?.title ?? 'X', value: fmtValue(p.x, q.s.xNf, L) });
    rows.push({ name: spec.yAxis?.title ?? (q.s.x ? 'Y' : 'Value'), value: fmtValue(p.y, q.s.nf, L) });
    if (bubble && q.s.sizes) rows.push({ name: 'Size', value: fmtValue(p.z, q.s.sizeNf, L) });
    return { key: `${q.s.index}-${p.i}`, title: name ? `${q.s.name} · ${name}` : q.s.name, rows: rows.map((o, i) => (i ? o : { ...o, color: q.color })), x, y, mark: <circle cx={F(x)} cy={F(y)} r={F(rOf(p.z) + 2)} fill={q.color} fillOpacity={bubble ? 0.35 : 1} stroke={T.ink} strokeWidth={1.5} /> };
  };
  return {
    stops: flat.length, stop: (i) => (flat[i] ? show(flat[i]) : null),
    hit: (x, y) => { let best = 26, at: (typeof flat)[number] | null = null; for (const p of flat) { const d = Math.hypot(X(p.x) - x, Y(p.y) - y) - (bubble ? rOf(p.z) : 0); if (d < best || (bubble && d <= 0 && at && p.z < at.z)) { best = Math.min(best, d); at = p; } } return at && show(at); },
    body: <>{clip && <defs>{clipOf(env, P)}</defs>}{fr.grid}{fr.axes}<g className={env.id + 'fade'} clipPath={clip ? `url(#${env.id}c)` : undefined}>{nodes}</g>{texts}</>,
  };
}

// ---- charts with one mark per category ------------------------------------------------------------------------------
/** Shared hover behaviour: a wash over the category band. */
function bands(fr: Frame, T: Env['T'], n: number, tip: (i: number) => { title?: string; rows: TipRow[]; y: number } | null): Pick<Plot, 'hit' | 'stop' | 'stops'> {
  const { P } = fr, stop = (i: number): Hit | null => { const t = i >= 0 && i < n ? tip(i) : null; return t && { ...t, key: String(i), x: fr.px(i), mark: <rect x={F(fr.px(i) - fr.bw / 2)} y={F(P.y)} width={F(fr.bw)} height={F(P.h)} fill={T.ink} opacity={0.055} /> }; };
  return { stops: n, stop, hit: (x, y) => { if (x < P.x || x > P.x + P.w || y < P.y - 8 || y > P.y + P.h + 8) return null; const h = stop(Math.max(0, Math.min(n - 1, Math.round((x - fr.px(0)) / ((fr.px(1) - fr.px(0)) || 1))))); return h && { ...h, y }; } };
}
const TOTAL = /^(grand |sub-?|net |gross |operating |ending |closing |final )?(total|subtotal|net|end|ending|closing|balance|result|ebit(da)?|profit|income)\b/i;
export const waterfallColors = (env: Env) => { const p = env.spec.palette; return { up: p?.[0] ?? env.T.palette[0], down: p?.[1] ?? env.T.down, total: p?.[2] ?? env.T.neutral }; };
/** Entries whose label says "total" and whose value equals the running sum are drawn from zero. */
export function waterfallSteps(chart: Env['chart'], s: ResolvedSeries | undefined) {
  let sum = 0;
  return (s?.values ?? []).map((v, i) => {
    if (v === null) return { a: sum, b: sum, v, total: false };
    const total = i > 0 && TOTAL.test(chart.categories[i]) && Math.abs(v - sum) <= Math.max(1e-6, Math.abs(sum) * 1e-3), a = total ? 0 : sum;
    sum = total ? v : sum + v;
    return { a, b: total ? v : sum, v, total };
  });
}
export function waterfall(env: Env, box: Box): Plot {
  const { chart, T, L } = env, s = visible(env)[0], st = waterfallSteps(chart, s), C = waterfallColors(env), n = st.length;
  const lo = Math.min(0, ...st.map((x) => Math.min(x.a, x.b))), hi = Math.max(0, ...st.map((x) => Math.max(x.a, x.b)));
  const fr = frame(env, box, { min: lo, max: hi, nf: s?.nf, room: env.spec.labels === false ? 0 : 16, below: 16 }, { kind: 'band', labels: chart.categories, dates: chart.dates, unit: chart.dateUnit, levels: chart.levels }), { P, Y, px, bw } = fr;
  const w = Math.min(64, bw * 0.66), nodes: ReactNode[] = [], texts: ReactNode[] = [], join: ReactNode[] = [], pl = new Placer({ x: P.x - 4, y: box.y - 2, w: P.w + 8, h: P.h + 6 });
  for (let i = 0; i < n; i++) pl.block({ x: px(i) - w / 2, y: Math.min(Y(st[i].a), Y(st[i].b)), w, h: Math.max(1, Math.abs(Y(st[i].a) - Y(st[i].b))) });
  const show = env.spec.labels !== false && Math.max(0, ...st.map((x) => (x.v === null ? 0 : textW('+' + compact(x.v, s!.nf, L), LB)))) < bw * 1.15;
  st.forEach((x, i) => {
    const a = Y(x.a), b = Y(x.b), top = Math.min(a, b), h = Math.abs(a - b), up = x.b >= x.a;
    if (i < n - 1) join.push(<path key={i} d={`M${F(px(i) + (px(i + 1) > px(i) ? w : -w) / 2)},${F(b)}H${F(px(i + 1) + (px(i + 1) > px(i) ? -w : w) / 2)}`} stroke={T.axis} />);
    if (x.v === null) return;
    nodes.push(<path key={i} d={barPath(px(i) - w / 2, top, w, Math.max(1, h), up ? 'top' : 'bottom', 3)} fill={x.total ? C.total : up ? C.up : C.down} />);
    if (!show) return;
    const t0 = short(env, x.v, s!.nf, bw - 2), t = x.total || i === 0 || x.v <= 0 ? t0 : '+' + t0, tw = textW(t, LB), at = pl.place([up ? [px(i), top - 9] : [px(i), top + h + 10], up ? [px(i), top + h + 10] : [px(i), top - 9]].map(([q, r]) => labelBox(q, r, tw)));
    if (at) texts.push(Txt(i, px(i), at.y + at.h - LB * 0.27, t, LB, T.ink, { a: 'middle', halo: T.surface }));
  });
  return { ...bands(fr, T, n, (i) => { const x = st[i]; if (x.v === null) return null; const c = x.total ? C.total : x.b >= x.a ? C.up : C.down; return { title: chart.categories[i], y: Y(Math.max(x.a, x.b)), rows: [{ color: c, name: x.total ? 'Total' : x.b >= x.a ? 'Increase' : 'Decrease', value: fmtValue(x.v, s!.nf, L) }, ...(x.total ? [] : [{ name: 'Running total', value: fmtValue(x.b, s!.nf, L) }])] }; }),
    body: <>{fr.grid}{join}<g className={env.id + 'fade'}>{nodes}</g>{fr.axes}{texts}</> };
}
export function histo(env: Env, box: Box): Plot {
  const { T, L } = env, s = visible(env)[0], vals = (s?.values ?? []).filter((v): v is number => v !== null), { bins, width } = histogram(vals), color = s ? seriesColor(env, s) : T.palette[0];
  const max = Math.max(1, ...bins.map((b) => b.n)), on = !!s && labelsOn(env, s);
  const lo = bins[0]?.a ?? 0, hi = bins[bins.length - 1]?.b ?? 1;
  const fr = frame(env, box, { min: 0, max, whole: true, nf: '0', room: on ? 16 : 0 }, { kind: 'num', min: lo, max: hi, nf: s?.nf, tight: true, ticks: bins.length ? [...bins.map((b) => b.a), hi] : [0, 1] }), { P, Y } = fr, X = fr.X!;
  const gap = P.w / Math.max(1, bins.length) > 6 ? 2 : 0.5, f = (v: number) => fmtValue(v, s?.nf, L), mid = (b: (typeof bins)[number]) => X((b.a + b.b) / 2);
  const tip = (i: number): Hit | null => { const b = bins[i]; return b ? { key: String(i), title: `${f(b.a)} – ${f(b.b)}`, x: mid(b), y: Y(b.n), rows: [{ color, name: 'Count', value: fmtValue(b.n, '#,##0', L) }, { name: 'Share', value: fmtValue(b.n / vals.length, '0.0%', L) }], mark: <rect x={F(Math.min(X(b.a), X(b.b)))} y={F(P.y)} width={F(Math.abs(X(b.b) - X(b.a)))} height={F(P.h)} fill={T.ink} opacity={0.055} /> } : null; };
  return { stops: bins.length, stop: tip, hit: (x, y) => { if (y < P.y - 8 || y > P.y + P.h + 8) return null; const i = bins.findIndex((b) => x >= Math.min(X(b.a), X(b.b)) && x < Math.max(X(b.a), X(b.b))), h = i >= 0 ? tip(i) : null; return h && { ...h, y }; },
    body: <>{fr.grid}<g className={env.id + 'rise'} style={{ transformOrigin: `0px ${F(Y.zero)}px` }}><path fill={color} d={bins.map((b) => (b.n ? barPath(Math.min(X(b.a), X(b.b)) + gap / 2, Y(b.n), Math.max(0.5, Math.abs(X(b.b) - X(b.a)) - gap), Y.zero - Y(b.n), 'top', 3) : '')).join('')} /></g>{fr.axes}{on && P.w / bins.length > 20 ? bins.map((b, i) => (b.n ? Txt(i, mid(b), Y(b.n) - 6, String(b.n), LB, T.ink, { a: 'middle', num: true }) : null)) : null}</> };
}
export function boxplot(env: Env, box: Box): Plot {
  const { chart, T, L } = env, ss = visible(env), cats: string[] = [], at = new Map<string, number>();
  chart.categories.forEach((c) => { if (!at.has(c)) { at.set(c, cats.length); cats.push(c); } });
  const grouped = cats.length < chart.categories.length && cats.length > 0, labels = grouped ? cats : ss.map((s) => s.name);
  interface BX { g: number; k: number; s: ResolvedSeries; q1: number; m: number; q3: number; lo: number; hi: number; mean: number; out: number[]; n: number }
  const boxes: BX[] = [];
  ss.forEach((s, k) => {
    const sets: number[][] = grouped ? cats.map(() => []) : [[]];
    s.values.forEach((v, i) => { if (v !== null) sets[grouped ? at.get(chart.categories[i])! : 0].push(v); });
    sets.forEach((v, g) => {
      if (!v.length) return;
      v.sort((a, b) => a - b);
      const q1 = quantile(v, 0.25), q3 = quantile(v, 0.75), f = 1.5 * (q3 - q1), inn = v.filter((x) => x >= q1 - f && x <= q3 + f);
      boxes.push({ g: grouped ? g : k, k: grouped ? k : 0, s, q1, q3, m: quantile(v, 0.5), lo: inn[0] ?? q1, hi: inn[inn.length - 1] ?? q3, mean: v.reduce((a, b) => a + b, 0) / v.length, out: v.filter((x) => x < q1 - f || x > q3 + f), n: v.length });
    });
  });
  const all = boxes.flatMap((b) => [b.lo, b.hi, ...b.out]), [a, b] = autoLimits(Math.min(...all), Math.max(...all), false), pad = (b - a) * 0.04;
  const fr = frame(env, box, { min: a === 0 ? 0 : a - pad, max: b + pad, nf: ss[0]?.nf }, { kind: 'band', labels }), { Y, px, bw } = fr, K = grouped ? ss.length : 1, slot = (bw * 0.7) / K, w = Math.min(64, slot * 0.86), nodes: ReactNode[] = [];
  boxes.forEach((q, i) => {
    const c = px(q.g) + (q.k - (K - 1) / 2) * slot, x = c - w / 2, col = seriesColor(env, q.s), ink = mix(col, T.ink, T.dark ? 0.15 : 0.25);
    nodes.push(<g key={i} stroke={ink} strokeWidth={1.5} fill="none">
      <path d={`M${F(c)},${F(Y(q.hi))}V${F(Y(q.q3))}M${F(c)},${F(Y(q.q1))}V${F(Y(q.lo))}M${F(c - w / 4)},${F(Y(q.hi))}h${F(w / 2)}M${F(c - w / 4)},${F(Y(q.lo))}h${F(w / 2)}`} />
      <rect x={F(x)} y={F(Math.min(Y(q.q3), Y(q.q1)))} width={F(w)} height={F(Math.max(1, Math.abs(Y(q.q1) - Y(q.q3))))} rx={3} fill={mix(col, T.surface, 0.62)} />
      <path d={`M${F(x)},${F(Y(q.m))}h${F(w)}`} strokeWidth={2.5} strokeLinecap="butt" />
      <path d={`M${F(c - 3)},${F(Y(q.mean) - 3)}l6,6m0,-6l-6,6`} />
      {q.out.length ? <path stroke="none" fill={col} fillOpacity={0.8} d={(q.out.length > 400 ? q.out.filter((_, j) => j % Math.ceil(q.out.length / 400) === 0) : q.out).map((v) => arcPath(c, Y(v), 0, 3, 0, Math.PI * 2)).join('')} /> : null}
    </g>);
  });
  const f = (v: number, s: ResolvedSeries) => fmtValue(+v.toPrecision(6), s.nf, L);
  const tip = (i: number): Hit | null => { const q = boxes[i]; if (!q) return null; const c = px(q.g) + (q.k - (K - 1) / 2) * slot; return { key: String(i), x: c, y: Y(q.hi), title: grouped && K > 1 ? `${labels[q.g]} · ${q.s.name}` : labels[q.g], mark: <rect x={F(c - slot / 2)} y={F(fr.P.y)} width={F(slot)} height={F(fr.P.h)} fill={T.ink} opacity={0.055} />, rows: [['Maximum', q.hi], ['Upper quartile', q.q3], ['Median', q.m], ['Mean', q.mean], ['Lower quartile', q.q1], ['Minimum', q.lo]].map(([name, v]) => ({ name: name as string, value: f(v as number, q.s) })).concat([{ name: 'Values', value: String(q.n) }, ...(q.out.length ? [{ name: 'Outliers', value: String(q.out.length) }] : [])]) }; };
  return { stops: boxes.length, stop: tip, body: <>{fr.grid}{fr.axes}<g className={env.id + 'fade'}>{nodes}</g></>,
    hit: (x, y) => { if (y < fr.P.y - 8 || y > fr.P.y + fr.P.h + 8) return null; const i = boxes.findIndex((q) => Math.abs(px(q.g) + (q.k - (K - 1) / 2) * slot - x) <= slot / 2), h = tip(i); return h && { ...h, y }; } };
}
export function candles(env: Env, box: Box): Plot {
  const { chart, spec, T, L } = env, ss = chart.series, f = (re: RegExp) => ss.find((s) => re.test(s.name.trim())), named = { h: f(/^(high|max)/i), l: f(/^(low|min)/i), c: f(/^(adj\.? ?)?(close|last)/i) };
  const ok = named.h && named.l && named.c, base = ss.length >= 5 ? 1 : 0;
  // Excel's stock order: [volume,] open, high, low, close, or high, low, close
  const O = ok ? f(/^open/i) : ss.length >= 4 ? ss[base] : undefined, H = ok ? named.h! : ss[ss.length >= 4 ? base + 1 : 0], Lo = ok ? named.l! : ss[ss.length >= 4 ? base + 2 : 1], C = ok ? named.c! : ss[ss.length >= 4 ? base + 3 : 2], V = ok ? f(/^vol/i) : base ? ss[0] : undefined;
  const n = chart.categories.length, up = spec.palette?.[0] ?? T.up, down = spec.palette?.[1] ?? T.down;
  const day = chart.categories.map((_, i) => ({ h: H?.values[i] ?? null, l: Lo?.values[i] ?? null, c: C?.values[i] ?? null, o: O ? O.values[i] : C?.values[i - 1] ?? C?.values[i] ?? null, v: V?.values[i] ?? null }));
  let a = Infinity, b = -Infinity; for (const d of day) if (d.h !== null && d.l !== null) { a = Math.min(a, d.l, d.h); b = Math.max(b, d.h, d.l); }
  if (!Number.isFinite(a)) { a = 0; b = 1; }
  if (V) a -= (b - a) * 0.28;
  const pad = (b - a) * 0.03, fr = frame(env, box, { min: a - pad, max: b + pad, nf: C?.nf }, { kind: 'band', labels: chart.categories, dates: chart.dates, unit: chart.dateUnit === 'time' ? undefined : chart.dates ? 'day' : undefined }), { P, Y, px, bw } = fr;
  const w = Math.max(1, Math.min(16, bw * 0.68)), vMax = V ? Math.max(1, ...day.map((d) => d.v ?? 0)) : 1, vh = P.h * 0.2;
  let du = '', dd = '', wu = '', wd = '', vu = '', vd = '';
  day.forEach((d, i) => {
    if (d.h === null || d.l === null || d.c === null) return;
    const o = d.o ?? d.c, rise = d.c >= o, x = px(i), top = Y(Math.max(o, d.c)), h = Math.max(1, Math.abs(Y(o) - Y(d.c))), body = O ? barPath(x - w / 2, top, w, h, 'none') : barPath(x - 0.5, Y(d.c) - 1, w / 2 + 0.5, 2, 'none') /* without an opening price only the close is marked */, wick = `M${F(x)},${F(Y(d.h))}V${F(Y(d.l))}`;
    if (rise) { du += body; wu += wick; } else { dd += body; wd += wick; }
    if (d.v) { const vv = barPath(x - w / 2, P.y + P.h - (d.v / vMax) * vh, w, (d.v / vMax) * vh, 'none'); if (rise) vu += vv; else vd += vv; }
  });
  const q = (v: number | null) => (v === null ? '–' : fmtValue(v, C?.nf, L));
  return { ...bands(fr, T, n, (i) => { const d = day[i]; if (d.h === null || d.c === null) return null; const o = d.o ?? d.c, ch = o ? (d.c - o) / o : 0; return { title: chart.categories[i], y: Y(d.h), rows: [...(O ? [{ name: 'Open', value: q(d.o) }] : []), { name: 'High', value: q(d.h) }, { name: 'Low', value: q(d.l) }, { name: 'Close', value: q(d.c) }, { name: 'Change', value: `${ch >= 0 ? '+' : ''}${fmtValue(ch, '0.00%', L)}`, color: ch >= 0 ? up : down }, ...(V && d.v !== null ? [{ name: 'Volume', value: compact(d.v, V.nf, L) }] : [])] }; }),
    body: <>{fr.grid}{fr.axes}<g className={env.id + 'wipe'}><path d={vu} fill={up} opacity={0.3} /><path d={vd} fill={down} opacity={0.3} /><path d={wu} stroke={up} /><path d={wd} stroke={down} /><path d={du} fill={up} /><path d={dd} fill={down} /></g></> };
}
