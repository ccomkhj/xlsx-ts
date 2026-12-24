import { isValidElement, useEffect, useId, useMemo, useRef, useState, type KeyboardEvent, type PointerEvent, type ReactElement, type ReactNode } from 'react';
import type { ResolvedChart } from '../../core/chartData.js';
import type { ChartSpec } from '../../core/model.js';
import { boxplot, candles, cartesian, histo, scatter, seriesLegend, waterfall, waterfallColors, waterfallSteps } from './cartesian.js';
import { Txt, type Env, type Hit, type LegendItem, type Plot } from './frame.js';
import { categoryLegend, funnel, gauge, heatmap, heatScale, pie, pieOutside, radar, treemap } from './shapes.js';
import { colorAt, compact, F, fit, FONT, mix, textW, themeFor, wrap, type Box, type Theme, type ChartTheme } from './util.js';

export { colorAt, themeFor } from './util.js';
export interface ChartViewProps {
  chart: ResolvedChart; spec: ChartSpec; width: number; height: number; /** `light`, `dark`, or `{ dark, paper, ink, line, palette }`. */ theme?: ChartTheme;
  /** Tooltip, legend toggling and keyboard access. Default true. */ interactive?: boolean;
  /** Entrance animation; always off when the reader prefers reduced motion. Default true. */ animate?: boolean;
  className?: string; /** Accessible name; defaults to the title and a short summary. */ alt?: string;
}
interface LegendSpot { item: LegendItem; x: number; y: number; w: number; text: string }
interface Scene { env: Env; background: string; head: ReactNode; legend: LegendSpot[]; extra: ReactNode; plot: Plot | null; label: string; empty: boolean }

const ROW = 20;
function legendOf(env: Env): LegendItem[] {
  const { chart, spec, T } = env, t = spec.type;
  if (t === 'pie' || t === 'doughnut') return chart.categories.length > 1 ? categoryLegend(env, (i) => chart.series.some((s) => s.values[i])) : [];
  if (t === 'treemap') return []; // cells and groups are labelled directly
  if (/^(heatmap|gauge|funnel|histogram|candlestick)$/.test(t)) return [];
  if (t === 'waterfall') { const C = waterfallColors(env), st = waterfallSteps(chart, chart.series[0]); return ([['Increase', C.up, (x) => !x.total && x.v !== null && x.v >= 0], ['Decrease', C.down, (x) => !x.total && x.v !== null && x.v < 0], ['Total', C.total, (x) => x.total]] as [string, string, (x: (typeof st)[number]) => boolean][]).filter(([, , f]) => st.some(f)).map(([label, color]) => ({ key: '', label, color, off: false, shape: 'rect' })); }
  const l = seriesLegend(env);
  return l.length > 1 ? l : [];
}

/** Pure layout: turns data and size into positioned SVG. Uses estimated text widths, so it also runs on a server. */
function build(chart: ResolvedChart, spec: ChartSpec, w: number, h: number, mode: ChartTheme, hidden: ReadonlySet<string>, id: string): Scene {
  const T = themeFor(mode, spec.background), small = w < 320 || h < 200, tiny = w < 170 || h < 110, fs = small ? 10 : 11;
  const env: Env = { chart, spec, w, h, T, L: chart.locale, hidden, id, fs, color: (i, own) => colorAt(T, spec.palette, i, own) };
  const pad = tiny ? 6 : small ? 10 : 16, box: Box = { x: pad, y: pad, w: w - 2 * pad, h: h - 2 * pad }, head: ReactNode[] = [];
  const title = chart.title ?? '', ts = small ? 13 : 15;
  if (title && h >= 70) {
    const l = wrap(title, box.w, h > 260 ? 2 : 1, ts, true).lines;
    l.forEach((t, i) => head.push(Txt('t' + i, box.x, box.y + ts * 0.85 + i * (ts + 4), t, ts, T.ink, { b: true })));
    const used = l.length * (ts + 4) + (small ? 4 : 6); box.y += used; box.h -= used;
  }
  if (chart.subtitle && h >= 150) { head.push(Txt('s', box.x, box.y + 9, fit(chart.subtitle, box.w, 12), 12, T.muted)); box.y += 20; box.h -= 20; }
  const has = chart.series.some((s) => s.values.some((v) => v !== null)), t = spec.type, round = t === 'pie' || t === 'doughnut';
  const label = `${title || 'Chart'}. ${t} chart, ${chart.series.length} series, ${chart.categories.length} categories.`, background = spec.background ?? T.surface;
  if (!has || box.w < 24 || box.h < 24) return { env, background, head, legend: [], extra: null, plot: null, label, empty: true };

  // legend
  const legend: LegendSpot[] = []; let extra: ReactNode = null;
  const items = spec.legend === 'none' || tiny || h < 130 ? [] : legendOf(env), LF = small ? 11 : 12;
  if (items.length && !(round && pieOutside(env) && !spec.legend)) {
    const auto = round ? (w > h * 1.2 && w >= 300 ? 'right' : 'bottom') : 'top', where = spec.legend ?? auto;
    const text = (s: string, max: number) => fit(s, max, LF);
    if (where === 'right' || where === 'left') {
      const wide = Math.min(box.w * 0.34, Math.max(...items.map((x) => textW(x.label, LF))) + 20), rows = Math.max(1, Math.floor(box.h / ROW)), show = items.length > rows ? items.slice(0, rows - 1) : items, hh = Math.min(items.length, rows) * ROW;
      const x = where === 'right' ? box.x + box.w - wide : box.x, y = round ? box.y + (box.h - hh) / 2 : box.y + 2;
      show.forEach((item, i) => legend.push({ item, x, y: y + i * ROW, w: wide, text: text(item.label, wide - 18) }));
      if (show.length < items.length) extra = Txt('more', x + 18, y + show.length * ROW + 14, `+${items.length - show.length} more`, LF, T.muted);
      const used = wide + (small ? 10 : 18); box.w -= used; if (where === 'left') box.x += used;
    } else {
      const maxRows = h > 420 ? 3 : h > 220 ? 2 : 1, lines: { item: LegendItem; w: number; text: string }[][] = [[]]; let x = 0, cut = 0;
      // shorten long names before leaving any series out
      const ws = items.map((x) => Math.min(180, textW(x.label, LF) + 0.5)), room = (box.w - 34 * maxRows) * maxRows - items.length * 32 + 14 * maxRows; let most = 180;
      if (maxRows === 1 ? ws.reduce((a, b) => a + b, 0) + items.length * 32 - 14 > box.w : ws.reduce((a, b) => a + b, 0) > room) for (most = 120; ws.reduce((a, b) => a + Math.min(b, most), 0) > (maxRows === 1 ? box.w + 14 - items.length * 32 : room); most -= 2) if (most <= 36) { most = 180; break; }
      for (const item of items) {
        const s = text(item.label, Math.min(most, box.w - 18)), iw = textW(s, LF) + 18;
        if (x && x + iw > box.w - (lines.length === maxRows ? 60 : 0)) { if (lines.length === maxRows && !(x + iw <= box.w && item === items[items.length - 1])) { cut = items.length - lines.flat().length; break; } if (x + iw > box.w) { lines.push([]); x = 0; } }
        lines[lines.length - 1].push({ item, w: iw, text: s }); x += iw + 14;
      }
      const hh = lines.length * ROW, y0 = where === 'top' ? box.y - 2 : box.y + box.h - hh + 4;
      lines.forEach((l, r) => {
        const last = r === lines.length - 1, total = l.reduce((a, q) => a + q.w + 14, -14) + (cut && last ? 60 : 0); let at = where === 'bottom' ? box.x + Math.max(0, (box.w - total) / 2) : box.x;
        for (const q of l) { legend.push({ item: q.item, x: at, y: y0 + r * ROW, w: q.w, text: q.text }); at += q.w + 14; }
        if (cut && last) extra = Txt('more', at, y0 + r * ROW + 14, `+${cut} more`, LF, T.muted);
      });
      if (where === 'top') box.y += hh + 4; box.h -= hh + (where === 'top' ? 4 : 6);
    }
  } else if (t === 'heatmap' && spec.legend !== 'none' && h >= 150 && w >= 200) {
    const S = heatScale(env), f = (v: number) => compact(+v.toPrecision(3), chart.series[0]?.nf, chart.locale), a = f(S.lo), b = f(S.hi), aw = textW(a, fs), bw = 110;
    extra = <g><defs><linearGradient id={id + 'h'}>{S.stops.map((c, i) => <stop key={i} offset={i / (S.stops.length - 1)} stopColor={c} />)}</linearGradient></defs>{Txt('a', box.x, box.y + 9, a, fs, T.muted, { num: true })}<rect x={F(box.x + aw + 8)} y={F(box.y)} width={bw} height={10} rx={3} fill={`url(#${id}h)`} />{Txt('b', box.x + aw + bw + 16, box.y + 9, b, fs, T.muted, { num: true })}</g>;
    box.y += 20; box.h -= 20;
  }
  box.h = Math.max(8, box.h);
  const make = round ? pie : t === 'scatter' || t === 'scatterLine' || t === 'bubble' ? scatter : t === 'radar' || t === 'radarFilled' ? radar : t === 'waterfall' ? waterfall : t === 'histogram' ? histo : t === 'boxplot' ? boxplot : t === 'candlestick' ? candles : t === 'funnel' ? funnel : t === 'treemap' ? treemap : t === 'heatmap' ? heatmap : t === 'gauge' ? gauge : cartesian;
  return { env, background, head, legend, extra, plot: make(env, box), label, empty: false };
}

function swatch(i: LegendItem, x: number, y: number): ReactNode {
  const c = i.color;
  return i.shape === 'rect' ? <rect x={F(x)} y={F(y + 5)} width={10} height={10} rx={3} fill={c} /> : i.shape === 'dot' ? <circle cx={F(x + 5)} cy={F(y + 10)} r={5} fill={c} />
    : <path d={`M${F(x)},${F(y + 10)}h12`} stroke={c} strokeWidth={i.shape === 'dash' ? 1.5 : 2.5} strokeDasharray={i.shape === 'dash' ? '4 3' : undefined} strokeLinecap="round" />;
}
function Legend(s: Scene, toggle?: (key: string) => void): ReactNode {
  const { T } = s.env;
  return <>{s.legend.map((l, i) => {
    const on = toggle && l.item.key, body = <><rect x={F(l.x - 4)} y={F(l.y)} width={F(l.w + 8)} height={ROW} fill="transparent" />{swatch(l.item, l.x, l.y)}{Txt('t', l.x + 18, l.y + 14, l.text, s.env.fs < 11 ? 11 : 12, T.muted)}</>;
    return on ? <g key={i} role="button" tabIndex={0} aria-pressed={!l.item.off} aria-label={l.item.label} opacity={l.item.off ? 0.35 : undefined} style={{ cursor: 'pointer', outlineOffset: 1 }}
      onClick={(e) => { e.stopPropagation(); toggle(l.item.key); }} onKeyDown={(e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); e.stopPropagation(); toggle(l.item.key); } }}>{body}</g> : <g key={i} opacity={l.item.off ? 0.35 : undefined}>{body}</g>;
  })}{s.extra}</>;
}
function Empty(s: Scene): ReactNode {
  const { w, h, T, chart } = s.env, cx = w / 2, cy = h / 2 + (s.head && chart.title ? 8 : 0), msg = chart.warnings.length ? 'This chart has a broken reference' : 'No numbers to plot', sub = chart.warnings[0] ?? 'Add values to the chart’s source range';
  if (w < 60 || h < 40) return null;
  return <g>{h > 120 ? <g fill={mix(T.muted, T.surface, 0.65)}><rect x={F(cx - 17)} y={F(cy - 30)} width={8} height={14} rx={2} /><rect x={F(cx - 4)} y={F(cy - 42)} width={8} height={26} rx={2} /><rect x={F(cx + 9)} y={F(cy - 35)} width={8} height={19} rx={2} /></g> : null}
    {Txt('m', cx, cy + 6, fit(msg, w - 16, 12, true), 12, T.ink, { a: 'middle', b: true })}{h > 90 ? Txt('d', cx, cy + 24, fit(sub, w - 24, 11), 11, T.muted, { a: 'middle' }) : null}</g>;
}
const shell = (s: Scene, toggle?: (key: string) => void) => <>
  {s.background === 'transparent' || s.background === 'none' ? null : <rect width={F(s.env.w)} height={F(s.env.h)} fill={s.background} />}
  {s.head}{s.empty ? Empty(s) : <>{Legend(s, toggle)}<g key={s.env.spec.type}>{s.plot!.body}</g></>}</>;

const css = (p: string) => `@media (prefers-reduced-motion:no-preference){.${p}rise{animation:${p}r .45s cubic-bezier(.2,.8,.3,1)}.${p}grow{animation:${p}g .45s cubic-bezier(.2,.8,.3,1)}.${p}wipe{animation:${p}w .6s ease-out}.${p}pop{animation:${p}p .4s cubic-bezier(.2,.8,.3,1)}.${p}fade{animation:${p}f .35s ease-out}.${p}late{animation:${p}f .3s ease-out .3s backwards}}
@keyframes ${p}r{from{transform:scaleY(0)}}@keyframes ${p}g{from{transform:scaleX(0)}}@keyframes ${p}w{from{clip-path:inset(-10px 100% -10px -10px)}to{clip-path:inset(-10px)}}@keyframes ${p}p{from{transform:scale(.86);opacity:0}}@keyframes ${p}f{from{opacity:0}}`;

function Tip({ hit, env }: { hit: Hit; env: Env }): ReactElement {
  const { T, w, h } = env, S = 12, lh = 18, cap = Math.max(1, Math.floor((h - (hit.title ? 40 : 22)) / lh)), rows = hit.rows.length > cap ? hit.rows.slice(0, Math.max(1, cap - 1)) : hit.rows, more = hit.rows.length - rows.length, maxW = Math.min(300, w - 8);
  const vw = Math.max(0, ...rows.map((r) => textW(r.value, S, true))), key = rows.some((r) => r.color) ? 16 : 0, nameMax = Math.max(24, maxW - 20 - key - vw - 14);
  const names = rows.map((r) => fit(r.name, nameMax, S)), title = hit.title ? fit(hit.title, maxW - 20, S, true) : '', bw = Math.min(maxW, Math.max(textW(title, S, true) + 20, Math.max(0, ...names.map((t) => textW(t, S))) + key + vw + 34)), bh = 12 + (title ? lh : 0) + (rows.length + (more ? 1 : 0)) * lh;
  let x = hit.x + 14; if (x + bw > w - 4) x = hit.x - 14 - bw; x = Math.max(4, Math.min(w - 4 - bw, x));
  const y = Math.max(4, Math.min(h - 4 - bh, hit.y - bh / 2)), y0 = y + 6 + (title ? lh : 0);
  return <g pointerEvents="none"><rect x={F(x)} y={F(y)} width={F(bw)} height={F(bh)} rx={8} fill={T.tip} stroke={T.tipLine} style={{ filter: `drop-shadow(0 4px 12px rgba(0,0,0,${T.dark ? 0.5 : 0.14}))` }} />
    {title ? Txt('t', x + 10, y + 19, title, S, T.ink, { b: true }) : null}
    {rows.map((r, i) => <g key={i}>{r.color ? <path d={`M${F(x + 10)},${F(y0 + i * lh + 9)}h10`} stroke={r.color} strokeWidth={3} strokeLinecap="round" /> : null}{Txt('n', x + 10 + key, y0 + i * lh + 13, names[i], S, T.muted)}{Txt('v', x + bw - 10, y0 + i * lh + 13, r.value, S, T.ink, { a: 'end', b: true, num: true })}</g>)}
    {more > 0 ? Txt('more', x + 10 + key, y0 + rows.length * lh + 13, `+${more} more`, S, T.muted) : null}</g>;
}

/** Renders a resolved chart as SVG. Needs no DOM measurements, so it can be server-rendered. */
export function ChartView({ chart, spec, width, height, theme = 'light', interactive = true, animate = true, className, alt }: ChartViewProps): ReactElement {
  const id = 'xc' + useId().replace(/[^\w]/g, ''), w = Math.max(1, width), h = Math.max(1, height);
  const [hidden, setHidden] = useState<ReadonlySet<string>>(() => new Set()), [hit, setHit] = useState<Hit | null>(null), at = useRef(-1);
  const scene = useMemo(() => build(chart, spec, w, h, theme, hidden, id), [chart, spec, w, h, theme, hidden, id]);
  useEffect(() => { setHit(null); at.current = -1; }, [scene]);
  const toggle = (key: string) => setHidden((s) => { const n = new Set(s); if (!n.delete(key)) n.add(key); return n; });
  const move = (e: PointerEvent<SVGSVGElement>) => {
    if (e.buttons && e.pointerType === 'mouse') { setHit(null); return; } // being dragged
    const r = e.currentTarget.getBoundingClientRect(), n = scene.plot?.hit?.(((e.clientX - r.left) * w) / (r.width || 1), ((e.clientY - r.top) * h) / (r.height || 1)) ?? null;
    setHit((o) => (o === n || (o && n && o.key === n.key && Math.abs(o.x - n.x) < 1 && Math.abs(o.y - n.y) < 1) ? o : n));
  };
  const keyDown = (e: KeyboardEvent<SVGSVGElement>) => {
    const n = scene.plot?.stops ?? 0, d = e.key === 'ArrowRight' || e.key === 'ArrowDown' ? 1 : e.key === 'ArrowLeft' || e.key === 'ArrowUp' ? -1 : 0;
    if (e.target !== e.currentTarget || !n) return;
    if (e.key === 'Escape' && hit) { setHit(null); at.current = -1; e.stopPropagation(); return; }
    if (!d) return;
    e.preventDefault(); e.stopPropagation();
    for (let k = 0; k < n; k++) { at.current = at.current < 0 ? (d > 0 ? 0 : n - 1) : (at.current + d + n) % n; const s = scene.plot!.stop!(at.current); if (s) { setHit(s); break; } }
  };
  const on = interactive && !scene.empty;
  return <svg xmlns="http://www.w3.org/2000/svg" className={className} width={w} height={h} viewBox={`0 0 ${F(w)} ${F(h)}`} role={on ? 'group' : 'img'} aria-roledescription="chart" aria-label={alt ?? scene.label} fontFamily={FONT} tabIndex={on ? 0 : undefined}
    style={{ display: 'block', userSelect: 'none', WebkitUserSelect: 'none', outline: 'none' }} onPointerMove={on ? move : undefined} onPointerLeave={on ? () => setHit(null) : undefined} onKeyDown={on ? keyDown : undefined} onBlur={on ? () => setHit(null) : undefined}>
    {animate ? <style>{css(id)}</style> : null}
    {shell(scene, interactive ? toggle : undefined)}
    {hit && on ? <><g pointerEvents="none">{hit.mark}</g><Tip hit={hit} env={scene.env} /></> : null}
    {hit && on ? <text x={-9999} y={-9999} aria-live="polite">{`${hit.title ?? ''} ${hit.rows.map((r) => `${r.name} ${r.value}`).join(', ')}`}</text> : null}
  </svg>;
}

// ---- export -----------------------------------------------------------------------------------------------------
const KEEP = new Set(['viewBox', 'gradientUnits', 'preserveAspectRatio']);
const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
const kebab = (k: string) => (KEEP.has(k) ? k : k === 'className' ? 'class' : k.replace(/[A-Z]/g, (c) => '-' + c.toLowerCase()));
/** Serialise host elements only; the chart body contains no components. */
function serial(n: ReactNode): string {
  if (n === null || n === undefined || typeof n === 'boolean') return '';
  if (typeof n === 'string' || typeof n === 'number') return esc(String(n));
  if (Array.isArray(n)) return n.map(serial).join('');
  if (!isValidElement(n)) return '';
  const { children, style, ...p } = n.props as Record<string, any>;
  if (typeof n.type !== 'string') return serial(children);
  let a = '';
  for (const k in p) if (p[k] !== undefined && p[k] !== null && p[k] !== false && typeof p[k] !== 'function') a += ` ${kebab(k)}="${esc(String(p[k]))}"`;
  if (style) a += ` style="${esc(Object.entries(style).map(([k, v]) => `${kebab(k)}:${v}`).join(';'))}"`;
  const inner = serial(children);
  return inner ? `<${n.type}${a}>${inner}</${n.type}>` : `<${n.type}${a}/>`;
}
/** Standalone SVG document of a chart, for files, printing or drawing to a canvas. */
export function chartToSvgString(chart: ResolvedChart, spec: ChartSpec, w: number, h: number, theme: ChartTheme = 'light'): string {
  const s = build(chart, spec, w, h, theme, new Set(), 'xc');
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${F(w)}" height="${F(h)}" viewBox="0 0 ${F(w)} ${F(h)}" font-family="${esc(FONT)}" role="img" aria-label="${esc(s.label)}">${serial(shell(s))}</svg>`;
}
/** Rasterise a chart in the browser. */
export async function chartToPng(chart: ResolvedChart, spec: ChartSpec, w: number, h: number, o: { theme?: ChartTheme; scale?: number } = {}): Promise<Blob> {
  const img = new Image(), k = o.scale ?? 2;
  img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(chartToSvgString(chart, spec, w, h, o.theme));
  await img.decode();
  const c = document.createElement('canvas'); c.width = Math.round(w * k); c.height = Math.round(h * k);
  const g = c.getContext('2d')!; g.scale(k, k); g.drawImage(img, 0, 0, w, h);
  return new Promise((ok, bad) => c.toBlob((b) => (b ? ok(b) : bad(new Error('The chart could not be converted to an image.'))), 'image/png'));
}
export type { Theme };
