import type { ReactNode } from 'react';
import { frame, Txt, type Env, type Hit, type LegendItem, type Plot } from './frame.js';
import { labelTextSize, seriesColor, visible } from './cartesian.js';
import { arcPath, axisFormat, barPath, compact, F, fit, fmtValue, inkOn, linePath, mix, niceDomain, rampAt, textW, wrap, type Box } from './util.js';

const LB = labelTextSize, TAU = Math.PI * 2;
export const categoryLegend = (env: Env, only?: (i: number) => boolean): LegendItem[] => env.chart.categories.map((label, i) => ({ key: 'c' + i, label: label || `Item ${i + 1}`, color: env.color(i), off: env.hidden.has('c' + i), shape: 'rect' as const })).filter((_, i) => !only || only(i));

/** Outside labels need room; smaller charts fall back to percentages plus a legend. */
export const pieOutside = (env: Env) => env.spec.labels === true && env.w >= 400 && env.h >= 190;
// ---- pie, doughnut ------------------------------------------------------------------------------------------------
export function pie(env: Env, box: Box): Plot {
  const { chart, spec, T, L } = env, ring = spec.type === 'doughnut', ss = (ring ? chart.series : chart.series.slice(0, 1)).filter((s) => s.values.some((v) => v));
  const outside = pieOutside(env), cx = box.x + box.w / 2, cy = box.y + box.h / 2;
  const rows = ss.map((s) => { const v = s.values.map((x, i) => (x === null || env.hidden.has('c' + i) ? 0 : Math.abs(x))), sum = v.reduce((a, b) => a + b, 0); let a = 0; return { s, sum, arcs: v.map((x, i) => { const a0 = a; a += sum ? (x / sum) * TAU : 0; return { i, v: x, a0, a1: a, p: sum ? x / sum : 0 }; }).filter((q) => q.v > 0) }; });
  const main = rows[rows.length - 1], pct = (p: number) => fmtValue(p, p < 0.0995 && p > 0 ? '0.0%' : '0%', L);
  const lab = outside && main ? main.arcs.map((q) => ({ q, name: chart.categories[q.i], val: `${main.s.nf || main.sum !== 100 ? fmtValue(q.v, main.s.nf, L) + ' · ' : ''}${pct(q.p)}` })) : [];
  const perSide = [0, 0]; for (const l of lab) perSide[Math.sin((l.q.a0 + l.q.a1) / 2) >= 0 ? 0 : 1]++;
  const oneLine = Math.max(...perSide) * 31 > box.h * 0.62 && box.w > 300;
  const labW = Math.min(box.w * 0.32, Math.max(0, ...lab.map((l) => (oneLine ? textW(l.name, LB, true) + textW(l.val, LB) + 8 : Math.max(textW(l.name, LB, true), textW(l.val, LB))))));
  const R = Math.max(4, Math.min(box.h / 2 - (outside ? 18 : 5), outside ? box.w / 2 - labW - 28 : box.w / 2 - 5));
  let hole = spec.doughnutHole ?? 0.62; if (hole > 1) hole /= 100;
  const r0 = ring ? R * Math.max(0.1, Math.min(0.92, hole)) : 0, th = (R - r0) / Math.max(1, rows.length), nodes: ReactNode[] = [], texts: ReactNode[] = [];
  rows.forEach((row, k) => {
    const a = r0 + k * th, b = a + th - (rows.length > 1 && k < rows.length - 1 ? 2 : 0);
    row.arcs.forEach((q) => {
      const col = env.color(q.i);
      nodes.push(<path key={`${k}-${q.i}`} d={arcPath(cx, cy, a, b, q.a0, q.a1)} fill={col} stroke={T.surface} strokeWidth={row.arcs.length > 1 ? 2 : 0} strokeLinejoin="round" />);
      if (spec.labels === false || outside) return;
      const t = pct(q.p), w = textW(t, LB, true), m = ring ? (a + b) / 2 : b * 0.68, mid = (q.a0 + q.a1) / 2, chord = q.a1 - q.a0 >= Math.PI ? 1e9 : 2 * m * Math.sin((q.a1 - q.a0) / 2);
      if ((ring ? b - a > w + 6 || (b - a > LB + 8 && Math.abs(Math.sin(mid)) < 0.35) : true) && chord > Math.max(LB + 8, w * Math.abs(Math.cos(mid)) + 10)) texts.push(Txt(`t${k}-${q.i}`, cx + m * Math.sin(mid), cy - m * Math.cos(mid) + LB * 0.36, t, LB, inkOn(col), { a: 'middle', b: true }));
    });
  });
  if (outside && main) for (const side of [1, -1]) {
    const list = lab.map((l) => { const m = (l.q.a0 + l.q.a1) / 2; return { ...l, m, y: cy - (R + 14) * Math.cos(m) }; }).filter((l) => (Math.sin(l.m) >= 0 ? 1 : -1) === side).sort((a, b) => a.y - b.y);
    const H = oneLine ? 18 : 31, top = box.y - 2, bot = box.y + box.h + 2, room = Math.max(1, Math.floor((bot - top) / H)), keep = list.length > room ? new Set([...list].sort((a, b) => b.q.v - a.q.v).slice(0, room)) : null, use = keep ? list.filter((l) => keep.has(l)) : list;
    // push overlapping labels apart from the middle of each cluster, then back inside the box
    for (let k = 0; k < 60; k++) { let moved = false; for (let i = 1; i < use.length; i++) { const d = use[i - 1].y + H - use[i].y; if (d > 0.1) { use[i - 1].y -= d / 2; use[i].y += d / 2; moved = true; } } if (use.length) { use[0].y = Math.max(use[0].y, top + H / 2); const z = use[use.length - 1]; z.y = Math.min(z.y, bot - H / 2); } if (!moved) break; }
    for (let i = 1; i < use.length; i++) use[i].y = Math.max(use[i].y, use[i - 1].y + H);
    for (const l of use) {
      const at = (r: number) => `${F(cx + r * Math.sin(l.m))},${F(cy - r * Math.cos(l.m))}`, edge = Math.sqrt(Math.max(0, (R + 15) ** 2 - Math.min(R + 15, Math.max(0, Math.abs(l.y - cy) - H / 2)) ** 2)), x3 = cx + side * Math.max(edge, 10), a = side > 0 ? 'start' as const : 'end' as const, tx = x3 + side * 5, w = side > 0 ? box.x + box.w - tx : tx - box.x;
      texts.push(<path key={'k' + l.q.i} d={`M${at(R + 2)}L${at(R + 8)}L${F(x3)},${F(l.y)}`} fill="none" stroke={T.axis} strokeLinejoin="round" />);
      if (oneLine) { const n = fit(l.name, w - textW(l.val, LB) - 8, LB, true), nm = <tspan key="n" fontWeight={600} fill={T.ink}>{n}</tspan>, vl = <tspan key="v">{l.val}</tspan>; texts.push(<text key={'n' + l.q.i} x={F(tx)} y={F(l.y + LB * 0.36)} fontSize={LB} fill={T.muted} textAnchor={side > 0 ? undefined : 'end'}>{nm}{'\u2002'}{vl}</text>); }
      else texts.push(Txt('n' + l.q.i, tx, l.y - 2, fit(l.name, w, LB, true), LB, T.ink, { a, b: true }), Txt('v' + l.q.i, tx, l.y + LB + 1, fit(l.val, w, LB), LB, T.muted, { a }));
    }
  }
  if (ring && rows.length === 1 && r0 > 30) {
    const t = compact(main.sum, main.s.nf, L), fs = Math.min(28, r0 * 0.42, (r0 * 1.6 * 10) / textW(t, 10, true));
    texts.push(Txt('sum', cx, cy + (r0 > 44 ? fs * 0.18 : fs * 0.36), t, Math.round(fs), T.ink, { a: 'middle', b: true }));
    if (r0 > 44) texts.push(Txt('suml', cx, cy + fs * 0.18 + LB + 6, 'Total', LB, T.muted, { a: 'middle' }));
  }
  const flat = rows.flatMap((row, k) => row.arcs.map((q) => ({ row, k, q })));
  const show = (z: (typeof flat)[number], x?: number, y?: number): Hit => { const m = (z.q.a0 + z.q.a1) / 2, a = r0 + z.k * th, b = a + th; return { key: `${z.k}-${z.q.i}`, title: rows.length > 1 ? `${chart.categories[z.q.i]} · ${z.row.s.name}` : chart.categories[z.q.i], x: x ?? cx + b * 0.8 * Math.sin(m), y: y ?? cy - b * 0.8 * Math.cos(m), rows: [{ color: env.color(z.q.i), name: z.row.s.name, value: fmtValue(z.row.s.values[z.q.i]!, z.row.s.nf, L) }, { name: 'Share', value: fmtValue(z.q.p, '0.0%', L) }], mark: <path d={arcPath(cx, cy, b + 1, b + 5, z.q.a0, z.q.a1)} fill={env.color(z.q.i)} fillOpacity={0.55} /> }; };
  return { stops: flat.length, stop: (i) => (flat[i] ? show(flat[i]) : null),
    hit: (x, y) => { const d = Math.hypot(x - cx, y - cy); if (d > R + 4 || d < r0) return null; const a = (Math.atan2(x - cx, cy - y) + TAU) % TAU, k = Math.min(rows.length - 1, Math.floor((d - r0) / th)), z = flat.find((f) => f.k === k && a >= f.q.a0 && a < f.q.a1); return z ? show(z, x, y) : null; },
    body: <><g className={env.id + 'pop'} style={{ transformOrigin: `${F(cx)}px ${F(cy)}px` }}>{nodes}</g><g className={env.id + 'late'}>{texts}</g></> };
}

// ---- radar --------------------------------------------------------------------------------------------------------
export function radar(env: Env, box: Box): Plot {
  const { chart, spec, T, L, fs } = env, ss = visible(env), n = chart.categories.length, fill = spec.type === 'radarFilled', o = spec.yAxis ?? {};
  const all = ss.flatMap((s) => s.values.filter((v): v is number => v !== null)), lo = Math.min(0, ...all), hi = Math.max(...all, lo);
  const cap = box.w * 0.24, turn = (i: number) => ((o.reverse ? -i : i) / n) * TAU, pole = (i: number) => Math.abs(Math.sin(turn(i))) < 0.08, texts = chart.categories.map((c, i) => wrap(c, pole(i) ? cap * 2 : cap, 2, fs).lines), lw = Math.max(0, ...texts.filter((_, i) => !pole(i)).flat().map((t) => textW(t, fs)));
  const R = Math.max(8, Math.min(box.h / 2 - fs - 9, box.w / 2 - lw - 12)), cx = box.x + box.w / 2, cy = box.y + box.h / 2 + (n % 2 ? R * 0.04 : 0);
  const d = niceDomain(lo, hi, R > 90 ? 5 : 3, o), f = axisFormat(d.ticks, d.step, ss[0]?.nf, o.format, L), rad = (v: number) => (Math.max(0, v - d.lo) / (d.hi - d.lo)) * R, ang = turn;
  const P = (i: number, r: number) => [cx + r * Math.sin(ang(i)), cy - r * Math.cos(ang(i))] as const, poly = (r: number) => linePath(chart.categories.map((_, i) => P(i, r))) + 'z';
  const labels = chart.categories.map((_, i) => { const [x, y] = P(i, R + 9), s = Math.sin(ang(i)), a = Math.abs(s) < 0.08 ? 'middle' as const : s > 0 ? 'start' as const : 'end' as const, k = texts[i].length, c = Math.cos(ang(i)); return texts[i].map((t, j) => Txt(`${i}-${j}`, x, y + fs * 0.35 + (j - (k - 1) / 2) * (fs + 2) - (c * (fs * 0.4 + (k - 1) * fs * 0.5)), t, fs, T.muted, { a })); });
  const shape = ss.map((s) => { const p = s.values.map((v, i) => (v === null ? null : P(i, rad(v)))), ok = p.filter((x): x is readonly [number, number] => !!x), col = seriesColor(env, s), m = spec.series[s.index]?.marker ?? !fill;
    return <g key={s.index}><path d={ok.length ? linePath(ok) + (ok.length > 2 ? 'z' : '') : ''} fill={col} fillOpacity={fill ? 0.24 : 0.07} stroke={col} strokeWidth={2} strokeLinejoin="round" />{m && n <= 40 ? <path d={ok.map(([x, y]) => arcPath(x, y, 0, 3, 0, TAU)).join('')} fill={col} /> : null}</g>; });
  const stop = (i: number): Hit | null => { const rows = ss.filter((s) => s.values[i] !== null && s.values[i] !== undefined).map((s) => ({ color: seriesColor(env, s), name: s.name, value: fmtValue(s.values[i]!, s.nf, L) })); if (!rows.length) return null; const [x, y] = P(i, R); return { key: String(i), title: chart.categories[i], rows, x: cx + (x - cx) * 0.6, y: cy + (y - cy) * 0.6, mark: <g><path d={`M${F(cx)},${F(cy)}L${F(x)},${F(y)}`} stroke={T.muted} />{ss.map((s) => { const v = s.values[i]; if (v === null || v === undefined) return null; const [a, b] = P(i, rad(v)); return <circle key={s.index} cx={F(a)} cy={F(b)} r={4.5} fill={seriesColor(env, s)} stroke={T.surface} strokeWidth={2} />; })}</g> }; };
  return { stops: n, stop, hit: (x, y) => { if (Math.hypot(x - cx, y - cy) > R + 14 || !n) return null; const a = (Math.atan2(x - cx, cy - y) * (o.reverse ? -1 : 1) + TAU) % TAU, h = stop(Math.round((a / TAU) * n) % n); return h && { ...h, x, y }; },
    body: <>{o.gridlines === false ? null : d.ticks.filter((t) => t > d.lo).map((t) => <path key={t} d={poly(rad(t))} fill="none" stroke={rad(t) > R - 1 ? T.axis : T.grid} />)}{n <= 60 ? chart.categories.map((_, i) => <path key={i} d={`M${F(cx)},${F(cy)}L${P(i, R).map(F).join(',')}`} stroke={T.grid} />) : null}
      <g className={env.id + 'pop'} style={{ transformOrigin: `${F(cx)}px ${F(cy)}px` }}>{shape}</g>{labels}{o.hidden || R < 50 ? null : d.ticks.filter((t) => t > d.lo && rad(t) < R - 8).map((t) => Txt('r' + t, cx + 4, cy - rad(t) + fs * 0.35, f(t), fs - 1, T.muted, { halo: T.surface, num: true }))}</> };
}

// ---- gauge --------------------------------------------------------------------------------------------------------
export function gauge(env: Env, box: Box): Plot {
  const { chart, spec, T, L, fs } = env, s = chart.series[0], v = s?.values.find((x) => x !== null) ?? null, o = spec.yAxis ?? {}, next = s?.values.filter((x): x is number => x !== null)[1];
  const lo = o.min ?? Math.min(0, v ?? 0), pct = /%/.test(s?.nf ?? ''), hi = o.max ?? (next !== undefined && next > lo ? next : pct && (v ?? 0) <= 1 ? 1 : (v ?? 0) <= 1 && (v ?? 0) > 0 && !Number.isInteger(v) ? 1 : (v ?? 0) <= 100 ? 100 : niceDomain(lo, v ?? 1, 4).hi);
  const A = Math.PI * 0.68, drop = Math.cos(Math.PI - A), labH = fs + 8, R = Math.max(10, Math.min(box.w / 2 - 6, (box.h - labH) / (1 + drop))), cx = box.x + box.w / 2, cy = box.y + (box.h - labH - R * (1 + drop)) / 2 + R;
  const th = Math.max(6, R * 0.17), col = s ? seriesColor(env, s) : T.palette[0], t = Math.max(0, Math.min(1, ((v ?? lo) - lo) / (hi - lo || 1))), r = R - th / 2;
  const arc = (a: number, b: number) => `M${F(cx + r * Math.sin(a))},${F(cy - r * Math.cos(a))}A${F(r)},${F(r)} 0 ${b - a > Math.PI ? 1 : 0} 1 ${F(cx + r * Math.sin(b))},${F(cy - r * Math.cos(b))}`;
  const text = v === null ? '–' : textW(fmtValue(v, s!.nf, L), 10) > 60 ? compact(v, s!.nf, L) : fmtValue(v, s!.nf, L), size = Math.round(Math.min(44, R * 0.44, (R * 1.25 * 10) / textW(text, 10, true))), name = chart.categories.length && s && chart.categories[0] !== '1' ? chart.categories[0] : s?.name ?? '', f = (x: number) => (pct ? fmtValue(x, Number.isInteger(Math.round(x * 1e6) / 1e4) ? '0%' : s?.nf, L) : compact(x, s?.nf, L));
  const ex = r * Math.sin(A), ey = cy - r * Math.cos(A) + th / 2 + fs + 3, show = (): Hit | null => (v === null ? null : { key: 'g', title: name, x: cx, y: cy, rows: [{ color: col, name: s!.name, value: fmtValue(v, s!.nf, L) }, { name: 'Of range', value: fmtValue(t, '0.0%', L) }] });
  return { stops: 1, stop: show, hit: (x, y) => { const d = Math.hypot(x - cx, y - cy), h = d <= R + 3 && d >= R - th - 3 ? show() : null; return h && { ...h, x, y }; },
    body: <><path d={arc(-A, A)} fill="none" stroke={mix(col, T.surface, 0.82)} strokeWidth={F(th)} strokeLinecap="round" />{t > 0 ? <path className={env.id + 'fade'} d={arc(-A, -A + 2 * A * t)} fill="none" stroke={col} strokeWidth={F(th)} strokeLinecap="round" /> : null}
      {Txt('v', cx, cy + size * 0.3, text, size, T.ink, { a: 'middle', b: true })}{R > 48 ? Txt('n', cx, cy + size * 0.3 + fs + 8, fit(name, R * 1.3, fs + 1), fs + 1, T.muted, { a: 'middle' }) : null}
      {R > 36 ? <>{Txt('lo', cx - ex, ey, f(lo), fs, T.muted, { a: 'middle' })}{Txt('hi', cx + ex, ey, f(hi), fs, T.muted, { a: 'middle' })}</> : null}</> };
}

// ---- funnel -------------------------------------------------------------------------------------------------------
export function funnel(env: Env, box: Box): Plot {
  const { chart, spec, T, L, fs } = env, s = visible(env)[0], v = s?.values.map((x) => Math.max(0, x ?? 0)) ?? [], n = v.length, max = Math.max(...v, 0) || 1, col = s ? seriesColor(env, s) : T.palette[0];
  const row = box.h / Math.max(1, n), gap = Math.min(10, row * 0.22), h = Math.min(56, row - gap), step = h + gap, y0 = box.y + (box.h - (n * step - gap)) / 2;
  const lw = Math.min(box.w * 0.3, Math.max(0, ...chart.categories.map((c) => textW(c, fs)))) + 12, first = v[0] || max, showPct = box.w > 260 && spec.labels !== false, rw = showPct ? 44 : 4, W = Math.max(10, box.w - lw - rw), cx = box.x + lw + W / 2;
  const w = v.map((x) => Math.max(2, (x / max) * W)), nodes: ReactNode[] = [], texts: ReactNode[] = [];
  v.forEach((x, i) => {
    const y = y0 + i * step, t = fmtValue(x, s!.nf, L), inside = textW(t, LB, true) + 12 < w[i];
    if (i < n - 1 && gap > 2) nodes.push(<path key={'c' + i} d={`M${F(cx - w[i] / 2)},${F(y + h)}L${F(cx - w[i + 1] / 2)},${F(y + step)}H${F(cx + w[i + 1] / 2)}L${F(cx + w[i] / 2)},${F(y + h)}z`} fill={mix(col, T.surface, 0.8)} />);
    nodes.push(<rect key={i} x={F(cx - w[i] / 2)} y={F(y)} width={F(w[i])} height={F(h)} rx={Math.min(4, h / 2, w[i] / 2)} fill={col} />);
    if (h >= fs) {
      texts.push(Txt('l' + i, box.x, y + h / 2 + fs * 0.35, fit(chart.categories[i], lw - 10, fs), fs, T.ink));
      if (spec.labels !== false) texts.push(inside ? Txt('v' + i, cx, y + h / 2 + LB * 0.36, t, LB, inkOn(col), { a: 'middle', b: true }) : cx + w[i] / 2 + 8 + textW(t, LB, true) > box.x + box.w - rw + 4 ? null : Txt('v' + i, cx + w[i] / 2 + 6, y + h / 2 + LB * 0.36, t, LB, T.ink, { b: true }));
      if (showPct) texts.push(Txt('p' + i, box.x + box.w, y + h / 2 + LB * 0.36, fmtValue(x / first, '0%', L), LB, T.muted, { a: 'end', num: true }));
    }
  });
  const stop = (i: number): Hit | null => (i >= 0 && i < n ? { key: String(i), title: chart.categories[i], x: cx + w[i] / 2, y: y0 + i * step + h / 2, rows: [{ color: col, name: s!.name, value: fmtValue(v[i], s!.nf, L) }, { name: 'Of first', value: fmtValue(v[i] / first, '0.0%', L) }, ...(i && v[i - 1] ? [{ name: 'Of previous', value: fmtValue(v[i] / v[i - 1], '0.0%', L) }] : [])], mark: <rect x={F(cx - w[i] / 2)} y={F(y0 + i * step)} width={F(w[i])} height={F(h)} rx={4} fill={T.ink} opacity={0.12} /> } : null);
  return { stops: n, stop, hit: (x, y) => { const i = Math.floor((y - y0) / step), t = x >= box.x && x <= box.x + box.w ? stop(i) : null; return t && { ...t, x, y }; }, body: <><g className={env.id + 'fade'}>{nodes}</g>{texts}</> };
}

// ---- treemap ------------------------------------------------------------------------------------------------------
function squarify<T extends { v: number }>(items: T[], b: Box): (T & Box)[] {
  const list = items.filter((x) => x.v > 0).sort((p, q) => q.v - p.v), out: (T & Box)[] = [], total = list.reduce((a, x) => a + x.v, 0);
  if (!total) return out;
  let { x, y, w, h } = b; const k = (b.w * b.h) / total;
  for (let i = 0; i < list.length;) {
    const side = Math.min(w, h); let sum = 0, j = i, worst = Infinity;
    for (; j < list.length; j++) { const s = sum + list[j].v * k, big = list[i].v * k, small = list[j].v * k, r = Math.max((side * side * big) / (s * s), (s * s) / (side * side * small)); if (r > worst) break; worst = r; sum = s; }
    const thick = side ? sum / side : 0; let at = 0;
    for (; i < j; i++) { const len = (list[i].v * k) / (thick || 1); out.push({ ...list[i], ...(w >= h ? { x, y: y + at, w: thick, h: len } : { x: x + at, y, w: len, h: thick }) }); at += len; }
    if (w >= h) { x += thick; w -= thick; } else { y += thick; h -= thick; }
  }
  return out;
}
export function treemap(env: Env, box: Box): Plot {
  const { chart, T, L } = env, s = visible(env)[0], n = chart.categories.length, top = chart.levels[0], keys = top ? [...new Set(top)] : [];
  const leaf = chart.categories.map((name, i) => ({ i, name, v: env.hidden.has(top ? 'c' + keys.indexOf(top[i]) : 'c' + i) ? 0 : Math.max(0, s?.values[i] ?? 0) })), total = leaf.reduce((a, x) => a + x.v, 0) || 1, max = Math.max(...leaf.map((x) => x.v), 1);
  const nodes: ReactNode[] = [], cells: ((typeof leaf)[number] & Box & { col: string })[] = [], one = !top && n > 8;
  const cell = (c: (typeof leaf)[number] & Box, col: string, g: number) => {
    const x = c.x + g / 2, y = c.y + g / 2, w = Math.max(0.5, c.w - g), h = Math.max(0.5, c.h - g), ink = inkOn(col);
    cells.push({ ...c, col });
    const val = fmtValue(c.v, s!.nf, L), fz = w < 74 || h < 34 ? 11 : 12, m = w < 74 ? 6 : 8, t = wrap(c.name, w - 2 * m + 2, h > 64 ? 2 : 1, fz, true), show = h > 22 && w > 34 && (t.whole || (t.lines[0]?.length ?? 0) > 4);
    nodes.push(<g key={c.i}><rect x={F(x)} y={F(y)} width={F(w)} height={F(h)} rx={Math.min(4, w / 4, h / 4)} fill={col} />{show ? t.lines.map((q, j) => Txt(j, x + m, y + 17 + j * 14, q, fz, ink, { b: true })) : null}{show && h > 26 + t.lines.length * 14 && textW(val, LB) < w - 2 * m + 2 ? Txt('v', x + m, y + 18 + t.lines.length * 14, val, LB, ink, { o: 0.9 }) : null}</g>);
  };
  if (top) for (const g of squarify(keys.map((k, gi) => ({ k, gi, v: leaf.reduce((a, x) => a + (top[x.i] === k ? x.v : 0), 0) })), box)) {
    const base = env.color(g.gi), head = g.h > 54 && g.w > 50 ? 20 : 0, kids = squarify(leaf.filter((x) => top[x.i] === g.k), { x: g.x + 1, y: g.y + 1 + head, w: g.w - 4, h: g.h - 4 - head }), big = kids[0]?.v || 1;
    if (head) nodes.push(Txt('h' + g.gi, g.x + 3, g.y + 15, fit(g.k, g.w - 8, 12, true), 12, T.ink, { b: true }));
    kids.forEach((c) => cell(c, mix(base, T.surface, 0.3 * (1 - Math.sqrt(c.v / big))), 2));
  } else for (const c of squarify(leaf, box)) cell(c, one ? mix(s ? seriesColor(env, s) : T.palette[0], T.surface, 0.55 * (1 - Math.sqrt(c.v / max))) : env.color(c.i), 2);
  const show = (c: (typeof cells)[number]): Hit => ({ key: String(c.i), title: [...chart.levels.map((l) => l[c.i]), c.name].join(' · '), x: c.x + c.w / 2, y: c.y + c.h / 2, rows: [{ color: c.col, name: s!.name, value: fmtValue(c.v, s!.nf, L) }, { name: 'Share', value: fmtValue(c.v / total, '0.0%', L) }], mark: <rect x={F(c.x + 1)} y={F(c.y + 1)} width={F(Math.max(0, c.w - 2))} height={F(Math.max(0, c.h - 2))} rx={4} fill={T.dark ? '#ffffff' : '#000000'} opacity={0.12} /> });
  return { stops: cells.length, stop: (i) => (cells[i] ? show(cells[i]) : null), hit: (x, y) => { const c = cells.find((q) => x >= q.x && x < q.x + q.w && y >= q.y && y < q.y + q.h); return c ? { ...show(c), x, y } : null; }, body: <g className={env.id + 'fade'}>{nodes}</g> };
}

// ---- heatmap ------------------------------------------------------------------------------------------------------
export function heatScale(env: Env) {
  let lo = Infinity, hi = -Infinity;
  for (const s of env.chart.series) for (const v of s.values) if (v !== null) { if (v < lo) lo = v; if (v > hi) hi = v; }
  if (!Number.isFinite(lo)) { lo = 0; hi = 1; }
  lo = env.spec.yAxis?.min ?? lo; hi = env.spec.yAxis?.max ?? hi;
  const { T, spec } = env, div = lo < 0 && hi > 0, m = Math.max(-lo, hi), stops = spec.palette && spec.palette.length > 1 ? spec.palette : div ? [T.down, mix(T.down, T.mid, 0.55), T.mid, mix(T.palette[0], T.mid, 0.55), T.palette[0]] : T.ramp;
  if (div) { lo = -m; hi = m; }
  return { lo, hi, stops, color: (v: number) => rampAt(stops, hi > lo ? (v - lo) / (hi - lo) : 0.5) };
}
export function heatmap(env: Env, box: Box): Plot {
  const { chart, spec, T, L, fs } = env, ss = chart.series, n = chart.categories.length, S = heatScale(env);
  const lw = Math.min(box.w * 0.3, Math.max(0, ...ss.map((s) => textW(s.name, fs))) + 1) + 8, inner = { x: box.x + lw, y: box.y - 5, w: box.w - lw, h: box.h + 5 };
  const fr = frame({ ...env, spec: { ...spec, xAxis: spec.xAxis, yAxis: { hidden: true, gridlines: false } } }, inner, { min: 0, max: 1 }, { kind: 'band', labels: chart.categories, dates: chart.dates, unit: chart.dateUnit, levels: chart.levels }), { P, px, bw } = fr;
  const rh = P.h / Math.max(1, ss.length), g = Math.min(2, bw * 0.12, rh * 0.12), nodes: ReactNode[] = [], texts: ReactNode[] = [], many = n * ss.length;
  const vals = ss.flatMap((s) => s.values.filter((v): v is number => v !== null).slice(0, 200).map((v) => textW(fmtValue(v, s.nf, L), LB))), full = Math.max(0, ...vals) + 6 <= bw, on = spec.labels !== false && many <= 600 && rh >= LB + 5 && bw >= 22;
  const batch = many > 1500 ? new Map<string, string>() : null;
  ss.forEach((s, r) => {
    const y = P.y + r * rh;
    if (rh >= fs || r % Math.ceil((fs + 2) / rh) === 0) texts.push(Txt('r' + r, box.x + lw - 8, y + rh / 2 + fs * 0.35, fit(s.name, lw - 8, fs), fs, T.muted, { a: 'end' }));
    for (let i = 0; i < n; i++) {
      const v = s.values[i], x = px(i) - bw / 2, col = v === null ? mix(T.mid, T.surface, 0.5) : S.color(v);
      if (batch) { const q = barPath(x, y, bw + 0.3, rh + 0.3, 'none'); batch.set(col, (batch.get(col) ?? '') + q); continue; }
      nodes.push(<rect key={`${r}-${i}`} x={F(x + g / 2)} y={F(y + g / 2)} width={F(Math.max(0.5, bw - g))} height={F(Math.max(0.5, rh - g))} rx={Math.min(3, bw / 5, rh / 5)} fill={col} />);
      if (on && v !== null) { const t = full ? fmtValue(v, s.nf, L) : compact(v, s.nf, L); if (textW(t, LB) + 4 <= bw) texts.push(Txt(`v${r}-${i}`, px(i), y + rh / 2 + LB * 0.36, t, LB, inkOn(col), { a: 'middle', num: true })); }
    }
  });
  if (batch) for (const [c, d] of batch) nodes.push(<path key={c} d={d} fill={c} />);

  const show = (r: number, i: number): Hit | null => { const v = ss[r]?.values[i]; if (v === null || v === undefined) return null; const y = P.y + r * rh; return { key: `${r}-${i}`, title: `${ss[r].name} · ${chart.categories[i]}`, x: px(i), y: y + rh / 2, rows: [{ color: S.color(v), name: 'Value', value: fmtValue(v, ss[r].nf, L) }], mark: <rect x={F(px(i) - bw / 2 + g / 2)} y={F(y + g / 2)} width={F(Math.max(1, bw - g))} height={F(Math.max(1, rh - g))} rx={3} fill="none" stroke={T.ink} strokeWidth={2} /> }; };
  return { stops: many, stop: (k) => show(Math.floor(k / n), k % n), hit: (x, y) => { if (x < P.x || x >= P.x + P.w || y < P.y || y >= P.y + rh * ss.length) return null; const i = Math.round((x - px(0)) / (n > 1 ? px(1) - px(0) : 1)); return i >= 0 && i < n ? show(Math.floor((y - P.y) / rh), i) : null; },
    body: <><g className={env.id + 'fade'}>{nodes}</g>{(fr.axes as ReactNode[]).filter((a) => (a as { key?: string } | null)?.key !== 'base')}{texts}</> };
}
