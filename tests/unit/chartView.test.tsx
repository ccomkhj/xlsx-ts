import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it } from 'vitest';
import { examples, sheetChart } from '../../examples/charts-gallery/data.js';
import type { ResolvedChart } from '../../src/core/chartData.js';
import { EN, getLocale } from '../../src/core/locale.js';
import type { ChartSpec, ChartType, Sparkline } from '../../src/core/model.js';
import { ChartView, chartToSvgString } from '../../src/react/charts/ChartView.js';
import { drawSparkline } from '../../src/react/charts/sparkline.js';
import { axisFormat, compact, decimate, fmtValue, histogram, niceDomain, quantile, timeTicks, trend, wrap } from '../../src/react/charts/util.js';

const TYPES: ChartType[] = ['column', 'columnStacked', 'column100', 'bar', 'barStacked', 'bar100', 'line', 'lineStacked', 'lineSmooth', 'area', 'areaStacked', 'area100', 'pie', 'doughnut', 'scatter', 'scatterLine', 'bubble', 'radar', 'radarFilled', 'combo', 'waterfall', 'funnel', 'treemap', 'histogram', 'boxplot', 'candlestick', 'heatmap', 'gauge'];
const html = (c: { chart: ResolvedChart; spec: ChartSpec }, w = 480, h = 300, theme: 'light' | 'dark' = 'light') => renderToStaticMarkup(<ChartView chart={c.chart} spec={c.spec} width={w} height={h} theme={theme} />);
const texts = (s: string) => [...s.matchAll(/<text[^>]*>(.*?)<\/text>/g)].map((m) => m[1].replace(/<[^>]+>/g, ''));
const chart = (values: (number | null)[][], x: Partial<ResolvedChart> = {}): ResolvedChart => ({ categories: (values[0] ?? []).map((_, i) => `c${i}`), levels: [], dates: null, locale: EN, warnings: [], series: values.map((v, index) => ({ index, name: `S${index}`, values: v, x: null, sizes: null })), ...x });
const spec = (type: ChartType, n: number, x: Partial<ChartSpec> = {}): ChartSpec => ({ type, series: Array.from({ length: n }, () => ({ values: 'A1' })), ...x });

describe('ChartView', () => {
  it('renders every gallery example in both themes and exports the same drawing', () => {
    for (const [name, make] of Object.entries(examples)) for (const theme of ['light', 'dark'] as const) {
      const c = make(), out = html(c, 480, 300, theme), svg = chartToSvgString(c.chart, c.spec, 480, 300, theme);
      expect(out, name).not.toMatch(/NaN|undefined|Infinity|\[object/);
      expect(svg, name).not.toMatch(/NaN|undefined|Infinity|\[object/);
      expect(texts(svg), name).toEqual(texts(out));
      expect(texts(svg)[0].length, name).toBeGreaterThan(2);
    }
  });
  it('survives awkward data at every size', () => {
    const sets: (number | null)[][][] = [[], [[]], [[null]], [[5]], [[0, 0, 0]], [[-3, -5, -1]], [[1e12, 3, null, -4e11], [null, null, null, null]], [[1e-7, 2e-7], [3e-7, 1e-7]], [Array.from({ length: 5000 }, (_, i) => Math.sin(i / 50) * 100)], Array.from({ length: 14 }, (_, i) => [i, i + 1, i + 2])];
    for (const type of TYPES) for (const [k, v] of sets.entries()) for (const [w, h] of [[1, 1], [60, 40], [200, 140], [480, 300]]) for (const extra of [{}, { labels: true, xAxis: { reverse: true, title: 'x' }, yAxis: { log: true, title: 'y' }, legend: 'right' as const }, { yAxis: { min: 2, max: 2, reverse: true } }]) {
      const out = html({ chart: chart(v), spec: spec(type, v.length, extra) }, w, h);
      expect(out, `${type} set ${k} ${w}x${h}`).not.toMatch(/NaN|undefined|Infinity/);
    }
  });
  it('escapes text and names broken references', () => {
    const c = chart([[1, 2]], { title: '<b>&"x"', categories: ['<script>', 'b'] });
    const svg = chartToSvgString(c, spec('column', 1), 400, 300);
    expect(svg).toContain('&lt;b&gt;&amp;');
    expect(svg).not.toContain('<script>');
    expect(html({ chart: chart([[null]], { warnings: ['Series 1: X!A1 is not a valid reference (#REF!).'] }), spec: spec('line', 1) })).toContain('broken reference');
  });
  it('omits the legend for one series and shows it for several', () => {
    expect(html({ chart: chart([[1, 2]]), spec: spec('line', 1) })).not.toContain('role="button"');
    expect(html({ chart: chart([[1, 2], [2, 3]]), spec: spec('line', 2) }).match(/role="button"/g)).toHaveLength(2);
    expect(html({ chart: chart([[1, 2], [2, 3]]), spec: spec('line', 2, { legend: 'none' }) })).not.toContain('role="button"');
  });
  it('keeps large data sets light', () => {
    const big = Array.from({ length: 50000 }, (_, i) => Math.sin(i / 900) * 50 + (i % 17));
    const t = performance.now(), out = html({ chart: chart([big, big.map((v) => v + 20)]), spec: spec('line', 2) }), ms = performance.now() - t;
    expect(out.length).toBeLessThan(80000);
    expect(ms).toBeLessThan(1000);
    expect(html({ chart: chart([big]), spec: spec('column', 1) }).length).toBeLessThan(80000);
  });
  it('treats a matching closing balance as a total and places both axes of a combo', () => {
    expect(html(examples.waterfall())).toContain('>Total<');
    const t = texts(html(examples.combo()));
    expect(t).toEqual(expect.arrayContaining(['$10.0K', '$0', '40%', '0%', 'Margin']));
  });
  it('localises months and separators', () => {
    const c = sheetChart('line', ['d', 'v'], [[45292, 1234.5], [45323, 2000], [45352, 1500]], { 0: 'mmm yyyy' });
    const t = texts(html({ ...c, chart: { ...c.chart, locale: getLocale('de-DE') } }));
    expect(t).toContain('2.000');
    expect(t.some((x) => /^Mär/.test(x))).toBe(true);
  });
});

describe('chart maths', () => {
  it('picks round axis limits', () => {
    expect(niceDomain(0, 97, 5).ticks).toEqual([0, 20, 40, 60, 80, 100]);
    expect(niceDomain(-7, 12, 4)).toMatchObject({ lo: -10, hi: 15 });
    expect(niceDomain(0.1, 0.35, 5).ticks).toEqual([0.1, 0.15, 0.2, 0.25, 0.3, 0.35]);
    expect(niceDomain(12, 34000, 5, { log: true }).ticks).toEqual([10, 100, 1000, 10000, 100000]);
    expect(niceDomain(0, 37, 5, {}, 4).ticks).toHaveLength(5);
    expect(niceDomain(3, 9, 5, { min: 0, max: 10 })).toMatchObject({ lo: 0, hi: 10 });
  });
  it('formats axes in one consistent style', () => {
    const f = (t: number[], nf?: string) => t.map(axisFormat(t, t[1] - t[0], nf, undefined, EN));
    expect(f([0, 5000, 10000, 15000], '$#,##0')).toEqual(['$0', '$5K', '$10K', '$15K']);
    expect(f([0, 2500, 5000])).toEqual(['0', '2,500', '5,000']);
    expect(f([0, 0.25, 0.5], '0.0%')).toEqual(['0%', '25%', '50%']);
    expect(f([-1.5e6, 0, 1.5e6])).toEqual(['-1.5M', '0', '1.5M']);
    expect(compact(1234567, '$#,##0', EN)).toBe('$1.2M');
    expect(compact(-950, undefined, EN)).toBe('-950');
    expect(fmtValue(1234.5, undefined, EN)).toBe('1,234.5');
  });
  it('fits trendlines', () => {
    const xs = [1, 2, 3, 4, 5, 6], at = (k: Parameters<typeof trend>[0], f: (x: number) => number) => { for (const [x, y] of trend(k, xs.map((x) => [x, f(x)] as const))) expect(y).toBeCloseTo(f(x), 6); };
    at('linear', (x) => 3 * x - 2); at('polynomial', (x) => 2 * x * x - x + 4); at('exponential', (x) => 5 * Math.exp(0.3 * x)); at('logarithmic', (x) => 2 * Math.log(x) + 1); at('power', (x) => 3 * x ** 1.7);
    expect(trend('movingAverage', [[1, 2], [2, 4], [3, 9]])).toEqual([[2, 3], [3, 6.5]]);
    expect(trend('linear', [[45000, 1], [45001, 2], [45002, 3]])[1][1]).toBeCloseTo(3, 9);
  });
  it('bins, quantiles, decimation, time ticks and wrapping', () => {
    const v = Array.from({ length: 200 }, (_, i) => i % 40), h = histogram(v);
    expect(h.bins.reduce((a, b) => a + b.n, 0)).toBe(200);
    expect(h.bins.every((b) => b.n === v.filter((x) => x >= b.a && x < b.b).length)).toBe(true);
    expect([0.25, 0.5, 0.75].map((q) => quantile([1, 2, 3, 4, 5, 6, 7], q))).toEqual([2, 4, 6]); // QUARTILE.EXC
    const p = Array.from({ length: 1000 }, (_, i) => [i, i === 500 ? 99 : 0] as const), d = decimate(p, 50);
    expect(d).toHaveLength(50); expect(d.some((q) => q[1] === 99)).toBe(true);
    expect(timeTicks(45292, 45657, 480, EN, 11).map((t) => t.label).slice(0, 3)).toEqual(['Jan', 'Feb', 'Mar']);
    expect(timeTicks(45292, 45657, 480, EN, 11)[0].sub).toBe('2024');
    expect(wrap('Headcount by department', 80, 1, 11).lines).toHaveLength(1);
    expect(wrap('one two three', 1000, 2, 11)).toEqual({ lines: ['one two three'], whole: true });
  });
});

describe('drawSparkline', () => {
  const ctx = () => { const calls: [string, number[]][] = [], rec = (n: string) => (...a: number[]) => { calls.push([n, a]); }; return { calls, g: { save: rec('save'), restore: rec('restore'), beginPath: rec('begin'), moveTo: rec('move'), lineTo: rec('line'), stroke: rec('stroke'), fill: rec('fill'), arc: rec('arc'), fillRect: rec('rect') } as unknown as CanvasRenderingContext2D }; };
  const s = (x: Partial<Sparkline>): Sparkline => ({ id: 'a', r: 0, c: 0, data: 'A1:A5', type: 'line', ...x });
  it('stays inside the cell for all kinds and sizes', () => {
    for (const type of ['line', 'column', 'winLoss'] as const) for (const v of [[], [null], [3], [0, 0], [-1, -2, null, 5], Array.from({ length: 3000 }, (_, i) => Math.sin(i))]) {
      const { g, calls } = ctx();
      drawSparkline(g, s({ type, markers: true, high: true, low: true }), v, 10, 20, 100, 18);
      for (const [n, a] of calls) if (/move|line|rect/.test(n)) { expect(a.every(Number.isFinite)).toBe(true); expect(a[0]).toBeGreaterThanOrEqual(9.9); expect(a[0]).toBeLessThanOrEqual(110.1); expect(a[1]).toBeGreaterThanOrEqual(19.5); expect(a[1] + (n === 'rect' ? a[3] : 0)).toBeLessThanOrEqual(38.5); }
      expect(calls.length).toBeLessThan(4000);
    }
  });
  it('draws a bar per non-zero win or loss', () => { const { g, calls } = ctx(); drawSparkline(g, s({ type: 'winLoss' }), [1, -1, 0, null, 2], 0, 0, 100, 20); expect(calls.filter((c) => c[0] === 'rect')).toHaveLength(3); });
});
