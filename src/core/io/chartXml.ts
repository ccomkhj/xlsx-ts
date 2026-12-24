import { isMatrix, RangeVal, UnionVal, type Scalar } from '../formula/values.js';
import type { AxisOptions, ChartSeries, ChartSpec, ChartType } from '../model.js';
import { formatValue } from '../numfmt.js';
import type { Sheet } from '../sheet.js';
import type { Workbook } from '../workbook.js';
import { fromFile, type FormulaWriter } from './fileFormula.js';
import { hexColor, readDrawingColor } from './theme.js';
import { esc, XML_HEAD, type XNode } from './xml.js';

const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart', NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main', NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
type Kind = 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'bubble' | 'radar' | 'stock';
interface Shape { kind: Kind; dir?: 'col' | 'bar'; grouping?: 'clustered' | 'standard' | 'stacked' | 'percentStacked'; smooth?: boolean }
/** Classic chart element for each of our types; types Excel only knows as "chartex" map to the closest classic one. */
const SHAPES: Record<ChartType, Shape> = {
  column: { kind: 'bar', dir: 'col', grouping: 'clustered' }, columnStacked: { kind: 'bar', dir: 'col', grouping: 'stacked' }, column100: { kind: 'bar', dir: 'col', grouping: 'percentStacked' },
  bar: { kind: 'bar', dir: 'bar', grouping: 'clustered' }, barStacked: { kind: 'bar', dir: 'bar', grouping: 'stacked' }, bar100: { kind: 'bar', dir: 'bar', grouping: 'percentStacked' },
  line: { kind: 'line', grouping: 'standard' }, lineStacked: { kind: 'line', grouping: 'stacked' }, line100: { kind: 'line', grouping: 'percentStacked' }, lineSmooth: { kind: 'line', grouping: 'standard', smooth: true },
  area: { kind: 'area', grouping: 'standard' }, areaStacked: { kind: 'area', grouping: 'stacked' }, area100: { kind: 'area', grouping: 'percentStacked' },
  pie: { kind: 'pie' }, doughnut: { kind: 'doughnut' }, scatter: { kind: 'scatter' }, scatterLine: { kind: 'scatter' }, bubble: { kind: 'bubble' }, radar: { kind: 'radar' }, radarFilled: { kind: 'radar' },
  combo: { kind: 'bar', dir: 'col', grouping: 'clustered' }, waterfall: { kind: 'bar', dir: 'col', grouping: 'clustered' }, funnel: { kind: 'bar', dir: 'bar', grouping: 'clustered' }, treemap: { kind: 'bar', dir: 'bar', grouping: 'clustered' },
  histogram: { kind: 'bar', dir: 'col', grouping: 'clustered' }, boxplot: { kind: 'bar', dir: 'col', grouping: 'clustered' }, candlestick: { kind: 'stock' }, heatmap: { kind: 'bar', dir: 'col', grouping: 'clustered' }, gauge: { kind: 'doughnut' },
};
const TREND: Record<string, string> = { linear: 'linear', exponential: 'exp', polynomial: 'poly', movingAverage: 'movingAvg', logarithmic: 'log', power: 'power' };
const looksRef = (t: string) => t[0] === '=' || /[!:$[]/.test(t);
const val = (n: string, v: string | number | boolean) => `<c:${n} val="${typeof v === 'boolean' ? +v : typeof v === 'string' ? esc(v) : v}"/>`;
const fillOf = (c: string | undefined, i: number) => { const h = hexColor(c); return h ? `<a:solidFill><a:srgbClr val="${h.slice(1).toUpperCase()}"/></a:solidFill>` : `<a:solidFill><a:schemeClr val="accent${(i % 6) + 1}"/></a:solidFill>`; };
const MAX_CACHE = 32000;

interface Pts { cells: { v: Scalar; nf?: string }[][]; byCol: boolean }
export function chartXml(spec: ChartSpec, wb: Workbook, sheet: Sheet, fw: FormulaWriter): string {
  const base = SHAPES[spec.type] ?? SHAPES.column;
  /** File form of a reference, always sheet-qualified. Null when it is not a storable reference. */
  const refText = (t: string): string | null => {
    try {
      const f = wb.compile(t.replace(/^=/, ''), 0, 0);
      if (f.ast.t === 'arr') return null;
      const p = fw.print(f.mapRefs((o) => (o.sheet === null ? { ...o, sheet: sheet.id, ar1: true, ar2: true, ac1: true, ac2: true } : { ...o, ar1: true, ar2: true, ac1: true, ac2: true })), sheet, 0, 0);
      if (!p.ok || !p.text) return null;
      return f.ast.t === 'union' && p.text[0] !== '(' ? `(${p.text})` : p.text;
    } catch { return null; }
  };
  /** Values behind a reference, as lanes of cells: the last lane is the innermost level. */
  const points = (t: string): Pts | null => {
    let v; try { v = wb.evaluate(t, sheet); } catch { return null; }
    const areas = v instanceof RangeVal ? [v] : v instanceof UnionVal ? v.areas : null;
    if (areas) {
      const lanes: Pts['cells'] = [], byCol = areas[0].cols === 1 || (areas[0].rows > 1 && areas[0].rows >= areas[0].cols);
      for (const a of areas) {
        const s = a.sheet, R = a.usedRows, C = a.usedCols, L = byCol ? C : R, N = Math.min(byCol ? R : C, MAX_CACHE);
        for (let l = 0; l < Math.min(L, 8); l++) for (let i = 0; i < N; i++) {
          const r = a.r1 + (byCol ? i : l), c = a.c1 + (byCol ? l : i);
          (lanes[l] ??= []).push({ v: s.value(r, c), nf: wb.styles.get(s.styleId(r, c)).nf });
        }
      }
      return { cells: lanes, byCol };
    }
    if (isMatrix(v)) return { cells: v.length > 1 && v[0].length === 1 ? [v.map((r) => ({ v: r[0] }))] : v.slice(0, 1).map((r) => r.map((x) => ({ v: x }))), byCol: false };
    return typeof v === 'number' || typeof v === 'string' ? { cells: [[{ v }]], byCol: false } : null;
  };
  const text = (c: { v: Scalar; nf?: string }) => formatValue(c.v, c.nf, wb.locale).text.trim();
  const numCache = (l: Pts['cells'][number]) => {
    const nf = l.find((x) => typeof x.v === 'number')?.nf;
    return `<c:formatCode>${esc(nf ?? 'General')}</c:formatCode><c:ptCount val="${l.length}"/>` + l.map((x, i) => (typeof x.v === 'number' ? `<c:pt idx="${i}"><c:v>${x.v}</c:v></c:pt>` : '')).join('');
  };
  const strCache = (l: Pts['cells'][number]) => `<c:ptCount val="${l.length}"/>` + l.map((x, i) => (x.v === null ? '' : `<c:pt idx="${i}"><c:v>${esc(text(x))}</c:v></c:pt>`)).join('');
  const numData = (tag: string, t: string | undefined): string => {
    if (!t) return '';
    const f = refText(t), p = points(t), l = p ? p.cells.flat() : [];
    return `<c:${tag}>${f ? `<c:numRef><c:f>${esc(f)}</c:f><c:numCache>${numCache(l)}</c:numCache></c:numRef>` : `<c:numLit>${numCache(l)}</c:numLit>`}</c:${tag}>`;
  };
  const catData = (tag: string, t: string | undefined, numeric = false): string => {
    if (!t) return '';
    const f = refText(t), p = points(t);
    if (!p || !p.cells.length) return f ? `<c:${tag}><c:strRef><c:f>${esc(f)}</c:f></c:strRef></c:${tag}>` : '';
    if (p.cells.length > 1 && f && !numeric) {
      const n = p.cells[0].length;
      return `<c:${tag}><c:multiLvlStrRef><c:f>${esc(f)}</c:f><c:multiLvlStrCache><c:ptCount val="${n}"/>${p.cells.slice().reverse().map((l) => `<c:lvl>${l.map((x, i) => (x.v === null ? '' : `<c:pt idx="${i}"><c:v>${esc(text(x))}</c:v></c:pt>`)).join('')}</c:lvl>`).join('')}</c:multiLvlStrCache></c:multiLvlStrRef></c:${tag}>`;
    }
    const l = p.cells[p.cells.length - 1], num = l.some((x) => typeof x.v === 'number') && l.every((x) => x.v === null || typeof x.v === 'number');
    if (num || numeric && l.every((x) => typeof x.v !== 'string')) return `<c:${tag}>${f ? `<c:numRef><c:f>${esc(f)}</c:f><c:numCache>${numCache(l)}</c:numCache></c:numRef>` : `<c:numLit>${numCache(l)}</c:numLit>`}</c:${tag}>`;
    return `<c:${tag}>${f ? `<c:strRef><c:f>${esc(f)}</c:f><c:strCache>${strCache(l)}</c:strCache></c:strRef>` : `<c:strLit>${strCache(l)}</c:strLit>`}</c:${tag}>`;
  };
  const refOrText = (t: string): { f: string; cache: string } | null => {
    const f = looksRef(t) ? refText(t) : null;
    if (!f || !/!/.test(f)) return null;
    const l = points(t)?.cells.flat() ?? [];
    return { f, cache: strCache(l) };
  };
  const rich = (paras: string[], size: number, bold: boolean, rot?: number) => `<c:rich><a:bodyPr${rot ? ` rot="${rot}" vert="horz"` : ''}/><a:lstStyle/>${paras.map((x, i) => { const p = `sz="${i ? Math.round(size * 0.75) : size}" b="${bold && !i ? 1 : 0}"`; return `<a:p><a:pPr><a:defRPr ${p}/></a:pPr><a:r><a:rPr lang="en-US" ${p}/><a:t>${esc(x)}</a:t></a:r></a:p>`; }).join('')}</c:rich>`;
  const title = (t: string, size: number, sub?: string, rot?: number) => {
    const ref = sub ? null : refOrText(t);
    const tx = ref ? `<c:strRef><c:f>${esc(ref.f)}</c:f><c:strCache>${ref.cache}</c:strCache></c:strRef>` : rich([...t.split('\n'), ...(sub ? [sub] : [])], size, size > 1000, rot);
    return `<c:title><c:tx>${tx}</c:tx><c:overlay val="0"/></c:title>`;
  };
  const labels = (on: boolean | undefined, kind: Kind) => (on ? `<c:dLbls>${val('showLegendKey', 0)}${val('showVal', kind !== 'pie' && kind !== 'doughnut')}${val('showCatName', 0)}${val('showSerName', 0)}${val('showPercent', kind === 'pie' || kind === 'doughnut')}${val('showBubbleSize', 0)}${kind === 'pie' ? val('showLeaderLines', 1) : ''}</c:dLbls>` : '');

  const series = (s: ChartSeries, i: number, kind: Kind, smooth: boolean, pointsOnly: boolean): string => {
    const color = s.color ?? spec.palette?.[i % (spec.palette.length || 1)], fill = fillOf(color, i);
    const nm = s.name ? refOrText(s.name) : null;
    let x = `<c:ser>${val('idx', i)}${val('order', i)}` + (nm ? `<c:tx><c:strRef><c:f>${esc(nm.f)}</c:f><c:strCache>${nm.cache}</c:strCache></c:strRef></c:tx>` : s.name ? `<c:tx><c:v>${esc(s.name)}</c:v></c:tx>` : '');
    const noLine = '<a:ln w="28575"><a:noFill/></a:ln>', line = `<a:ln w="28575" cap="rnd">${fill}<a:round/></a:ln>`;
    if (kind === 'line' || kind === 'scatter' || (kind === 'radar' && spec.type !== 'radarFilled')) x += `<c:spPr>${pointsOnly ? noLine : line}</c:spPr>`;
    else if (kind === 'stock') x += `<c:spPr>${noLine}</c:spPr>`;
    else if (kind !== 'pie' && kind !== 'doughnut') x += `<c:spPr>${fill}</c:spPr>`;
    if (kind === 'bar' || kind === 'bubble') x += val('invertIfNegative', 0);
    if (kind === 'line' || kind === 'scatter' || (kind === 'radar' && spec.type !== 'radarFilled') || kind === 'stock') {
      const on = kind !== 'stock' && (pointsOnly || (s.marker ?? false));
      x += on ? `<c:marker><c:symbol val="circle"/><c:size val="${pointsOnly ? 7 : 5}"/><c:spPr>${fill}<a:ln w="9525">${fill}</a:ln></c:spPr></c:marker>` : '<c:marker><c:symbol val="none"/></c:marker>';
    }
    if (kind === 'pie' || kind === 'doughnut') {
      const n = Math.min(points(s.values)?.cells.flat().length ?? 0, 256);
      for (let k = 0; k < n; k++) x += `<c:dPt>${val('idx', k)}${val('bubble3D', 0)}<c:spPr>${fillOf(spec.palette?.[k % (spec.palette.length || 1)], k)}<a:ln w="19050"><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></a:ln></c:spPr></c:dPt>`;
    }
    x += labels(s.labels ?? spec.labels, kind);
    if (s.trendline && TREND[s.trendline] && kind !== 'pie' && kind !== 'doughnut' && kind !== 'radar') x += `<c:trendline><c:spPr><a:ln w="19050" cap="rnd">${fill}<a:prstDash val="sysDot"/></a:ln></c:spPr><c:trendlineType val="${TREND[s.trendline]}"/>${s.trendline === 'polynomial' ? val('order', Math.max(2, Math.min(6, Math.round(s.trendN ?? 2)))) : s.trendline === 'movingAverage' ? val('period', Math.max(2, Math.min(255, Math.round(s.trendN ?? 2)))) : ''}${val('dispRSqr', 0)}${val('dispEq', 0)}</c:trendline>`;
    if (kind === 'scatter' || kind === 'bubble') x += catData('xVal', s.categories, true) + numData('yVal', s.values);
    else x += catData('cat', s.categories) + numData('val', s.values);
    if (kind === 'bubble') x += (s.sizes ? numData('bubbleSize', s.sizes) : '') + val('bubble3D', 0);
    if (kind === 'line' || kind === 'scatter' || kind === 'stock') x += val('smooth', s.smooth ?? smooth);
    return x + '</c:ser>';
  };

  // group series by drawing kind and axis; every group becomes one chart element
  const cartesian = base.kind === 'bar' || base.kind === 'line' || base.kind === 'area';
  const groups: { kind: Kind; secondary: boolean; items: number[]; dots: boolean }[] = [];
  spec.series.forEach((s, i) => {
    const t = spec.type === 'combo' || (cartesian && s.type) ? s.type : undefined;
    const kind: Kind = !t ? base.kind : t === 'column' ? 'bar' : t === 'scatter' ? 'line' : t, secondary = !!s.secondary && (cartesian || base.kind === 'scatter');
    const dots = t === 'scatter', g = groups.find((x) => x.kind === kind && x.secondary === secondary && x.dots === dots);
    if (g) g.items.push(i); else groups.push({ kind, secondary, items: [i], dots });
  });
  if (!groups.length) groups.push({ kind: base.kind, secondary: false, items: [], dots: false });
  if (groups.every((g) => g.secondary)) for (const g of groups) g.secondary = false;
  // Excel draws areas first, then columns, then lines
  const z: Record<string, number> = { area: 0, bar: 1, line: 2 };
  groups.sort((a, b) => +a.secondary - +b.secondary || (z[a.kind] ?? 0) - (z[b.kind] ?? 0));
  let body = '';
  const second = groups.some((g) => g.secondary);
  for (const g of groups) {
    const ax = g.secondary ? val('axId', 50030) + val('axId', 50040) : val('axId', 50010) + val('axId', 50020);
    const pointsOnly = spec.type === 'scatter' || g.dots;
    const ser = g.items.map((i) => series(spec.series[i], i, g.kind, !!base.smooth, pointsOnly)).join('');
    const own = spec.type === 'combo' && spec.stack ? (g.kind === (groups.some((q) => q.kind === 'bar') ? 'bar' : 'area') ? (spec.stack === 'percent' ? 'percentStacked' : 'stacked') : undefined) : g.kind === base.kind ? base.grouping : undefined;
    switch (g.kind) {
      case 'bar': body += `<c:barChart>${val('barDir', base.dir ?? 'col')}${val('grouping', own ?? 'clustered')}${val('varyColors', 0)}${ser}${val('gapWidth', spec.type === 'histogram' ? 0 : spec.type === 'funnel' ? 20 : 75)}${own && own !== 'clustered' ? val('overlap', 100) : ''}${ax}</c:barChart>`; break;
      case 'line': body += `<c:lineChart>${val('grouping', own ?? 'standard')}${val('varyColors', 0)}${ser}${val('marker', 1)}${ax}</c:lineChart>`; break;
      case 'area': body += `<c:areaChart>${val('grouping', own ?? 'standard')}${val('varyColors', 0)}${ser}${ax}</c:areaChart>`; break;
      case 'pie': body += `<c:pieChart>${val('varyColors', 1)}${ser}${val('firstSliceAng', 0)}</c:pieChart>`; break;
      case 'doughnut': { const h = spec.doughnutHole ?? 0.6; body += `<c:doughnutChart>${val('varyColors', 1)}${ser}${val('firstSliceAng', spec.type === 'gauge' ? 270 : 0)}${val('holeSize', Math.max(1, Math.min(90, Math.round(h <= 1 ? h * 100 : h))))}</c:doughnutChart>`; break; }
      case 'scatter': body += `<c:scatterChart>${val('scatterStyle', 'lineMarker')}${val('varyColors', 0)}${ser}${ax}</c:scatterChart>`; break;
      case 'bubble': body += `<c:bubbleChart>${val('varyColors', 0)}${ser}${val('bubbleScale', 100)}${val('showNegBubbles', 0)}${ax}</c:bubbleChart>`; break;
      case 'radar': body += `<c:radarChart>${val('radarStyle', spec.type === 'radarFilled' ? 'filled' : 'marker')}${val('varyColors', 0)}${ser}${ax}</c:radarChart>`; break;
      case 'stock': {
        if (g.items.length < 3 || g.items.length > 4) { body += `<c:lineChart>${val('grouping', 'standard')}${val('varyColors', 0)}${ser}${val('marker', 1)}${ax}</c:lineChart>`; break; }
        const bar = (n: string, c: string) => `<c:${n}><c:spPr><a:solidFill><a:srgbClr val="${c}"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="595959"/></a:solidFill></a:ln></c:spPr></c:${n}>`;
        body += `<c:stockChart>${ser}<c:hiLowLines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="595959"/></a:solidFill></a:ln></c:spPr></c:hiLowLines>${g.items.length === 4 ? `<c:upDownBars>${val('gapWidth', 100)}${bar('upBars', '70AD47')}${bar('downBars', 'C00000')}</c:upDownBars>` : ''}${ax}</c:stockChart>`;
      }
    }
  }
  if (base.kind !== 'pie' && base.kind !== 'doughnut') {
    const horizontal = base.kind === 'bar' && base.dir === 'bar', xy = base.kind === 'scatter' || base.kind === 'bubble';
    const axis = (el: 'catAx' | 'valAx', id: number, cross: number, pos: string, o: AxisOptions, isY: boolean, del = false, crosses = 'autoZero') => {
      const grid = del || id > 50020 ? false : isY ? o.gridlines !== false : !!o.gridlines, isVal = el === 'valAx';
      return `<c:${el}>${val('axId', id)}<c:scaling>${o.log && isVal ? val('logBase', 10) : ''}${val('orientation', o.reverse ? 'maxMin' : 'minMax')}${o.max !== undefined && isVal ? val('max', o.max) : ''}${o.min !== undefined && isVal ? val('min', o.min) : ''}</c:scaling>${val('delete', del || !!o.hidden)}${val('axPos', pos)}`
        + (grid ? '<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>' : '') + (o.title && !del ? title(o.title, 1000, undefined, pos === 'l' || pos === 'r' ? -5400000 : undefined) : '')
        + (o.format ? `<c:numFmt formatCode="${esc(o.format)}" sourceLinked="0"/>` : '<c:numFmt formatCode="General" sourceLinked="1"/>')
        + `${val('majorTickMark', 'none')}${val('minorTickMark', 'none')}${val('tickLblPos', isVal ? 'nextTo' : 'low')}<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill></a:ln></c:spPr>${val('crossAx', cross)}${val('crosses', crosses)}`
        + (isVal ? val('crossBetween', xy || (base.kind === 'area' && !second) ? 'midCat' : 'between') : `${val('auto', 1)}${val('lblAlgn', 'ctr')}${val('lblOffset', 100)}${val('noMultiLvlLbl', 0)}`) + `</c:${el}>`;
    };
    const X = spec.xAxis ?? {}, Y = spec.yAxis ?? {};
    const catReverse = horizontal && (spec.type === 'funnel') ? { ...X, reverse: !X.reverse } : X;
    body += axis(xy ? 'valAx' : 'catAx', 50010, 50020, horizontal ? 'l' : 'b', catReverse, false) + axis('valAx', 50020, 50010, horizontal ? 'b' : 'l', Y, true);
    if (second) body += axis('valAx', 50040, 50030, horizontal ? 't' : 'r', spec.y2Axis ?? {}, true, false, 'max') + axis(xy ? 'valAx' : 'catAx', 50030, 50040, horizontal ? 'l' : 'b', { reverse: X.reverse }, false, true);
  }
  const lg = spec.legend ?? (spec.series.length > 1 || base.kind === 'pie' || base.kind === 'doughnut' ? 'bottom' : 'none');
  const bg = hexColor(spec.background);
  return `${XML_HEAD}<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">${val('date1904', 0)}${val('roundedCorners', 0)}<c:chart>`
    + (spec.title ? title(spec.title, 1400, spec.subtitle) : '') + val('autoTitleDeleted', !spec.title) + `<c:plotArea><c:layout/>${body}</c:plotArea>`
    + (lg !== 'none' ? `<c:legend>${val('legendPos', lg[0])}${val('overlay', 0)}</c:legend>` : '') + `${val('plotVisOnly', 1)}${val('dispBlanksAs', 'gap')}</c:chart>`
    + `<c:spPr>${bg ? `<a:solidFill><a:srgbClr val="${bg.slice(1).toUpperCase()}"/></a:solidFill>` : '<a:solidFill><a:schemeClr val="bg1"/></a:solidFill>'}<a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr>`
    + '<c:printSettings><c:headerFooter/><c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" header="0.3" footer="0.3"/><c:pageSetup/></c:printSettings></c:chartSpace>';
}


// ---- reading ----------------------------------------------------------------------------------------------------
const paragraphs = (rich: XNode | undefined): string[] => (rich?.all('p') ?? []).map((p) => p.kids.filter((k) => k.name === 'r' || k.name === 'fld' || k.name === 'br').map((k) => (k.name === 'br' ? '\n' : k.c('t')?.text ?? '')).join('')).filter(Boolean);
const lit = (pts: XNode | undefined, numeric: boolean): string => {
  const n = Math.min(+(pts?.val('ptCount') ?? 0) || 0, MAX_CACHE), out: string[] = new Array(n).fill(numeric ? '0' : '""');
  for (const p of pts?.all('pt') ?? []) { const i = p.num('idx') ?? -1, v = p.c('v')?.text ?? ''; if (i >= 0 && i < n) out[i] = numeric ? (Number.isFinite(+v) ? String(+v) : '0') : `"${v.replace(/"/g, '""')}"`; }
  return out.length ? `{${out.join(',')}}` : '';
};
export interface ChartReadContext { theme: readonly string[]; /** True when a formula text can be used in this workbook. */ usable(text: string): boolean }

/** Reference (or literal) behind a cat/val/xVal/... element. */
function data(n: XNode | undefined, cx: ChartReadContext): string | undefined {
  if (!n) return undefined;
  for (const k of n.kids) {
    const numeric = /^num/.test(k.name);
    if (/Lit$/.test(k.name)) return lit(k, numeric) || undefined;
    if (!/Ref$/.test(k.name)) continue;
    const f = fromFile(k.c('f')?.text.trim() ?? '');
    if (f && cx.usable(f)) return f;
    const cache = k.c('numCache') ?? k.c('strCache') ?? k.at('multiLvlStrCache', 'lvl');
    return cache ? lit(cache, numeric) || undefined : f || undefined;
  }
  return undefined;
}
function textOf(tx: XNode | undefined, cx: ChartReadContext): string[] {
  if (!tx) return [];
  const r = tx.c('strRef');
  if (r) { const f = fromFile(r.c('f')?.text.trim() ?? ''); if (f && cx.usable(f)) return [f]; const t = r.at('strCache', 'pt', 'v')?.text; return t ? [t] : []; }
  if (tx.c('v')) return [tx.c('v')!.text];
  return paragraphs(tx.c('rich') ?? tx.c('tx')?.c('rich'));
}
const isAccent = (fill: XNode | undefined, i: number) => { const c = fill?.kids[0]; return c?.name === 'schemeClr' && c.a('val') === `accent${(i % 6) + 1}` && !c.kids.length; };

/** Parse a classic chart part. Undefined when it holds no chart type we can show. */
export function readChart(root: XNode, cx: ChartReadContext): ChartSpec | undefined {
  const chart = root.c('chart'), plot = chart?.c('plotArea');
  if (!chart || !plot) return undefined;
  const groups = plot.kids.filter((k) => /Chart$/.test(k.name));
  if (!groups.length) return undefined;
  const axes = new Map<string, XNode>();
  for (const k of plot.kids) if (/Ax$/.test(k.name)) axes.set(k.val('axId') ?? '', k);
  const valAxis = (g: XNode) => { const l = g.all('axId').map((a) => axes.get(a.a('val') ?? '')).filter((a): a is XNode => !!a && a.name === 'valAx'); return l[l.length - 1]; };
  const catAxis = (g: XNode) => { const l = g.all('axId').map((a) => axes.get(a.a('val') ?? '')).filter((a): a is XNode => !!a); return l.find((a) => a.name !== 'valAx') ?? l[0]; };
  let primary = groups[0];
  for (const g of groups) if (valAxis(g) && valAxis(g)!.val('crosses') !== 'max') { primary = g; break; }
  const y1 = valAxis(primary), y2 = groups.map(valAxis).find((a) => a && a !== y1);
  const kindOf = (g: XNode) => g.name.replace(/Chart$/, '').replace(/3D$/, '');
  const kinds = new Set(groups.map((g) => { const k = kindOf(g); return k === 'bar' ? g.val('barDir') ?? 'col' : k; }));
  const combo = kinds.size > 1;
  let type: ChartType = 'column', smoothAll = true, linesSeen = false, dotsOnly = true;
  const rows: { order: number; s: ChartSeries }[] = [], palette: string[] = [];
  const spec: ChartSpec = { type, series: [] };
  for (const g of groups) {
    const kind = kindOf(g), secondary = !!valAxis(g) && valAxis(g) !== y1;
    for (const q of g.all('ser')) {
      const idx = +(q.val('idx') ?? 0) || 0, xy = kind === 'scatter' || kind === 'bubble';
      const values = data(q.c(xy ? 'yVal' : 'val'), cx);
      if (!values) continue;
      const s: ChartSeries = { values }, name = textOf(q.c('tx'), cx).join(' '), cats = data(q.c(xy ? 'xVal' : 'cat'), cx), sizes = data(q.c('bubbleSize'), cx);
      if (name) s.name = name;
      if (cats) s.categories = cats;
      if (sizes) s.sizes = sizes;
      const pr = q.c('spPr'), ln = pr?.c('ln'), lineKind = kind === 'line' || kind === 'scatter' || kind === 'radar' || kind === 'stock';
      const markerFill = q.at('marker', 'spPr', 'solidFill'), src = lineKind ? (ln?.c('noFill') ? markerFill : ln?.c('solidFill') ?? markerFill) : pr?.c('solidFill') ?? pr?.at('gradFill', 'gsLst', 'gs');
      if (src && !isAccent(src, idx)) { const c = readDrawingColor(src, cx.theme); if (c) s.color = c; }
      if (combo) s.type = kind === 'bar' ? 'column' : kind === 'area' ? 'area' : kind === 'scatter' ? 'scatter' : 'line';
      if (secondary) s.secondary = true;
      const tl = q.c('trendline')?.val('trendlineType');
      if (tl) { const k = Object.keys(TREND).find((x) => TREND[x] === tl); if (k) s.trendline = k as ChartSeries['trendline']; const size = +(q.c('trendline')!.val(k === 'polynomial' ? 'order' : 'period') ?? 2) || 2; if ((k === 'polynomial' || k === 'movingAverage') && size !== 2) s.trendN = size; }
      const dl = q.c('dLbls');
      if (dl && dl.val('delete') !== '1' && ['showVal', 'showPercent', 'showCatName'].some((k) => dl.val(k) === '1')) s.labels = true;
      if (lineKind && kind !== 'stock') {
        linesSeen = true;
        if (!ln?.c('noFill')) dotsOnly = false;
        const smooth = q.c('smooth') ? q.c('smooth')!.bool('val', true) : false;
        if (!smooth) smoothAll = false; else if (kind === 'scatter') s.smooth = true;
        const sym = q.c('marker')?.val('symbol');
        if (kind === 'scatter') { if (sym && sym !== 'none' && !ln?.c('noFill')) s.marker = true; }
        else if (sym ? sym !== 'none' : g.c('marker') && kind === 'line' && !q.c('marker')) s.marker = true;
      }
      if (kind === 'pie' || kind === 'doughnut' || kind === 'ofPie') for (const d of q.all('dPt')) { const i = +(d.val('idx') ?? 0) || 0, f = d.at('spPr', 'solidFill'); if (f && i < 256 && !isAccent(f, i)) { const c = readDrawingColor(f, cx.theme); if (c) palette[i] = c; } }
      rows.push({ order: +(q.val('order') ?? 0) || 0, s });
    }
    const dl = g.c('dLbls');
    if (dl && ['showVal', 'showPercent', 'showCatName'].some((k) => dl.val(k) === '1')) spec.labels = true;
  }
  if (!rows.length) return undefined;
  const k = kindOf(primary), gr = primary.val('grouping');
  if (kinds.has('stock') && (combo ? rows.length === 5 : rows.length >= 3)) { type = 'candlestick'; for (const { s } of rows) { delete s.type; delete s.secondary; } }
  else if (combo) { type = 'combo'; const q = (groups.find((g) => kindOf(g) === 'bar') ?? groups.find((g) => kindOf(g) === 'area'))?.val('grouping'); if (q === 'stacked') spec.stack = 'stacked'; else if (q === 'percentStacked') spec.stack = 'percent'; }
  else if (k === 'bar') { const b = primary.val('barDir') === 'bar' ? 'bar' : 'column'; type = gr === 'stacked' ? `${b}Stacked` : gr === 'percentStacked' ? `${b}100` : b; }
  else if (k === 'line') type = linesSeen && smoothAll ? 'lineSmooth' : gr === 'stacked' ? 'lineStacked' : gr === 'percentStacked' ? 'line100' : 'line';
  else if (k === 'area') type = gr === 'stacked' ? 'areaStacked' : gr === 'percentStacked' ? 'area100' : 'area';
  else if (k === 'pie' || k === 'ofPie') type = 'pie';
  else if (k === 'doughnut') { type = 'doughnut'; const h = +(primary.val('holeSize') ?? 0); if (h) spec.doughnutHole = h / 100; }
  else if (k === 'scatter') type = dotsOnly || primary.val('scatterStyle') === 'marker' ? 'scatter' : 'scatterLine';
  else if (k === 'bubble') type = 'bubble';
  else if (k === 'radar') type = primary.val('radarStyle') === 'filled' ? 'radarFilled' : 'radar';
  else if (k === 'stock') type = 'line';
  else if (k === 'surface') type = 'heatmap';
  spec.type = type;
  rows.sort((a, b) => a.order - b.order);
  spec.series = rows.map((r) => r.s);
  if (spec.series.length && spec.series.every((s) => s.labels)) { spec.labels = true; for (const s of spec.series) delete s.labels; }
  if (palette.length) { for (let i = 0; i < palette.length; i++) palette[i] ??= cx.theme[4 + (i % 6)]; spec.palette = palette; }
  const t = chart.c('title');
  if (t && chart.val('autoTitleDeleted') !== '1') {
    const p = textOf(t.c('tx'), cx);
    if (p.length) { spec.title = p[0]; if (p.length > 1) spec.subtitle = p.slice(1).join('\n'); }
    else if (!t.c('tx') && spec.series.length === 1 && spec.series[0].name) spec.title = spec.series[0].name;
  }
  const lg = chart.c('legend'), pos = lg?.val('legendPos') ?? 'r';
  spec.legend = !lg ? 'none' : pos === 't' ? 'top' : pos === 'b' ? 'bottom' : pos === 'l' ? 'left' : 'right';
  const bg = root.at('spPr', 'solidFill');
  if (bg && !/^(?:bg1|lt1)$/.test(bg.kids[0]?.a('val') ?? '')) { const c = readDrawingColor(bg, cx.theme); if (c && c !== '#ffffff') spec.background = c; }
  const axis = (a: XNode | undefined, isY: boolean): AxisOptions | undefined => {
    if (!a) return undefined;
    const o: AxisOptions = {}, sc = a.c('scaling'), tt = textOf(a.at('title', 'tx'), cx).join('\n'), nf = a.c('numFmt');
    if (tt) o.title = tt;
    for (const q of ['min', 'max'] as const) { const v = sc?.c(q)?.num('val'); if (v !== undefined) o[q] = v; }
    if (nf && !nf.bool('sourceLinked') && nf.a('formatCode') && nf.a('formatCode') !== 'General') o.format = nf.a('formatCode');
    if (isY !== !!a.c('majorGridlines')) o.gridlines = !isY;
    if (a.c('delete')?.bool('val', true)) o.hidden = true;
    if (sc?.c('logBase')) o.log = true;
    if (sc?.val('orientation') === 'maxMin') o.reverse = true;
    return Object.keys(o).length ? o : undefined;
  };
  if (y1) {
    const x = axis(catAxis(primary), false), y = axis(y1, true);
    if (x) spec.xAxis = x;
    if (y) spec.yAxis = y;
    if (y2) { const z = axis(y2, true); if (z) { delete z.gridlines; if (Object.keys(z).length) spec.y2Axis = z; } }
  }
  return spec;
}
/** Charts introduced in Excel 2016 (waterfall, funnel, treemap, histogram, box plot). */
export function readChartEx(root: XNode, cx: ChartReadContext): ChartSpec | undefined {
  const TYPES: Record<string, ChartType> = { waterfall: 'waterfall', treemap: 'treemap', sunburst: 'treemap', clusteredColumn: 'histogram', boxWhisker: 'boxplot', funnel: 'funnel' };
  const sets = new Map<string, XNode>();
  for (const d of root.at('chartData')?.all('data') ?? []) sets.set(d.a('id') ?? '', d);
  const series: ChartSeries[] = []; let type: ChartType | undefined;
  for (const s of root.findAll('series')) {
    const t = TYPES[s.a('layoutId') ?? ''];
    if (!t) continue;
    type ??= t;
    const d = sets.get(s.val('dataId') ?? '0'), dim = (k: string) => d?.kids.find((x) => x.name === k);
    const ref = (n: XNode | undefined) => { const f = fromFile(n?.c('f')?.text.trim().replace(/^_xlchart\S*$/, '') ?? ''); return f && cx.usable(f) ? f : undefined; };
    const cache = dim('numDim')?.c('lvl'), values = ref(dim('numDim')) ?? (cache ? `{${cache.all('pt').map((p) => String(+p.text || 0)).join(',')}}` : undefined);
    if (!values || values === '{}') continue;
    const td = s.at('tx', 'txData'), nf = td?.c('f') ? ref(td) : undefined, name = nf ?? td?.c('v')?.text, categories = ref(dim('strDim'));
    series.push({ values, ...(name ? { name } : {}), ...(categories ? { categories } : {}) });
  }
  if (!type || !series.length) return undefined;
  const title = root.at('chart', 'title') && (paragraphs(root.at('chart', 'title', 'tx', 'rich'))[0] ?? root.at('chart', 'title', 'tx', 'txData', 'v')?.text), lg = root.at('chart', 'legend')?.a('pos');
  return { type, series, ...(title ? { title } : {}), legend: !lg ? 'none' : lg === 't' ? 'top' : lg === 'b' ? 'bottom' : lg === 'l' ? 'left' : 'right' };
}
