import { inRange, intersect, quoteSheet, rangeName, unionRange, type Range } from './address.js';
import { serialToParts, ymdToSerial } from './dates.js';
import { CellError } from './errors.js';
import { EN, type Locale } from './locale.js';
import type { ChartSeries, ChartSpec, ChartType } from './model.js';
import { formatValue, isDateFormat } from './numfmt.js';
import { isMatrix, RangeVal, UnionVal, type Scalar, type Value } from './formula/values.js';
import type { Sheet } from './sheet.js';
import type { Workbook } from './workbook.js';

type Num = number | null;
export type DateUnit = 'time' | 'day' | 'month' | 'year';
export interface ResolvedSeries {
  /** Position in `spec.series`; colours follow this, so hiding a series never repaints the others. */
  index: number; name: string;
  /** Numbers aligned with `categories`; null = gap (blank, text or error cell). */
  values: Num[];
  /** Number format of the first value cell. */
  nf?: string;
  /** Numeric x positions, when the category cells hold numbers. */
  x: Num[] | null; xNf?: string;
  sizes: Num[] | null; sizeNf?: string;
}
/** A chart with every reference evaluated. Plain data: can be rendered anywhere, including on a server. */
export interface ResolvedChart {
  title?: string; subtitle?: string;
  /** Display text of each category. */
  categories: string[];
  /** Outer category levels, outermost first, one label per category (repeated within a group). */
  levels: string[][];
  /** Date serial of each category, ascending, when the categories are dates. */
  dates: number[] | null; dateUnit?: DateUnit; categoryNf?: string;
  series: ResolvedSeries[];
  locale: Locale;
  /** Human-readable problems such as references that could not be evaluated. */
  warnings: string[];
}

interface Cel { v: Scalar; nf?: string }
interface Vec { lanes: Cel[][]; byRow: boolean }

const BAND = /^(column|bar)|^candlestick$|^combo$/;
const TIME = /^(column|bar|line|area)|^combo$/;

function readCell(s: Sheet, r: number, c: number): Cel {
  const x = s.rows[r]?.[c];
  if (!x) return { v: null };
  let v: Scalar = x.v;
  if (x.node || x.p) { try { v = s.read(r, c); } catch (e) { if (!(e instanceof CellError)) throw e; v = e; } }
  return { v, nf: x.s ? s.wb.styles.get(x.s).nf : undefined };
}
const colHidden = (s: Sheet, c: number) => !!s.colInfo.get(c)?.hidden;
/** Visible cells of a reference as parallel lanes. A vertical reference has one lane per column. */
function vec(v: Value, vertical?: boolean): Vec | null {
  if (v instanceof UnionVal) {
    const parts = v.areas.map((a) => vec(a, vertical)).filter((x): x is Vec => !!x);
    if (!parts.length) return null;
    return { byRow: parts[0].byRow, lanes: parts[0].lanes.map((_, i) => parts.flatMap((p) => p.lanes[i] ?? [])) };
  }
  if (v instanceof RangeVal) {
    const s = v.sheet, down = v.rows === 1 && v.cols === 1 ? vertical ?? true : v.rows === 1 ? false : v.cols === 1 ? true : vertical ?? v.rows >= v.cols;
    const r2 = v.rows > 10000 ? Math.min(v.r2, Math.max(v.r1, s.rowCount - 1)) : v.r2, c2 = v.cols > 5000 ? Math.min(v.c2, Math.max(v.c1, s.colCount - 1)) : v.c2;
    const rs: number[] = [], cs: number[] = [];
    for (let r = v.r1; r <= r2; r++) if (!s.isRowHidden(r)) rs.push(r);
    for (let c = v.c1; c <= c2; c++) if (!colHidden(s, c)) cs.push(c);
    return { byRow: !down, lanes: down ? cs.map((c) => rs.map((r) => readCell(s, r, c))) : rs.map((r) => cs.map((c) => readCell(s, r, c))) };
  }
  if (isMatrix(v)) {
    const down = v.length > 1 && (v[0]?.length ?? 0) === 1;
    return { byRow: !down, lanes: down ? [v.map((r) => ({ v: r[0] }))] : v.map((r) => r.map((x) => ({ v: x }))) };
  }
  if (typeof v === 'number') return { byRow: false, lanes: [[{ v }]] };
  return null;
}
const numOf = (c: Cel | undefined): Num => (c && typeof c.v === 'number' && Number.isFinite(c.v) ? c.v : null);
const textOf = (c: Cel | undefined, L: Locale) => (!c || c.v === null ? '' : formatValue(c.v, c.nf, L).text.trim());
/** Texts containing a reference marker are evaluated; anything else (e.g. `Q1`) is a literal label. */
const looksRef = (t: string) => t[0] === '=' || /[!:$[]/.test(t);

function label(wb: Workbook, sheet: Sheet, t: string | undefined): string | undefined {
  if (t === undefined || t === '' || !looksRef(t)) return t;
  const v = wb.evaluate(t, sheet);
  if (v instanceof RangeVal || v instanceof UnionVal) return vec(v)?.lanes.flat().map((c) => textOf(c, wb.locale)).filter(Boolean).join(' ') ?? '';
  if (t[0] !== '=' || v instanceof CellError) return t;
  return typeof v === 'object' ? t : formatValue(v, undefined, wb.locale).text;
}
const lead = (nf: Cel[]) => nf.find((c) => typeof c.v === 'number')?.nf;

const gcd = (a: number, b: number): number => (b ? gcd(b, a % b) : a);
const monthNo = (d: number) => { const p = serialToParts(d); return p.y * 12 + p.m - 1; };
/** Coarsest unit in which every (ascending) date is distinct and aligned, and the regular step in that unit. */
function dateGrid(d: number[]): { unit: DateUnit; step: number } {
  if (d.some((x) => x % 1 !== 0)) return { unit: 'time', step: 0 };
  let min = Infinity;
  for (let i = 1; i < d.length; i++) if (d[i] > d[i - 1]) min = Math.min(min, d[i] - d[i - 1]);
  if (min === Infinity) return { unit: 'day', step: 1 };
  const m = d.map(monthNo), diffs = (a: number[]) => a.slice(1).reduce((g, x, i) => gcd(g, x - a[i]), 0) || 1;
  if (min >= 28) { const g = diffs(m); return g % 12 === 0 ? { unit: 'year', step: g / 12 } : { unit: 'month', step: g }; }
  return { unit: 'day', step: diffs(d) };
}
function addUnits(d: number, unit: DateUnit, n: number, monthEnd: boolean): number {
  if (unit === 'day') return d + n;
  const p = serialToParts(d), k = p.y * 12 + p.m - 1 + n * (unit === 'year' ? 12 : 1), y = Math.floor(k / 12), m = (k % 12) + 1;
  return monthEnd ? ymdToSerial(y, m + 1, 0) : ymdToSerial(y, m, p.d);
}

/** Evaluate every reference of a chart to numbers and labels. Hidden rows and columns are left out, as in Excel. */
export function resolveChart(wb: Workbook, sheet: Sheet, spec: ChartSpec): ResolvedChart {
  const L = wb.locale, warnings: string[] = [];
  const raw = spec.series.map((q, index) => {
    const v = q.values ? wb.evaluate(q.values, sheet) : null;
    if (v instanceof CellError) warnings.push(`Series ${index + 1}: ${q.values} is not a valid reference (${v.code}).`);
    const val = v === null || v instanceof CellError ? null : vec(v), cells = val ? val.lanes.flat() : [];
    const side = (t: string | undefined, what: string): Vec | null => {
      if (!t) return null;
      const w = wb.evaluate(t, sheet);
      if (w instanceof CellError) { warnings.push(`Series ${index + 1}: ${what} ${t} is not a valid reference (${w.code}).`); return null; }
      return vec(w, val ? !val.byRow : undefined);
    };
    return { index, name: label(wb, sheet, q.name) || `Series ${index + 1}`, cells, cats: side(q.categories, 'categories'), sizes: side(q.sizes, 'sizes')?.lanes.flat() ?? null };
  });
  const first = raw.find((q) => q.cats?.lanes.length)?.cats ?? null;
  const inner = first ? first.lanes[first.lanes.length - 1] : null;
  let n = 0;
  for (const q of raw) n = Math.max(n, q.cells.length);
  if (inner) n = Math.max(n, Math.min(inner.length, n || inner.length));
  const idx = Array.from({ length: n }, (_, i) => i);
  let categories = idx.map((i) => (inner ? textOf(inner[i], L) : String(i + 1)));
  let levels = first ? first.lanes.slice(0, -1).map((lane) => { let cur = ''; return idx.map((i) => (cur = textOf(lane[i], L) || cur)); }) : [];
  const catNf = inner ? lead(inner) : undefined;
  let series: ResolvedSeries[] = raw.map((q) => {
    const own = q.cats?.lanes[q.cats.lanes.length - 1] ?? inner;
    const numeric = !!own && own.some((c) => typeof c.v === 'number') && own.every((c) => c.v === null || typeof c.v === 'number');
    return {
      index: q.index, name: q.name, values: idx.map((i) => numOf(q.cells[i])), nf: lead(q.cells),
      x: numeric ? idx.map((i) => numOf(own![i])) : null, xNf: numeric ? lead(own!) : undefined,
      sizes: q.sizes ? idx.map((i) => numOf(q.sizes![i])) : null, sizeNf: q.sizes ? lead(q.sizes) : undefined,
    };
  });
  let dates: number[] | null = null, dateUnit: DateUnit | undefined;
  if (inner && n > 1 && isDateFormat(catNf) && !levels.length && inner.slice(0, n).every((c) => typeof c.v === 'number')) {
    const at = inner.slice(0, n).map((c) => c.v as number);
    while (at.length < n) at.push(NaN);
    if (at.every((x) => x >= 0) && (TIME.test(spec.type) || spec.type === 'candlestick')) {
      const pick = (o: number[]) => {
        categories = o.map((i) => (i < 0 ? '' : categories[i]));
        series = series.map((q) => ({ ...q, values: o.map((i) => (i < 0 ? null : q.values[i])), x: q.x && o.map((i) => (i < 0 ? null : q.x![i])), sizes: q.sizes && o.map((i) => (i < 0 ? null : q.sizes![i])) }));
      };
      dates = at;
      if (at.some((x, i) => i && x < at[i - 1])) { const o = idx.slice().sort((a, b) => at[a] - at[b] || a - b); dates = o.map((i) => at[i]); pick(o); }
      const g = dateGrid(dates);
      dateUnit = g.unit;
      // bars sit in equal slots, so missing periods need empty slots to keep time honest
      const bars = BAND.test(spec.type) || spec.series.some((q) => q.type === 'column');
      if (bars && spec.type !== 'candlestick' && g.unit !== 'time' && dates.every((x, i) => !i || x > dates![i - 1])) {
        const d0 = dates[0], end = dates.every((x) => serialToParts(x + 1).d === 1);
        const pos = dates.map((x) => (g.unit === 'day' ? x - d0 : (monthNo(x) - monthNo(d0)) / (g.unit === 'year' ? 12 : 1)) / g.step);
        const total = pos[n - 1] + 1;
        if (total > n && total <= Math.max(12, n * 3) && total <= 2000) {
          const o: number[] = new Array(total).fill(-1), old = dates;
          pos.forEach((p, i) => { o[p] = i; });
          pick(o);
          dates = o.map((i, k) => (i < 0 ? addUnits(d0, g.unit, k * g.step, end) : old[i]));
          categories = categories.map((c, k) => (o[k] < 0 ? formatValue(dates![k], catNf, L).text.trim() : c));
          levels = [];
        }
      }
    }
  }
  return { title: label(wb, sheet, spec.title), subtitle: label(wb, sheet, spec.subtitle), categories, levels, dates, dateUnit, categoryNf: catNf, series, locale: L, warnings };
}

// ---- building specs from a selection ---------------------------------------------------------------------------
export interface ChartRangeOptions { type?: ChartType; seriesIn?: 'rows' | 'cols' }
type Kind = 'num' | 'date' | 'text' | 'blank';
interface Shape {
  g: Range; header: boolean; labels: number[]; values: number[]; rows: number[]; seriesIn: 'rows' | 'cols';
  /** Kind of each label / value column, by column index. */
  kinds: Map<number, Kind>; headText: (c: number) => string; labelText: (r: number) => string;
}
const MONTH = /^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?([ '-]?\d{2,4})?$|^(q[1-4]|qtr ?[1-4]|[1-4]q)\b.*$|^(19|20)\d\d([ -]?q[1-4])?$|^(week|wk|day|fy) ?\d+$/i;
const LABELISH = /^(year|years|fy|month|day|week|wk|quarter|qtr|period|date|time|hour|no\.?|nr\.?|#|id|key|index|rank|bin|bucket|age)$/i;
const ID = /(^|[ _-])(id|no\.?|nr\.?|#|index|zip|zipcode|postcode|phone|sku)$/i;
const yearish = (v: Scalar) => typeof v === 'number' && Number.isInteger(v) && v >= 1900 && v <= 2100;

/** Clip a selection to real data; a lone cell grows to its table or surrounding block. */
export function chartSourceRange(sheet: Sheet, range: Range): Range {
  let g = range;
  const t = sheet.meta.tables.find((x) => inRange(x.ref, g.r1, g.c1) && inRange(x.ref, g.r2, g.c2));
  if (g.r1 === g.r2 && g.c1 === g.c2) g = t ? t.ref : sheet.currentRegion(g.r1, g.c1);
  const used = sheet.usedRange();
  g = (used && intersect(g, used)) ?? range;
  if (t?.totals && g.r2 === t.ref.r2 && g.r2 > g.r1) g = { ...g, r2: g.r2 - 1 };
  // drop blank edges
  const empty = (a: Range) => { let e = true; sheet.each(a, (x) => { if (x.v !== null || x.f) e = false; }); return e; };
  while (g.r2 > g.r1 && empty({ ...g, r1: g.r2 })) g = { ...g, r2: g.r2 - 1 };
  while (g.c2 > g.c1 && empty({ ...g, c1: g.c2 })) g = { ...g, c2: g.c2 - 1 };
  while (g.r2 > g.r1 && empty({ ...g, r2: g.r1 })) g = { ...g, r1: g.r1 + 1 };
  while (g.c2 > g.c1 && empty({ ...g, c2: g.c1 })) g = { ...g, c1: g.c1 + 1 };
  return g;
}

function analyse(wb: Workbook, sheet: Sheet, g: Range): Shape {
  const cel = (r: number, c: number) => readCell(sheet, r, c);
  const kind = (x: Cel): Kind => (x.v === null || x.v === '' ? 'blank' : typeof x.v === 'number' ? (isDateFormat(x.nf) ? 'date' : 'num') : 'text');
  const major = (c: number, r1: number): Kind => {
    const n = { num: 0, date: 0, text: 0, blank: 0 }, last = Math.min(g.r2, r1 + 400);
    for (let r = r1; r <= last; r++) n[kind(cel(r, c))]++;
    return !n.num && !n.date && !n.text ? 'blank' : n.num >= n.date && n.num >= n.text ? 'num' : n.date >= n.text ? 'date' : 'text';
  };
  const cols: number[] = [];
  for (let c = g.c1; c <= g.c2; c++) if (!colHidden(sheet, c)) cols.push(c);
  if (!cols.length) cols.push(g.c1);
  const corner = cel(g.r1, cols[0]), cornerBlank = kind(corner) === 'blank', multi = g.r2 > g.r1;
  let header = false;
  if (multi) {
    const top = cols.map((c) => cel(g.r1, c)), rest = cornerBlank || kind(corner) === 'text' ? cols.slice(1) : cols;
    const body = new Map(cols.map((c) => [c, major(c, g.r1 + 1)]));
    const vals = rest.filter((c) => body.get(c) === 'num');
    if (cornerBlank && top.slice(1).some((x) => kind(x) !== 'blank')) header = true;
    else if (vals.length && vals.filter((c) => kind(cel(g.r1, c)) === 'text').length * 2 >= vals.length) header = true;
    else if (vals.length > 1 && kind(corner) === 'text' && vals.every((c) => kind(cel(g.r1, c)) === 'date')) header = true;
    else if (vals.length > 1 && kind(corner) === 'text' && vals.every((c, i) => yearish(cel(g.r1, c).v) && (!i || (cel(g.r1, c).v as number) > (cel(g.r1, vals[i - 1]).v as number))) && vals.some((c) => !yearish(cel(g.r1 + 1, c).v))) header = true;
    else if (!vals.length && top.every((x) => kind(x) === 'text') && cols.some((c) => body.get(c) === 'date')) header = true;
  }
  const r1 = g.r1 + (header ? 1 : 0), kinds = new Map(cols.map((c) => [c, major(c, r1)]));
  const headText = (c: number) => (header ? textOf(cel(g.r1, c), wb.locale) : '');
  let values = cols.filter((c) => kinds.get(c) === 'num');
  const firstNum = values[0];
  let labels = cols.filter((c) => (firstNum === undefined || c < firstNum) && (kinds.get(c) === 'text' || kinds.get(c) === 'date'));
  if (!labels.length && values.length > 1) {
    const c = values[0], col: Scalar[] = [];
    for (let r = r1; r <= Math.min(g.r2, r1 + 400); r++) col.push(cel(r, c).v);
    const up = col.every((v, i) => typeof v === 'number' && (!i || v > (col[i - 1] as number)));
    if ((header && cornerBlank) || LABELISH.test(headText(c)) || (up && col.every(yearish))) { labels = [c]; values = values.slice(1); }
  }
  if (!values.length) { // counts of dates or text cannot be plotted, but the reference is still useful once numbers arrive
    values = cols.filter((c) => !labels.includes(c) && kinds.get(c) !== 'text');
    if (!values.length) values = [cols[cols.length - 1]];
    labels = labels.filter((c) => !values.includes(c));
  }
  if (values.length > 1) { const keep = values.filter((c) => !ID.test(headText(c))); if (keep.length) values = keep; }
  if (labels.length > 1) {
    // a date column beats text; several levels only when the outer ones really group the inner one
    const d = labels.filter((c) => kinds.get(c) === 'date');
    if (d.length) labels = [d[d.length - 1]];
    else {
      const grouped = (c: number) => { let same = 0, n = 0, prev: string | null = null; for (let r = r1; r <= Math.min(g.r2, r1 + 400); r++) { const t = textOf(cel(r, c), wb.locale); if (prev !== null && (t === '' || t === prev)) same++; if (t) prev = t; n++; } return same >= n * 0.3; };
      const contiguous = labels[labels.length - 1] - labels[0] === labels.length - 1;
      labels = contiguous && labels.length <= 3 && g.r2 - r1 < 60 && labels.slice(0, -1).every(grouped) ? labels : labels.slice(-1);
    }
  }
  const lc = labels[labels.length - 1], labelText = (r: number) => (lc === undefined ? '' : textOf(cel(r, lc), wb.locale));
  let r2 = g.r2;
  if (r2 - r1 >= 2 && labels.length && /^(grand )?totals?:?$/i.test(labelText(r2) || textOf(cel(r2, labels[0]), wb.locale))) r2--;
  const rows: number[] = [];
  for (let r = r1; r <= r2; r++) if (!sheet.isRowHidden(r)) rows.push(r);
  const across = header && values.length >= 3 && values.every((c) => { const x = cel(g.r1, c); return kind(x) === 'date' || yearish(x.v) || MONTH.test(headText(c)); });
  const seriesIn = labels.length && labels.length < 2 && ((across && rows.length <= 8) || (values.length > rows.length && labels.every((c) => kinds.get(c) === 'text'))) ? 'rows'
    : !labels.length && !header && rows.length === 1 && values.length > 1 ? 'rows'
    : labels.length && rows.length === 1 && values.length > 1 ? 'rows' : 'cols';
  return { g: { ...g, r2 }, header, labels, values, rows, seriesIn, kinds, headText, labelText };
}

/**
 * Turn a selection into a chart the way Excel does: finds the header row and label column, decides whether series run
 * down or across, and (unless `type` is given) picks a suitable chart type.
 */
export function recommendChart(wb: Workbook, sheet: Sheet, range: Range, opts: ChartRangeOptions = {}): ChartSpec {
  const src = chartSourceRange(sheet, range), S = analyse(wb, sheet, src), g = S.g;
  // a heat map mirrors the sheet: one series per row
  const seriesIn = opts.seriesIn ?? (opts.type === 'heatmap' && S.values.length > 1 && S.rows.length <= 255 ? 'rows' : S.seriesIn), q = quoteSheet(sheet.name) + '!';
  const ref = (r1: number, c1: number, r2: number, c2: number) => q + rangeName({ r1, c1, r2, c2 }, true);
  const r1 = g.r1 + (S.header ? 1 : 0), r2 = g.r2, vs = S.values, l1 = S.labels[0], l2 = S.labels[S.labels.length - 1];
  const v1 = vs[0], v2 = vs[vs.length - 1];
  let series: ChartSeries[];
  if (seriesIn === 'cols') {
    const categories = S.labels.length ? ref(r1, l1, r2, l2) : undefined;
    series = vs.map((c) => ({ name: S.header ? ref(g.r1, c, g.r1, c) : undefined, categories, values: ref(r1, c, r2, c) }));
  } else {
    const categories = S.header ? ref(g.r1, v1, g.r1, v2) : undefined;
    series = S.rows.slice(0, 255).map((r) => ({ name: S.labels.length ? ref(r, l1, r, l2) : undefined, categories, values: ref(r, v1, r, v2) }));
  }
  const base = { source: q + rangeName(src, true), seriesIn } as const;
  const type = opts.type ?? pickType(wb, sheet, S, seriesIn);
  const head = (c: number) => S.headText(c);

  if ((type === 'scatter' || type === 'scatterLine' || type === 'bubble') && seriesIn === 'cols') {
    // the first numeric column is x unless a numeric or date label column already is
    const xc = l2 !== undefined && S.kinds.get(l2) !== 'text' ? l2 : vs.length > 1 ? vs[0] : undefined;
    const ys = vs.filter((c) => c !== xc);
    if (xc !== undefined && ys.length) {
      const x = ref(r1, xc, r2, xc), nm = (c: number) => (S.header ? ref(g.r1, c, g.r1, c) : undefined);
      if (type === 'bubble') {
        const out: ChartSeries[] = [];
        for (let i = 0; i < ys.length; i += 2) out.push({ name: nm(ys[i]), categories: x, values: ref(r1, ys[i], r2, ys[i]), sizes: ys[i + 1] !== undefined ? ref(r1, ys[i + 1], r2, ys[i + 1]) : undefined });
        series = out;
      } else series = ys.map((c) => ({ name: nm(c), categories: x, values: ref(r1, c, r2, c) }));
      return { type, series, ...base, title: ys.length === 1 && head(ys[0]) && head(xc) ? `${head(ys[0])} vs. ${head(xc)}` : undefined, xAxis: head(xc) ? { title: head(xc) } : undefined, yAxis: (type === 'bubble' || ys.length === 1) && head(ys[0]) ? { title: head(ys[0]) } : undefined };
    }
  }
  if (type === 'candlestick' && seriesIn === 'cols') {
    const o = ohlc(vs, head);
    if (o) series = o.map((c) => series[vs.indexOf(c)]);
  }
  if (type === 'combo' && series.length > 1) {
    const max = series.map((_, i) => peak(sheet, S, seriesIn, i)), pct = (i: number) => seriesIn === 'cols' && /%/.test(readCell(sheet, r1, vs[i]).nf ?? '');
    const odd = series.findIndex((_, i) => pct(i) !== pct(0)), line = odd > 0 ? odd : series.length - 1, others = Math.max(...max.filter((_, i) => i !== line));
    const far = others > 0 && max[line] > 0 && (others / max[line] > 8 || max[line] / others > 8);
    series = series.map((x, i) => (i === line ? { ...x, type: 'line', secondary: far || pct(i) !== pct(line === 0 ? 1 : 0) } : { ...x, type: 'column' }));
  }
  const cat = l2 !== undefined ? head(l2) : '', names = seriesIn === 'cols' ? vs.map(head) : S.rows.map((r) => S.labelText(r));
  let title: string | undefined;
  if (type !== 'candlestick' && names.length === 1 && names[0]) title = cat && !LABELISH.test(cat) && seriesIn === 'cols' && type !== 'histogram' ? `${names[0]} by ${cat}` : names[0];
  else if (names.length === 2 && names[0] && names[1] && seriesIn === 'cols') title = `${names[0]} and ${names[1]}`;
  return { type, series, ...base, ...(title && { title }) };
}
function ohlc(vs: number[], head: (c: number) => string): number[] | null {
  const f = (re: RegExp) => vs.find((c) => re.test(head(c)));
  const o = f(/^open/i), h = f(/^high|^max/i), l = f(/^low|^min/i), c = f(/^(adj\.? ?)?close|^last/i), v = f(/^vol/i);
  return h === undefined || l === undefined || c === undefined ? null : [...(v !== undefined ? [v] : []), ...(o !== undefined ? [o] : []), h, l, c];
}
function peak(sheet: Sheet, S: Shape, dir: 'rows' | 'cols', i: number): number {
  let m = 0;
  const see = (r: number, c: number) => { const v = readCell(sheet, r, c).v; if (typeof v === 'number' && Math.abs(v) > m) m = Math.abs(v); };
  if (dir === 'cols') for (const r of S.rows) see(r, S.values[i]); else for (const c of S.values) see(S.rows[i], c);
  return m;
}
function pickType(wb: Workbook, sheet: Sheet, S: Shape, dir: 'rows' | 'cols'): ChartType {
  const { values: vs, rows, labels } = S, r1 = S.g.r1 + (S.header ? 1 : 0);
  const nSeries = dir === 'cols' ? vs.length : rows.length, nCats = dir === 'cols' ? rows.length : vs.length;
  const cats = dir === 'cols' ? (labels.length ? rows.slice(0, 200).map(S.labelText) : []) : S.header ? vs.map(S.headText) : [];
  if (dir === 'cols') {
    const o = ohlc(vs, S.headText);
    if (o && o.length >= 4 && labels.length) return 'candlestick';
    if (!labels.length && S.header && vs.length === 3 && nCats > 2 && /size|population|volume|weight/i.test(S.headText(vs[2]))) return 'bubble';
    if (!labels.length && vs.length >= 2 && vs.length <= 5 && nCats > 2) return 'scatter';
    if (!labels.length && vs.length === 1 && nCats >= 20) return 'histogram';
  }
  const lk = labels.length ? S.kinds.get(labels[labels.length - 1]) : undefined;
  const top = S.header ? readCell(sheet, S.g.r1, vs[0]) : null;
  const time = dir === 'cols' ? lk === 'date' || (lk === 'num' && nCats > 6) : !!top && (typeof top.v === 'number' && isDateFormat(top.nf));
  if (time) return nCats <= 4 ? 'column' : 'line';
  const seq = cats.length > 1 && cats.every((t) => MONTH.test(t));
  if (nSeries >= 2 && dir === 'cols') {
    const pct = vs.map((c) => /%/.test(readCell(sheet, r1, c).nf ?? '')), any = pct.some(Boolean) && pct.some((x) => !x);
    const m = vs.map((_, i) => peak(sheet, S, dir, i)).filter((x) => x > 0);
    if (nCats > 1 && nCats <= 40 && (any || (nSeries === 2 && m.length === 2 && Math.max(...m) / Math.min(...m) > 20))) return 'combo';
  }
  if (seq && (nSeries > 1 ? nCats >= 5 : nCats > 12)) return 'line';
  if (nSeries === 1 && nCats > 1 && nCats <= 6 && !seq) {
    const v = (dir === 'cols' ? rows.map((r) => readCell(sheet, r, vs[0]).v) : vs.map((c) => readCell(sheet, rows[0], c).v)).filter((x): x is number => typeof x === 'number');
    const sum = v.reduce((a, b) => a + b, 0);
    if (v.length > 1 && v.every((x) => x >= 0) && (Math.abs(sum - 1) < 1e-3 || Math.abs(sum - 100) < 0.1)) return 'doughnut';
  }
  const long = cats.length ? cats.reduce((a, t) => a + t.length, 0) / cats.length : 0;
  if (nCats > 40 && nSeries <= 8) return cats.length && !seq && nCats <= 60 && nSeries === 1 ? 'bar' : 'line';
  if ((long > 14 && nCats > 3) || (nSeries === 1 && nCats > 12 && !seq && long > 5)) return 'bar';
  return 'column';
}

/** Ranked suggestions for a "Recommended charts" picker; the first is `recommendChart`'s answer. */
export function recommendCharts(wb: Workbook, sheet: Sheet, range: Range, max = 8): ChartSpec[] {
  const best = recommendChart(wb, sheet, range), n = best.series.length, out = [best];
  const alt: ChartType[] = best.type === 'scatter' || best.type === 'bubble' ? ['scatter', 'scatterLine', 'bubble', 'line', 'column']
    : best.type === 'candlestick' ? ['line', 'area'] : best.type === 'histogram' ? ['boxplot', 'line', 'column']
    : n === 1 ? ['column', 'line', 'bar', 'area', 'doughnut', 'pie', 'waterfall', 'funnel', 'treemap']
    : ['column', 'line', 'columnStacked', 'bar', 'areaStacked', 'column100', 'combo', 'heatmap', 'radar'];
  for (const t of alt) if (out.length < max && !out.some((x) => x.type === t)) out.push(recommendChart(wb, sheet, range, { type: t }));
  return out;
}

/** Rectangle covering everything a chart refers to, with the sheet it is on. */
export function chartSource(wb: Workbook, sheet: Sheet, spec: ChartSpec): (Range & { sheet: Sheet }) | null {
  const texts = spec.source ? [spec.source] : spec.series.flatMap((q) => [q.name && looksRef(q.name) ? q.name : undefined, q.categories, q.values, q.sizes]).filter((x): x is string => !!x);
  let g: Range | null = null, s: Sheet | null = null;
  for (const t of texts) {
    const v = wb.evaluate(t, sheet);
    for (const a of v instanceof RangeVal ? [v] : v instanceof UnionVal ? v.areas : []) {
      if (s && a.sheet !== s) return null;
      s = a.sheet; g = g ? unionRange(g, a) : { r1: a.r1, c1: a.c1, r2: a.r2, c2: a.c2 };
    }
  }
  return g && s && { ...g, sheet: s };
}
/** Exchange series and categories (Excel's "Switch Row/Column"), keeping type, titles and options. */
export function switchRowCol(wb: Workbook, sheet: Sheet, spec: ChartSpec): ChartSpec {
  const src = chartSource(wb, sheet, spec);
  if (!src) return spec;
  const now = spec.seriesIn ?? (() => { const v = spec.series[0] && wb.evaluate(spec.series[0].values, sheet); return v instanceof RangeVal && v.cols > v.rows ? 'rows' : 'cols'; })();
  const next = recommendChart(wb, src.sheet, src, { type: spec.type, seriesIn: now === 'rows' ? 'cols' : 'rows' });
  const auto = recommendChart(wb, src.sheet, src, { type: spec.type, seriesIn: now }).title;
  return { ...spec, series: next.series, source: next.source, seriesIn: next.seriesIn, title: spec.title === auto ? next.title : spec.title };
}
