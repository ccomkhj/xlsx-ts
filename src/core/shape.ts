import { MAX_COLS, MAX_ROWS } from './address.js';
import { isTheme } from './themes.js';
import type { CellExtra, DimInfo } from './model.js';
import type { Style } from './style.js';

/** Checks on data from files and other people, so that bad input is dropped or refused instead of breaking the workbook. */
type Check = (v: any) => boolean;
const S: Check = (v) => typeof v === 'string', B: Check = (v) => typeof v === 'boolean', N: Check = (v) => typeof v === 'number' && Number.isFinite(v), I = (max: number): Check => (v) => Number.isInteger(v) && v >= 0 && v < max;
const row = I(MAX_ROWS), column = I(MAX_COLS), obj: Check = (v) => !!v && typeof v === 'object' && !Array.isArray(v), nil = (f: Check): Check => (v) => v === null || v === undefined || f(v), or = (...l: Check[]): Check => (v) => l.some((f) => f(v));
const A = (f: Check): Check => (v) => Array.isArray(v) && v.every(f);
/** Object with required fields and optional ones; other fields are left alone. */
const O = (need: Record<string, Check>, may: Record<string, Check> = {}): Check => (v) => { if (!obj(v)) return false; for (const k in need) if (!need[k](v[k])) return false; for (const k in may) if (v[k] !== undefined && v[k] !== null && !may[k](v[k])) return false; return true; };
const all = (f: Check, ...keys: string[]) => Object.fromEntries(keys.map((k) => [k, f])), map = (f: Check): Check => (v) => obj(v) && Object.values(v).every((x) => x === undefined || f(x));
export const isRange: Check = (v) => obj(v) && row(v.r1) && row(v.r2) && column(v.c1) && column(v.c2) && v.r1 <= v.r2 && v.c1 <= v.c2;

const border = O({ style: S }, { color: S });
const STYLE: Record<keyof Style, Check> = { ...all(S, 'nf', 'font', 'color', 'vertAlign', 'bg', 'pattern', 'patternColor', 'align', 'valign'), ...all(N, 'size', 'indent', 'rotate'), ...all(B, 'bold', 'italic', 'strike', 'wrap', 'shrink', 'locked', 'hiddenFormula'), underline: or(B, S), ...all(border, 'bt', 'br', 'bb', 'bl', 'dd', 'du') } as Record<keyof Style, Check>;
const stylePatch = O({}, STYLE as Record<string, Check>);
const cond = O({ op: S }, { values: A(S) }), viewFilter: Check = (v) => obj(v) && (Array.isArray(v.items) ? v.items.every(viewFilter) : S(v.column) && cond(v.cond));
const sortKey = O({ col: N }, { list: A(S), color: S }), autoFilter = O({ ref: isRange, cols: map(O({}, { values: A(S), conditions: A(cond), top: O({ n: N }), color: obj })) }, { sort: A(sortKey) });
const byColumn = A(O({ column: S })), view = O({ id: S, name: S, type: S }, { filter: viewFilter, sorts: byColumn, groupBy: byColumn, ...all(A(S), 'hidden', 'order', 'collapsed'), widths: map(N), ...all(S, 'rowHeight', 'stackBy', 'dateColumn', 'endColumn', 'cover', 'coverFit', 'colorBy'), form: O({}, { ...all(S, 'title', 'description', 'submitLabel', 'thanks'), ...all(A(S), 'fields', 'required') }), summaries: map(S) });
const options = O({}, { options: A(O({ id: S, name: S }, { color: S })), ...all(N, 'precision', 'max'), ...all(S, 'symbol', 'color', 'ratingIcon', 'dateFormat', 'durationFormat', 'table', 'linkColumn', 'targetColumn', 'rollup', 'accept', 'buttonLabel', 'buttonUrl') });
const table = O({ id: S, name: S, ref: isRange, columns: A(O({ id: S, name: S }, { ...all(S, 'type', 'description', 'formula', 'total', 'totalLabel'), options })) }, { style: S, filter: autoFilter, views: A(view) });
const point = O({ type: S }, { value: or(N, S), color: S }), ranges = A(isRange);
const rule = O({ id: S, ranges, type: S }, { ...all(S, 'op', 'f1', 'f2', 'text', 'period', 'formula', 'color', 'negativeColor', 'set'), n: N, stdDev: N, points: A(point), min: point, max: point, style: stylePatch });
const axis = O({}, { title: S, format: S, min: N, max: N }), anchor = O({ r: row, c: column, ...all(N, 'dx', 'dy', 'w', 'h') });
const chart = O({ type: S, series: A(O({ values: S }, { ...all(S, 'name', 'categories', 'sizes', 'color', 'type', 'trendline'), trendN: N })) }, { ...all(S, 'title', 'subtitle', 'legend', 'background', 'source', 'seriesIn', 'stack'), xAxis: axis, yAxis: axis, y2Axis: axis, palette: A(S), doughnutHole: N });
const drawing: Check = (v) => O({ id: S, anchor, kind: S }, { ...all(S, 'name', 'alt', 'text', 'fill', 'stroke', 'link'), z: N, rot: N, crop: (c) => A(N)(c) && c.length === 4 && c[0] + c[2] < 1 && c[1] + c[3] < 1, strokeWidth: N, style: stylePatch })(v) && (v.kind === 'chart' ? chart(v.chart) : v.kind === 'image' ? S(v.src) : v.kind === 'slicer' ? O({ field: S }, { table: S, pivots: A(S), title: S, columns: N })(v.slicer) : v.kind === 'shape' && S(v.shape));
const pivotField = O({ field: S }, { collapsed: A(S) }), pivot = O({ id: S, name: S, source: S, r: row, c: column, rows: A(pivotField), cols: A(pivotField), values: A(O({ field: S, agg: S }, { name: S, nf: S, base: S })), filters: A(O({ field: S }, { values: A(S) })) }, { extent: isRange, slices: A(O({ field: S, values: A(S) })), calcs: A(O({ name: S, formula: S })), formats: A(O({ rows: A(S), cols: A(S) }, { style: stylePatch })) });
const rows2: Check = (v) => Array.isArray(v) && v.length === 2 && v.every(row), lock = O({}, { hash: S, salt: S, allow: map(B) });
const SHEET: Record<string, Check> = {
  name: (v) => S(v) && !!v.trim(), hidden: nil(or(B, S)), tabColor: nil(S), merges: ranges, freeze: O({ r: row, c: column }), cf: A(rule), dv: A(O({ id: S, ranges, type: S }, all(S, 'op', 'f1', 'f2', 'errorStyle', 'errorTitle', 'error', 'promptTitle', 'prompt'))), tables: A(table), filter: nil(autoFilter), drawings: A(drawing),
  sparklines: A(O({ id: S, r: row, c: column, data: S, type: S }, all(S, 'color', 'negativeColor'))), pivots: A(pivot), protection: nil(lock), ...all(nil(B), 'gridlines', 'headings', 'showFormulas', 'showZeros', 'rtl', 'summaryBelow', 'summaryRight'), zoom: (v) => N(v) && v >= 0.05 && v <= 10, ...all((v) => nil(N)(v) && !(v <= 0), 'defaultRowHeight', 'defaultColWidth'),
  background: nil(O({ src: (v) => S(v) && /^(data:image\/|https?:|blob:|\/)/i.test(v) }, { strength: N })),
  print: nil(O({}, { orientation: S, paper: N, area: isRange, titleRows: rows2, titleCols: rows2, ...all(N, 'scale', 'fitWidth', 'fitHeight'), margins: O(all(N, 'l', 'r', 't', 'b'), all(N, 'header', 'footer')), header: S, footer: S, breaks: A(N), areas: ranges, colBreaks: A(N), firstPage: N, ...all(O({}, { header: S, footer: S }), 'first', 'even') })),
};
const BOOK: Record<string, Check> = { names: A(O({ name: S, ref: S }, { scope: N, comment: S })), users: A(O({ id: S, name: S }, all(S, 'email', 'avatar', 'color'))), calc: O({ mode: S }, { maxIterations: N, maxChange: N }), props: nil(map(nil(S))), theme: nil(A(S)), design: nil(isTheme), protected: nil(lock), active: nil(N) };
const extra = O({}, { link: O({ url: S }, { tip: S }), note: S, thread: O({ entries: A(O({ text: S }, all(S, 'id', 'author', 'at'))) }), files: A(O({ name: S, url: S }, { ...all(S, 'id', 'type', 'thumbnail'), ...all(N, 'size', 'width', 'height') })), rich: A(O({ text: S }, { style: stylePatch })), rid: S, links: A(nil(S)) });

export const validSetting = (book: boolean, k: string, v: unknown): boolean => { const t = book ? BOOK : SHEET; return Object.hasOwn(t, k) && t[k](v); };
/** The usable part of a setting read from a file, or undefined. */
export function cleanSetting(book: boolean, k: string, v: unknown): unknown {
  if (validSetting(book, k, v)) return v; if (!Array.isArray(v) || !Object.hasOwn(book ? BOOK : SHEET, k)) return undefined;
  const l = v.filter((x) => validSetting(book, k, [x])); return validSetting(book, k, l) ? l : undefined;
}
export function cleanStyle(s: any): Style { if (!obj(s)) return {}; let o = s; for (const k of Object.keys(s)) if (s[k] !== undefined && s[k] !== null && !(STYLE[k as keyof Style]?.(s[k]) ?? false)) { if (o === s) o = { ...s }; delete o[k]; } return o; }
export const cleanExtra = (x: any): CellExtra | undefined => (extra(x) ? x : undefined);
const dimInfo = O({}, { size: (v) => N(v) && v >= 0 && v < 1e5, s: N, level: N });
export const cleanDim = (d: any): DimInfo | null => (dimInfo(d) ? d : null);

const value = or(nil(or(S, N, B)), O({ e: S })), at = A((v) => Array.isArray(v) && row(v[0]) && column(v[1]) && (v[2] === 0 || O({}, { v: value, f: S, cse: O({ rows: N, cols: N }), s: N, x: obj })(v[2])));
const ax: Check = (v) => v === 'row' || v === 'col', STEP: Record<string, Check> = {
  splice: (v) => Array.isArray(v.s) && N(v.s[0]) && ax(v.s[1]) && I(v.s[1] === 'row' ? MAX_ROWS : MAX_COLS)(v.s[2]) && Number.isInteger(v.s[3]) && v.s[3] !== 0 && Math.abs(v.s[3]) <= (v.s[1] === 'row' ? MAX_ROWS : MAX_COLS),
  sort: ({ s: v }) => { if (!obj(v)) return false; const { sheet, axis, lo, hi, order } = v as any, i = I(axis === 'row' ? MAX_ROWS : MAX_COLS), k = I(axis === 'row' ? MAX_COLS : MAX_ROWS); return N(sheet) && ax(axis) && k(lo) && k(hi) && lo <= hi && A(i)(order) && new Set(order).size === order.length; },
  dims: (v) => N(v.sheet) && ax(v.axis) && A((x) => Array.isArray(x) && I(MAX_ROWS)(x[0]) && nil(dimInfo)(x[1]))(v.ch), meta: (v) => nil(N)(v.sheet) && S(v.k) && obj(v.d), add: (v) => Number.isSafeInteger(v.id) && v.id > 0 && S(v.name) && v.name.length <= 31 && !!v.name.trim() && !/[\\/?*[\]:]/.test(v.name) && N(v.index) && v.index >= 0, move: (v) => N(v.id) && I(1e5)(v.to),
};
const change = O({ steps: A((v) => obj(v) && Object.hasOwn(STEP, v.t) && STEP[v.t](v)), cells: A((v) => Array.isArray(v) && N(v[0]) && at(v[1])), styles: A(obj) }, { del: A(N), names: A(O({ k: (v) => v === 'name' || v === 'table' || v === 'field', from: S, to: S }, { table: S })), into: A((v) => Array.isArray(v) && N(v[0]) && S(v[1]) && ax(v[2]) && row(v[3]) && Number.isInteger(v[4]) && v[4] > 0 && v[4] < MAX_ROWS) });
export const isChange = (v: unknown) => change(v);
const text = (max: number): Check => (v) => S(v) && v.length <= max;
export const isPeer = O({ id: text(64), name: text(200), color: (v) => S(v) && /^#[0-9a-f]{3,8}$/i.test(v) }, { sheet: N, ranges });
