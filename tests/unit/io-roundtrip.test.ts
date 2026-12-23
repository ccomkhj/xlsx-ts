import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { CellError } from '../../src/core/errors.js';
import { fromJSON, toJSON } from '../../src/core/io/json.js';
import { readXlsx } from '../../src/core/io/xlsxRead.js';
import { writeXlsx } from '../../src/core/io/xlsxWrite.js';
import { DEFAULT_THEME, resolveColor } from '../../src/core/io/theme.js';
import type { Sheet } from '../../src/core/sheet.js';
import type { Style } from '../../src/core/style.js';
import type { Workbook } from '../../src/core/workbook.js';
import { richBook } from '../fixtures/rich.js';

/** Files hold resolved colours. */
const style = (s: Style): Style => { const o: any = { ...s }; for (const k of ['color', 'bg', 'patternColor']) if (o[k]) o[k] = resolveColor(o[k], DEFAULT_THEME); return o; };
/** Everything about a sheet except ids, with styles and formulas spelled out. */
export function dump(wb: Workbook, s: Sheet, keepIds = false) {
  const cells: Record<string, unknown> = {};
  s.each({ r1: 0, c1: 0, r2: 1e6, c2: 16383 }, (c, r, col) => {
    const f = wb.formulaText(s, r, col), v = c.v instanceof CellError ? c.v.code : c.v, st = style(wb.styles.get(c.s)), o: Record<string, unknown> = { v };
    if (f) o.f = f; if (c.s) o.s = st; if (c.x) o.x = c.x; if (c.f?.cse) o.cse = c.f.cse;
    if (v !== null || f || c.s || c.x) cells[`R${r + 1}C${col + 1}`] = o;
  });
  const dims = (m: Map<number, any>) => Object.fromEntries([...m].map(([i, d]) => [i, { ...d, ...(d.s ? { s: style(wb.styles.get(d.s)) } : {}) }]));
  const clean = (x: unknown): unknown => JSON.parse(JSON.stringify(x, (k, v) => (!keepIds && k === 'id' ? undefined : v)));
  if (!Object.keys(cells).length) throw new Error('nothing to compare');
  return clean({ cells, rows: dims(s.rowInfo), cols: dims(s.colInfo), meta: s.meta }) as { cells: Record<string, any>; rows: any; cols: any; meta: any };
}
/** Repack a file after editing parts of it, e.g. to pose as another application. */
export function edit(file: Uint8Array, fn: (parts: Record<string, string>) => void): Uint8Array {
  const z = unzipSync(file), t: Record<string, string> = {};
  for (const k of Object.keys(z)) if (/\.(xml|rels|vml)$/.test(k)) t[k] = strFromU8(z[k]);
  const before = Object.keys(t);
  fn(t);
  for (const k of before) if (!(k in t)) delete z[k];
  for (const k of Object.keys(t)) z[k] = strToU8(t[k]);
  return zipSync(z);
}

describe('xlsx round trip', () => {
  const a = richBook(), file = writeXlsx(a), b = readXlsx(file);
  it('keeps sheets in order', () => expect(b.sheets.map((s) => s.name)).toEqual(a.sheets.map((s) => s.name)));
  for (let i = 0; i < a.sheets.length; i++) for (const part of ['cells', 'rows', 'cols', 'meta'] as const) {
    it(`${a.sheets[i].name}: ${part}`, () => expect(dump(b, b.sheets[i])[part]).toEqual(dump(a, a.sheets[i])[part]));
  }
  it('keeps workbook settings', () => {
    const m = (w: Workbook) => ({ ...w.meta, names: w.meta.names.map((n) => ({ ...n, scope: n.scope && w.sheets.findIndex((s) => s.id === n.scope) })).sort((x, y) => (x.name < y.name ? -1 : 1)) });
    expect(m(b)).toEqual(m(a));
  });
  it('is stable: writing what was read gives the same file', () => {
    const f2 = writeXlsx(b), again = unzipSync(writeXlsx(readXlsx(f2))), first = unzipSync(f2);
    expect(Object.keys(again).sort()).toEqual(Object.keys(first).sort());
    for (const k of Object.keys(first)) if (/worksheets\/sheet|styles|sharedStrings|workbook/.test(k)) expect(strFromU8(again[k]).replace(/\{[0-9A-F-]{36}\}/g, 'G'), k).toBe(strFromU8(first[k]).replace(/\{[0-9A-F-]{36}\}/g, 'G'));
  });
});

describe('xlsx without our private part', () => {
  // the same file as if Excel had written it: only what the format itself can say
  const a = richBook(), b = readXlsx(edit(writeXlsx(a), (p) => { p['docProps/app.xml'] = p['docProps/app.xml'].replace('xlsx-ts', 'Microsoft Excel'); for (const k of Object.keys(p)) if (k.startsWith('customXml')) delete p[k]; }));
  for (const i of [0, 1, 2, 3]) it(`${a.sheets[i].name} survives`, () => {
    const x = dump(a, a.sheets[i]), y = dump(b, b.sheets[i]);
    // attachments have no native form
    delete x.cells.R15C1; delete y.cells.R15C1;
    expect(y).toEqual(x);
  });
  it('reads charts, pictures and shapes', () => {
    const x = a.sheets[4].meta.drawings, y = b.sheets[4].meta.drawings;
    expect(y.map((d) => d.kind)).toEqual(x.map((d) => d.kind));
    y.forEach((d, i) => { const e = x[i].anchor; for (const k of ['r', 'c', 'dx', 'dy', 'w', 'h'] as const) expect(Math.abs(d.anchor[k] - e[k]), `${x[i].name} ${k}`).toBeLessThan(0.6); });
    const native = new Set(['column', 'columnStacked', 'column100', 'bar', 'barStacked', 'bar100', 'line', 'lineStacked', 'lineSmooth', 'area', 'areaStacked', 'area100', 'pie', 'doughnut', 'scatter', 'scatterLine', 'bubble', 'radar', 'radarFilled', 'combo', 'candlestick']);
    for (let i = 0; i < x.length; i++) { const d = x[i], e = y[i]; if (d.kind !== 'chart' || e.kind !== 'chart') continue; expect(e.chart.title).toBe(d.chart.title); if (native.has(d.chart.type)) { expect(e.chart.type).toBe(d.chart.type); expect(e.chart.series.map((s) => [s.name, s.values, s.categories, s.sizes])).toEqual(d.chart.series.map((s) => [s.name, s.values, s.categories, s.sizes])); } }
  });
  it('reads tables', () => { const t = b.sheets[5].meta.tables[0]; expect(t).toMatchObject({ name: 'Tasks', totals: true, style: 'TableStyleMedium9', banded: true, firstCol: true }); expect(t.columns.map((c) => [c.name, c.total, c.totalLabel, c.formula])).toEqual([['Task', 'none', 'Total', undefined], ['Done', undefined, undefined, undefined], ['Cost', 'sum', undefined, undefined], ['Tags', undefined, undefined, undefined], ['Files', undefined, undefined, undefined], ['Double', 'average', undefined, '[@Cost]*2']]); });
});

describe('json', () => {
  it('is lossless and serialisable', () => {
    const a = richBook(), j = toJSON(a), b = fromJSON(JSON.parse(JSON.stringify(j)));
    expect(b.sheets.map((s) => [s.id, s.name])).toEqual(a.sheets.map((s) => [s.id, s.name]));
    a.sheets.forEach((s, i) => expect(dump(b, b.sheets[i], true)).toEqual(dump(a, s, true)));
    expect(b.meta).toEqual(a.meta);
    expect(JSON.stringify(toJSON(b))).toBe(JSON.stringify(j));
  });
});
