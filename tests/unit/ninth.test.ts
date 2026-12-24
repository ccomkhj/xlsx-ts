import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import * as X from '../../src/core/index.js';

const R = (t: string) => X.parseRange(t)!;
const val = (s: any, a: string) => { const g = R(a), q = s.value(g.r1, g.c1); return q && q.code ? q.code : q; };
const fx = (s: any, a: string) => { const g = R(a); return s.wb.formulaText(s, g.r1, g.c1); };
const fresh = (rows: any[][] = []) => { const wb = new X.Workbook(), s = wb.sheets[0]; if (rows.length) s.setValues('A1', rows); return { wb, s }; };
const part = (wb: any, name = 'xl/worksheets/sheet1.xml') => strFromU8(unzipSync(X.writeXlsx(wb))[name]);
/** The file as another program would have written it: without our private part, and with some text changed. */
const foreign = (wb: any, edits: Record<string, (x: string) => string> = {}) => { const z = unzipSync(X.writeXlsx(wb)); for (const k in edits) { const now = edits[k](strFromU8(z[k])); expect(now).not.toBe(strFromU8(z[k])); z[k] = strToU8(now); } for (const k of Object.keys(z)) if (/customXml/i.test(k)) delete z[k]; for (const k of ['[Content_Types].xml', '_rels/.rels', 'xl/_rels/workbook.xml.rels']) if (z[k]) z[k] = strToU8(strFromU8(z[k]).replace(/<(?:Relationship|Override)[^>]*customXml[^>]*\/>/g, '')); return X.readXlsx(zipSync(z)); };
const col = (s: any, a: string) => { const g = R(a); return Array.from({ length: g.r2 - g.r1 + 1 }, (_, i) => X.displayText(s, g.r1 + i, g.c1)); };

describe('calculation', () => {
  it('a value read again and again inside one edit never turns into a circle', () => {
    const { wb, s } = fresh([[0]]); s.set('B1', '=A1*2'); const got: any[] = [];
    wb.transact('x', () => { for (let i = 1; i <= 60; i++) { X.setValue(s, 0, 0, i); got.push(s.read(0, 1)); } }); expect(got).toEqual(Array.from({ length: 60 }, (_, i) => (i + 1) * 2)); expect(val(s, 'B1')).toBe(120);
  });
  it.each([['=B1^3-B1', 1, 100], ['=MAX(0,B1-1000)*0.2', 100, 50], ['=EXP(B1)', 3, 5000], ['=ROUND(B1*3,0)', 2, 300]])('goal seek %s', (f, from, want) => {
    const { s } = fresh(); s.set('B1', from); s.set('B2', f); s.set('B3', '=B2+1'); const r = X.goalSeek(s, { r: 1, c: 1 }, want, { r: 0, c: 1 }); expect(r.found).toBe(true); expect(val(s, 'B2')).toBeCloseTo(want, 3); expect(val(s, 'B3')).toBeCloseTo(want + 1, 3);
  });
  it('long chains that may run up or down, and real circles in them', () => {
    const n = 1500, { wb, s } = fresh([[1]]); wb.transact('x', () => { s.set('B1', '=IF($A$1=1,0,B2+1)'); for (let i = 2; i < n; i++) s.set(`B${i}`, `=IF($A$1=1,B${i - 1}+1,B${i + 1}+1)`); s.set(`B${n}`, `=IF($A$1=1,B${n - 1}+1,0)`); });
    expect(val(s, `B${n}`)).toBe(n - 1); s.set('A1', 2); expect(val(s, 'B1')).toBe(n - 1); expect(val(s, `B${n}`)).toBe(0);
    s.set(`B${n}`, '=B1'); for (const a of ['B1', 'B700', `B${n}`]) expect(val(s, a), a).toBe('#CIRC!'); s.set('A1', 1); expect(val(s, 'B1')).toBe(0); expect(val(s, `B${n}`)).toBe(0);
  });
  it('long chains through INDIRECT', () => {
    const { wb, s } = fresh([[1]]); wb.transact('x', () => { for (let i = 1000; i > 1; i--) s.set(`A${i}`, `=INDIRECT("A${i - 1}")+1`); }); expect(val(s, 'A1000')).toBe(1000); s.set('A1', 5); expect(val(s, 'A1000')).toBe(1004);
  });
});

describe('subtotals', () => {
  const list = () => fresh([['Reg', 'Amt'], ['E', 100], ['N', 1], ['N', 2], ['S', 3], ['S', 4]]);
  it('are replaced when run again, and can be removed', () => {
    const { wb, s } = list(), before = JSON.stringify(X.toJSON(wb).sheets); X.insertSubtotals(s, R('A1:B6'), 0, 9, [1]); expect(col(s, 'A1:A10')).toEqual(['Reg', 'E', 'E Total', 'N', 'N', 'N Total', 'S', 'S', 'S Total', 'Grand Total']); expect(col(s, 'B1:B10')).toEqual(['Amt', '100', '100', '1', '2', '3', '3', '4', '7', '110']);
    X.insertSubtotals(s, R('A1:B10'), 0, 1, [1]); expect(col(s, 'A1:A11')).toEqual(['Reg', 'E', 'E Average', 'N', 'N', 'N Average', 'S', 'S', 'S Average', 'Grand Average', '']); expect(val(s, 'B10')).toBe(22);
    expect(X.removeSubtotals(s, R('A1:B10'))).toBe(4); expect(col(s, 'A1:A7')).toEqual(['Reg', 'E', 'N', 'N', 'S', 'S', '']); expect([...s.rowInfo.values()].some((d: any) => d.level)).toBe(false); for (let i = 0; i < 3; i++) wb.undo(); expect(JSON.stringify(X.toJSON(wb).sheets)).toBe(before);
  });
});

describe('opening files from other programs', () => {
  it('names that end like a cell address, and references in small letters', () => {
    const { wb, s } = fresh([[1, 10], [2, 20], [3, 30]]); wb.setWb('names', [1, 2, 3].flatMap((n) => [{ name: `売上Q${n}`, ref: `Sheet1!$B$${n}` }, { name: `PRÄMIE${n}`, ref: `Sheet1!$B$${n}` }])); for (const n of [1, 2, 3]) { s.set(`D${n}`, `=売上Q${n}*1`); s.set(`E${n}`, `=PRÄMIE${n}+0`); } for (const a of ['F1', 'F3', 'G5']) s.set(a, '=A1*2');
    const b = foreign(wb, { 'xl/worksheets/sheet1.xml': (x) => x.replace(/<f>A1\*2<\/f>/g, '<f>a1*2</f>') }).sheets[0]; for (const n of [1, 2, 3]) { expect(fx(b, `D${n}`)).toBe(`=売上Q${n}*1`); expect(fx(b, `E${n}`)).toBe(`=PRÄMIE${n}+0`); } for (const a of ['F1', 'F3', 'G5']) expect(fx(b, a)).toBe('=A1*2');
  });
  it('rules on several ranges belong to the corner of all of them, in files', () => {
    const { wb, s } = fresh([[1]]), ranges = [R('C5:C9'), R('A1:A9')]; wb.setMeta(s, 'cf', [{ id: 'x', type: 'formula', formula: 'C5>3', ranges, style: { bg: '#ff0000' } }] as any); wb.setMeta(s, 'dv', [{ id: 'd', type: 'custom', f1: 'C5<$C$1', ranges }] as any);
    const x = part(wb); expect(x).toContain('<formula>A1&gt;3</formula>'); expect(x).toContain('<formula1>A1&lt;$C$1</formula1>');
    const b = foreign(wb).sheets[0]; expect(b.meta.cf[0]).toMatchObject({ formula: 'C5>3' }); expect(b.meta.dv[0].f1).toBe('C5<$C$1');
    wb.setMeta(s, 'cf', []); wb.setMeta(s, 'dv', [{ id: 'd', type: 'custom', f1: 'B2>A1', ranges: [R('B2'), R('A5')] }] as any); expect(part(wb)).toContain('<formula1>A2&gt;XFD1</formula1>'); expect(foreign(wb).sheets[0].meta.dv[0].f1).toBe('B2>A1'); // a reference off the sheet goes round
  });
  it('page setup: areas, breaks, headers, order and centring', () => {
    const { wb, s } = fresh([[1]]), print = { area: R('A1:C10'), areas: [R('E1:G10'), R('A20:C30')], breaks: [5], colBreaks: [2], centerH: true, centerV: true, over: true, firstPage: 5, blackWhite: true, header: '&CAll', first: { header: '&CFirst' }, even: { footer: '&REven' }, margins: { l: 1, r: 1, t: 1, b: 1, header: 0.5, footer: 0.4 } }; wb.setMeta(s, 'print', print);
    const b = foreign(wb).sheets[0]; expect(b.meta.print).toEqual(print);
    X.insertAxis(s, 'col', 0, 1); expect(s.meta.print).toMatchObject({ area: R('B1:D10'), areas: [R('F1:H10'), R('B20:D30')], colBreaks: [3] }); X.deleteAxis(s, 'col', [[1, 3]]); expect(s.meta.print!.area).toEqual(R('C1:E10')); expect(s.meta.print!.areas).toBeUndefined();
  });
  it('pictures: cropped, turned, mirrored and linked', () => {
    const { wb, s } = fresh([[1]]), src = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==', anchor = { r: 5, c: 3, dx: 2, dy: 3, w: 200, h: 80 };
    wb.setMeta(s, 'drawings', [{ id: 'a', kind: 'image', src, anchor, crop: [0.5, 0, 0.1, 0.25], rot: 90, link: 'https://example.com/a' }, { id: 'b', kind: 'image', src, anchor, rot: 200, flipV: true, link: '#Sheet1!B2' }, { id: 'c', kind: 'shape', shape: 'rect', anchor, flipH: true, rot: 315 }] as any);
    const d = foreign(wb).sheets[0].meta.drawings as any[]; expect(d[0]).toMatchObject({ crop: [0.5, 0, 0.1, 0.25], rot: 90, link: 'https://example.com/a' }); expect(d[1]).toMatchObject({ rot: 200, flipV: true, link: '#Sheet1!B2' }); expect(d[2]).toMatchObject({ flipH: true, rot: 315 });
    for (const x of d) { expect(x.anchor.w).toBeCloseTo(200, 0); expect(x.anchor.h).toBeCloseTo(80, 0); expect(b0(s, x)).toEqual(b0(s, { anchor })); }
  });
  const b0 = (s: any, d: any) => [Math.round(s.colGeom.offset(d.anchor.c) + d.anchor.dx), Math.round(s.rowGeom.offset(d.anchor.r) + d.anchor.dy)];
  it('charts: stacked combos, 100% lines, trendline sizes and high-low-close', () => {
    const { wb, s } = fresh([['m', 'a', 'b', 'c'], ['x', 1, 2, 3], ['y', 2, 3, 4], ['z', 3, 4, 5], ['w', 4, 5, 6]]), ser = (l: string, x = {}) => ({ name: `Sheet1!$${l}$1`, categories: 'Sheet1!$A$2:$A$5', values: `Sheet1!$${l}$2:$${l}$5`, ...x }), anchor = { r: 0, c: 6, dx: 0, dy: 0, w: 300, h: 200 };
    const specs = [{ type: 'combo', stack: 'percent', series: [ser('B', { type: 'column' }), ser('C', { type: 'column' }), ser('D', { type: 'line' })] }, { type: 'combo', stack: 'stacked', series: [ser('B', { type: 'area' }), ser('C', { type: 'area' }), ser('D', { type: 'line' })] }, { type: 'line100', series: [ser('B'), ser('C')] }, { type: 'column', series: [ser('B', { trendline: 'polynomial', trendN: 4 }), ser('C', { trendline: 'movingAverage', trendN: 3 })] }, { type: 'candlestick', series: [ser('D'), ser('B'), ser('C')] }];
    wb.setMeta(s, 'drawings', specs.map((chart, i) => ({ id: 'c' + i, kind: 'chart', anchor, chart })) as any); const d = foreign(wb).sheets[0].meta.drawings as any[];
    expect(d.map((x) => [x.chart.type, x.chart.stack])).toEqual([['combo', 'percent'], ['combo', 'stacked'], ['line100', undefined], ['column', undefined], ['candlestick', undefined]]); expect(d[3].chart.series.map((x: any) => [x.trendline, x.trendN])).toEqual([['polynomial', 4], ['movingAverage', 3]]);
  });
});

describe('PivotTables', () => {
  const make = () => { const { wb, s } = fresh([['Reg', 'Prod', 'Qty', 'Rev'], ['E', 'a', 1, 30], ['N', 'b', 5, 10], ['S', 'a', 3, 20], ['N', 'a', 2, 5]]), p = wb.addSheet('P'); X.savePivot(wb, p, { id: 'p', name: 'PT', source: 'Sheet1!$A$1:$D$5', r: 0, c: 0, rows: [{ field: 'Reg', sort: { by: 1, desc: true } }], cols: [], values: [{ field: 'Qty', agg: 'sum' }, { field: 'Rev', agg: 'sum' }], filters: [] }); return { wb, s, p, now: () => p.meta.pivots[0] }; };
  it('a field sorted by a value follows it when other values leave or move', () => {
    const { wb, p, now } = make(); expect(col(p, 'A2:A4')).toEqual(['E', 'S', 'N']); const [q, r] = now().values;
    X.savePivot(wb, p, { ...now(), values: [r, q] }); expect(now().rows[0].sort).toEqual({ by: 0, desc: true }); expect(col(p, 'A2:A4')).toEqual(['E', 'S', 'N']); X.savePivot(wb, p, { ...now(), values: [r] }); expect(col(p, 'A2:A4')).toEqual(['E', 'S', 'N']); X.savePivot(wb, p, { ...now(), values: [q] }); expect(now().rows[0].sort).toBeUndefined(); expect(col(p, 'A2:A4')).toEqual(['E', 'N', 'S']);
  });
  it('formatting stays with its items when the table is refreshed', () => {
    const { wb, s, p, now } = make(); X.setStyle(p, [R('C2:C5')], { nf: '0.000' }); X.setStyle(p, [R('A4:C4')], { bg: '#ffff00' }); // N
    s.set('D2', 1); s.set('B9', 'x'); X.insertAxis(s, 'row', 3, 1); s.setValues('A4', [['W', 'a', 7, 99]]); expect(X.refreshPivots(wb).errors).toEqual([]);
    expect(col(p, 'A2:A6')).toEqual(['W', 'S', 'N', 'E', 'Grand Total']); expect(col(p, 'C2:C6')).toEqual(['99.000', '20.000', '15.000', '1.000', '135.000']); expect(col(p, 'B2:B3')).toEqual(['7', '3']); expect([1, 2, 3, 4].map((r) => p.style(r, 0).bg)).toEqual([undefined, undefined, '#ffff00', undefined]);
    const back = X.fromJSON(JSON.parse(JSON.stringify(X.toJSON(wb)))); X.refreshPivots(back); expect(back.sheets[1].style(3, 0).bg).toBe('#ffff00'); X.clearFormats(p, [R('A1:C6')]); X.refreshPivots(wb); expect(p.style(3, 0).bg).toBeUndefined(); expect(X.displayText(p, 1, 2)).toBe('99'); while (wb.canUndo) wb.undo(); expect(now()).toBeUndefined();
  });
});
