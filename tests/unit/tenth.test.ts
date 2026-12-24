import { describe, expect, it } from 'vitest';
import * as X from '../../src/core/index.js';
import { pivotGroup } from '../../src/core/pivot.js';

const R = (t: string) => X.parseRange(t)!;
const val = (s: any, a: string) => { const g = R(a), q = s.value(g.r1, g.c1); return q && q.code ? q.code : q; };
const fx = (s: any, a: string) => { const g = R(a); return s.wb.formulaText(s, g.r1, g.c1); };
const fresh = (rows: any[][] = []) => { const wb = new X.Workbook(), s = wb.sheets[0]; if (rows.length) s.setValues('A1', rows); return { wb, s }; };
const grid = (s: any, a: string) => { const g = R(a); return Array.from({ length: g.r2 - g.r1 + 1 }, (_, i) => Array.from({ length: g.c2 - g.c1 + 1 }, (_, j) => X.displayText(s, g.r1 + i, g.c1 + j))); };

describe('a copied sheet', () => {
  it('stands on its own: charts, names, tables, rules, pivots and formulas that name the sheet', () => {
    const { wb, s } = fresh([['Item', 'Price', 'Share'], ['a', 10], ['b', 30]]); const t = X.createTable(s, R('A1:C3'), { name: 'Table1' });
    X.updateColumn(s, t.id, t.columns[2].id, { formula: '=[@Price]/SUM(Table1[Price])' }); for (const r of [2, 3]) s.set(`C${r}`, '=[@Price]/SUM(Table1[Price])');
    wb.setWb('names', [{ name: 'Loc', ref: 'Sheet1!$B$2', scope: s.id }, { name: 'Glob', ref: 'Sheet1!$B$3' }, { name: 'Rate', ref: '0.5' }] as any);
    s.set('E1', '=Loc'); s.set('E2', '=Glob*Rate'); s.set('E3', '=Sheet1!B2&"Sheet1!B2 Table1[Price]"'); s.set('E4', '=SUM(Table1[Price])');
    wb.setMeta(s, 'drawings', [{ id: 'c', kind: 'chart', anchor: { r: 9, c: 0, dx: 0, dy: 0, w: 9, h: 9 }, chart: { type: 'line', series: [{ name: 'Sheet1!$B$1', values: 'Sheet1!$B$2:$B$3' }] } }] as any);
    wb.setMeta(s, 'cf', [{ id: 'f', type: 'formula', formula: 'B2>Sheet1!$B$2', ranges: [R('B2:B3')], style: { bold: true } }] as any); X.savePivot(wb, s, { id: 'p', name: 'P', source: 'Table1', r: 20, c: 0, rows: [{ field: 'Item' }], cols: [], values: [{ field: 'Price', agg: 'sum' }], filters: [] });
    const n = X.duplicateSheet(s), q = `'${n.name}'`, tn = n.meta.tables[0].name; expect(tn).not.toBe('Table1'); n.set('B2', 100);
    expect(val(n, 'E1')).toBe(100); expect(val(n, 'E2')).toBe(15); n.set('B3', 50); expect(val(n, 'E2')).toBe(25); expect(fx(n, 'E3')).toBe(`=${q}!B2&"Sheet1!B2 Table1[Price]"`); expect(val(n, 'E4')).toBe(150); expect([val(s, 'E1'), val(s, 'E2'), val(s, 'E4')]).toEqual([10, 15, 40]);
    expect((n.meta.drawings[0] as any).chart.series[0]).toMatchObject({ name: `${q}!$B$1`, values: `${q}!$B$2:$B$3` }); expect(n.meta.tables[0].columns[2].formula).toBe(`=[@Price]/SUM(${tn}[Price])`); expect((n.meta.cf[0] as any).formula).toBe(`B2>${q}!$B$2`); expect(n.meta.pivots[0].source).toBe(tn);
    expect(X.refreshPivots(wb).errors).toEqual([]); expect(X.displayText(n, 21, 1)).toBe('100'); expect(X.displayText(s, 21, 1)).toBe('10'); const b = X.fromJSON(JSON.parse(JSON.stringify(X.toJSON(wb)))).sheets[1]; expect(val(b, 'E1')).toBe(100);
    for (let i = 0; i < 4; i++) wb.undo(); expect(wb.sheets.length).toBe(1); expect(wb.meta.names.length).toBe(3);
  });
});
describe('names', () => {
  it('with relative references mean the cells beside the one that uses them, also in files', () => {
    const { wb, s } = fresh([[1, null], [2, null], [3, null], [40, null]]); const ref = X.placeName(wb, 'Sheet1!A2', { r: 1, c: 1 }, { r: 0, c: 0 }); expect(ref).toBe('Sheet1!XFD1'); wb.setWb('names', [{ name: 'LeftOne', ref }, { name: 'Up', ref: X.placeName(wb, 'Sheet1!B1', { r: 1, c: 1 }, { r: 0, c: 0 }) }] as any);
    s.set('B4', '=LeftOne+1'); s.set('C1', 7); s.set('C2', '=Up'); expect(val(s, 'B4')).toBe(41); expect(val(s, 'C2')).toBe(7); s.set('A4', 50); s.set('C1', 8); expect(val(s, 'B4')).toBe(51); expect(val(s, 'C2')).toBe(8); expect(X.placeName(wb, ref, { r: 0, c: 0 }, { r: 3, c: 1 })).toBe('Sheet1!A4');
    const b = X.readXlsx(X.writeXlsx(wb)).sheets[0]; b.set('A4', 60); expect(val(b, 'B4')).toBe(61);
  });
});
describe('PivotTables', () => {
  const make = (p: any = {}) => { const { wb, s } = fresh([['Reg', 'Mon', 'Cost', 'Qty'], ['E', 1, 10, 1], ['E', 2, 20, 2], ['W', 1, 5, 3], ['W', 2, 6, 4], ['W', 3, 7, 5]]), t = X.createTable(s, R('A1:D6'), { name: 'Src' }), n = wb.addSheet('P'); X.savePivot(wb, n, { id: 'p', name: 'PT', source: 'Src', r: 0, c: 0, rows: [{ field: 'Reg' }], cols: [{ field: 'Mon' }], values: [{ field: 'Cost', agg: 'sum' }], filters: [], grandCols: false, grandRows: false, ...p }); return { wb, s, t, n, now: () => n.meta.pivots[0] }; };
  it('running totals, ranks and differences go along the field asked for', () => {
    const at = (showAs: string, base?: string) => grid(make({ values: [{ field: 'Cost', agg: 'sum', showAs, base }] }).n, 'B3:D4');
    expect(at('runningTotal', 'Mon')).toEqual([['10', '30', '30'], ['5', '11', '18']]); expect(at('runningTotal', 'Reg')).toEqual([['10', '20', '0'], ['15', '26', '7']]); expect(at('runningTotal')).toEqual(at('runningTotal', 'Reg')); expect(at('difference', 'mon')).toEqual([['', '10', '-20'], ['', '1', '1']]); expect(at('rank', 'Mon')).toEqual([['2', '1', ''], ['3', '2', '1']]);
    const deep = make({ rows: [{ field: 'Reg' }, { field: 'Mon' }], cols: [], values: [{ field: 'Cost', agg: 'sum', showAs: 'runningTotal', base: 'Reg' }] }).n; expect(grid(deep, 'A2:B8')).toEqual([['E', '30'], ['1', '10'], ['2', '20'], ['W', '48'], ['1', '15'], ['2', '26'], ['3', '7']]);
  });
  it('follow a source column that gets another name', () => {
    const { wb, s, t, n, now } = make({ values: [{ field: 'Cost', agg: 'sum' }, { field: 'Per', agg: 'sum' }], calcs: [{ name: 'Per', formula: '=Cost/Qty&"Cost"' }], slices: [{ field: 'Reg', values: ['E'] }] }); wb.setMeta(n, 'drawings', [{ id: 'd', kind: 'slicer', anchor: { r: 0, c: 9, dx: 0, dy: 0, w: 9, h: 9 }, slicer: { pivots: ['p'], field: 'Reg' } }] as any);
    X.renameColumn(s, t.id, t.columns[2].id, 'Unit cost'); X.renameColumn(s, t.id, t.columns[0].id, 'Region'); expect(now()).toMatchObject({ rows: [{ field: 'Region' }], values: [{ field: 'Unit cost' }, { field: 'Per' }], slices: [{ field: 'Region', values: ['E'] }], calcs: [{ formula: '=\'Unit cost\'/Qty&"Cost"' }] }); expect((n.meta.drawings[0] as any).slicer.field).toBe('Region');
    expect(X.refreshPivots(wb).errors).toEqual([]); expect(grid(n, 'A4:B5')).toEqual([['E', '10'], ['', '']]); wb.undo(); expect(now().rows[0].field).toBe('Region'); wb.undo(); expect(now().rows[0].field).toBe('Reg'); expect(now().values[0].field).toBe('Unit cost'); wb.undo(); expect(now().values[0].field).toBe('Cost');
  });
  it('groups close and open again', () => {
    const { wb, n, now } = make({ rows: [{ field: 'Reg' }, { field: 'Mon' }], cols: [] }); expect(pivotGroup(n, 2, 0)).toBeNull(); const g = pivotGroup(n, 1, 0)!; expect([g.label, g.collapsed]).toEqual(['E', false]); X.savePivot(wb, n, g.toggle()); expect(grid(n, 'A2:A4')).toEqual([['E'], ['W'], ['1']]); X.savePivot(wb, n, pivotGroup(n, 1, 0)!.toggle()); expect(grid(n, 'A2:A4')).toEqual([['E'], ['1'], ['2']]); expect(now().rows[0].collapsed).toBeUndefined();
    X.savePivot(wb, n, { ...now(), rows: [], cols: [{ field: 'Reg' }, { field: 'Mon' }] }); expect(grid(n, 'B2:B3')).toEqual([['E'], ['1']]); X.savePivot(wb, n, pivotGroup(n, 1, 1)!.toggle()); expect(grid(n, 'B2:C3')).toEqual([['E', 'W'], ['', '1']]); expect(pivotGroup(n, 2, 2)).toBeNull(); expect(pivotGroup(n, 1, 1)!.collapsed).toBe(true);
    X.savePivot(wb, n, { ...now(), cols: [], rows: [{ field: 'Reg' }, { field: 'Mon' }], layout: 'tabular' }); expect(pivotGroup(n, 1, 0)!.label).toBe('E'); expect(pivotGroup(n, 1, 1)).toBeNull();
  });
});
