import { describe, expect, it } from 'vitest';
import { computePivot, createTable, duplicateSheet, fromJSON, readXlsx, savePivot, setInput, setSlicer, slicerState, toJSON, Workbook, writeXlsx, type Pivot } from '../../src/core/index.js';
import { checkCalc } from '../../src/core/pivot.js';

const make = () => {
  const wb = new Workbook(), s = wb.sheets[0], rows = [['Region', 'Item', 'Q1', 'Unit cost'], ['North', 'Pen', 10, 4], ['North', 'Cup', 30, 12], ['South', 'Pen', 20, 5], ['South', '', 40, 0]];
  rows.forEach((r, i) => r.forEach((v, j) => setInput(s, i, j, String(v)))); const t = createTable(s, { r1: 0, c1: 0, r2: 4, c2: 3 }, { header: true } as any);
  const base: Pivot = { id: 'p1', name: 'P', source: t.name, r: 0, c: 6, rows: [{ field: 'Region' }], cols: [], values: [{ field: 'Q1', agg: 'sum' }], filters: [] };
  return { wb, s, t: () => s.meta.tables[0], base };
};
describe('slicers', () => {
  it('filter a table and show what other filters leave', () => {
    const { wb, s, t } = make(), region = { table: t().id, field: t().columns[0].id }, item = { table: t().id, field: t().columns[1].id };
    expect(slicerState(wb, item)!.items.map((x) => x.label)).toEqual(['Cup', 'Pen', '']);
    setSlicer(wb, region, ['South']); expect([1, 2, 3, 4].map((r) => s.isRowHidden(r))).toEqual([true, true, false, false]);
    expect(slicerState(wb, region)).toMatchObject({ filtered: true, items: [{ label: 'North', on: false, used: true }, { label: 'South', on: true }] }); expect(slicerState(wb, item)!.items.map((x) => x.used)).toEqual([false, true, true]);
    setSlicer(wb, item, ['']); expect([1, 2, 3, 4].map((r) => s.isRowHidden(r))).toEqual([true, true, true, false]); wb.undo(); wb.undo(); expect(s.isRowHidden(1)).toBe(false); expect(slicerState(wb, region)!.filtered).toBe(false);
  });
  it('filter several PivotTables without a page filter', () => {
    const { wb, s, base } = make(); savePivot(wb, s, base); savePivot(wb, s, { ...base, id: 'p2', name: 'P2', c: 10, rows: [{ field: 'Item' }] }); const sp = { pivots: ['p1', 'p2'], field: 'Region' };
    setSlicer(wb, sp, ['South']); expect(s.value(1, 6)).toBe('South'); expect(s.value(2, 7)).toBe(60); expect(s.value(3, 11)).toBe(60); expect(slicerState(wb, { pivots: ['p2'], field: 'Item' })!.items.find((x) => x.label === 'Cup')).toMatchObject({ used: false, on: true });
    setSlicer(wb, sp, null); expect(s.value(3, 7)).toBe(100); expect(s.meta.pivots[0].slices).toBeUndefined();
  });
  it('follow a copied sheet and survive storage', async () => {
    const { wb, s, t } = make(); wb.setMeta(s, 'drawings', [{ id: 'd', kind: 'slicer', name: 'R', slicer: { table: t().id, field: t().columns[0].id, columns: 2 }, anchor: { r: 1, c: 6, dx: 0, dy: 0, w: 180, h: 200 } }]); setSlicer(wb, (s.meta.drawings[0] as any).slicer, ['North']);
    const n = duplicateSheet(s), d = n.meta.drawings[0] as any; expect(d.slicer.table).toBe(n.meta.tables[0].id); setSlicer(wb, d.slicer, null); expect(n.isRowHidden(3)).toBe(false); expect(s.isRowHidden(3)).toBe(true);
    for (const w of [fromJSON(toJSON(wb)), await readXlsx(await writeXlsx(wb))]) { const q = w.sheets[0].meta.drawings[0] as any; expect(q.kind).toBe('slicer'); expect(slicerState(w, q.slicer)).toMatchObject({ filtered: true, name: 'Region' }); }
  });
});
describe('calculated fields', () => {
  const calcs = [{ name: 'Margin', formula: "=(Q1-'Unit cost')/Q1" }, { name: 'Twice', formula: '=Margin*2' }];
  it('work on sums, in every total', () => {
    const { wb, s, base } = make(), r = computePivot(wb, { ...base, calcs, values: [{ field: 'Margin', agg: 'sum' }, { field: 'Q1', agg: 'max' }, { field: 'Twice', agg: 'sum', nf: '0%' }], rows: [{ field: 'Region', sort: { by: 0, desc: true } }] }, s);
    expect(r.cells.slice(1).map((x) => x.map((c) => c.v))).toEqual([['South', 55 / 60, 40, 110 / 60], ['North', 24 / 40, 30, 48 / 40], ['Grand Total', 79 / 100, 40, 158 / 100]]); expect(r.cells[0][1].v).toBe('Sum of Margin'); expect(r.cells[1][3].nf).toBe('0%');
  });
  it('explain mistakes', () => {
    const { wb, s, base } = make(), bad = (formula: string) => checkCalc(wb, { ...base, calcs: [{ name: 'X', formula }] }, 'X', s);
    expect(bad('=Q1*2')).toBeNull(); expect(bad('=LET(a,Q1,a*2)')).toBeNull(); expect(bad('=Sales*2')).toMatch(/no field called “Sales”/); expect(bad("='Unit price'*2")).toMatch(/Unit price/); expect(bad('=B2*2')).toMatch(/not cells/); expect(bad('=X+1')).toMatch(/itself/); expect(bad('=')).toMatch(/formula/); expect(bad('=Q1*/2')).toBeTruthy();
    expect(computePivot(wb, { ...base, calcs: [{ name: 'D', formula: '=Q1/0' }], values: [{ field: 'D', agg: 'sum' }] }, s).cells[1][1].v).toMatchObject({ code: '#DIV/0!' });
  });
});
