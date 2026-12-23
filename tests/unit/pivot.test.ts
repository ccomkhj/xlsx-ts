import { describe, expect, it } from 'vitest';
import { ymdToSerial, serialToParts } from '../../src/core/dates.js';
import { CellError } from '../../src/core/errors.js';
import type { Scalar } from '../../src/core/formula/values.js';
import type { Pivot, PivotAgg } from '../../src/core/model.js';
import { computePivot, pivotDetails, pivotFields, refreshPivots, removePivot, renderPivot, savePivot } from '../../src/core/pivot.js';
import { Workbook } from '../../src/core/workbook.js';

type Rec = [date: number, region: string | null, product: string, qty: number, price: number | string | null];
const HEAD = ['Date', 'Region', 'Product', 'Qty', 'Price'];
function rng(seed: number) { return () => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff); }
function records(n: number, seed = 7): Rec[] {
  const r = rng(seed), pick = <T,>(a: T[]) => a[Math.floor(r() * a.length)];
  return Array.from({ length: n }, () => [ymdToSerial(2022, 1, 1) + Math.floor(r() * 1000), pick(['North', 'South', 'east', 'West', null]), pick(['Pen', 'Book', 'Lamp', 'Desk']), Math.floor(r() * 50), r() < 0.05 ? null : r() < 0.03 ? 'n/a' : Math.round(r() * 10000) / 100]);
}
function book(recs: Scalar[][], head = HEAD): Workbook {
  const wb = new Workbook(), s = wb.sheets[0], date = wb.styles.patch(0, { nf: 'm/d/yyyy' }), money = wb.styles.patch(0, { nf: '$#,##0.00' });
  wb.load(() => {
    head.forEach((h, c) => wb.putCell(s, 0, c, { v: h, s: 0 }));
    recs.forEach((x, i) => x.forEach((v, c) => { if (v !== null) wb.putCell(s, i + 1, c, { v, s: head === HEAD ? (c === 0 ? date : c === 4 ? money : 0) : 0 }); }));
  });
  wb.addSheet('P');
  return wb;
}
const P = (x: Partial<Pivot>): Pivot => ({ id: 'p1', name: 'Pivot1', source: 'Sheet1!A:E', r: 0, c: 0, rows: [], cols: [], values: [], filters: [], ...x });
const grid = (wb: Workbook, p: Pivot) => computePivot(wb, p).cells.map((r) => r.map((c) => (c.v instanceof CellError ? c.v.code : c.v)));
const small = () => book([['a', 'x', 1], ['a', 'y', 2], ['b', 'x', 3], ['b', 'x', 4], ['c', 'y', 10]], ['K', 'L', 'N']);
const S = (x: Partial<Pivot>) => P({ source: 'Sheet1!$A$1:$C$6', ...x });

const brute: Record<PivotAgg, (v: Scalar[]) => Scalar> = (() => {
  const nums = (v: Scalar[]) => v.filter((x): x is number => typeof x === 'number'), sum = (a: number[]) => a.reduce((x, y) => x + y, 0);
  const ss = (a: number[]) => { const m = sum(a) / a.length; return sum(a.map((x) => (x - m) ** 2)); };
  return {
    sum: (v) => sum(nums(v)), count: (v) => v.filter((x) => x !== null).length, countNums: (v) => nums(v).length, average: (v) => sum(nums(v)) / nums(v).length,
    max: (v) => Math.max(...nums(v)), min: (v) => Math.min(...nums(v)), product: (v) => nums(v).reduce((a, b) => a * b, 1), countUnique: (v) => new Set(v.filter((x) => x !== null)).size,
    var: (v) => ss(nums(v)) / (nums(v).length - 1), varP: (v) => ss(nums(v)) / nums(v).length, stdDev: (v) => Math.sqrt(ss(nums(v)) / (nums(v).length - 1)), stdDevP: (v) => Math.sqrt(ss(nums(v)) / nums(v).length),
    median: (v) => { const a = nums(v).sort((x, y) => x - y), h = a.length >> 1; return a.length % 2 ? a[h] : (a[h - 1] + a[h]) / 2; },
  };
})();

describe('computePivot', () => {
  it('lays out one row and one column field with grand totals', () => {
    expect(grid(small(), S({ rows: [{ field: 'K' }], cols: [{ field: 'L' }], values: [{ field: 'N', agg: 'sum' }] }))).toEqual([
      ['Sum of N', 'L', null, null], ['K', 'x', 'y', 'Grand Total'], ['a', 1, 2, 3], ['b', 7, null, 7], ['c', null, 10, 10], ['Grand Total', 8, 12, 20]]);
  });
  it('compact and tabular layouts with subtotals and collapsed groups', () => {
    const wb = small(), v = { values: [{ field: 'N', agg: 'sum' as const }] };
    expect(grid(wb, S({ rows: [{ field: 'K' }, { field: 'L' }], ...v }))).toEqual([['Row Labels', 'Sum of N'], ['a', 3], ['x', 1], ['y', 2], ['b', 7], ['x', 7], ['c', 10], ['y', 10], ['Grand Total', 20]]);
    expect(grid(wb, S({ rows: [{ field: 'K', collapsed: ['a', 'c'], subtotal: false }, { field: 'L' }], grandRows: false, ...v }))).toEqual([['Row Labels', 'Sum of N'], ['a', 3], ['b', null], ['x', 7], ['c', 10]]);
    expect(grid(wb, S({ layout: 'tabular', rows: [{ field: 'K' }, { field: 'L' }], ...v }))).toEqual([['K', 'L', 'Sum of N'], ['a', 'x', 1], [null, 'y', 2], ['a Total', null, 3], ['b', 'x', 7], ['b Total', null, 7], ['c', 'y', 10], ['c Total', null, 10], ['Grand Total', null, 20]]);
    const res = computePivot(wb, S({ rows: [{ field: 'K', collapsed: ['b'] }, { field: 'L' }], ...v }));
    expect(res.rowLines.filter((l) => l.expandable).map((l) => [l.key, l.collapsed])).toEqual([['a', false], ['b', true], ['c', false]]);
    expect(res.cells[2][0].indent).toBe(1);
  });
  it('puts several values on columns, with column subtotals', () => {
    const wb = small(), values = [{ field: 'N', agg: 'sum' as const }, { field: 'N', agg: 'count' as const, name: 'Cnt' }];
    expect(grid(wb, S({ rows: [{ field: 'K' }], values }))).toEqual([['K', 'Sum of N', 'Cnt'], ['a', 3, 2], ['b', 7, 2], ['c', 10, 1], ['Grand Total', 20, 5]]);
    expect(grid(wb, S({ rows: [{ field: 'K' }], cols: [{ field: 'L' }], values }))).toEqual([
      [null, 'L', null, null, null, null, null], [null, 'x', null, 'y', null, 'Total Sum of N', 'Total Cnt'], ['K', 'Sum of N', 'Cnt', 'Sum of N', 'Cnt', null, null],
      ['a', 1, 1, 2, 1, 3, 2], ['b', 7, 2, null, null, 7, 2], ['c', null, null, 10, 1, 10, 1], ['Grand Total', 8, 3, 12, 2, 20, 5]]);
    expect(grid(wb, S({ cols: [{ field: 'K' }, { field: 'L' }], values: values.slice(0, 1) }))).toEqual([
      ['Sum of N', 'Column Labels', null, null, null, null, null, null], [null, 'a', null, 'a Total', 'b', 'b Total', 'c', 'c Total', 'Grand Total'].slice(0, 9), [null, 'x', 'y', null, 'x', null, 'y', null, null], ['Total', 1, 2, 3, 7, 7, 10, 10, 20]].map((r) => { while (r.length < 9) (r as Scalar[]).push(null); return r; }));
  });
  it('sorts by label and by value; filters by item', () => {
    const wb = small(), v = { values: [{ field: 'N', agg: 'sum' as const }], grandRows: false };
    const keys = (x: Partial<Pivot>) => grid(wb, S({ ...v, ...x })).slice(1).map((r) => r[0]);
    expect(keys({ rows: [{ field: 'K', sort: 'desc' }] })).toEqual(['c', 'b', 'a']);
    expect(keys({ rows: [{ field: 'K', sort: { by: 0, desc: true } }] })).toEqual(['c', 'b', 'a']);
    expect(keys({ rows: [{ field: 'L', sort: { by: 0 } }] })).toEqual(['x', 'y']);
    expect(grid(wb, S({ ...v, rows: [{ field: 'K' }], filters: [{ field: 'L', values: ['x'] }, { field: 'K', values: null }] }))).toEqual([['L', 'x'], ['K', '(All)'], [null, null], ['K', 'Sum of N'], ['a', 1], ['b', 7]]);
  });
  it('show values as', () => {
    const wb = small(), col = (showAs: any) => grid(wb, S({ rows: [{ field: 'K' }], values: [{ field: 'N', agg: 'sum', showAs }] })).slice(1).map((r) => r[1]);
    expect(col('percentOfGrand')).toEqual([0.15, 0.35, 0.5, 1]);
    expect(col('percentOfCol')).toEqual([0.15, 0.35, 0.5, 1]);
    expect(col('runningTotal')).toEqual([3, 10, 20, null]);
    expect(col('rank')).toEqual([3, 2, 1, null]);
    expect(col('difference')).toEqual([null, 4, 3, null]);
    const g = grid(wb, S({ rows: [{ field: 'K' }], cols: [{ field: 'L' }], values: [{ field: 'N', agg: 'sum', showAs: 'percentOfRow' }] }));
    expect(g[2]).toEqual(['a', 1 / 3, 2 / 3, 1]);
  });
  it('every aggregation matches a brute-force computation', () => {
    const recs = records(3000), wb = book(recs), rows = ['North', 'South', 'east', 'West', null], prods = ['Pen', 'Book', 'Lamp', 'Desk'];
    for (const agg of Object.keys(brute) as PivotAgg[]) {
      const f = agg === 'product' ? 'Qty' : 'Price', fi = HEAD.indexOf(f);
      const res = computePivot(wb, P({ rows: [{ field: 'Region' }], cols: [{ field: 'Product' }], values: [{ field: f, agg }] }));
      const at = (a: Scalar, b: Scalar) => res.cells[res.rowLines.findIndex((l) => (a === undefined ? l.kind === 'grand' : l.path[0] === (a ?? '(blank)'))) + res.bodyRow][res.colLines.findIndex((l) => (b === undefined ? l.kind === 'grand' : l.path[0] === b)) + res.bodyCol].v;
      for (const a of [...rows, undefined]) for (const b of [...prods, undefined]) {
        const want = brute[agg](recs.filter((x) => (a === undefined || x[1] === a) && (b === undefined || x[2] === b)).map((x) => x[fi])) as number, got = at(a as Scalar, b as Scalar) as number;
        expect(Math.abs(got - want), `${agg} ${a} ${b}: ${got} vs ${want}`).toBeLessThanOrEqual(Math.abs(want) * 1e-9);
      }
    }
  });
  it('groups dates and numbers', () => {
    const recs = records(2000), wb = book(recs);
    const res = computePivot(wb, P({ rows: [{ field: 'Date', group: 'years' }, { field: 'Date', group: 'quarters' }, { field: 'Date', group: 'months' }], values: [{ field: 'Qty', agg: 'sum' }] }));
    const line = (path: string[]) => res.cells[res.bodyRow + res.rowLines.findIndex((l) => l.path.join() === path.join())][1].v;
    const sum = (ok: (y: number, m: number) => boolean) => recs.filter((x) => { const p = serialToParts(x[0]); return ok(p.y, p.m); }).reduce((a, x) => a + x[3], 0);
    expect(line(['2023'])).toBe(sum((y) => y === 2023));
    expect(line(['2023', 'Q3'])).toBe(sum((y, m) => y === 2023 && m >= 7 && m <= 9));
    expect(line(['2022', 'Q4', 'Nov'])).toBe(sum((y, m) => y === 2022 && m === 11));
    expect(res.rowLines.filter((l) => l.path.length === 2 && l.path[0] === '2022').map((l) => l.path[1])).toEqual(['Q1', 'Q2', 'Q3', 'Q4']);
    const n = computePivot(wb, P({ rows: [{ field: 'Qty', group: { step: 10 } }], values: [{ field: 'Qty', agg: 'count' }] }));
    expect(n.rowLines.map((l) => l.path[0])).toEqual(['0-9', '10-19', '20-29', '30-39', '40-49', undefined]);
    expect(n.cells[n.bodyRow + 1][1].v).toBe(recs.filter((x) => x[3] >= 10 && x[3] < 20).length);
    const pr = computePivot(wb, P({ rows: [{ field: 'Price', group: { step: 25, start: 25 } }], values: [{ field: 'Qty', agg: 'count' }] }));
    expect(pr.rowLines.map((l) => l.path[0])).toEqual(['<$25.00', '$25.00-$50.00', '$50.00-$75.00', '$75.00-$100.00', 'n/a', '(blank)', undefined]);
  });
  it('propagates errors in sums but still counts them, and reports bad set-ups', () => {
    const wb = book([['a', 1], ['b', new CellError('#DIV/0!')]], ['K', 'N']);
    expect(grid(wb, P({ source: 'Sheet1!A1:B3', rows: [{ field: 'K' }], values: [{ field: 'N', agg: 'sum' }, { field: 'N', agg: 'count' }] }))).toEqual([['K', 'Sum of N', 'Count of N'], ['a', 1, 1], ['b', '#DIV/0!', 1], ['Grand Total', '#DIV/0!', 2]]);
    expect(() => computePivot(wb, P({ source: 'Sheet1!A1:B3', rows: [{ field: 'Zed' }] }))).toThrow(/Zed/);
    expect(() => computePivot(wb, P({ source: 'Missing' }))).toThrow(/not a valid range/);
    expect(grid(wb, P({ source: 'Sheet1!A1:B3' }))).toHaveLength(1);
    expect(grid(wb, P({ source: 'Sheet1!A1:B1', rows: [{ field: 'K' }], values: [{ field: 'N', agg: 'sum' }] }))).toEqual([['K', 'Sum of N'], ['Grand Total', null]]);
  });
  it('describes fields', () => {
    const wb = book(records(500)), f = pivotFields(wb, 'Sheet1!A1:E501');
    expect(f.map((x) => [x.name, x.type])).toEqual([['Date', 'date'], ['Region', 'text'], ['Product', 'text'], ['Qty', 'number'], ['Price', 'mixed']]);
    expect(f[1].items.map((x) => x.label)).toEqual(['east', 'North', 'South', 'West', '(blank)']);
    expect(f[2].items.reduce((a, x) => a + x.count, 0)).toBe(500);
  });
  it('handles 100k records quickly', () => {
    const wb = book(records(100000)), p = P({ rows: [{ field: 'Region' }, { field: 'Product' }, { field: 'Date', group: 'months' }], cols: [{ field: 'Date', group: 'years' }], values: [{ field: 'Qty', agg: 'sum' }, { field: 'Price', agg: 'average' }] });
    computePivot(wb, p);
    const t = performance.now(); computePivot(wb, p); const ms = performance.now() - t;
    console.log(`100k pivot: ${ms.toFixed(0)} ms`);
    expect(ms).toBeLessThan(1500);
  });
});

describe('renderPivot', () => {
  it('writes, refreshes after a source edit, shrinks, undoes and removes', () => {
    const wb = small(), p = wb.sheets[1];
    const saved = savePivot(wb, p, S({ r: 2, c: 1, rows: [{ field: 'K' }], cols: [{ field: 'L' }], values: [{ field: 'N', agg: 'sum' }] }));
    expect(saved.extent).toEqual({ r1: 2, c1: 1, r2: 7, c2: 4 });
    expect(p.value(7, 4)).toBe(20);
    expect(p.style(7, 4)).toMatchObject({ bold: true, nf: '#,##0' });
    wb.transact('edit', () => { wb.putCell(wb.sheets[0], 5, 0, { v: 'b', s: 0 }); wb.putCell(wb.sheets[0], 5, 2, { v: 100, s: 0 }); expect(refreshPivots(wb)).toEqual({ refreshed: 1, errors: [] }); });
    expect(p.meta.pivots[0].extent).toEqual({ r1: 2, c1: 1, r2: 6, c2: 4 });
    expect(p.value(6, 4)).toBe(110);
    expect(p.cell(7, 4)).toBeUndefined();
    const before = wb.undoStack.length;
    refreshPivots(wb);
    expect(wb.undoStack.length).toBe(before); // nothing changed, nothing recorded
    wb.undo();
    expect(p.value(7, 4)).toBe(20);
    expect(pivotDetails(wb, p, p.meta.pivots[0], 5, 2)!.rows).toEqual([3, 4]);
    expect(pivotDetails(wb, p, p.meta.pivots[0], 7, 4)!.rows).toHaveLength(5);
    expect(pivotDetails(wb, p, p.meta.pivots[0], 2, 2)).toBeNull();
    removePivot(wb, p, 'p1');
    expect(p.usedRange()).toBeNull();
    expect(p.meta.pivots).toEqual([]);
  });
  it('refuses to overwrite data and leaves the sheet as it was', () => {
    const wb = small(), p = wb.sheets[1], x = S({ rows: [{ field: 'K' }], values: [{ field: 'N', agg: 'sum' }] });
    wb.transact('t', () => wb.putCell(p, 2, 1, { v: 'mine', s: 0 }));
    expect(() => wb.transact('r', () => renderPivot(wb, p, x))).toThrow(/overwrite data in B3/);
    expect(p.usedRange()).toEqual({ r1: 2, c1: 1, r2: 2, c2: 1 });
    expect(() => renderPivot(wb, wb.sheets[0], { ...x, r: 3 })).toThrow(/overlap its source/);
    wb.transact('t', () => wb.setMeta(p, 'pivots', [x]));
    expect(refreshPivots(wb).errors[0].message).toMatch(/B3/);
  });
  it('reads tables, without header and totals rows, and pending formulas inside a transaction', () => {
    const wb = small(), s = wb.sheets[0];
    wb.transact('t', () => {
      wb.setMeta(s, 'tables', [{ id: 't', name: 'Data', ref: { r1: 0, c1: 0, r2: 6, c2: 2 }, header: true, totals: true, columns: ['K', 'L', 'N'].map((name) => ({ id: name, name })) }]);
      wb.putCell(s, 6, 0, { v: 'Total', s: 0 });
      wb.putCell(s, 1, 2, { v: null, f: wb.compile('C3*10', 1, 2), s: 0 });
      savePivot(wb, wb.sheets[1], P({ source: 'Data', rows: [{ field: 'K' }], values: [{ field: 'N', agg: 'sum' }] }));
    });
    expect(wb.sheets[1].value(1, 1)).toBe(22);
    expect(wb.sheets[1].value(3, 0)).toBe('c');
  });
});
