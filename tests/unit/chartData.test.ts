import { describe, expect, it } from 'vitest';
import { parseRange } from '../../src/core/address.js';
import { recommendChart, recommendCharts, resolveChart, switchRowCol } from '../../src/core/chartData.js';
import { ymdToSerial } from '../../src/core/dates.js';
import type { Workbook } from '../../src/core/workbook.js';
import { book, set } from './helpers.js';

const R = (a: string) => parseRange(a)!;
function fill(wb: Workbook, at: string, rows: (string | number | null)[][], nf: Record<number, string> = {}) {
  const o = R(at), s = wb.sheets[0];
  wb.transact('fill', () => rows.forEach((row, i) => row.forEach((v, j) => {
    if (v !== null) wb.putCell(s, o.r1 + i, o.c1 + j, { v, s: nf[j] && typeof v === 'number' ? wb.styles.patch(0, { nf: nf[j] }) : 0 });
  })));
}
const sales = [['Region', '2023', '2024'], ['North', 10, 20], ['South', 30, 40], ['East', 50, 60], ['West', 70, 80]];

describe('resolveChart', () => {
  it('evaluates names, labels, values and number formats', () => {
    const wb = book();
    fill(wb, 'B2', sales, { 1: '$#,##0' });
    const s = wb.sheets[0];
    const c = resolveChart(wb, s, { type: 'column', title: '=Sheet1!B2', series: [{ name: 'Sheet1!$C$2', categories: 'Sheet1!$B$3:$B$6', values: 'Sheet1!$C$3:$C$6' }, { name: 'Q1', values: 'Sheet1!$D$3:$D$6' }] });
    expect(c.title).toBe('Region');
    expect(c.categories).toEqual(['North', 'South', 'East', 'West']);
    expect(c.series.map((q) => q.name)).toEqual(['2023', 'Q1']);
    expect(c.series[0]).toMatchObject({ values: [10, 30, 50, 70], nf: '$#,##0', x: null });
    expect(c.warnings).toEqual([]);
  });
  it('skips hidden and filtered rows, leaves gaps for blanks, text and errors', () => {
    const wb = book({ A1: 'a', A2: 'b', A3: 'c', A4: 'd', A5: 'e', B1: 1, B2: null, B3: '=1/0', B4: 4, B5: 'x' });
    const s = wb.sheets[0], spec = { type: 'line' as const, series: [{ values: 'B1:B5', categories: 'A1:A5' }] };
    expect(resolveChart(wb, s, spec).series[0].values).toEqual([1, null, null, 4, null]);
    wb.transact('hide', () => { wb.putDim(s, 'row', 0, { hidden: true }); wb.putDim(s, 'row', 2, { filtered: true }); });
    const c = resolveChart(wb, s, spec);
    expect(c.categories).toEqual(['b', 'd', 'e']);
    expect(c.series[0].values).toEqual([null, 4, null]);
  });
  it('reports broken references instead of throwing', () => {
    const wb = book();
    const c = resolveChart(wb, wb.sheets[0], { type: 'line', series: [{ values: 'Nope!A1:A3' }, { values: '((' }] });
    expect(c.warnings).toHaveLength(2);
    expect(c.categories).toEqual([]);
  });
  it('handles whole-column references, literals and multi-level categories', () => {
    const wb = book({ A1: 'x', A3: 'y', B1: 'p', B2: 'q', B3: 'r', C1: 1, C2: 2, C3: 3 });
    const s = wb.sheets[0];
    expect(resolveChart(wb, s, { type: 'column', series: [{ values: 'C:C' }] }).series[0].values).toEqual([1, 2, 3]);
    expect(resolveChart(wb, s, { type: 'column', series: [{ values: '{4,5,6}' }] }).series[0].values).toEqual([4, 5, 6]);
    const c = resolveChart(wb, s, { type: 'column', series: [{ values: 'C1:C3', categories: 'A1:B3' }] });
    expect(c.categories).toEqual(['p', 'q', 'r']);
    expect(c.levels).toEqual([['x', 'x', 'y']]);
  });
  it('sorts date axes and fills missing months for columns only', () => {
    const wb = book(), d = (m: number) => ymdToSerial(2024, m, 1);
    fill(wb, 'A1', [[d(5), 5], [d(1), 1], [d(2), 2]], { 0: 'mmm yy' });
    const spec = { type: 'line' as const, series: [{ values: 'B1:B3', categories: 'A1:A3' }] };
    const line = resolveChart(wb, wb.sheets[0], spec), col = resolveChart(wb, wb.sheets[0], { ...spec, type: 'column' });
    expect(line.dates).toEqual([d(1), d(2), d(5)]);
    expect(line.dateUnit).toBe('month');
    expect(line.series[0].values).toEqual([1, 2, 5]);
    expect(col.categories).toEqual(['Jan 24', 'Feb 24', 'Mar 24', 'Apr 24', 'May 24']);
    expect(col.series[0].values).toEqual([1, 2, null, null, 5]);
    expect(col.dates).toEqual([1, 2, 3, 4, 5].map(d));
  });
});

describe('recommendChart', () => {
  it('finds headers and label column, quoting sheet names', () => {
    const wb = book();
    fill(wb, 'B2', sales);
    wb.renameSheet(wb.sheets[0], "Bob's data");
    const c = recommendChart(wb, wb.sheets[0], R('B2:D6'));
    expect(c.type).toBe('column');
    expect(c.seriesIn).toBe('cols');
    expect(c.source).toBe("'Bob''s data'!$B$2:$D$6");
    expect(c.series).toEqual([
      { name: "'Bob''s data'!$C$2", categories: "'Bob''s data'!$B$3:$B$6", values: "'Bob''s data'!$C$3:$C$6" },
      { name: "'Bob''s data'!$D$2", categories: "'Bob''s data'!$B$3:$B$6", values: "'Bob''s data'!$D$3:$D$6" }]);
  });
  it('grows a single cell to its region and drops a trailing total', () => {
    const wb = book();
    fill(wb, 'A1', [...sales, ['Total', 160, 200]]);
    expect(recommendChart(wb, wb.sheets[0], R('B3')).series[0].values).toBe('Sheet1!$B$2:$B$5');
  });
  it('puts series in rows for wide data and switches back and forth', () => {
    const wb = book();
    fill(wb, 'A1', [['', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun'], ['A', 1, 2, 3, 4, 5, 6], ['B', 6, 5, 4, 3, 2, 1]].map((r) => r.map((v) => v === '' ? null : v)));
    const s = wb.sheets[0], c = recommendChart(wb, s, R('A1:G3'));
    expect(c.type).toBe('line');
    expect(c.series).toHaveLength(2);
    expect(c.series[0]).toEqual({ name: 'Sheet1!$A$2', categories: 'Sheet1!$B$1:$G$1', values: 'Sheet1!$B$2:$G$2' });
    const t = switchRowCol(wb, s, { ...c, title: 'Mine', legend: 'right' });
    expect(t.series).toHaveLength(6);
    expect(t).toMatchObject({ title: 'Mine', legend: 'right', type: 'line', seriesIn: 'cols' });
    expect(t.series[0]).toEqual({ name: 'Sheet1!$B$1', categories: 'Sheet1!$A$2:$A$3', values: 'Sheet1!$B$2:$B$3' });
    expect(switchRowCol(wb, s, t).series).toEqual(c.series);
    expect(switchRowCol(wb, s, { type: 'column', series: c.series }).series).toEqual(t.series);
  });
  it('numeric headers under a blank corner', () => {
    const wb = book();
    fill(wb, 'A1', [[null, 2021, 2022, 2023], ['A', 1, 2, 3], ['B', 4, 5, 6], ['C', 4, 5, 6], ['D', 4, 5, 6]]);
    const c = recommendChart(wb, wb.sheets[0], R('A1:D5'));
    expect(c.series[0].values).toBe('Sheet1!$B$2:$D$2');
    expect(c.series[0].categories).toBe('Sheet1!$B$1:$D$1');
  });
  it('picks a type from the shape of the data', () => {
    const type = (rows: (string | number | null)[][], nf: Record<number, string> = {}) => { const wb = book(); fill(wb, 'A1', rows, nf); return recommendChart(wb, wb.sheets[0], R('A1:Z999')).type; };
    const day = Array.from({ length: 30 }, (_, i) => [45000 + i, 100 + i, 105 + i, 95 + i, 101 + i]);
    expect(type([['Date', 'Price'], ...day.map((r) => r.slice(0, 2))], { 0: 'm/d/yyyy' })).toBe('line');
    expect(type([['Date', 'Open', 'High', 'Low', 'Close'], ...day], { 0: 'm/d/yyyy' })).toBe('candlestick');
    expect(type([['Height', 'Weight'], ...day.map((_, i) => [170 + (i * 7) % 13, 60 + i])])).toBe('scatter');
    expect(type([['Score'], ...day.map((_, i) => [(i * 17) % 29])])).toBe('histogram');
    expect(type([['Browser', 'Share'], ['A', 0.6], ['B', 0.3], ['C', 0.1]], { 1: '0%' })).toBe('doughnut');
    expect(type([['Q', 'Revenue', 'Margin'], ['a', 5000, 0.2], ['b', 7000, 0.3], ['c', 6000, 0.25]], { 2: '0%' })).toBe('combo');
    expect(type([['Country', 'Pop'], ...['United Kingdom of GB', 'United States of America', 'Dominican Republic', 'Papua New Guinea'].map((x, i) => [x, i + 1])])).toBe('bar');
    expect(type([['a']])).toBe('column');
  });
  it('x column for scatter and secondary axis for combo', () => {
    const wb = book();
    fill(wb, 'A1', [['Q', 'Revenue', 'Margin'], ['a', 5000, 0.2], ['b', 7000, 0.3], ['c', 6000, 0.25]], { 2: '0%' });
    const c = recommendChart(wb, wb.sheets[0], R('A1:C4'));
    expect(c.series.map((q) => [q.type, !!q.secondary])).toEqual([['column', false], ['line', true]]);
    const wb2 = book({ A1: 'x', B1: 'y', A2: 3, B2: 1, A3: 1, B3: 2, A4: 2, B4: 5 });
    const s = recommendChart(wb2, wb2.sheets[0], R('A1:B4'));
    expect(s).toMatchObject({ type: 'scatter', title: 'y vs. x', series: [{ categories: 'Sheet1!$A$2:$A$4', values: 'Sheet1!$B$2:$B$4' }] });
    expect(resolveChart(wb2, wb2.sheets[0], s).series[0].x).toEqual([3, 1, 2]);
  });
  it('always resolves, whatever the selection', () => {
    const wb = book({ A1: 'only text', C3: '=NA()' });
    for (const a of ['A1', 'C3', 'A1:C3', 'F9', 'A:A', '1:1']) for (const c of recommendCharts(wb, wb.sheets[0], R(a))) expect(() => resolveChart(wb, wb.sheets[0], c)).not.toThrow();
    set(wb, { A1: null, C3: null });
    expect(recommendChart(wb, wb.sheets[0], R('B2:C3')).series.length).toBeGreaterThan(0);
  });
});
