import { describe, expect, it } from 'vitest';
import { zipSync, unzipSync, strFromU8, strToU8 } from 'fflate';
import * as X from '../../src/core/index.js';
import { copyCells, pasteField } from '../../src/core/clipboard.js';

const R = (t: string) => X.parseRange(t)!;
const at = (s: any, a: string) => { const g = R(a), q = s.value(g.r1, g.c1); return q && q.code ? q.code : q; };
const fx = (s: any, a: string) => { const g = R(a); return s.wb.formulaText(s, g.r1, g.c1); };
const book = (rows: any[][], name = 'Data') => { const wb = new X.Workbook(), s = wb.addSheet(name); s.setValues('A1', rows); return { wb, s }; };

describe('moving the end of a range', () => {
  it('does not make a total count itself', () => {
    const { wb, s } = book([[1], [2], [3]]); X.setInput(s, 3, 0, '=SUM(A1:A3)'); X.moveRange(s, R('A3'), s, 6, 0);
    expect(at(s, 'A4')).not.toBe('#CIRC!'); expect(fx(s, 'A4')).toBe('=SUM(A1:A3)'); void wb;
    const b = book([[null, null, 1, 2, 3]]).s; X.setInput(b, 0, 5, '=SUM(C1:E1)'); X.moveRange(b, R('E1'), b, 0, 7); expect(at(b, 'F1')).toBe(3);
  });
  it('still follows over empty cells', () => { const { s } = book([[1], [2], [3]]); X.setInput(s, 0, 2, '=SUM(A1:A3)'); X.moveRange(s, R('A3'), s, 6, 0); expect(fx(s, 'C1')).toBe('=SUM(A1:A7)'); expect(at(s, 'C1')).toBe(6); });
  it('does not take in other entries on the way', () => { const { s } = book([[1], [2], [3], [null], [50]]); X.setInput(s, 0, 2, '=SUM(A1:A3)'); X.moveRange(s, R('A3'), s, 6, 0); expect(at(s, 'C1')).toBe(3); });
});

describe('calculated columns', () => {
  const mk = () => { const { wb, s } = book([['N', 'Q', 'T'], ['a', 1, null], ['b', 2, null]]), o = wb.addSheet('Rates'); o.setValues('A1', [[3]]); const t = X.createTable(s, R('A1:C3'), { header: true, name: 'Tab' }); X.setInput(s, 1, 2, '=B2*Rates!$A$1'); return { wb, s, o, id: t.id }; };
  const next = (s: any, id: string) => { const r = X.addRecord(s, id, { N: 'new', Q: 10 }), t = s.meta.tables.find((q: any) => q.id === id); return s.value(r, t.ref.c1 + 2); };
  it.each<[string, (k: ReturnType<typeof mk>) => any]>([
    ['nothing changed', () => 0], ['rows were inserted above', (k) => X.insertAxis(k.s, 'row', 0, 2)], ['a column was inserted on the left', (k) => X.insertAxis(k.s, 'col', 0, 1)],
    ['the other sheet was renamed', (k) => k.wb.renameSheet(k.o, 'My rates')], ['the other cell moved', (k) => X.insertAxis(k.o, 'row', 0, 1)], ['the table moved', (k) => X.moveRange(k.s, R('A1:C3'), k.s, 5, 4)],
    ['the first record was deleted', (k) => X.deleteAxis(k.s, 'row', [[1, 1]])],
  ])('fill a new record after %s', (_, go) => { const k = mk(); go(k); expect(next(k.s, k.id)).toBe(30); });
  it('follow the table to another sheet', () => { const k = mk(); X.moveRange(k.s, R('A1:C3'), k.o, 5, 4); expect(next(k.o, k.id)).toBe(30); });
  it('survive deleting another column, and undo', () => {
    const { wb, s } = book([['N', 'X', 'Q', 'T'], ['a', 0, 1, null], ['b', 0, 2, null]]), t = X.createTable(s, R('A1:D3'), { header: true, name: 'Tab' }); X.setInput(s, 1, 3, '=C2*3'); const was = JSON.stringify(s.meta.tables);
    X.deleteColumn(s, t.id, s.meta.tables[0].columns[1].id); const r = X.addRecord(s, t.id, { N: 'c', Q: 5 }); expect(s.value(r, 2)).toBe(15); wb.undo(); wb.undo(); expect(JSON.stringify(s.meta.tables)).toBe(was);
  });
});

describe('records', () => {
  it('keep their own number and author whatever a caller gives', () => {
    const { s } = book([['N', 'No'], ['a', null], ['b', null]]), t = X.createTable(s, R('A1:B3'), { header: true, name: 'Tab' }); X.setColumnType(s, t.id, s.meta.tables[0].columns[1].id, 'autoNumber');
    const r = X.addRecord(s, t.id, { N: 'c', No: 1 }); expect(s.value(r, 1)).toBe(3);
  });
  it('are copied with full values and pasted into typed fields', () => {
    const { s } = book([['N', 'V', 'W'], ['a', 1.23456, null], ['b', 45000.75, null]]); X.setStyle(s, [R('B2:B3')], { nf: '0.0' }); const t = X.createTable(s, R('A1:C3'), { header: true, name: 'Tab' }), id = t.columns[2].id;
    X.setColumnType(s, t.id, id, 'number', { precision: 1 }); const clip = copyCells(s, [1, 2], [1]); expect(clip.cells[0][0]!.t).toBe('1.2'); pasteField(s, 1, 2, clip.cells[0][0]); expect(s.value(1, 2)).toBe(1.23456);
    pasteField(s, 1, 0, clip.cells[0][0]); expect(s.value(1, 0)).toBe(1.23456);
  });
  it('are filtered by linked records whose names hold commas, and by fields that still exist', () => {
    const wb = new X.Workbook(), a = wb.addSheet('P'), b = wb.addSheet('T'); a.setValues('A1', [['Name'], ['Smith, Jo'], ['Lee']]); X.createTable(a, R('A1:A3'), { header: true, name: 'People' });
    b.setValues('A1', [['Task', 'Who'], ['x', null], ['y', null], ['z', null]]); const t = X.createTable(b, R('A1:B4'), { header: true, name: 'Tasks' }), who = t.columns[1].id; X.setColumnType(b, t.id, who, 'link', { table: 'People' });
    const col = () => b.meta.tables[0].columns[1]; X.setLinks(b, col(), 1, 1, ['Smith, Jo']); X.setLinks(b, col(), 2, 1, ['Lee']);
    const rows = (filter: any) => X.viewRows(b, b.meta.tables[0], { filter });
    expect(rows({ join: 'and', items: [{ column: who, cond: { op: 'isAnyOf', values: ['Smith, Jo'] } }] })).toEqual([1]); expect(rows({ join: 'and', items: [{ column: who, cond: { op: 'isNoneOf', values: ['Smith, Jo'] } }] })).toEqual([2, 3]);
    const gone = { column: 'gone', cond: { op: 'eq', value: 'q' } }, x = { column: t.columns[0].id, cond: { op: 'eq', value: 'x' } };
    expect(rows({ join: 'or', items: [gone, x] })).toEqual([1]); expect(rows({ join: 'or', items: [gone] })).toEqual([1, 2, 3]); expect(rows({ join: 'or', items: [{ join: 'and', items: [gone] }, x] })).toEqual([1]);
  });
});

describe('filters from Excel this library has no name for', () => {
  const load = (col: string) => { const { wb, s } = book([['D'], [45000], [45031], [45062]]); X.toggleSheetFilter(s, R('A1:A4')); X.setColumnFilter(s, X.filterAt(s, 0, 0)!, 0, { values: ['45031'] }); void wb; const z = unzipSync(X.writeXlsx(wb) as any), k = Object.keys(z).find((n) => /worksheets\/sheet\d+\.xml$/.test(n) && strFromU8(z[n]).includes('<filterColumn'))!; z[k] = strToU8(strFromU8(z[k]).replace(/<filterColumn.*<\/filterColumn>/, `<filterColumn colId="0">${col}</filterColumn>`)); return X.readXlsx(zipSync(z)).sheets.find((q) => q.name === 'Data')!; };
  it.each(['<dynamicFilter type="M3"/>', '<iconFilter iconSet="3Arrows" iconId="0"/>'])('keep the rows they show and can be cleared: %s', (c) => {
    const s = load(c), hid = () => [1, 2, 3].filter((r) => s.isRowHidden(r)); expect(hid()).toEqual([1, 3]); expect(s.meta.filter!.cols[0]).toEqual({ values: ['45031'] }); X.clearAllFilters(s); expect(hid()).toEqual([]);
  });
});

describe('table headers', () => {
  it('keep partly bold text in a file, and the filter covers the total row', () => {
    const { wb, s } = book([['bold it', 'Q'], ['a', 1]]); wb.transact('x', () => wb.putCell(s, 0, 0, { v: 'bold it', s: 0, x: { rich: [{ text: 'bold', style: { bold: true } }, { text: ' it' }] } })); const t = X.createTable(s, R('A1:B2'), { header: true, name: 'Tab' });
    expect(X.readXlsx(X.writeXlsx(wb)).sheets.find((q) => q.name === 'Data')!.cell(0, 0)?.x?.rich).toEqual([{ text: 'bold', style: { bold: true } }, { text: ' it' }]);
    X.setTotalsRow(s, t.id, true); expect(s.meta.tables[0].filter!.ref).toEqual(s.meta.tables[0].ref); X.setTotalsRow(s, t.id, false); expect(s.meta.tables[0].filter!.ref).toEqual(s.meta.tables[0].ref);
  });
});

describe('totals and merged cells', () => {
  it('AutoSum looks past merged cells and never writes under them', () => {
    const { s } = book([[1, 2, 3], [4, 5, 6]]); X.mergeCells(s, [R('A3:C3')]); X.autoSum(s, R('A1:C2')); for (const a of ['B3', 'C3']) expect(at(s, a)).toBe(null); expect([at(s, 'A4'), at(s, 'B4'), at(s, 'C4')]).toEqual([5, 7, 9]);
  });
  it('subtotals need rows of data', () => { const { s } = book([['A', 'B']]); expect(() => X.insertSubtotals(s, R('A1:B1'), 0, 9, [1])).toThrow(/at least one row/); });
});

describe('the block around a cell', () => {
  const slow = (s: any, r: number, c: number) => { const g = { r1: r, c1: c, r2: r, c2: c }, full = (r1: number, c1: number, r2: number, c2: number) => { for (let i = Math.max(0, r1); i <= r2; i++) for (let j = Math.max(0, c1); j <= c2; j++) if (s.value(i, j) !== null) return true; return false; }; for (let on = true; on;) { on = false; if (g.r1 && full(g.r1 - 1, g.c1 - 1, g.r1 - 1, g.c2 + 1)) { g.r1--; on = true; } if (full(g.r2 + 1, g.c1 - 1, g.r2 + 1, g.c2 + 1)) { g.r2++; on = true; } if (g.c1 && full(g.r1 - 1, g.c1 - 1, g.r2 + 1, g.c1 - 1)) { g.c1--; on = true; } if (full(g.r1 - 1, g.c2 + 1, g.r2 + 1, g.c2 + 1)) { g.c2++; on = true; } } return g; };
  it('is the same as looking at every edge again', () => { let n = 7; const rnd = () => (n = (n * 16807) % 2147483647) / 2147483647; for (let k = 0; k < 150; k++) { const { s } = book([]), p = 0.15 + rnd() * 0.3; for (let r = 0; r < 14; r++) for (let c = 0; c < 14; c++) if (rnd() < p) s.setValues(X.rangeName({ r1: r, r2: r, c1: c, c2: c }), [[1]]); const r = Math.floor(rnd() * 14), c = Math.floor(rnd() * 14), g = s.currentRegion(r, c); expect({ r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2 }).toEqual(slow(s, r, c)); } });
  it('is found quickly in a long list', () => { const { s } = book(Array.from({ length: 80000 }, (_, i) => [i, 'x', i * 2])), t0 = performance.now(), g = s.currentRegion(10, 1); expect(g.r2).toBe(79999); expect(performance.now() - t0).toBeLessThan(1500); });
});
