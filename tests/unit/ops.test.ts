import { describe, expect, it } from 'vitest';
import { parseRange } from '../../src/core/address.js';
import * as E from '../../src/core/edit.js';
import { copy, paste, parseTsv, pasteText, clipToHtml, clipToText, clipFromHtml } from '../../src/core/clipboard.js';
import { autoFill, fillDir, flashFill, inferTransform } from '../../src/core/fill.js';
import { sortRange, toggleSheetFilter, filterAt, setColumnFilter, distinctValues, viewRows } from '../../src/core/sortfilter.js';
import * as T from '../../src/core/tables.js';
import { CfEngine } from '../../src/core/cf.js';
import { checkValidation } from '../../src/core/validation.js';
import { findAll, goalSeek, removeDuplicates, replaceIn, textToColumns, insertSubtotals } from '../../src/core/tools.js';
import { displayText, editText } from '../../src/core/display.js';
import { Workbook } from '../../src/core/workbook.js';
import { book, formula, get, grid, set } from './helpers.js';

const R = (a: string) => parseRange(a)!;
const col = (wb: Workbook, a: string) => grid(wb, R(a)).map((r) => r[0]);
const type = (wb: Workbook, cells: Record<string, string>) => { for (const [a, t] of Object.entries(cells)) { const p = R(a); E.setInput(wb.sheets[0], p.r1, p.c1, t); } };

describe('typing', () => {
  it('implies formats', () => {
    const wb = new Workbook(), s = wb.sheets[0];
    type(wb, { A1: '12%', A2: '$1,234.50', A3: '1/15/2024', A4: "'007", A5: '10:30', B1: '=A1*100', B3: '=A3+1', A6: '1 1/2', A7: '3e2' });
    expect(['A1', 'A2', 'A3', 'A4', 'A5', 'B3', 'A6'].map((a) => displayText(s, R(a).r1, R(a).c1))).toEqual(['12%', '$1,234.50', '1/15/2024', '007', '10:30', '1/16/2024', '1 1/2']);
    expect(['A1', 'A3', 'A4', 'A5'].map((a) => editText(s, R(a).r1, R(a).c1))).toEqual(['12%', '1/15/2024', "'007", '10:30:00']);
    type(wb, { A1: '50' }); expect(get(wb, 'A1')).toBe(0.5);
  });
  it('styles do not recalculate or lose spills', () => {
    const wb = book({ A1: '=RAND()', B1: '=SEQUENCE(3)', C1: '=SUM(B1#)' }), s = wb.sheets[0], v = get(wb, 'A1');
    E.setStyle(s, [R('A1:B3')], { bold: true });
    expect([get(wb, 'A1'), get(wb, 'B3'), get(wb, 'C1'), s.style(2, 1).bold]).toEqual([v, 3, 6, true]);
    set(wb, { D1: 1 }); expect(get(wb, 'A1')).not.toBe(v);
    wb.undo(); wb.undo(); expect([get(wb, 'B3'), s.style(2, 1).bold]).toEqual([3, undefined]);
  });
  it('column formats apply to new cells', () => {
    const wb = book({ A2: 1 }), s = wb.sheets[0];
    E.setStyle(s, [R('A:A')], { nf: '0.00' }); type(wb, { A9: '5' });
    expect([displayText(s, 1, 0), displayText(s, 8, 0)]).toEqual(['1.00', '5.00']);
  });
});
describe('moving and shifting cells', () => {
  it('moves with references', () => {
    const wb = book({ A1: 1, A2: 2, B1: '=SUM(A1:A2)', B2: '=A1', C1: '=B2' }), s = wb.sheets[0];
    E.moveRange(s, R('A1:A2'), s, 4, 3);
    expect([formula(wb, 'B1'), formula(wb, 'B2'), get(wb, 'B1'), get(wb, 'D5'), get(wb, 'A1')]).toEqual(['=SUM(D5:D6)', '=D5', 3, 1, null]);
    E.moveRange(s, R('B2'), s, 9, 0); expect([formula(wb, 'A10'), formula(wb, 'C1')]).toEqual(['=D5', '=A10']);
    wb.undo(); wb.undo(); expect(formula(wb, 'B1')).toBe('=SUM(A1:A2)');
  });
  it('moves across sheets', () => {
    const wb = book({ A1: 5, B1: '=A1*2' }), s = wb.sheets[0], t = wb.addSheet('Two');
    E.moveRange(s, R('A1'), t, 0, 0); expect([formula(wb, 'B1'), get(wb, 'B1')]).toEqual(['=Two!A1*2', 10]);
    E.moveRange(s, R('B1'), t, 0, 1); expect([formula(wb, 'B1', t), get(wb, 'B1', t)]).toEqual(['=Two!A1*2', 10]);
  });
  it('shifts cells', () => {
    const wb = book({ A1: 1, A2: 2, A3: 3, B1: '=SUM(A1:A3)', B2: '=A3', C2: 9 }), s = wb.sheets[0];
    E.shiftCells(s, R('A2'), 'down'); expect([formula(wb, 'B1'), formula(wb, 'B2'), get(wb, 'A3'), get(wb, 'C2')]).toEqual(['=SUM(A1:A4)', '=A4', 2, 9]);
    E.shiftCells(s, R('A2:A3'), 'up'); expect([formula(wb, 'B1'), formula(wb, 'B2'), get(wb, 'A2')]).toEqual(['=SUM(A1:A2)', '=A2', 3]);
  });
  it('merge keeps first value; autosum', () => {
    const wb = book({ B1: 'x', A2: 'y', D1: 1, D2: 2, E1: 3, E2: 4 }), s = wb.sheets[0];
    E.mergeCells(s, [R('A1:B2')], 'center'); expect([get(wb, 'A1'), get(wb, 'A2'), s.style(0, 0).align]).toEqual(['x', null, 'center']);
    E.autoSum(s, R('D3')); expect(formula(wb, 'D3')).toBe('=SUM(D1:D2)');
    wb.undo(); E.autoSum(s, R('D1:F3')); expect([get(wb, 'D3'), get(wb, 'F1'), get(wb, 'F3')]).toEqual([4 - 1, 4, 10]);
  });
});
describe('clipboard', () => {
  it('copies relative formulas, tiles, transposes', () => {
    const wb = book({ A1: 1, A2: 2, B1: '=A1*10', B2: '=A$1+$A2' }), s = wb.sheets[0];
    paste(s, R('C1'), copy(s, [R('B1:B2')])); expect([formula(wb, 'C1'), formula(wb, 'C2')]).toEqual(['=B1*10', '=B$1+$A2']);
    paste(s, R('E1:E4'), copy(s, [R('A1:A2')])); expect(col(wb, 'E1:E4')).toEqual([1, 2, 1, 2]);
    paste(s, R('G1'), copy(s, [R('A1:B2')]), { transpose: true, mode: 'values' }); expect(grid(wb, R('G1:H2'))).toEqual([[1, 2], [10, 3]]);
    paste(s, R('A5'), copy(s, [R('A1:A2')]), { op: 'add' }); paste(s, R('A5'), copy(s, [R('A1:A2')]), { op: 'multiply' }); expect(col(wb, 'A5:A6')).toEqual([1, 4]);
  });
  it('round trips through html and text', () => {
    const wb = book({ A1: 'a\tb', B1: '=1+1' }), s = wb.sheets[0]; const c = copy(s, [R('A1:B1')]);
    expect(parseTsv(clipToText(c))).toEqual([['a\tb', '2']]);
    const w2 = new Workbook(), d = clipFromHtml(clipToHtml(c), w2, w2.sheets[0])!;
    paste(w2.sheets[0], R('C3'), d as any); expect([get(w2, 'C3'), formula(w2, 'D3')]).toEqual(['a\tb', '=1+1']);
    pasteText(s, R('A5'), parseTsv('1\t2\n3\t"x\ny"\n')); expect(grid(wb, R('A5:B6'))).toEqual([[1, 2], [3, 'x\ny']]);
  });
  it('skips filtered rows when copying', () => {
    const wb = book({ A1: 'h', A2: 1, A3: 2, A4: 3 }), s = wb.sheets[0];
    toggleSheetFilter(s, R('A1')); setColumnFilter(s, filterAt(s, 0, 0)!, 0, { values: ['1', '3'] });
    const o = wb.addSheet('Other'); paste(o, R('C1'), copy(s, [R('A1:A4')])); expect([0, 1, 2, 3].map((r) => o.value(r, 2))).toEqual(['h', 1, 3, null]);
    paste(s, R('C1'), copy(s, [R('A1:A4')])); expect(col(wb, 'C1:C4')).toEqual(['h', 1, null, 3]); // rows a filter hides are never overwritten
  });
});
describe('fill', () => {
  const run = (vals: string[], n: number, mode?: any) => { const wb = new Workbook(), s = wb.sheets[0]; vals.forEach((v, i) => E.setInput(s, i, 0, v)); autoFill(s, { r1: 0, c1: 0, r2: vals.length - 1, c2: 0 }, { r1: 0, c1: 0, r2: vals.length + n - 1, c2: 0 }, mode); return Array.from({ length: n }, (_, i) => displayText(s, vals.length + i, 0)); };
  it.each([
    [['1'], ['1', '1']], [['1', '2'], ['3', '4']], [['1', '3'], ['5', '7']], [['Mon'], ['Tue', 'Wed']], [['JAN'], ['FEB', 'MAR']], [['Item 1'], ['Item 2', 'Item 3']], [['Q3'], ['Q4', 'Q1']],
    [['1/31/2024'], ['2/1/2024', '2/2/2024']], [['1/31/2024', '2/29/2024'], ['3/31/2024', '4/30/2024']], [['a', 'b'], ['a', 'b']], [['1st'], ['2nd', '3rd']], [['x009'], ['x010', 'x011']], [['0.1', '0.2'], ['0.3', '0.4']],
  ])('%j', (a, b) => expect(run(a, 2)).toEqual(b));
  it('backwards, formulas, directions', () => {
    const wb = book({ A5: 5, A6: 6, B1: '=A1' }), s = wb.sheets[0];
    autoFill(s, R('A5:A6'), R('A1:A6')); expect(col(wb, 'A1:A6')).toEqual([1, 2, 3, 4, 5, 6]);
    fillDir(s, R('B1:B3'), 'down'); expect(formula(wb, 'B3')).toBe('=A3');
    fillDir(s, R('C1'), 'right'); expect(formula(wb, 'C1')).toBe('=B1');
  });
  it('flash fill', () => {
    const wb = book({ A1: 'Ada Lovelace', A2: 'Alan Turing', A3: 'Grace Hopper', B1: 'A. Lovelace' }), s = wb.sheets[0];
    expect(flashFill(s, 1, 1)).toBe(2); expect(col(wb, 'B1:B3')).toEqual(['A. Lovelace', 'A. Turing', 'G. Hopper']);
    const f = inferTransform([{ row: ['ada', 'lovelace'], out: 'ada.lovelace@x.com' }])!; expect(f(['alan', 'turing'])).toBe('alan.turing@x.com');
  });
});
describe('sort and filter', () => {
  it('sorts with formulas and blanks last', () => {
    const wb = book({ A1: 3, A2: null, A3: 'b', A4: 1, A5: 'A', B1: '=A1&"!"', B4: '=A4&"!"' }), s = wb.sheets[0];
    sortRange(s, R('A1:B5'), [{ col: 0 }]); expect(col(wb, 'A1:A5')).toEqual([1, 3, 'A', 'b', null]); expect([formula(wb, 'B1'), get(wb, 'B2')]).toEqual(['=A1&"!"', '3!']);
    sortRange(s, R('A1:B5'), [{ col: 0, desc: true }]); expect(col(wb, 'A1:A5')).toEqual(['b', 'A', 3, 1, null]);
  });
  it('filters', () => {
    const wb = book({ A1: 'n', B1: 'c', A2: 1, B2: 'x', A3: 2, B3: 'y', A4: 3, B4: 'x' }), s = wb.sheets[0], vis = () => [1, 2, 3].filter((r) => !s.isRowHidden(r));
    toggleSheetFilter(s, R('B2')); setColumnFilter(s, filterAt(s, 0, 1)!, 1, { values: ['x'] }); expect(vis()).toEqual([1, 3]);
    expect(distinctValues(s, filterAt(s, 0, 0)!, 0).map((x) => x.text)).toEqual(['1', '3']);
    setColumnFilter(s, filterAt(s, 0, 0)!, 0, { conditions: [{ op: 'gt', value: 1 }] }); expect(vis()).toEqual([3]);
    toggleSheetFilter(s, R('A1')); expect(vis()).toEqual([1, 2, 3]);
  });
});
describe('tables', () => {
  const mk = () => { const wb = book({ A1: 'Name', B1: 'Qty', A2: 'a', B2: 1, A3: 'b', B3: 2 }), s = wb.sheets[0]; const t = T.createTable(s, R('A1:B3'), { name: 'Tbl' }); return { wb, s, id: t.id, t: () => T.getTable(s, t.id)! }; };
  it('expands, calculates columns, renames', () => {
    const { wb, s, t } = mk();
    type(wb, { A4: 'c' }); expect(t().ref.r2).toBe(3);
    type(wb, { C1: 'Dbl' }); expect(t().columns.map((c) => c.name)).toEqual(['Name', 'Qty', 'Dbl']);
    type(wb, { C2: '=[@Qty]*2' }); expect([get(wb, 'C3'), formula(wb, 'C4')]).toEqual([4, '=[@Qty]*2']);
    type(wb, { A5: 'd', B5: '7' }); expect(get(wb, 'C5')).toBe(14);
    type(wb, { E1: '=SUM(Tbl[Qty])', B1: 'Amount' }); expect([formula(wb, 'E1'), formula(wb, 'C2'), get(wb, 'E1')]).toEqual(['=SUM(Tbl[Amount])', '=[@Amount]*2', 10]);
  });
  it('totals, records, columns', () => {
    const { wb, s, id, t } = mk();
    T.setTotalsRow(s, id, true); expect([get(wb, 'A4'), get(wb, 'B4')]).toEqual(['Total', 3]);
    T.addRecord(s, id, { Name: 'z', Qty: 10 }); expect([get(wb, 'B4'), get(wb, 'B5'), t().ref.r2]).toEqual([10, 13, 4]);
    T.deleteRecords(s, id, [1]); expect([get(wb, 'A2'), get(wb, 'B4')]).toEqual(['b', 12]);
    const c = T.addColumn(s, id, { name: 'Status', type: 'singleSelect' }); type(wb, { C2: 'Open', C3: 'open' });
    expect([t().columns[2].options!.options!.length, get(wb, 'C3')]).toEqual([1, 'Open']);
    T.deleteColumn(s, id, c); expect(t().columns.length).toBe(2);
    expect(viewRows(s, t(), { filter: { join: 'and', items: [{ column: 'Qty', cond: { op: 'gt', value: 5 } }] } })).toEqual([2]);
  });
  it('converts to range and links records', () => {
    const { wb, s, id } = mk(); type(wb, { E1: '=SUM(Tbl[Qty])', D8: 'Who', D9: 'b' });
    const t2 = T.createTable(s, R('D8:D9'), { name: 'Uses', fields: { Who: { type: 'link', options: { table: 'Tbl' } } } });
    T.addColumn(s, t2.id, { name: 'Q', type: 'lookup', options: { linkColumn: 'Who', targetColumn: 'Qty' } });
    type(wb, { A3: 'bee' }); expect(get(wb, 'D9')).toBe('bee'); expect(formula(wb, 'E9')).toContain('LINKLOOKUP');
    T.removeTable(s, id); expect(formula(wb, 'E1')).toBe('=SUM($B$2:$B$3)');
  });
});
describe('rules and tools', () => {
  it('conditional formats', () => {
    const wb = book({ A1: 1, A2: 5, A3: 10, B1: 1 }), s = wb.sheets[0], cf = new CfEngine(s);
    wb.transact('cf', () => wb.setMeta(s, 'cf', [{ id: '1', ranges: [R('A1:A3')], type: 'scale', points: [{ type: 'min', color: '#ff0000' }, { type: 'max', color: '#00ff00' }] }, { id: '2', ranges: [R('A1:A3')], type: 'formula', formula: 'A1>$B$1', style: { bold: true } }, { id: '3', ranges: [R('A1:A3')], type: 'icons', set: '3Arrows' }]));
    expect([cf.at(0, 0)?.style, cf.at(2, 0)?.style, cf.at(1, 0)?.icon?.index]).toEqual([{ bg: '#ff0000' }, { bold: true, bg: '#00ff00' }, 1]);
    wb.transact('i', () => wb.spliceAxis(s, 'row', 0, 1)); expect((s.meta.cf[1] as any).formula).toBe('A2>$B$2');
  });
  it('validation', () => {
    const wb = book({ D1: 'x', D2: 'y' }), s = wb.sheets[0];
    wb.transact('v', () => wb.setMeta(s, 'dv', [{ id: '1', ranges: [R('A1:A5')], type: 'whole', op: 'between', f1: '1', f2: '10' }, { id: '2', ranges: [R('B1')], type: 'list', f1: '$D$1:$D$2' }]));
    expect([checkValidation(s, 0, 0, 5), !!checkValidation(s, 0, 0, 11), !!checkValidation(s, 0, 0, 1.5), checkValidation(s, 0, 1, 'x'), !!checkValidation(s, 0, 1, 'q')]).toEqual([null, true, true, null, true]);
  });
  it('find, replace, split, dedupe, goal seek, subtotals', () => {
    const wb = book({ A1: 'foo bar', A2: 'Foo', A3: '=1+2', B1: 'a,b', C5: 2, D5: '=C5^2+1' }), s = wb.sheets[0];
    expect(findAll(wb, s, 'foo').length).toBe(2); expect(findAll(wb, s, 'f*r').length).toBe(1); expect(replaceIn(findAll(wb, s, 'foo'), 'foo', 'x')).toBe(2); expect(get(wb, 'A1')).toBe('x bar');
    textToColumns(s, R('B1'), {}); expect(grid(wb, R('B1:C1'))).toEqual([['a', 'b']]);
    expect(goalSeek(s, { r: 4, c: 3 }, 50, { r: 4, c: 2 }).input).toBeCloseTo(7, 6); wb.undo(); expect(get(wb, 'C5')).toBe(2);
    const w = book({ A1: 'k', A2: 'a', A3: 'b', A4: 'a', B1: 'v', B2: 1, B3: 2, B4: 1 }), q = w.sheets[0];
    expect(removeDuplicates(q, R('A1:B4'), [0, 1], true)).toEqual({ removed: 1, kept: 2 });
    insertSubtotals(q, R('A1:B3'), 0, 9, [1]); expect(col(w, 'A1:A6')).toEqual(['k', 'a', 'a Total', 'b', 'b Total', 'Grand Total']);
  });
});
