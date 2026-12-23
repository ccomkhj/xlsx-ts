import { describe, expect, it } from 'vitest';
import { parseRange, type Range } from '../../src/core/address.js';
import { copy, paste, pasteText } from '../../src/core/clipboard.js';
import { displayText } from '../../src/core/display.js';
import * as E from '../../src/core/edit.js';
import { autoFill } from '../../src/core/fill.js';
import type { Sheet } from '../../src/core/sheet.js';
import { filterAt, setColumnFilter, toggleSheetFilter } from '../../src/core/sortfilter.js';
import { createTable, dataRange } from '../../src/core/tables.js';
import { findAll } from '../../src/core/tools.js';
import { Workbook } from '../../src/core/workbook.js';

const R = (a: string): Range => parseRange(a)!, book = (rows: any[][]) => { const wb = new Workbook(), s = wb.sheets[0]; wb.transact('x', () => rows.forEach((l, r) => l.forEach((v, c) => { if (v !== null) { if (typeof v === 'string') E.setInput(s, r, c, v); else E.setValue(s, r, c, v); } }))); return s; };
const col = (s: Sheet, c: number, n: number) => Array.from({ length: n }, (_, r) => s.value(r, c));
/** Rows 3 and 5 (B, D) are hidden. */
const filtered = () => { const s = book([['Name', 'N'], ['a', 1], ['b', 2], ['c', 3], ['d', 4], ['e', 5]]); toggleSheetFilter(s, R('A1')); setColumnFilter(s, filterAt(s, 0, 0)!, 0, { values: ['a', 'c', 'e'] }); return s; };

describe('filtered lists', () => {
  it('delete only the rows that show', () => { const s = filtered(); E.deleteAxis(s, 'row', E.shownSpans(s, [[1, 5]])); expect(col(s, 0, 4)).toEqual(['Name', 'b', 'd', null]); });
  it('paste, type and format only the rows that show', () => {
    const s = filtered(); E.setValue(s, 0, 4, 'x'); paste(s, R('B2:B6'), copy(s, [R('E1')])); expect(col(s, 1, 6)).toEqual(['N', 'x', 2, 'x', 4, 'x']);
    pasteText(s, R('C2'), [['1'], ['2'], ['3']]); expect(col(s, 2, 6)).toEqual([null, 1, null, 2, null, 3]);
    E.setStyle(s, [R('A2:A6')], { bold: true }); expect([1, 2, 3, 4, 5].map((r) => !!s.style(r, 0).bold)).toEqual([true, false, true, false, true]);
  });
  it('take in rows typed or pasted underneath', () => { const s = filtered(); E.setInput(s, 6, 0, 'f'); expect(s.meta.filter!.ref.r2).toBe(6); pasteText(s, R('A8'), [['g', '1'], ['h', '2']]); expect(s.meta.filter!.ref.r2).toBe(8); E.setInput(s, 9, 1, '=SUBTOTAL(9,B2:B9)'); expect(s.meta.filter!.ref.r2).toBe(8); });
});
describe('paste', () => {
  it('fills a whole column down to the last used row', () => { const s = book([[1, 9], [2], [3]]); paste(s, R('C1:C1048576'), copy(s, [R('B1')])); expect(col(s, 2, 4)).toEqual([9, 9, 9, null]); });
  it('copies the width and format of whole columns and replaces everything below', () => {
    const s = book([[1, 7], [null, 7], [null, 7]]); E.setSize(s, 'col', [[0, 0]], 200); E.setStyle(s, [R('A1:A1048576')], { bg: '#ff0000' });
    paste(s, R('B1:B1048576'), copy(s, [R('A1:A1048576')])); expect(col(s, 1, 3)).toEqual([1, null, null]); expect(s.colInfo.get(1)!.size).toBe(200); expect(s.style(50, 1).bg).toBe('#ff0000');
    s.wb.undo(); expect(col(s, 1, 3)).toEqual([7, 7, 7]); expect(s.colInfo.get(1)?.size).toBeUndefined();
  });
  it('puts one value into a merged cell and keeps it merged', () => {
    for (const mode of ['all', 'values', 'formulas'] as const) { const s = book([[5]]); E.mergeCells(s, [R('B1:C2')], 'all'); paste(s, R('B1:C2'), copy(s, [R('A1')]), { mode }); expect([s.value(0, 1), s.value(0, 2), s.value(1, 1)]).toEqual([5, null, null]); expect(s.meta.merges.length).toBe(1); }
  });
  it('arithmetic turns numbers stored as text into numbers', () => { const s = book([["'12", 1], ['word'], [3]]); paste(s, R('A1:A3'), copy(s, [R('B1')]), { mode: 'values', op: 'multiply' }); expect(col(s, 0, 3)).toEqual([12, 'word', 3]); });
  it('extends a table when pasted right below or beside it', () => {
    const s = book([['A', 'B'], [1, 2], [3, 4], [null], [null, null, null, null, 'C', null], [null, null, null, null, 7], [null, null, null, null, 8]]), t = createTable(s, R('A1:B3'), { header: true });
    pasteText(s, R('A4'), [['5', '6'], ['7', '8']]); expect(dataRange(s.meta.tables[0]).r2).toBe(4);
    paste(s, R('C1'), copy(s, [R('E5:E7')])); expect(s.meta.tables[0].columns.map((c) => c.name)).toEqual(['A', 'B', 'C']); expect(s.meta.tables[0].ref).toEqual({ ...t.ref, r2: 4, c2: 2 });
  });
});
describe('typing and filling', () => {
  it.each([['+5+3', 8], ['-5*2', -10], ['@SUM(A2,2)', 2], ['+A2+4', 4], ['-(2+3)', -5], ['- call back', '- call back'], ['+1-800-555-0100', '+1-800-555-0100'], ['+49 170 1234567', '+49 170 1234567'], ['-abc', '-abc'], ['--', '--'], ['-5', -5], ['@anna', '@anna'], ['+1 (555) 123-4567', '+1 (555) 123-4567']])('%s', (t, v) => { const s = book([]); E.setInput(s, 0, 0, t); expect(s.value(0, 0)).toBe(v); });
  it('counts up a single time by the hour', () => { const s = book([['9:30 AM']]); autoFill(s, R('A1'), R('A1:A3')); expect([1, 2].map((r) => displayText(s, r, 0))).toEqual(['10:30 AM', '11:30 AM']); });
  it('finds what shows and what was typed', () => { const s = book([['=SUM(B1:B2)', 4], [null, 5]]), n = (q: string, lookIn: any) => findAll(s.wb, s, q, { lookIn }).length; expect([n('SUM', 'any'), n('9', 'any'), n('SUM', 'values'), n('9', 'formulas')]).toEqual([1, 1, 0, 0]); });
});
