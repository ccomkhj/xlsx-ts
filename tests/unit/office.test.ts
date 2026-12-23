import { describe, expect, it } from 'vitest';
import { Workbook } from '../../src/core/workbook.js';
import { clearAll, clearContents, continueFormat, continueList, deleteAxis, fillInput, insertAxis, moveRange, setInput, setStyle, shiftCells } from '../../src/core/edit.js';
import { copy, paste, pasteText } from '../../src/core/clipboard.js';
import { autoFill } from '../../src/core/fill.js';
import { savePivot } from '../../src/core/pivot.js';
import { fitNumber } from '../../src/core/numfmt.js';
import { EN } from '../../src/core/locale.js';
import { parseRange } from '../../src/core/address.js';
import { sortRange } from '../../src/core/sortfilter.js';
import { removeDuplicates, textToColumns, textToColumnsHits } from '../../src/core/tools.js';
import { checkValidation } from '../../src/core/validation.js';

const R = (t: string) => parseRange(t)!;
const book = (rows: (string | null)[][]) => { const wb = new Workbook(), s = wb.addSheet('Data'); rows.forEach((x, r) => x.forEach((v, c) => { if (v !== null) setInput(s, r, c, v); })); return { wb, s }; };
const type = (s: any, a: string, t: string) => { const g = R(a); s.wb.transact('Typing', () => { continueFormat(s, g.r1, g.c1); setInput(s, g.r1, g.c1, t); continueList(s, g.r1, g.c1); }); };
const f = (s: any, a: string) => { const g = R(a); return s.wb.formulaText(s, g.r1, g.c1) ?? s.value(g.r1, g.c1); };

describe('PivotTables keep their cells', () => {
  const make = () => { const { wb, s } = book([['Region', 'Amount'], ['North', '1'], ['South', '2'], ['North', '3']]), p = wb.addSheet('Pivot'); const pv = savePivot(wb, p, { id: 'p', name: 'P', source: 'Data!A1:B4', r: 2, c: 0, rows: [{ field: 'Region' }], cols: [], values: [{ field: 'Amount', agg: 'sum' }], filters: [], grandRows: true, grandCols: true } as any); return { wb, s, p, e: pv.extent! }; };
  const no = (fn: () => void) => expect(fn).toThrow(/PivotTable/);
  it('refuses edits of a part', () => {
    const { p, e, s, wb } = make(), before = JSON.stringify([...Array(6)].map((_, r) => [p.value(r, 0), p.value(r, 1)]));
    no(() => setInput(p, 3, 1, '99')); no(() => clearContents(p, [R('A3:A4')])); no(() => insertAxis(p, 'row', 3, 1)); no(() => deleteAxis(p, 'row', [[3, 3]])); no(() => pasteText(p, R('B4'), [['5']]));
    no(() => paste(p, R('B4'), copy(s, [R('A1')]))); no(() => autoFill(p, R('A4'), R('A4:A9'))); no(() => moveRange(p, R('A4'), p, 20, 0)); no(() => fillInput(p, [R('A4:B4')], { r: 3, c: 0 }, 'x'));
    no(() => clearAll(p, [R('B4')])); no(() => shiftCells(p, R('A4'), 'down')); no(() => shiftCells(p, R('A4'), 'up')); no(() => shiftCells(p, R('A1'), 'down')); no(() => removeDuplicates(p, R('A3:B6'), [0], true)); no(() => textToColumns(p, R('A4:A5'), {})); no(() => sortRange(p, R('A4:B5'), [{ col: 0 }]));
    expect(JSON.stringify([...Array(6)].map((_, r) => [p.value(r, 0), p.value(r, 1)]))).toBe(before);
    setInput(p, e.r2 + 2, 0, 'free'); setInput(p, 1, 5, 'beside'); shiftCells(p, R('F1'), 'down'); shiftCells(p, R('F1'), 'up'); shiftCells(p, R('A1:B1'), 'down'); expect(p.meta.pivots[0].r).toBe(3); shiftCells(p, R('A1:B1'), 'up'); setStyle(p, [R('B4')], { bold: true }); insertAxis(p, 'row', 0, 1); expect(p.meta.pivots[0].r).toBe(3); insertAxis(p, 'row', p.meta.pivots[0].extent!.r2 + 1, 1); void wb;
  });
  it('deletes the whole table when all of it is cleared', () => { const { p, wb } = make(); clearContents(p, [R('A1:F30')]); expect([p.meta.pivots.length, p.value(3, 0)]).toEqual([0, null]); wb.undo(); expect([p.meta.pivots.length, p.value(3, 0)]).toEqual([1, 'North']); });
  it('deletes with all of its rows', () => { const { p, e } = make(); deleteAxis(p, 'row', [[e.r1, e.r2]]); expect(p.value(e.r1, 0)).toBe(null); });
  it('groups one date field by year and month', () => {
    const { wb } = book([['Day', 'N'], ['1/5/2023', '1'], ['2/5/2023', '2'], ['1/9/2024', '4']]), p = wb.addSheet('P');
    savePivot(wb, p, { id: 'p', name: 'P', source: 'Data!A1:B4', r: 0, c: 0, rows: [{ field: 'Day', group: 'years' }, { field: 'Day', group: 'months' }], cols: [], values: [{ field: 'N', agg: 'sum' }], filters: [], grandRows: true, grandCols: true } as any);
    expect([...Array(7)].map((_, r) => [p.value(r, 0), p.value(r, 1)])).toEqual([[expect.any(String), expect.any(String)], [2023, 3], ['Jan', 1], ['Feb', 2], [2024, 4], ['Jan', 4], ['Grand Total', 7]]);
  });
});
describe('array formulas entered with Ctrl+Shift+Enter', () => {
  it('change only as a whole', () => {
    const { s } = book([['1', '2'], ['3', '4'], ['5', '6']]); fillInput(s, [R('D1:D3')], { r: 0, c: 3 }, '=A1:A3*B1:B3', { cse: true }); expect(s.value(2, 3)).toBe(30);
    for (const a of ['D1', 'D2', 'D3']) { expect(() => setInput(s, R(a).r1, 3, 'x')).toThrow(/array/); expect(() => clearContents(s, [R(a)])).toThrow(/array/); }
    fillInput(s, [R('D1:D3')], { r: 0, c: 3 }, '=A1:A3+B1:B3', { cse: true }); expect(s.value(2, 3)).toBe(11); clearContents(s, [R('D1:D3')]); expect([s.value(0, 3), s.value(2, 3)]).toEqual([null, null]);
    fillInput(s, [R('D1')], { r: 0, c: 3 }, '=SUM(A1:A3*B1:B3)', { cse: true }); setInput(s, 0, 3, '1'); expect(s.value(0, 3)).toBe(1);
  });
});
describe('lists continue', () => {
  it('formulas and totals', () => {
    const { s, wb } = book([['Qty', 'Price', 'Total'], ...[1, 2, 3, 4].map((n) => [`${n}`, '10', `=A${n + 1}*B${n + 1}`]), [null, null, null], ['=SUM(A2:A5)']]);
    type(s, 'A6', '5'); expect(f(s, 'C6')).toBe(null); type(s, 'B6', '10'); expect([f(s, 'C6'), s.value(5, 2)]).toEqual(['=A6*B6', 50]); expect(f(s, 'A7')).toBe('=SUM(A2:A6)'); wb.undo(); expect(f(s, 'C6')).toBe(null);
  });
  it('a total only takes the row right above it', () => { const { s } = book([['1'], ['2'], [null], ['=SUM(A1:A2)']]); type(s, 'A3', '3'); expect(f(s, 'A4')).toBe('=SUM(A1:A3)'); type(s, 'A3', 'x'); expect(f(s, 'A4')).toBe('=SUM(A1:A3)'); const q = book([['1'], [null], [null], ['=SUM(A1:A1)']]).s; type(q, 'A3', '3'); expect(f(q, 'A4')).toBe('=SUM(A1:A1)'); });
  it('formats after three alike rows', () => { const { s } = book([['1'], ['2'], ['3']]); setStyle(s, [R('A1:A3')], { nf: '$#,##0.00', bold: true }); type(s, 'A4', '7'); expect(s.style(3, 0)).toMatchObject({ nf: '$#,##0.00', bold: true }); type(s, 'A6', '7'); expect(s.style(5, 0).bold).toBeUndefined(); const q = book([['1'], ['2']]).s; setStyle(q, [R('A1:A2')], { bold: true }); type(q, 'A3', '7'); expect(q.style(2, 0).bold).toBeUndefined(); });
  it('formulas with their own rows do not spread', () => { const { s } = book([['1', '=$A$1'], ['2', '=$A$1'], ['3', '=$A$1'], ['4', '=$A$1']]); type(s, 'A5', '5'); expect(f(s, 'B5')).toBe(null); });
});
describe('entry', () => {
  it('a sign before a time or a ratio is not a formula', () => { const { s } = book([['-1:30'], ['-5*2'], ['-$5']]); expect([f(s, 'A1'), s.value(1, 0), s.value(2, 0)]).toEqual(['-1:30', -10, -5]); });
  it('stops at 32,767 characters', () => { const { s } = book([]); setInput(s, 0, 0, 'x'.repeat(32767)); expect(() => setInput(s, 0, 0, 'x'.repeat(32768))).toThrow(/32,767/); });
  it('compares list items from cells without case', () => { const { s, wb } = book([['Yes', 'x'], ['No']]); wb.setMeta(s, 'dv', [{ id: 'a', ranges: [R('C1')], type: 'list', f1: '$A$1:$A$2' }, { id: 'b', ranges: [R('D1')], type: 'list', f1: '"Yes,No"' }] as any); expect([checkValidation(s, 0, 2, 'yes'), !!checkValidation(s, 0, 2, 'maybe'), !!checkValidation(s, 0, 3, 'yes')]).toEqual([null, true, true]); });
});
describe('numbers that do not fit', () => {
  const at = (n: number, w: number) => fitNumber(n, EN, (t) => t.length <= w);
  it.each([[1234567890, 8, '1.23E+09'], [1234567890, 5, '1E+09'], [1234567890, 4, null], [3.14159265, 5, '3.142'], [1234.5678, 4, '1235'], [0.000012345, 7, '1.2E-05'], [-1234567890, 9, '-1.23E+09'], [123456, 3, null], [0.001, 2, '0']])('%d in %d', (n, w, t) => { expect(at(n, w)).toBe(t); });
});
describe('text to columns', () => {
  it('counts what it would replace and can write elsewhere', () => {
    const { s } = book([['a,b,c', 'keep'], ['d,e']]); expect(textToColumnsHits(s, R('A1:A2'), {})).toBe(1); expect(textToColumnsHits(s, R('A1:A2'), { to: { r: 0, c: 3 } })).toBe(0);
    textToColumns(s, R('A1:A2'), { to: { r: 0, c: 3 } }); expect([s.value(0, 0), s.value(0, 1), s.value(0, 3), s.value(0, 5), s.value(1, 4)]).toEqual(['a,b,c', 'keep', 'a', 'c', 'e']);
    textToColumns(s, R('A1:A2'), { to: { r: 1, c: 0 } }); expect([s.value(1, 0), s.value(1, 2), s.value(2, 0), s.value(2, 1)]).toEqual(['a', 'c', 'd', 'e']);
  });
});
