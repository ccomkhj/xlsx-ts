import { describe, expect, it } from 'vitest';
import { Workbook } from '../../src/core/workbook.js';
import { autoSum, sumGuess, clearAll, clearContents, continueFormat, continueList, deleteAxis, fillInput, insertAxis, mergeCells, moveRange, setInput, setStyle, shiftCells } from '../../src/core/edit.js';
import { copy, paste, pasteText } from '../../src/core/clipboard.js';
import { autoFill, fillSeries } from '../../src/core/fill.js';
import { pivotCaption, refreshPivots, savePivot } from '../../src/core/pivot.js';
import { fitNumber } from '../../src/core/numfmt.js';
import { EN } from '../../src/core/locale.js';
import { parseRange } from '../../src/core/address.js';
import { sortRange } from '../../src/core/sortfilter.js';
import { removeDuplicates, textToColumns, textToColumnsHits } from '../../src/core/tools.js';
import { checkValidation } from '../../src/core/validation.js';

const R = (t: string) => parseRange(t)!;
const book = (rows: (string | null)[][]) => { const wb = new Workbook(), s = wb.addSheet('Data'); rows.forEach((x, r) => x.forEach((v, c) => { if (v !== null) setInput(s, r, c, v); })); return { wb, s }; };
const type = (s: any, a: string, t: string) => { const g = R(a); s.wb.transact('Typing', () => { continueFormat(s, g.r1, g.c1, t); setInput(s, g.r1, g.c1, t); continueList(s, g.r1, g.c1); }); };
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

describe('whole PivotTables and arrays', () => {
  const make = () => { const { wb, s } = book([['Region', 'Amount'], ['North', '1'], ['South', '2']]), p = wb.addSheet('Pivot'); const pv = savePivot(wb, p, { id: 'p', name: 'P', source: 'Data!A1:B3', r: 2, c: 0, rows: [{ field: 'Region' }], cols: [], values: [{ field: 'Amount', agg: 'sum' }], filters: [] } as any); return { wb, s, p, e: pv.extent! }; };
  it('go when something else takes their place', () => {
    for (const act of [(p: any, s: any, e: any) => deleteAxis(p, 'row', [[e.r1, e.r2]]), (p: any) => pasteText(p, R('A1'), Array(12).fill(['x', 'y', 'z'])), (p: any, s: any) => paste(p, R('A1:F20'), copy(s, [R('A1')])), (p: any, s: any) => moveRange(s, R('A1:F20'), p, 0, 0), (p: any) => shiftCells(p, R('A1:F20'), 'up'), (p: any) => fillSeries(p, R('A1:F20'), { by: 'cols', type: 'linear', step: 1 })]) {
      const { wb, s, p, e } = make(); act(p, s, e); expect(p.meta.pivots.length, act.toString()).toBe(0); wb.undo(); expect(p.meta.pivots.length).toBe(1); expect(p.value(3, 0)).toBe('North');
    }
  });
  it('moves with its cells', () => { const { p, e } = make(); moveRange(p, e, p, e.r1 + 1, 0); expect(p.meta.pivots.map((x) => x.r)).toEqual([3]); expect(p.value(4, 0)).toBe('North'); });
  it('refuses merging', () => { const { p } = make(); expect(() => mergeCells(p, [R('A4:B4')])).toThrow(/PivotTable/); });
  it('renames a value by typing over its caption', () => {
    const { wb, p, e } = make(); let at: number[] = []; p.each(e, (x, r, c) => { if (x.v === 'Sum of Amount') at = [r, c]; }); expect(at.length).toBe(2);
    savePivot(wb, p, pivotCaption(p, at[0], at[1], 'Money')!); expect(p.value(at[0], at[1])).toBe('Money'); expect(() => pivotCaption(p, at[0], at[1], 'amount')).toThrow(/already/); expect(pivotCaption(p, 3, 0, 'x')).toBeNull();
  });
  it('shows formula results in a workbook built with load', () => { const wb = new Workbook(); wb.load(() => { const s = wb.addSheet('Data'); wb.setRange(s, 0, 0, [['K', 'V'], ['a', '=1+1'], ['a', '=2+3']] as any); savePivot(wb, s, { id: 'p', name: 'P', source: 'Data!A1:B3', r: 0, c: 4, rows: [{ field: 'K' }], cols: [], values: [{ field: 'V', agg: 'sum' }], filters: [] } as any); }); let hit = false; wb.sheets.at(-1)!.each(R('E1:H9'), (x) => { if (x.v === 7) hit = true; }); expect(hit).toBe(true); });
  it('keeps arrays whole', () => {
    const { s } = book([['1'], ['2'], ['3']]), no = (fn: () => void) => expect(fn).toThrow(/part of an array/); fillInput(s, [R('B1:B3')], { r: 0, c: 1 }, '=A1:A3*2', { cse: true }); expect(s.value(2, 1)).toBe(6);
    no(() => insertAxis(s, 'row', 1, 1)); no(() => deleteAxis(s, 'row', [[1, 1]])); no(() => mergeCells(s, [R('B2:C2')])); no(() => setInput(s, 1, 1, '5')); fillInput(s, [R('B2')], { r: 1, c: 1 }, '=A1:A3*3', { cse: true }); expect([s.value(0, 1), s.value(2, 1)]).toEqual([3, 9]);
    insertAxis(s, 'row', 0, 1); insertAxis(s, 'col', 1, 1); expect(s.value(3, 2)).toBe(9); deleteAxis(s, 'row', [[1, 3]]); expect(s.value(1, 2)).toBeNull();
  });
});
describe('lists and totals', () => {
  it('AutoSum fills empty selected cells', () => {
    const { s } = book([['1', '2', 'x'], ['3', '4', '5']]); autoSum(s, R('A3:C3')); expect([f(s, 'A3'), f(s, 'B3'), f(s, 'C3')]).toEqual(['=SUM(A1:A2)', '=SUM(B1:B2)', '=SUM(C2)']);
    autoSum(s, R('E1:E2')); expect([f(s, 'E1'), f(s, 'E2')]).toEqual([null, '=SUM(A2:D2)']);
  });
  it('extends every range of a total, also below formulas it filled', () => {
    const { s } = book([['Q', 'P', 'T'], ['1', '2', '=A2*B2'], ['2', '3', '=A3*B3'], ['3', '4', '=A4*B4'], ['4', '5', '=A5*B5'], [null, null, null], ['=SUM(A2:A5)', '=SUMPRODUCT(A2:A5,B2:B5)', '=SUM(C2:C5)&" A2:A5"']]);
    type(s, 'B6', '9'); type(s, 'A6', '10'); expect([f(s, 'A7'), f(s, 'B7'), f(s, 'C6'), f(s, 'C7')]).toEqual(['=SUM(A2:A6)', '=SUMPRODUCT(A2:A6,B2:B6)', '=A6*B6', '=SUM(C2:C6)&" A2:A5"']);
  });
  it('continues formulas shared by three of five rows', () => { const { s } = book([['1', '=A1*2'], ['1', '5'], ['1', '=A3*2'], ['1', '=A4*2']]); type(s, 'A5', '7'); expect(s.value(4, 1)).toBe(14); });
  it('leaves locked cells alone', () => { const { wb, s } = book([1, 2, 3, 4].map((i) => ['1', `=A${i}*2`])); setStyle(s, [R('A1:A9')], { locked: false }); wb.setMeta(s, 'protection', {} as any); type(s, 'A5', '7'); expect(s.value(4, 1)).toBeNull(); });
  it('continues text, but not over a format typed', () => {
    const { s } = book([[null]]); setStyle(s, [R('A1:A3')], { nf: '@' }); for (const a of ['A1', 'A2', 'A3']) setInput(s, R(a).r1, 0, '007'); type(s, 'A4', '012'); expect(s.value(3, 0)).toBe('012'); type(s, 'A5', '=1+1'); expect(s.value(4, 0)).toBe(2);
    for (const a of ['C1', 'C2', 'C3']) setInput(s, R(a).r1, 2, '1/5/2026'); type(s, 'C4', '5%'); expect([s.value(3, 2), s.style(3, 2).nf]).toEqual([0.05, '0%']);
  });
});

describe('fourth review', () => {
  it('leaves totals alone that already use the new cell', () => {
    const { s } = book([['850'], ['240'], ['360'], [null], ['=SUM(A1:A3)-A4']]); type(s, 'A4', '100'); expect([f(s, 'A5'), s.value(4, 0)]).toEqual(['=SUM(A1:A3)-A4', 1350]);
    const b = book([['1'], ['2'], ['3'], [null], ['=SUM(A1:A3)*(1+$A$4)']]).s; type(b, 'A4', '0.5'); expect(b.value(4, 0)).toBe(9);
  });
  it('leaves other columns of formulas alone', () => {
    const { s } = book([['a', '1'], ['b', '2'], ['c', '3'], ['d', '4']]); for (let r = 0; r < 8; r++) setInput(s, r, 4, `=SUMIF($A$1:$A$4,D${r + 1},$B$1:$B$4)`); setInput(s, 5, 6, '=SUM(B1:B4)'); type(s, 'A5', 'e'); type(s, 'B5', '50');
    expect(new Set([...Array(8)].map((_, r) => (f(s, `E${r + 1}`) as string).replace(/D\d/, 'D')))).toEqual(new Set(['=SUMIF($A$1:$A$4,D,$B$1:$B$4)'])); expect(f(s, 'G6')).toBe('=SUM(B1:B4)');
  });
  it('AutoSum: gaps, errors, subtotals', () => {
    const g = (rows: any[][], r: number, c = 0) => sumGuess(book(rows).s, r, c);
    expect(g([['1'], ['2'], ['3']], 4)).toBe('A1:A4'); expect(g([['1'], ['2'], ['=1/0'], ['4']], 4)).toBe('A1:A4'); expect(g([['1'], ['2'], ['=SUM(A1:A2)'], ['3'], ['4'], ['=SUM(A4:A5)']], 6)).toBe('A6,A3'); expect(g([['1'], ['2'], ['=SUM(A1:A2)'], ['3'], ['4']], 5)).toBe('A4:A5');
    expect(g([['1', '2', '=SUM(A1:B1)'], ['3', '4', '=SUM(A2:B2)']], 2, 2)).toBe('C1:C2'); expect(g([['x']], 1)).toBeNull(); expect(g([['5', '6']], 0, 2)).toBe('A1:B1');
  });
  it('sorting refuses arrays over several rows', () => {
    for (const cse of [true, false]) { const { s } = book([['3'], ['1'], ['2']]); fillInput(s, [R(cse ? 'C1:C3' : 'C1')], { r: 0, c: 2 }, '=A1:A3*2', { cse }); expect(() => sortRange(s, R('A1:C3'), [{ col: 0 }])).toThrow(/array|several cells/); expect([0, 1, 2].map((r) => s.value(r, 2))).toEqual([6, 2, 4]); sortRange(s, R('A1:A3'), [{ col: 0 }]); expect(s.value(0, 2)).toBe(2); }
  });
  it('copies arrays with their formula', () => {
    for (const cse of [true, false]) {
      const { s } = book([['3'], ['1'], ['2']]); fillInput(s, [R(cse ? 'B1:B3' : 'B1')], { r: 0, c: 1 }, '=$A1:$A3*2', { cse }); paste(s, R('D1'), copy(s, [R('B1:B3')])); expect([0, 1, 2].map((r) => s.value(r, 3))).toEqual([6, 2, 4]); if (cse) expect(() => setInput(s, 1, 3, 'x')).toThrow(/part of an array/);
      paste(s, R('F1'), copy(s, [R('B2:B3')])); expect([s.value(0, 5), s.value(1, 5)]).toEqual([2, 4]); paste(s, R('G1'), copy(s, [R('B1:B3')]), { mode: 'values' }); expect(s.value(2, 6)).toBe(4);
    }
  });
  it('moves everything to another sheet', () => {
    const { wb, s } = book([['Region', 'Amount'], ['North', '1'], ['South', '2']]), t = wb.addSheet('To'); savePivot(wb, s, { id: 'p', name: 'P', source: 'A1:B3', r: 0, c: 4, rows: [{ field: 'Region' }], cols: [], values: [{ field: 'Amount', agg: 'sum' }], filters: [] } as any);
    wb.setMeta(s, 'cf', [{ id: 'c', type: 'formula', formula: 'E1>5', ranges: [R('E1:E9')] } as any]); wb.setMeta(s, 'sparklines', [{ id: 'q', r: 1, c: 5, data: 'A2:B2', type: 'line' }]); paste(t, R('B2'), copy(s, [R('E1:F5')], true));
    expect([s.meta.pivots.length, s.meta.sparklines.length, t.meta.pivots.map((p) => [p.r, p.c, p.source]), t.meta.sparklines.map((p) => [p.r, p.c, p.data])]).toEqual([0, 0, [[1, 1, 'Data!A1:B3']], [[2, 2, 'Data!A2:B2']]]); expect([t.meta.cf.map((k: any) => [k.formula, k.ranges]), s.meta.cf.map((k: any) => [k.formula, k.ranges])]).toEqual([[['B2>5', [R('B2:B6')]]], [['E6>5', [R('E6:E9')]]]]);
    setInput(s, 1, 1, '100'); refreshPivots(wb); let hit = 0; t.each(R('A1:H20'), (x) => { if (x.v === 102) hit++; }); expect(hit).toBeGreaterThan(0); setInput(s, 1, 4, 'free'); wb.undo(); wb.undo(); wb.undo(); wb.undo(); expect(s.meta.pivots.length).toBe(1);
  });
  it('rules keep their meaning when their first cells are cleared', () => { const { wb, s } = book([['1']]); wb.setMeta(s, 'cf', [{ id: 'c', type: 'formula', formula: 'A1>$C$1', ranges: [R('A1:A9')] } as any]); clearAll(s, [R('A1:A3')]); expect(s.meta.cf.map((k: any) => [k.formula, k.ranges])).toEqual([['A4>$C$1', [R('A4:A9')]]]); });
});
