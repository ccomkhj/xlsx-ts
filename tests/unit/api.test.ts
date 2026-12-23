import { describe, expect, it } from 'vitest';
import { cellRange, createTable, setStyle, Workbook } from '../../src/core/index';
import { importWorkbook } from '../../src/core/sheets';

const make = (rows: any[][]) => { const w = new Workbook(), s = w.sheets[0]; w.transact('t', () => w.setRange(s, 0, 0, rows)); return { w, s }; };
describe('workbook api', () => {
  it('writes values, formulas, dates and blanks in one undoable step', () => {
    const { w, s } = make([[1, '=A1+1', true, null, 'x']]); expect([0, 1, 2, 3, 4].map((c) => s.value(0, c))).toEqual([1, 2, true, null, 'x']);
    w.undo(); expect(s.value(0, 1)).toBe(null); w.redo(); expect(s.value(0, 1)).toBe(2);
  });
  it('rolls a refused edit back completely', () => {
    const { w, s } = make([[1], [2]]); const check = () => { throw new Error('no'); };
    expect(() => w.transact('bad', () => { w.setRange(s, 0, 0, [[99], [98]]); throw new Error('stop'); })).toThrow('stop');
    expect([s.value(0, 0), s.value(1, 0)]).toEqual([1, 2]); w.checks.add(check);
    expect(() => w.transact('bad', () => w.setRange(s, 0, 0, [[5]]))).toThrow('no'); expect(s.value(0, 0)).toBe(1); w.checks.delete(check);
    w.transact('ok', () => w.setRange(s, 0, 0, [[5]])); expect(s.value(0, 0)).toBe(5);
  });
  it('copies the sheets of another workbook, keeping formulas and names apart', () => {
    const a = make([[1, '=A1*2']]), b = make([[7, '=A1*3'], ['=Sheet1!A1']]); createTable(b.s, { r1: 3, c1: 0, r2: 4, c2: 1 }, { header: true, name: 'T' });
    setStyle(b.s, [cellRange(0, 0)], { bold: true } as any); const [n] = importWorkbook(a.w, b.w);
    expect(a.w.sheets.length).toBe(2); expect(n.name).not.toBe('Sheet1'); expect([n.value(0, 1), n.value(1, 0)]).toEqual([21, 7]); expect(a.s.value(0, 1)).toBe(2); expect(n.meta.tables[0].name).toBe('T');
    a.w.undo(); expect(a.w.sheets.length).toBe(1);
  });
});
