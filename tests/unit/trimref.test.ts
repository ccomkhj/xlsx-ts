import { describe, expect, it } from 'vitest';
import { readXlsx, setInput, Workbook, writeXlsx } from '../../src/core/index.js';

describe('trimmed references', () => {
  const wb = new Workbook(), s = wb.sheets[0]; [null, 1, 2, null, 4].forEach((v, r) => v !== null && setInput(s, r, 0, String(v))); setInput(s, 1, 1, '9');
  const set = (r: number, f: string) => { setInput(s, r, 5, f); return s.value(r, 5); };
  it('leave out empty edges', () => {
    expect(set(0, '=ROWS(A1:.A100)')).toBe(5); expect(set(1, '=ROWS(A1.:A100)')).toBe(99); expect(set(2, '=ROWS(A1.:.A100)')).toBe(4); expect(set(3, '=ROWS(A:.A)')).toBe(5); expect(set(4, '=COLUMNS($A$1:.$E$9)')).toBe(2); expect(set(5, '=COUNT(20:.30)')).toBe(0);
    expect(String((set(6, '=ROWS(C1:.D9)') as any).code)).toBe('#REF!'); expect(set(7, '=SUM(Sheet1!A.:.A)*2')).toBe(14);
  });
  it('print as typed and follow edits', () => {
    expect(wb.formulaText(s, 2, 5)).toBe('=ROWS(A1.:.A100)'); setInput(s, 7, 0, '5'); expect(s.value(0, 5)).toBe(8); wb.undo(); expect(s.value(0, 5)).toBe(5);
    wb.transact('i', () => wb.spliceAxis(s, 'row', 0, 1)); expect(wb.formulaText(s, 1, 5)).toBe('=ROWS(A2:.A101)'); wb.undo();
  });
  it('survive a file', async () => { const b = await writeXlsx(wb), t = (await readXlsx(b)).sheets[0]; for (let r = 0; r < 8; r++) expect(t.wb.formulaText(t, r, 5)).toBe(wb.formulaText(s, r, 5)); });
});
