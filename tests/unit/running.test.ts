import { describe, expect, it } from 'vitest';
import { setInput, Workbook } from '../../src/core/index.js';
import type { Scalar } from '../../src/core/formula/values.js';

const F = ['SUM', 'AVERAGE', 'MAX', 'MIN', 'COUNT'];
/** The same results as totals written so that they cannot share work. */
const same = (s: any, n: number, from = 0) => { for (let r = from; r < n; r++) F.forEach((_, k) => { const a = s.value(r, 3 + k), b = s.value(r, 9 + k); if (!Object.is(a?.code ?? a, b?.code ?? b)) throw new Error(`row ${r + 1} ${F[k]}: ${a?.code ?? a} instead of ${b?.code ?? b}`); }); };
describe('running totals', () => {
  const N = 300, wb = new Workbook(), s = wb.sheets[0], put = (r: number, v: Scalar) => wb.putCell(s, r, 0, { v, s: 0 });
  wb.transact('x', () => { for (let r = 0; r < N; r++) put(r, r % 17 === 5 ? null : r % 23 === 7 ? 'text' : r % 29 === 3 ? true : Math.sin(r) * 10 ** ((r % 9) - 3)); F.forEach((f, k) => { const a = wb.compile(`${f}(A$1:A1)`, 0, 3 + k), b = wb.compile(`${f}(A$1:A1,Z$1:Z1)`, 0, 9 + k); for (let r = 0; r < N; r++) { wb.putCell(s, r, 3 + k, { v: null, f: a, s: 0 }); wb.putCell(s, r, 9 + k, { v: null, f: b, s: 0 }); } }); });
  it('equal separate totals to the last digit', () => same(s, N));
  it('follow edits, errors and undo', () => {
    wb.transact('e', () => put(100, 5)); same(s, N); setInput(s, 150, 0, '=1/0'); expect((s.value(149, 3) as any).code).toBeUndefined(); expect((s.value(150, 3) as any).code).toBe('#DIV/0!'); expect(s.value(150, 7)).toBe(s.value(149, 7)); same(s, N); wb.undo(); same(s, N);
    wb.transact('i', () => wb.spliceAxis(s, 'row', 40, 2)); same(s, N + 2, 42); wb.undo(); same(s, N);
  });
  it('work when each row depends on the total above it', () => {
    const w = new Workbook(), t = w.sheets[0]; w.transact('x', () => { setInput(t, 0, 0, '1'); const f = w.compile('SUM(A$1:A1)', 1, 0); for (let r = 1; r < 200; r++) w.putCell(t, r, 0, { v: null, f: r > 48 ? w.compile(`SUM(A$1:A${r})-SUM(A$1:A${r - 1})`, r, 0) : f, s: 0 }); });
    expect(t.value(48, 0)).toBe(2 ** 47); expect(t.value(199, 0)).toBe(2 ** 47); setInput(t, 0, 0, '2'); expect(t.value(199, 0)).toBe(2 ** 48);
  });
  it('see arrays that spill into the column', () => { const w = new Workbook(), t = w.sheets[0]; w.transact('x', () => { for (let r = 0; r < 60; r++) setInput(t, r, 2, `=SUM(A$1:A${r + 1})`); setInput(t, 9, 0, '=SEQUENCE(B1)'); setInput(t, 0, 1, '40'); }); expect(t.value(59, 2)).toBe(820); setInput(t, 0, 1, '50'); expect(t.value(59, 2)).toBe(1275); expect(t.value(40, 2)).toBe(528); });
});
