import { describe, expect, it } from 'vitest';
import { book, ev, formula, get, grid, set } from './helpers.js';

describe('parsing and evaluation', () => {
  it.each([
    ['=1+2*3', 7], ['=-2^2', 4], ['=2^3^2', 64], ['=10%', 0.1], ['=50%%', 0.005], ['="a"&1+1', 'a2'], ['=1=1', true], ['="A"="a"', true],
    ['=(1+2)*3', 9], ['=1/0', '#DIV/0!'], ['="x"+1', '#VALUE!'], ['="5"+1', 6], ['=TRUE+1', 2], ['=0.1+0.2=0.3', true], ['=0.1+0.2-0.3', 0],
    ['=#N/A', '#N/A'], ['=NOPE(1)', '#NAME?'], ['=nope', '#NAME?'], ['=1<2', true], ['="b">"a"', true], ['=TRUE>"z"', true], ['=5>"a"', false],
    ['=IF(1,2', 2], ['=SUM(1,2,,3)', 6], ['=-"3"', -3], ['=1e3', 1000], ['="say ""hi"""', 'say "hi"'], ['=--TRUE', 1], ['=2*-3', -6],
  ])('%s', (f, v) => expect(ev(f as string)).toEqual(v));
  it('arrays', () => {
    expect(ev('={1,2;3,4}*10')).toEqual([[10, 20], [30, 40]]);
    expect(ev('={1,2,3}+{10;20}')).toEqual([[11, 12, 13], [21, 22, 23]]);
    expect(ev('=IF({1,0},"a","b")')).toEqual([['a', 'b']]);
    expect(ev('={1,2}+{1,2,3}')).toEqual([[2, 4, '#N/A']]);
  });
  it('lambda and let', () => {
    expect(ev('=LET(x,5,y,x*2,x+y)')).toBe(15);
    expect(ev('=LAMBDA(a,b,a+b)(3,4)')).toBe(7);
    expect(ev('=REDUCE(0,SEQUENCE(5),LAMBDA(a,b,a+b))')).toBe(15);
    expect(ev('=MAP({1,2,3},LAMBDA(x,x*x))')).toEqual([[1, 4, 9]]);
    expect(ev('=LET(f,LAMBDA(n,IF(n<2,1,n*2)),f(4))')).toBe(8);
    expect(ev('=BYROW({1,2;3,4},SUM)')).toEqual([[3], [7]]);
    expect(ev('=SCAN(0,{1,2,3},LAMBDA(a,b,a+b))')).toEqual([[1, 3, 6]]);
    expect(ev('=MAKEARRAY(2,2,LAMBDA(r,c,r*c))')).toEqual([[1, 2], [2, 4]]);
  });
});
describe('dependencies', () => {
  it('recalculates chains, ranges and undo', () => {
    const wb = book({ A1: 1, A2: 2, A3: 3, B1: '=SUM(A1:A3)', C1: '=B1*2', D1: '=SUM(A:A)' });
    expect(get(wb, 'C1')).toBe(12);
    set(wb, { A2: 10 });
    expect([get(wb, 'B1'), get(wb, 'C1'), get(wb, 'D1')]).toEqual([14, 28, 14]);
    wb.undo(); expect(get(wb, 'C1')).toBe(12);
    wb.redo(); expect(get(wb, 'C1')).toBe(28);
  });
  it('long chains do not overflow the stack', () => {
    const wb = book(); const s = wb.sheets[0];
    wb.transact('x', () => { wb.putCell(s, 0, 0, { v: 1, s: 0 }); const f = wb.compile('A1+1', 1, 0); for (let r = 1; r < 50000; r++) wb.putCell(s, r, 0, { v: null, f, s: 0 }); });
    expect(s.value(49999, 0)).toBe(50000);
    set(wb, { A1: 2 }); expect(s.value(49999, 0)).toBe(50001);
  });
  it('circular references', () => {
    const wb = book({ A1: '=B1+1', B1: '=A1+1', C1: '=IF(TRUE,1,C1)' });
    expect([get(wb, 'A1'), get(wb, 'B1'), get(wb, 'C1')]).toEqual(['#CIRC!', '#CIRC!', 1]);
    set(wb, { B1: 5 }); expect(get(wb, 'A1')).toBe(6);
  });
  it('iterative calculation', () => {
    const wb = book();
    wb.transact('i', () => wb.setWb('calc', { mode: 'auto', iterate: true, maxIterations: 200, maxChange: 1e-9 }));
    set(wb, { A1: '=100+B1*0.1', B1: '=A1*0.5' });
    expect(get(wb, 'A1')).toBeCloseTo(100 / 0.95, 5);
  });
});
describe('spill', () => {
  it('spills, resizes, blocks and unblocks', () => {
    const wb = book({ A1: '=SEQUENCE(C1)', C1: 3, D1: '=SUM(A1#)', E1: '=A3' });
    expect(grid(wb, { r1: 0, c1: 0, r2: 3, c2: 0 })).toEqual([[1], [2], [3], [null]]);
    expect([get(wb, 'D1'), get(wb, 'E1')]).toEqual([6, 3]);
    set(wb, { C1: 5 }); expect([get(wb, 'A5'), get(wb, 'D1')]).toEqual([5, 15]);
    set(wb, { C1: 2 }); expect([get(wb, 'A3'), get(wb, 'D1'), get(wb, 'E1')]).toEqual([null, 3, 0]);
    set(wb, { A2: 'x' }); expect([get(wb, 'A1'), get(wb, 'D1')]).toEqual(['#SPILL!', '#REF!']);
    set(wb, { A2: null }); expect([get(wb, 'A1'), get(wb, 'A2'), get(wb, 'D1')]).toEqual([1, 2, 3]);
    set(wb, { A2: 'x' }); wb.undo(); expect([get(wb, 'A1'), get(wb, 'A2')]).toEqual([1, 2]);
  });
});
describe('structure', () => {
  it('insert and delete rows rewrite references', () => {
    const wb = book({ A1: 1, A2: 2, A3: 3, B1: '=SUM(A1:A3)', B2: '=A2', B3: '=$A$3+A1', C5: '=B3' }); const s = wb.sheets[0];
    wb.transact('ins', () => wb.spliceAxis(s, 'row', 1, 2));
    expect([formula(wb, 'B1'), formula(wb, 'B4'), formula(wb, 'B5'), formula(wb, 'C7')]).toEqual(['=SUM(A1:A5)', '=A4', '=$A$5+A1', '=B5']);
    expect(get(wb, 'B1')).toBe(6);
    wb.undo(); expect([formula(wb, 'B1'), formula(wb, 'B3'), get(wb, 'C5')]).toEqual(['=SUM(A1:A3)', '=$A$3+A1', 4]);
    wb.transact('del', () => wb.spliceAxis(s, 'row', 1, -1));
    expect([formula(wb, 'B1'), formula(wb, 'B2'), get(wb, 'B1')]).toEqual(['=SUM(A1:A2)', '=$A$2+A1', 4]);
    wb.transact('del', () => wb.spliceAxis(s, 'row', 0, -1));
    expect([formula(wb, 'B1'), get(wb, 'B1')]).toEqual(['=$A$1+#REF!', '#REF!']);
    wb.undo(); wb.undo(); expect([formula(wb, 'B2'), get(wb, 'B1'), get(wb, 'C5')]).toEqual(['=A2', 6, 4]);
  });
  it('insert columns and sheets', () => {
    const wb = book({ A1: 1, B1: 2, C1: '=A1+B1' }); const s = wb.sheets[0];
    const s2 = wb.addSheet('My Data');
    set(wb, { A1: "=Sheet1!C1*2", A2: "=SUM(Sheet1!A1:B1)" }, s2);
    wb.transact('ins', () => wb.spliceAxis(s, 'col', 1, 1));
    expect([formula(wb, 'D1'), formula(wb, 'A1', s2), formula(wb, 'A2', s2)]).toEqual(['=A1+C1', '=Sheet1!D1*2', '=SUM(Sheet1!A1:C1)']);
    wb.renameSheet(s, "Bob's"); expect(formula(wb, 'A1', s2)).toBe("='Bob''s'!D1*2");
    wb.removeSheet(s); expect([formula(wb, 'A1', s2), get(wb, 'A1', s2)]).toEqual(['=#REF!*2', '#REF!']);
    wb.undo(); expect(get(wb, 'A1', s2)).toBe(6);
  });
  it('names and structured references', () => {
    const wb = book({ A1: 'Item', B1: 'Price', C1: 'Qty', A2: 'x', B2: 2, C2: 3, A3: 'y', B3: 5, C3: 4, D2: '=[@Price]*[@Qty]' }); const s = wb.sheets[0];
    wb.transact('t', () => {
      wb.setMeta(s, 'tables', [{ id: '1', name: 'Sales', ref: { r1: 0, c1: 0, r2: 2, c2: 3 }, header: true, totals: false, columns: ['Item', 'Price', 'Qty', 'Total'].map((name) => ({ id: name, name })) }]);
      wb.setWb('names', [{ name: 'Tax', ref: '0.5' }, { name: 'Dbl', ref: 'LAMBDA(x,x*2)' }]);
    });
    set(wb, { F1: '=SUM(Sales[Price])', F2: '=SUM(Sales[[Price]:[Qty]])*Tax', F3: '=Dbl(4)', F4: '=Sales[[#Headers],[Qty]]' });
    expect([get(wb, 'D2'), get(wb, 'F1'), get(wb, 'F2'), get(wb, 'F3'), get(wb, 'F4')]).toEqual([6, 7, 7, 8, 'Qty']);
    set(wb, { B3: 10 }); expect(get(wb, 'F1')).toBe(12);
  });
});
