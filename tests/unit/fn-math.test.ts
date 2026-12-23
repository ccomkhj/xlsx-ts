import { describe, expect, it } from 'vitest';
import { book, ev, get, set } from './helpers.js';
import { near } from './near.js';

describe('math functions', () => {
  it.each([
    ['=ACOT(2)', 0.463647609000806], ['=ACOTH(6)', 0.168236118310606], ['=ACOT(-1)', 2.35619449019234], ['=ATAN2(-1,-1)', -2.35619449019234], ['=ATAN2(0,0)', '#DIV/0!'],
    ['=COT(30)', -0.156119952161659], ['=COTH(2)', 1.03731472072755], ['=CSC(15)', 1.53778056154080], ['=CSCH(1.5)', 0.469642440595225], ['=SEC(45)', 1.90359440740442], ['=SECH(45)', 5.72503716109828e-20],
    ['=SIN(134217728)', '#NUM!'], ['=LOG(8,2)', 3], ['=LOG(86,2.7182818)', 4.45434734288829], ['=LOG(5,1)', '#DIV/0!'], ['=LN(0)', '#NUM!'], ['=POWER(98.6,3.2)', 2401077.22206958], ['=SQRT(-16)', '#NUM!'], ['=SQRTPI(2)', 2.50662827463100],
    ['=DEGREES(PI())', 180], ['=RADIANS(270)', 4.71238898038469], ['=POWER(0,0)', '#NUM!'], ['=EXP(710)', '#NUM!'],
  ])('%s', (f, v) => near(ev(f as string), v));
  it.each([
    ['=ROUND(1.005,2)', 1.01], ['=ROUND(2.5,0)', 3], ['=ROUND(-2.5,0)', -3], ['=ROUND(2.15,1)', 2.2], ['=ROUND(-1.475,2)', -1.48], ['=ROUND(21.5,-1)', 20], ['=ROUND(626.3,-3)', 1000], ['=ROUND(-50.55,-2)', -100],
    ['=ROUND(1.1*1.15,3)', 1.265], ['=ROUND(4.35*100,0)', 435], ['=ROUND(1E+20,2)', 1e20], ['=ROUND(1E-20,2)', 0], ['=ROUNDUP(3.14159,3)', 3.142], ['=ROUNDUP(-3.14159,1)', -3.2], ['=ROUNDUP(31415.92654,-2)', 31500],
    ['=ROUNDDOWN(-3.14159,1)', -3.1], ['=ROUNDDOWN(4.35,2)', 4.35], ['=TRUNC(-8.9)', -8], ['=INT(-8.9)', -9], ['=EVEN(1.5)', 2], ['=EVEN(-1)', -2], ['=ODD(1.5)', 3], ['=ODD(0)', 1], ['=ODD(-2)', -3],
    ['=CEILING(2.5,1)', 3], ['=CEILING(-2.5,-2)', -4], ['=CEILING(-2.5,2)', -2], ['=CEILING(0.234,0.01)', 0.24], ['=CEILING(2.5,-2)', '#NUM!'], ['=CEILING(4.2,0.1)', 4.2],
    ['=FLOOR(3.7,2)', 2], ['=FLOOR(-2.5,-2)', -2], ['=FLOOR(2.5,-2)', '#NUM!'], ['=FLOOR(1.58,0.1)', 1.5], ['=FLOOR(1,0)', '#DIV/0!'],
    ['=CEILING.MATH(24.3,5)', 25], ['=CEILING.MATH(-8.1,2)', -8], ['=CEILING.MATH(-5.5,2,-1)', -6], ['=FLOOR.MATH(24.3,5)', 20], ['=FLOOR.MATH(-8.1,2)', -10], ['=FLOOR.MATH(-5.5,2,-1)', -4],
    ['=CEILING.PRECISE(-4.3)', -4], ['=ISO.CEILING(4.3,-2)', 6], ['=FLOOR.PRECISE(-3.2,-1)', -4],
    ['=MROUND(10,3)', 9], ['=MROUND(1.3,0.2)', 1.4], ['=MROUND(5,-2)', '#NUM!'], ['=MROUND(6.05,0.1)', 6], ['=MROUND(7.05,0.1)', 7.1],
    ['=MOD(-3,2)', 1], ['=MOD(3,-2)', -1], ['=MOD(-3,-2)', -1], ['=MOD(1,0)', '#DIV/0!'], ['=MOD(5.5,2)', 1.5], ['=QUOTIENT(-10,3)', -3], ['=SIGN(-0.1)', -1],
  ])('%s', (f, v) => near(ev(f as string), v));
  it.each([
    ['=COMBIN(8,2)', 28], ['=COMBIN(100,50)', 1.0089134454556419e29], ['=COMBINA(4,3)', 20], ['=COMBINA(10,3)', 220], ['=FACT(5)', 120], ['=FACT(1.9)', 1], ['=FACT(-1)', '#NUM!'], ['=FACT(170)', 7.257415615307994e306], ['=FACTDOUBLE(7)', 105],
    ['=GCD(24,36)', 12], ['=GCD(5,0)', 5], ['=GCD(TRUE,2)', '#VALUE!'], ['=LCM(24,36)', 72], ['=MULTINOMIAL(2,3,4)', 1260], ['=BASE(7,2)', '111'], ['=BASE(100,16)', '64'], ['=BASE(15,2,10)', '0000001111'], ['=DECIMAL("FF",16)', 255], ['=DECIMAL("zap",36)', 45745],
    ['=ARABIC("LVII")', 57], ['=ARABIC("mcmxii")', 1912], ['=ARABIC("-MMXI")', -2011], ['=ROMAN(499,0)', 'CDXCIX'], ['=ROMAN(499,1)', 'LDVLIV'], ['=ROMAN(499,2)', 'XDIX'], ['=ROMAN(499,3)', 'VDIV'], ['=ROMAN(499,4)', 'ID'], ['=ROMAN(4000)', '#VALUE!'],
    ['=SUMSQ(3,4)', 25], ['=PRODUCT(5,15,30)', 2250], ['=SERIESSUM(PI()/4,0,2,{1,-0.5,0.041666666666666664,-0.001388888888888889})', 0.707103214822846],
    ['=SUMX2MY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})', -55], ['=SUMX2PY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})', 521], ['=SUMXMY2({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})', 79], ['=SUMX2MY2({1,2},{1,2,3})', '#N/A'],
    ['=SUMPRODUCT({3,4;8,6;1,9},{2,7;6,7;5,3})', 156], ['=SUMPRODUCT({1,2},{1;2})', '#VALUE!'], ['=MDETERM({1,3,8,5;1,3,6,1;1,1,1,0;7,3,10,2})', 88], ['=MDETERM({1,2,3;4,5,6;7,8,9})', 0], ['=MDETERM({1,2,3;4,5,6})', '#VALUE!'],
    ['=PERCENTOF({1,2},{1,2,3,4})', 0.3], ['=MINVERSE({1,2;2,4})', '#NUM!'], ['=MMULT({1,2},{1,2})', '#VALUE!'],
  ])('%s', (f, v) => near(ev(f as string), v));
  it('matrices', () => {
    near(ev('=MINVERSE({1,2,1;3,4,-1;0,2,0})'), [[0.25, 0.25, -0.75], [0, 0, 0.5], [0.75, -0.25, -0.25]]);
    near(ev('=MMULT({1,3;7,2},{2,0;0,2})'), [[2, 6], [14, 4]]);
    near(ev('=MUNIT(2)'), [[1, 0], [0, 1]]);
    near(ev('=ROUND({1.25,-1.25},1)'), [[1.3, -1.3]]);
  });
  it('random', () => {
    const v = ev('=RANDARRAY(20,3,5,9,TRUE)').flat();
    expect(v).toHaveLength(60);
    expect(v.every((x: number) => Number.isInteger(x) && x >= 5 && x <= 9)).toBe(true);
    expect(ev('=RANDBETWEEN(3,2)')).toBe('#NUM!');
    const r = ev('=RAND()'); expect(r >= 0 && r < 1).toBe(true);
  });
});

describe('conditional sums', () => {
  const wb = book({ A1: 100000, A2: 200000, A3: 300000, A4: 400000, B1: 7000, B2: 14000, B3: 21000, B4: 28000, C1: 250000, D1: 'x', D2: 'xyz', D4: '="x"', E1: 1, E2: 2, E3: '=NA()', E4: 4 });
  it.each([
    ['=SUMIF(A1:A4,">160000",B1:B4)', 63000], ['=SUMIF(A1:A4,">160000")', 900000], ['=SUMIF(A1:A4,300000,B1:B4)', 21000], ['=SUMIF(A1:A4,">"&C1,B1:B4)', 49000], ['=SUMIF(A1:A4,">160000",B1)', 63000],
    ['=SUMIF(D1:D4,"",B1:B4)', 21000], ['=SUMIF(D:D,"x*",B:B)', 49000], ['=SUMIF(D1:D4,"<>x",B1:B4)', 35000], ['=SUMIF(D1:D4,"x",E1:E4)', 5], ['=SUMIF(D1:D4,"",E1:E4)', '#N/A'], ['=SUMIF({1,2},1)', '#VALUE!'],
    ['=SUMIFS(B1:B4,D1:D4,"x",A1:A4,"<400000")', 7000], ['=SUMIFS(B1:B4,D1:D3,"x")', '#VALUE!'], ['=SUMIF(D1:D4,{"x","xyz"},B1:B4)', [[35000, 14000]]],
  ])('%s', (f, v) => near(ev(f as string, wb), v));
});

describe('SUBTOTAL and AGGREGATE', () => {
  const make = () => book({ A1: 1, A2: 2, A3: '=SUBTOTAL(9,A1:A2)', A4: 4, A5: 8, A6: '=AGGREGATE(9,0,A4:A5)', B1: 5, B2: '=1/0', B3: 3 });
  it('skips nested subtotals', () => {
    const wb = make();
    expect(ev('=SUBTOTAL(9,A1:A6)', wb)).toBe(15);
    expect(ev('=AGGREGATE(9,0,A1:A6)', wb)).toBe(15);
    expect(ev('=AGGREGATE(9,4,A1:A6)', wb)).toBe(30);
    expect(ev('=SUBTOTAL(3,A:A)', wb)).toBe(4);
  });
  it('skips filtered rows always and hidden rows for 101-111', () => {
    const wb = make(), s = wb.sheets[0];
    wb.transact('hide', () => { wb.putDim(s, 'row', 0, { hidden: true }); wb.putDim(s, 'row', 4, { filtered: true }); });
    expect(ev('=SUBTOTAL(9,A1:A6)', wb)).toBe(7);
    expect(ev('=SUBTOTAL(109,A1:A6)', wb)).toBe(6);
    expect(ev('=AGGREGATE(9,1,A1:A6)', wb)).toBe(6);
  });
  it('ignores errors and accepts arrays', () => {
    const wb = make();
    expect(ev('=AGGREGATE(9,6,B1:B3)', wb)).toBe(8);
    expect(ev('=AGGREGATE(9,4,B1:B3)', wb)).toBe('#DIV/0!');
    expect(ev('=AGGREGATE(15,6,B1:B3/(B1:B3<5),1)', wb)).toBe(3);
    expect(ev('=AGGREGATE(14,6,B1:B3,{1,2,3})', wb)).toEqual([[5, 3, '#NUM!']]);
    expect(ev('=SUBTOTAL(9,{1,2})', wb)).toBe('#VALUE!');
  });
});

describe('scale', () => {
  it('SUMIF, COUNTIF and friends over 50k rows are near linear', () => {
    const wb = book(), s = wb.sheets[0], N = 50000, t = Date.now();
    wb.transact('fill', () => {
      const f = ['SUMIF(A$1:A$50000,A1,B$1:B$50000)', 'COUNTIFS(A$1:A$50000,A1,B$1:B$50000,">0")', 'COUNTIF(B$1:B$50000,">"&B1)', 'RANK(B1,B$1:B$50000)', 'AVERAGEIF(C$1:C$50000,C1,B$1:B$50000)'].map((x, j) => wb.compile(x, 0, 3 + j));
      for (let r = 0; r < N; r++) {
        wb.putCell(s, r, 0, { v: (r * 7919) % 20000, s: 0 });
        wb.putCell(s, r, 1, { v: r, s: 0 });
        wb.putCell(s, r, 2, { v: 'cat' + (r % 10), s: 0 });
        f.forEach((x, j) => wb.putCell(s, r, 3 + j, { v: null, f: x, s: 0 }));
      }
    });
    expect(get(wb, 'D1')).toBe(0 + 20000 + 40000);
    expect(get(wb, 'E1')).toBe(2);
    expect(get(wb, 'E5')).toBe(3);
    expect(get(wb, 'F1')).toBe(49999);
    expect(get(wb, 'G50000')).toBe(1);
    expect(get(wb, 'H1')).toBe(24995);
    expect(Date.now() - t).toBeLessThan(15000);
  }, 60000);
  it('expanding ranges share one index', () => {
    const wb = book(), s = wb.sheets[0], f = wb.compile('COUNTIF(A$1:A1,A1)', 0, 1);
    wb.transact('fill', () => { for (let r = 0; r < 5000; r++) { wb.putCell(s, r, 0, { v: r % 1000, s: 0 }); wb.putCell(s, r, 1, { v: null, f, s: 0 }); } });
    expect(['B1', 'B1001', 'B4999'].map((c) => get(wb, c))).toEqual([1, 2, 5]);
  });
  it('indexes see edits', () => {
    const wb = book({ A1: 'a', A2: 'b', A3: 'a', B1: '=COUNTIF(A$1:A$3,A1)', B2: '=COUNTIF(A$1:A$3,A2)', B3: '=COUNTIF(A$1:A$3,A3)' });
    expect(['B1', 'B2', 'B3'].map((c) => get(wb, c))).toEqual([2, 1, 2]);
    set(wb, { A2: 'a' });
    expect(['B1', 'B2', 'B3'].map((c) => get(wb, c))).toEqual([3, 3, 3]);
  });
  it('expanding criteria ranges may hold the formulas they feed', () => {
    // running id: each row counts the ids above it
    const wb = book({ A1: 'x', ...Object.fromEntries(Array.from({ length: 30 }, (_, i) => [`A${i + 2}`, `=IF(COUNTIF(A$1:A${i + 1},"x")<5,"x","y")`])) });
    expect(ev('=COUNTIF(A1:A31,"x")', wb)).toBe(5);
  });
});
