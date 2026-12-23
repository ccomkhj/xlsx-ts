import { describe, expect, it } from 'vitest';
import { Workbook } from '../../src/core/workbook.js';
import { book, ev, get, set } from './helpers.js';
const cases = (l: [string, unknown][], wb?: Workbook) => it.each(l)('%s', (f, v) => { for (let i = 0; i < 3; i++) expect(ev(f, wb)).toEqual(v); }); // repeats switch to the indexed search
describe('MATCH, VLOOKUP, HLOOKUP, LOOKUP', () => {
  const wb = book({ A1: 'Axles', B1: 'Bearings', C1: 'Bolts', A2: 4, B2: 4, C2: 9, A3: 5, B3: 7, C3: 10, A4: 6, B4: 8, C4: 11, E1: 25, E2: 38, E3: 40, E4: 41, F1: 'red', F2: 'orange', F3: 'yellow', F4: 'green', G1: 'a*c', G2: 'abc', G3: 'a?c', G4: 'ABD' });
  cases([
    ['=MATCH(39,E1:E4,1)', 2], ['=MATCH(41,E1:E4,0)', 4], ['=MATCH(40,E1:E4,-1)', '#N/A'], ['=MATCH(1,E1:E4)', '#N/A'], ['=MATCH(99,E1:E4)', 4], ['=MATCH("ORANGE",F1:F4,0)', 2], ['=MATCH("*low",F1:F4,0)', 3], ['=MATCH("a~*c",G1:G4,0)', 1], ['=MATCH("a~?c",G1:G4,0)', 3], ['=MATCH("a?d",G1:G4,0)', 4], ['=MATCH(1,A1:B2,0)', '#N/A'],
    ['=MATCH(3,{1,2,2,3,3,4})', 5], ['=MATCH(0,{3,2,2},-1)', 3], ['=MATCH(4,{5,4,3},-1)', 2], ['=MATCH(3.5,{5,4,3},-1)', 2], ['=MATCH("b",{"a","b","c"})', 2], ['=MATCH(2,{1,"x",3,#N/A,5})', 1], ['=MATCH(0.3,{0.3,1},0)', 1], ['=MATCH(TRUE,{1,"TRUE",TRUE},0)', 3], ['=MATCH("5",{5},0)', '#N/A'], ['=MATCH({2;9},{1,2,3},0)', [[2], ['#N/A']]], ['=MATCH(1,E:E,0)', '#N/A'], ['=MATCH(41,E:E,0)', 4], ['=MATCH(41,E:E)', 4],
    ['=HLOOKUP("Axles",A1:C4,2,TRUE)', 4], ['=HLOOKUP("Bearings",A1:C4,3,FALSE)', 7], ['=HLOOKUP("B",A1:C4,3,TRUE)', 5], ['=HLOOKUP("Bolts",A1:C4,4)', 11], ['=HLOOKUP(3,{1,2,3;"a","b","c";"d","e","f"},2,TRUE)', 'c'],
    ['=VLOOKUP(40,E1:F4,2,FALSE)', 'yellow'], ['=VLOOKUP(39,E1:F4,2)', 'orange'], ['=VLOOKUP(39,E1:F4,2,FALSE)', '#N/A'], ['=VLOOKUP(40,E1:F4,3,FALSE)', '#REF!'], ['=VLOOKUP(40,E1:F4,0,FALSE)', '#VALUE!'], ['=VLOOKUP(40,E1:F4,{1,2},FALSE)', [[40, 'yellow']]], ['=VLOOKUP(40,E:F,2,)', 'yellow'], ['=VLOOKUP("a*",G1:G4,1,0)', 'a*c'], ['=VLOOKUP(1,#REF!,1)', '#REF!'],
    ['=LOOKUP(38,E1:E4,F1:F4)', 'orange'], ['=LOOKUP(39.5,E1:E4,F1:F4)', 'orange'], ['=LOOKUP(0,E1:E4,F1:F4)', '#N/A'], ['=LOOKUP("C",{"a","b","c","d";1,2,3,4})', 3], ['=LOOKUP("bump",{"a",1;"b",2;"c",3})', 2], ['=LOOKUP(2,1/(A1:A9<>""),A1:A9)', 6], ['=LOOKUP(9.99E+307,A:A)', 6], ['=LOOKUP("zzz",A:A)', 'Axles'],
  ], wb);
  it('looks up blank cells as zero and never matches blanks', () => { const w = book({ A2: 0, A3: 3 }); expect(ev('=MATCH(B1,A1:A3,0)', w)).toBe(2); expect(ev('=XMATCH(B1,A1:A3)', w)).toBe(1); });
});
describe('XLOOKUP and XMATCH', () => {
  const wb = book({ A1: 'China', B1: 'CN', C1: 86, A2: 'India', B2: 'IN', C2: 91, A3: 'United States', B3: 'US', C3: 1, A4: 'India', B4: 'I2', C4: 7, E1: 10, E2: 30, E3: 20, E4: 20 });
  cases([
    ['=XLOOKUP("India",A1:A4,C1:C4)', 91], ['=XLOOKUP("India",A1:A4,C1:C4,,0,-1)', 7], ['=XLOOKUP("India",A1:A4,B1:C4)', [['IN', 91]]], ['=XLOOKUP("Peru",A1:A4,C1:C4)', '#N/A'], ['=XLOOKUP("Peru",A1:A4,C1:C4,"none")', 'none'], ['=XLOOKUP("U*",A1:A4,B1:B4,,2)', 'US'], ['=XLOOKUP("^U.*s$",A1:A4,B1:B4,,3)', 'US'],
    ['=XLOOKUP(15,E1:E4,E1:E4,,-1)', 10], ['=XLOOKUP(15,E1:E4,E1:E4,,1)', 20], ['=XMATCH(15,E1:E4,1)', 3], ['=XMATCH(15,E1:E4,1,-1)', 4], ['=XMATCH(25,E1:E4,-1)', 3], ['=XMATCH(5,E1:E4,-1)', '#N/A'], ['=XMATCH(99,E1:E4,1)', '#N/A'],
    ['=XMATCH(3,{1,3,3,5},0,2)', 2], ['=XMATCH(4,{1,3,5},-1,2)', 2], ['=XMATCH(4,{1,3,5},1,2)', 3], ['=XMATCH(4,{5,3,1},-1,-2)', 2], ['=XMATCH(4,{5,3,1},1,-2)', 1], ['=XMATCH(4,{5,3,1},0,-2)', '#N/A'], ['=XMATCH(3,{5,3,1},0,-2)', 2], ['=XMATCH(9,{5,3,1},1,-2)', '#N/A'], ['=XMATCH(0,{3,2,2},1)', 2],
    ['=XLOOKUP(2,{1,2,3},{1,2,3;4,5,6})', [[2], [5]]], ['=XLOOKUP({"China";"Peru"},A1:A4,C1:C4,0)', [[86], [0]]], ['=XLOOKUP(1,{1,2},{1;2})', '#VALUE!'], ['=XMATCH(1,E1:E4,5)', '#VALUE!'], ['=XMATCH(1,A1:B2)', '#VALUE!'], ['=XMATCH("a*",{"a*","ab"})', 1],
    ['=SUM(XLOOKUP(10,E1:E4,E1:E4):XLOOKUP(20,E1:E4,E1:E4))', 60], ['=ISREF(XLOOKUP(10,E1:E4,E1:E4))', true], ['=XLOOKUP("India",A:A,C:C)', 91],
  ], wb);
});
describe('references', () => {
  const wb = book({ A1: 1, B1: 2, C1: 3, A2: 4, B2: 5, C2: 6, A3: 7, B3: 8, C3: 9, D1: '=A1+1', E1: 'B2', E2: 'R1C1' });
  const s2 = wb.addSheet('My Data'); set(wb, { A1: 100, A2: 200 }, s2);
  wb.transact('n', () => wb.setWb('names', [{ name: 'Block', ref: 'Sheet1!$A$1:$B$2' }]));
  cases([
    ['=INDEX(A1:C3,2,3)', 6], ['=SUM(INDEX(A1:C3,0,2))', 15], ['=SUM(INDEX(A1:C3,2,0))', 15], ['=SUM(A1:INDEX(A1:C3,2,2))', 12], ['=INDEX(A1:C1,2)', 2], ['=INDEX(A1:A3,2)', 4], ['=INDEX(A1:C3,4,1)', '#REF!'], ['=INDEX(A1:C3,-1,1)', '#VALUE!'], ['=INDEX({1,2;3,4},2,2)', 4], ['=INDEX({1,2;3,4},0,2)', [[2], [4]]], ['=INDEX((A1:A2,C1:C3),3,1,2)', 9], ['=INDEX(A1:A3,{1;3})', [[1], [7]]], ['=INDEX(A1:C3,2)', [[4, 5, 6]]], ['=ISREF(INDEX(A1:C3,1,1))', true], ['=INDEX(A:C,3,2)', 8],
    ['=OFFSET(A1,1,1)', 5], ['=SUM(OFFSET(A1,0,0,3,3))', 45], ['=SUM(OFFSET(C3,0,0,-2,-2))', 28], ['=OFFSET(A1,-1,0)', '#REF!'], ['=OFFSET(A1,0,0,0,1)', '#REF!'], ['=SUM(OFFSET(A1:B2,1,1))', 28], ['=SUM(OFFSET(A1,1,,,3))', 15],
    ['=INDIRECT("B2")', 5], ['=INDIRECT(E1)', 5], ['=SUM(INDIRECT("A1:B2"))', 12], ['=INDIRECT("\'My Data\'!A2")', 200], ['=SUM(INDIRECT("Block"))', 12], ['=INDIRECT("R2C3",FALSE)', 6], ['=SUM(INDIRECT("\'My Data\'!R1C1:R2C1",FALSE))', 300], ['=INDIRECT(E2,0)', 1], ['=SUM(INDIRECT("C2",FALSE))', 15], ['=INDIRECT("")', '#REF!'], ['=INDIRECT("nope")', '#REF!'], ['=INDIRECT("1+1")', '#REF!'], ['=INDIRECT("Nope!A1")', '#REF!'], ['=SUM(INDIRECT("A"&1):C1)', 6], ['=SUM(INDIRECT("A:A"))', 12], ['=ROWS(INDIRECT("1:5"))', 5],
    ['=ROW()', 100], ['=COLUMN()', 26], ['=ROW(C10)', 10], ['=ROW(A2:B4)', [[2], [3], [4]]], ['=COLUMN(B1:D2)', [[2, 3, 4]]], ['=ROWS(A:A)', 1048576], ['=COLUMNS(1:1)', 16384], ['=ROWS({1,2,3;4,5,6})', 2], ['=COLUMNS(A1:C3)', 3], ['=SUM(ROW(INDIRECT("1:10")))', 55], ['=AREAS((A1:B2,C3,D4:E5))', 3], ['=AREAS(A1)', 1],
    ['=ADDRESS(2,3)', '$C$2'], ['=ADDRESS(2,3,2)', 'C$2'], ['=ADDRESS(2,3,2,FALSE)', 'R2C[3]'], ['=ADDRESS(2,3,1,FALSE,"[Book1]Sheet1")', "'[Book1]Sheet1'!R2C3"], ['=ADDRESS(2,3,1,FALSE,"EXCEL SHEET")', "'EXCEL SHEET'!R2C3"], ['=ADDRESS(1,1,4,,"Data")', 'Data!A1'], ['=ADDRESS(0,1)', '#VALUE!'], ['=ADDRESS(1,1,5)', '#VALUE!'],
    ['=TRANSPOSE(A1:C2)', [[1, 4], [2, 5], [3, 6]]], ['=FORMULATEXT(D1)', '=A1+1'], ['=FORMULATEXT(A1)', '#N/A'], ['=FORMULATEXT(1)', '#VALUE!'], ['=HYPERLINK("https://a.b","go")', 'go'], ['=HYPERLINK("https://a.b")', 'https://a.b'], ['=IMAGE("https://a.b/x.png","alt")', 'https://a.b/x.png'], ['=IMAGE("https://a.b/x.png","alt",3)', '#VALUE!'],
  ], wb);
  it('structured references through INDIRECT', () => {
    const w = book({ A1: 'k', B1: 'v', A2: 'x', B2: 3, A3: 'y', B3: 4 });
    w.transact('t', () => w.setMeta(w.sheets[0], 'tables', [{ id: '1', name: 'T', ref: { r1: 0, c1: 0, r2: 2, c2: 1 }, header: true, totals: false, columns: [{ id: 'a', name: 'k' }, { id: 'b', name: 'v' }] }]));
    expect(ev('=SUM(INDIRECT("T[v]"))', w)).toBe(7);
  });
  it('recalculates through indirect references', () => { const w = book({ A1: 1, B1: '=INDIRECT("A1")*2', C1: '=OFFSET(A1,0,0)+1' }); set(w, { A1: 5 }); expect([get(w, 'B1'), get(w, 'C1')]).toEqual([10, 6]); });
});
describe('indexing', () => {
  it('sees edits between evaluations without formulas in the sheet', () => {
    const w = book({ A1: 1, A2: 2 }); for (let i = 0; i < 3; i++) expect(ev('=MATCH(2,A1:A2,0)', w)).toBe(2);
    set(w, { A1: 2 }); expect(ev('=MATCH(2,A1:A2,0)', w)).toBe(1);
  });
  it('100k exact lookups in 100k rows stay fast', () => {
    const w = new Workbook(), s = w.sheets[0], N = 100000;
    const t = performance.now();
    w.transact('x', () => {
      for (let r = 0; r < N; r++) { w.putCell(s, r, 0, { v: 'k' + r, s: 0 }); w.putCell(s, r, 1, { v: r, s: 0 }); w.putCell(s, r, 2, { v: 'K' + (N - 1 - r), s: 0 }); }
      const f = w.compile(`VLOOKUP(C1,A$1:B$${N},2,FALSE)`, 0, 3), g = w.compile(`XLOOKUP(C1,A:A,B:B,0,-1)`, 0, 4), h = w.compile(`MATCH(B1+0.5,B$1:B$${N})`, 0, 5);
      for (let r = 0; r < N; r++) { w.putCell(s, r, 3, { v: null, f, s: 0 }); w.putCell(s, r, 4, { v: null, f: g, s: 0 }); w.putCell(s, r, 5, { v: null, f: h, s: 0 }); }
    });
    expect([s.value(0, 3), s.value(N - 1, 3), s.value(5, 4), s.value(77, 5)]).toEqual([N - 1, 0, N - 6, 78]);
    expect(performance.now() - t).toBeLessThan(8000);
  }, 30000);
});
describe('LINKLOOKUP', () => {
  const wb = book({ A1: 'Apple', B1: 3, C1: 'red', A2: 'Pear', B2: 5, C2: 'green', A3: 'Smith, J.', B3: 7, C3: 'red', A4: 12, B4: 1, C4: true });
  cases([
    ['=LINKLOOKUP("pear",A1:A4,B1:B4)', 5], ['=LINKLOOKUP("Apple, Pear",A1:A4,B1:B4)', '3, 5'], ['=LINKLOOKUP("Apple, Smith, J., Pear",A1:A4,B1:B4,"SUM")', 15], ['=LINKLOOKUP("Apple, Pear",A1:A4,B1:B4,"AVERAGE")', 4], ['=LINKLOOKUP("Apple, Smith, J.",A1:A4,C1:C4,"UNIQUE")', 'red'], ['=LINKLOOKUP("Apple, Pear, Nope",A1:A4,B1:B4,"COUNT")', 2], ['=LINKLOOKUP("",A1:A4,B1:B4,"SUM")', 0], ['=LINKLOOKUP("",A1:A4,B1:B4)', ''], ['=LINKLOOKUP("12",A1:A4,C1:C4,"AND")', true], ['=LINKLOOKUP("Apple",A1:A4,B1:B4,"MAX")', 3], ['=LINKLOOKUP("Apple",A1:A4,B1:B4,"BAD")', '#VALUE!'],
  ], wb);
});
describe('GETPIVOTDATA', () => {
  const wb = book({ A1: 'Region', B1: 'Year', C1: 'Sales', A2: 'East', B2: 2020, C2: 10, A3: 'West', B3: 2020, C3: 20, A4: 'East', B4: 2021, C4: 5 });
  wb.transact('p', () => wb.setMeta(wb.sheets[0], 'pivots', [{ id: 'p', name: 'P', source: 'Sheet1!A1:C4', r: 9, c: 0, rows: [{ field: 'Region' }], cols: [{ field: 'Year' }], values: [{ field: 'Sales', agg: 'sum' }], filters: [], extent: { r1: 9, c1: 0, r2: 13, c2: 3 } }]));
  cases([['=GETPIVOTDATA("Sales",A10)', 35], ['=GETPIVOTDATA("Sum of Sales",B11,"Region","east")', 15], ['=GETPIVOTDATA("Sales",A10,"Region","East","Year",2021)', 5], ['=GETPIVOTDATA("Sales",A10,"Region","North")', '#REF!'], ['=GETPIVOTDATA("Sales",A1)', '#REF!']], wb);
});
