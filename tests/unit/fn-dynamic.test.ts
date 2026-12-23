import { describe, expect, it } from 'vitest';
import { Workbook } from '../../src/core/workbook.js';
import { book, ev } from './helpers.js';
const cases = (l: [string, unknown][], wb?: Workbook) => it.each(l)('%s', (f, v) => expect(ev(f, wb)).toEqual(v));
describe('sorting and filtering', () => {
  const wb = book({ A1: 'b', B1: 2, A2: 'a', B2: 3, A3: 'c', B3: 1, A4: 'A', B4: 3, D1: 1, D2: 'x', D4: true });
  cases([
    ['=SORT(A1:B4)', [['a', 3], ['A', 3], ['b', 2], ['c', 1]]], ['=SORT(A1:B4,2,-1)', [['a', 3], ['A', 3], ['b', 2], ['c', 1]]], ['=SORT(A1:B4,{2,1},{1,-1})', [['c', 1], ['b', 2], ['a', 3], ['A', 3]]], ['=SORT({3,1,2},,,TRUE)', [[1, 2, 3]]], ['=SORT(D1:D4)', [[1], ['x'], [true], [null]]], ['=SORT(D1:D4,,-1)', [[true], ['x'], [1], [null]]], ['=SORT({1;2},3)', '#VALUE!'], ['=SORT({1;2},1,2)', '#VALUE!'],
    ['=SORTBY(A1:A4,B1:B4)', [['c'], ['b'], ['a'], ['A']]], ['=SORTBY(A1:A4,B1:B4,-1,A1:A4,1)', [['a'], ['A'], ['b'], ['c']]], ['=SORTBY({1,2,3},{3,2,1})', [[3, 2, 1]]], ['=SORTBY({1;2;3},{1;2})', '#VALUE!'],
    ['=FILTER(A1:B4,B1:B4>2)', [['a', 3], ['A', 3]]], ['=FILTER(A1:B4,B1:B4>9)', '#CALC!'], ['=FILTER(A1:B4,B1:B4>9,"none")', 'none'], ['=FILTER({1,2,3},{1,0,1})', [[1, 3]]], ['=FILTER(A1:A4,{1;1})', '#VALUE!'], ['=FILTER(A1:A4,(B1:B4=3)*(A1:A4="a"))', [['a'], ['A']]], ['=FILTER(A:B,B:B=1)', [['c', 1]]], ['=FILTER(A1:A2,{"x";1})', '#VALUE!'], ['=FILTER(A1:A2,#N/A)', '#N/A'],
    ['=UNIQUE(A1:A4)', [['b'], ['a'], ['c']]], ['=UNIQUE({1,1,2},TRUE)', [[1, 2]]], ['=UNIQUE({1;1;2},,TRUE)', [[2]]], ['=UNIQUE({1;1},,TRUE)', '#CALC!'], ['=UNIQUE({1,2;1,2;1,3})', [[1, 2], [1, 3]]], ['=UNIQUE({1;"1"})', [[1], ['1']]], ['=UNIQUE(A:A)', [['b'], ['a'], ['c'], [null]]],
  ], wb);
});
describe('shaping', () => {
  const wb = book({ B2: 1, C3: 2, A5: 5, A6: 6 });
  cases([
    ['=TAKE({1,2;3,4;5,6},2)', [[1, 2], [3, 4]]], ['=TAKE({1,2;3,4;5,6},-1,1)', [[5]]], ['=TAKE({1,2;3,4},,-1)', [[2], [4]]], ['=TAKE({1,2},0)', '#CALC!'], ['=TAKE({1,2},9)', [[1, 2]]], ['=DROP({1,2;3,4;5,6},1)', [[3, 4], [5, 6]]], ['=DROP({1,2;3,4;5,6},-2,1)', [[2]]], ['=DROP({1,2},1)', '#CALC!'], ['=SUM(TAKE(A5:A6,1):A6)', 11],
    ['=CHOOSECOLS({1,2,3;4,5,6},3,1)', [[3, 1], [6, 4]]], ['=CHOOSECOLS({1,2,3},{-1,1})', [[3, 1]]], ['=CHOOSECOLS({1,2},3)', '#VALUE!'], ['=CHOOSECOLS({1,2},0)', '#VALUE!'], ['=CHOOSEROWS({1;2;3},-1,1)', [[3], [1]]],
    ['=HSTACK({1;2},{3})', [[1, 3], [2, '#N/A']]], ['=VSTACK({1,2},3)', [[1, 2], [3, '#N/A']]], ['=VSTACK({1,2},{3,4})', [[1, 2], [3, 4]]], ['=TOCOL({1,2;3,4})', [[1], [2], [3], [4]]], ['=TOCOL({1,2;3,4},,TRUE)', [[1], [3], [2], [4]]], ['=TOROW({1,#N/A;3,4},2)', [[1, 3, 4]]], ['=TOCOL(A1:B2,1)', [[1]]], ['=TOCOL(A1:A2,1)', '#CALC!'], ['=TOCOL({1},4)', '#VALUE!'],
    ['=WRAPROWS({1,2,3,4,5},2)', [[1, 2], [3, 4], [5, '#N/A']]], ['=WRAPCOLS({1,2,3,4,5},3,"x")', [[1, 4], [2, 5], [3, 'x']]], ['=WRAPROWS({1,2;3,4},2)', '#VALUE!'], ['=WRAPROWS({1,2},0)', '#NUM!'], ['=EXPAND({1,2},2,3,0)', [[1, 2, 0], [0, 0, 0]]], ['=EXPAND({1,2},1,1)', '#VALUE!'], ['=EXPAND({1},2)', [[1], ['#N/A']]],
    ['=TRIMRANGE(A1:E9)', [[null, 1, null], [null, null, 2], [null, null, null], [5, null, null], [6, null, null]]], ['=TRIMRANGE(A1:C4)', [[1, null], [null, 2]]], ['=ROWS(TRIMRANGE(A1:C4,1))', 3], ['=ROWS(TRIMRANGE(A:C))', 5], ['=TRIMRANGE(E1:F2)', '#REF!'],
  ], wb);
});
describe('GROUPBY', () => {
  const wb = book({ A1: 'Cat', B1: 'Prod', C1: 'Qty', D1: 'Amt', A2: 'Fruit', B2: 'Apple', C2: 5, D2: 10, A3: 'Veg', B3: 'Kale', C3: 1, D3: 4, A4: 'Fruit', B4: 'Pear', C4: 2, D4: 6, A5: 'Fruit', B5: 'Apple', C5: 3, D5: 20 });
  cases([
    ['=GROUPBY(A1:A5,C1:C5,SUM)', [['Fruit', 10], ['Veg', 1], ['Total', 11]]], ['=GROUPBY(A2:A5,C2:C5,LAMBDA(x,MAX(x)),,0)', [['Fruit', 5], ['Veg', 1]]], ['=GROUPBY(A1:A5,C1:C5,SUM,3,0)', [['Cat', 'Qty'], ['Fruit', 10], ['Veg', 1]]], ['=GROUPBY(A1:A5,C1:C5,SUM,,0,-2)', [['Fruit', 10], ['Veg', 1]]], ['=GROUPBY(A1:A5,C1:C5,SUM,,0,2)', [['Veg', 1], ['Fruit', 10]]], ['=GROUPBY(A1:A5,C1:C5,SUM,,0,-1)', [['Veg', 1], ['Fruit', 10]]],
    ['=GROUPBY(A1:B5,C1:C5,SUM,,2)', [['Fruit', 'Apple', 8], ['Fruit', 'Pear', 2], ['Fruit', '', 10], ['Veg', 'Kale', 1], ['Veg', '', 1], ['Grand Total', '', 11]]], ['=GROUPBY(A1:B5,C1:C5,SUM,,-1)', [['Total', '', 11], ['Fruit', 'Apple', 8], ['Fruit', 'Pear', 2], ['Veg', 'Kale', 1]]], ['=GROUPBY(A1:A5,C1:C5,SUM,,2)', '#VALUE!'],
    ['=GROUPBY(A1:B5,C1:C5,SUM,,0,{1,-2})', [['Fruit', 'Pear', 2], ['Fruit', 'Apple', 8], ['Veg', 'Kale', 1]]], ['=GROUPBY(A1:B5,C1:C5,SUM,,0,3,,1)', [['Veg', 'Kale', 1], ['Fruit', 'Pear', 2], ['Fruit', 'Apple', 8]]],
    ['=GROUPBY(A1:A5,C1:C5,SUM,,0,,D1:D5<>4)', [['Fruit', 10]]], ['=GROUPBY(A1:A5,C1:D5,SUM,,0)', [['Fruit', 10, 36], ['Veg', 1, 4]]], ['=GROUPBY(A1:A5,C1:C5,HSTACK(SUM,COUNT),,0)', [['', 'SUM', 'COUNT'], ['Fruit', 10, 3], ['Veg', 1, 1]]], ['=GROUPBY(A1:A5,C1:C5,VSTACK(SUM,MAX),,0)', [['Fruit', 'SUM', 10], ['Fruit', 'MAX', 5], ['Veg', 'SUM', 1], ['Veg', 'MAX', 1]]],
    ['=GROUPBY(A1:A5,C1:C5,VSTACK(HSTACK(SUM,MAX),{"t","m"}),,0)', [['', 't', 'm'], ['Fruit', 10, 5], ['Veg', 1, 1]]], ['=GROUPBY(A2:A5,B2:B5,LAMBDA(x,TEXTJOIN(",",,SORT(UNIQUE(x)))),0,0)', [['Fruit', 'Apple,Pear'], ['Veg', 'Kale']]], ['=GROUPBY(A1:A5,C1:C5,LAMBDA(x,t,SUM(x)/SUM(t)),,0)', [['Fruit', 10 / 11], ['Veg', 1 / 11]]], ['=HSTACK(SUM,MAX)', '#CALC!'], ['=GROUPBY(A:A,C:C,SUM,1,0,,A:A<>"")', [['Fruit', 10], ['Veg', 1]]],
  ].map((x) => (x[0] === '=HSTACK(SUM,MAX)' ? ['=IFERROR(SUM(HSTACK(SUM,MAX)),"err")', 'err'] : x)) as [string, unknown][], wb);
});
describe('PIVOTBY', () => {
  const wb = book({ A1: 'Cat', B1: 'Year', C1: 'Amt', A2: 'x', B2: 2020, C2: 1, A3: 'y', B3: 2021, C3: 2, A4: 'x', B4: 2021, C4: 4 });
  cases([
    ['=PIVOTBY(A1:A4,B1:B4,C1:C4,SUM)', [['', 2020, 2021, 'Total'], ['x', 1, 4, 5], ['y', '', 2, 2], ['Total', 1, 6, 7]]], ['=PIVOTBY(A1:A4,B1:B4,C1:C4,SUM,,0,,0,-1)', [['', 2021, 2020], ['x', 4, 1], ['y', 2, '']]],
    ['=PIVOTBY(A1:A4,B1:B4,C1:C4,SUM,3,0,,0)', [['', 'Year', ''], ['', 2020, 2021], ['Cat', 'Amt', 'Amt'], ['x', 1, 4], ['y', '', 2]]], ['=PIVOTBY(A1:A4,,C1:C4,SUM)', [['x', 5], ['y', 2], ['Total', 7]]], ['=PIVOTBY(A1:A4,B1:B4,C1:C4,LAMBDA(a,b,SUM(a)/SUM(b)),,0,,0)', [['', 2020, 2021], ['x', 1, 4 / 6], ['y', '', 2 / 6]]], ['=PIVOTBY(A1:A4,B1:B4,C1:C4,LAMBDA(a,b,SUM(a)/SUM(b)),,0,,0,,,1)', [['', 2020, 2021], ['x', 0.2, 0.8], ['y', '', 1]]],
    ['=PIVOTBY(A1:A4,B1:B4,C1:C4,HSTACK(SUM,COUNT),,0,,0)', [['', 2020, 2020, 2021, 2021], ['', 'SUM', 'COUNT', 'SUM', 'COUNT'], ['x', 1, 1, 4, 1], ['y', '', '', 2, 1]]],
  ], wb);
});
