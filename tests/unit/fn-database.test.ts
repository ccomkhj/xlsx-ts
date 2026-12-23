import { describe, it } from 'vitest';
import { book, ev } from './helpers.js';
import { near } from './near.js';

describe('database functions', () => {
  const rows = ['Tree,Height,Age,Yield,Profit', 'Apple,18,20,14,105', 'Pear,12,12,10,96', 'Cherry,13,14,9,105', 'Apple,14,15,10,75', 'Pear,9,8,8,77', 'Apple,8,9,6,45'];
  const cells: Record<string, string | number> = { G1: 'Tree', H1: 'Height', I1: 'Height', G2: '="=Apple"', H2: '>10', I2: '<16', G3: '="=Pear"', K1: 'tree', K2: 'App', L1: 'Tree', L2: 'Fig', M2: '=B2>C2', M1: 'taller', N1: 'Yield', O1: 'Tree', O2: 'Cherry' };
  rows.forEach((r, i) => r.split(',').forEach((v, j) => { cells['ABCDE'[j] + (i + 1)] = i && j ? +v : v; }));
  const wb = book(cells);
  it.each([
    ['=DCOUNT(A1:E7,"Age",G1:I2)', 1], ['=DCOUNTA(A1:E7,"Profit",G1:I2)', 1], ['=DMAX(A1:E7,"Profit",G1:G3)', 105], ['=DMIN(A1:E7,"Profit",G1:H2)', 75], ['=DSUM(A1:E7,"Profit",G1:G2)', 225], ['=DSUM(A1:E7,"Profit",G1:I2)', 75], ['=DPRODUCT(A1:E7,"Yield",G1:I3)', 800], ['=DAVERAGE(A1:E7,"Yield",G1:H2)', 12], ['=DAVERAGE(A1:E7,3,A1:E7)', 13],
    ['=DSTDEV(A1:E7,"Yield",G1:G3)', 2.96647939483827], ['=DSTDEVP(A1:E7,"Yield",G1:G3)', 2.65329983228432], ['=DVAR(A1:E7,"Yield",G1:G3)', 8.8], ['=DVARP(A1:E7,"Yield",G1:G3)', 7.04],
    ['=DGET(A1:E7,"Yield",O1:O2)', 9], ['=DGET(A1:E7,"Yield",G1:G2)', '#NUM!'], ['=DGET(A1:E7,"Yield",L1:L2)', '#VALUE!'], ['=DSUM(A1:E7,"Nope",G1:G2)', '#VALUE!'], ['=DCOUNT(A1:E7,,G1:G2)', 3], ['=DSUM(A1:E7,"Profit",N1:N2)', 503],
    ['=DSUM(A1:E7,"Profit",K1:K2)', 225], ['=DSUM(A1:E7,"Profit",M1:M2)', 77], ['=DMAX(A1:E7,"Profit",L1:L2)', 0], ['=DAVERAGE(A1:E7,"Profit",L1:L2)', '#DIV/0!'],
  ])('%s', (f, v) => near(ev(f as string, wb), v));
});
