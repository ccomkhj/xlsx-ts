import { describe, expect, it } from 'vitest';
import { csvToSheet, parseCsv, sheetToCsv, toCsv } from '../../src/core/io/csv.js';
import { fromJSON, toJSON } from '../../src/core/io/json.js';
import { Workbook } from '../../src/core/workbook.js';
import { put, R } from '../fixtures/rich.js';
import { book, get } from './helpers.js';

describe('csv', () => {
  it('parses RFC 4180', () => {
    expect(parseCsv('a,"b ""q"", x",c\r\n1,"two\r\nlines",\r\n')).toEqual([['a', 'b "q", x', 'c'], ['1', 'two\r\nlines', '']]);
    expect(parseCsv('')).toEqual([]); expect(parseCsv('a')).toEqual([['a']]); expect(parseCsv('a,\n')).toEqual([['a', '']]); expect(parseCsv('a\n\nb')).toEqual([['a'], [''], ['b']]);
    expect(parseCsv('\ufeffa\rb')).toEqual([['a'], ['b']]); expect(parseCsv('"open,1\n2')).toEqual([['open,1\n2']]); expect(parseCsv('a"b,"c"d')).toEqual([['a"b', 'cd']]);
  });
  it('detects the delimiter', () => {
    expect(parseCsv('a;b;c\n1,5;2,5;3,5')[1]).toEqual(['1,5', '2,5', '3,5']);
    expect(parseCsv('a\tb\n1, 2\t3')[1]).toEqual(['1, 2', '3']);
    expect(parseCsv('a|b\n1|2')[1]).toEqual(['1', '2']);
    expect(parseCsv('"x;y;z",b\n"p;q;r",d')[0]).toEqual(['x;y;z', 'b']);
    expect(parseCsv('sep=;\na;b')).toEqual([['a', 'b']]);
    expect(parseCsv('a;b', { delimiter: ',' })).toEqual([['a;b']]);
  });
  it('writes what it can read back', () => {
    const rows = [['a,b', 'q"q', ' pad ', 'x\ny', ''], ['', '', '', '', ''], ['1', 'é', '=x', ';', '\t']];
    for (const d of [',', ';', '\t', '|']) expect(parseCsv(toCsv(rows, { delimiter: d }), { delimiter: d })).toEqual(rows);
    expect(parseCsv(toCsv([[''], ['a'], ['']]))).toEqual([[''], ['a'], ['']]);
    expect(toCsv([['=1+1', -5, true, null]], { escapeFormulas: true, bom: true })).toBe("\ufeff'=1+1,-5,TRUE,");
  });
  it('types fields but leaves identifiers alone', () => {
    const wb = new Workbook(), s = wb.sheets[0];
    expect(csvToSheet(wb, s, '00123,12345678901234567,1234567890,2024-02-29,12%,TRUE,=1+1,0.5,-0.5,0,text,"$1,234.50"')).toEqual(R('A1:L1'));
    expect(['A1', 'B1', 'C1', 'D1', 'E1', 'F1', 'G1', 'H1', 'I1', 'J1', 'K1', 'L1'].map((a) => get(wb, a))).toEqual(['00123', '12345678901234567', 1234567890, 45351, 0.12, true, '=1+1', 0.5, -0.5, 0, 'text', 1234.5]);
    wb.undo(); expect(s.usedRange()).toBeNull();
  });
  it('exports a sheet as shown or raw', () => {
    const wb = book({ B2: 0.256, C3: '=1/0' }); put(wb, wb.sheets[0], 'B2', 0.256, { nf: '0.0%' });
    expect(sheetToCsv(wb.sheets[0])).toBe(',,\r\n,25.6%,\r\n,,#DIV/0!');
    expect(sheetToCsv(wb.sheets[0], { formatted: false, range: R('B2:C2'), delimiter: ';' })).toBe('0.256;');
    expect(sheetToCsv(new Workbook().sheets[0])).toBe('');
  });
});
describe('json edges', () => {
  it('rejects other data and newer versions', () => { expect(() => fromJSON({} as any)).toThrow(/snapshot/); expect(() => fromJSON({ ...toJSON(new Workbook()), v: 2 } as any)).toThrow(/newer/); });
  it('loads into an existing workbook, dropping its content and history', () => {
    const a = book({ A1: 1, A2: '=A1+1' }), b = book({ C9: 'old' });
    b.addSheet('Extra'); fromJSON(toJSON(a), b);
    expect([b.sheets.length, get(b, 'A2'), get(b, 'C9'), b.canUndo]).toEqual([1, 2, null, false]);
    put(b, b.sheets[0], 'A1', 5); expect(get(b, 'A2')).toBe(6);
  });
  it('keeps sheet ids, so new sheets do not collide', () => { const a = new Workbook(); const x = a.addSheet('X'); a.removeSheet(a.sheets[0]); const b = fromJSON(toJSON(a)); expect(b.sheets[0].id).toBe(x.id); expect(b.addSheet('Y').id).not.toBe(x.id); });
});
