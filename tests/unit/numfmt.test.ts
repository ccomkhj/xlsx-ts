import { describe, expect, it } from 'vitest';
import { daysInMonth, dateToSerial, serialToDate, serialToParts, ymdToSerial } from '../../src/core/dates.js';
import { getLocale } from '../../src/core/locale.js';
import { adjustDecimals, formatKind, formatValue, generalNumber, isDateFormat, toFixedDec } from '../../src/core/numfmt.js';
import { editableDate, parseInput, textToNumber } from '../../src/core/parseInput.js';

const f = (v: number | string | boolean, c: string) => formatValue(v, c).text;
const table = (l: [number | string | boolean, string, string][]) => it.each(l)('%s as %s is "%s"', (v, c, t) => expect(f(v, c)).toBe(t));

describe('numbers', () => table([
  [1234.567, '0', '1235'], [1234.567, '0.00', '1234.57'], [1234.567, '#,##0.00', '1,234.57'], [2.5, '0', '3'], [-2.5, '0', '-3'], [1.005, '0.00', '1.01'], [99.995, '0.00', '100.00'], [0.1 + 0.2, '0.000000000000000000', '0.300000000000000000'], [1e-7, '0.0000000', '0.0000001'],
  [0, '#', ''], [0, '#.##', '.'], [5, '#.##', '5.'], [0.5, '#.##', '.5'], [12.3, '.00', '12.30'], [0.5, '.00', '.50'], [5, '00000', '00005'], [-5, '00000', '-00005'], [5, '0,000', '0,005'], [1234567, '#,###', '1,234,567'], [0, '#,###', ''], [12, '??,???', '    12'], [1234, '??,???', ' 1,234'],
  [5, '0.0??', '5.0  '], [5.25, '0.0??', '5.25 '], [1234567890123456, '0', '1234567890123460'], [1e20, '0', '100000000000000000000'], [1.5e25, '#,##0', '15,000,000,000,000,000,000,000,000'], [-0.001, '0.00', '-0.00'], [-0.004, '0%', '-0%'],
]));
describe('literals, percent and scaling', () => table([
  [0.285, '0.0%', '28.5%'], [1.15, '0%', '115%'], [0.5, '0%%', '5000%%'], [1234567, '0.0,,"M"', '1.2M'], [1234567, '#,##0,"K"', '1,235K'], [1234567, '0,', '1235'], [1234567, '0.00,', '1234.57'], [500, '0,,', '0'],
  [5551234567, '(###) ###-####', '(555) 123-4567'], [5551234, '(###) ###-####', '() 555-1234'], [123456789, '000-00-0000', '123-45-6789'], [12, '0-0', '1-2'], [123, '0-0', '12-3'], [12, '0 "x" 0', '1 x 2'], [5, '0 "units"', '5 units'], [5, '0\\x', '5x'], [5, '"a;b"0', 'a;b5'], [-5, '$0.00', '-$5.00'], [5, '"abc"', 'abc'], [-5, '"abc"', '-abc'],
  [5, '0_)', '5 '], [1234.5, '#,##0.00 [$€-407]', '1,234.50 €'], [5, '[$USD] 0', 'USD 5'],
]));
describe('exponents', () => table([
  [1234.5, '0.00E+00', '1.23E+03'], [0.000123, '0.00E+00', '1.23E-04'], [0.000123, '0.00E-00', '1.23E-04'], [12345, '0.0E-0', '1.2E4'], [0, '0.00E+00', '0.00E+00'], [12345, '##0.0E+0', '12.3E+3'], [123456, '##0.0E+0', '123.5E+3'], [999999, '##0.0E+0', '1.0E+6'], [9.99e9, '0.0E+00', '1.0E+10'], [-1500, '0.0E+0', '-1.5E+3'], [1e-300, '0E+0', '1E-300'],
]));
describe('fractions', () => table([
  [0.5, '# ?/?', ' 1/2'], [5, '# ?/?', '5    '], [1.3, '# ?/?', '1 2/7'], [3.14159, '# ??/??', '3 14/99'], [3.14159265, '# ???/???', '3  16/113'], [1.25, '# ?/8', '1 2/8'], [1.25, '# ??/16', '1  4/16'], [2.5, '?/?', '5/2'], [0.3, '0 0/0', '0 2/7'], [-1.5, '# ?/?', '-1 1/2'], [0.99, '# ?/?', '1    '], [5.5, '# ??/??', '5  1/2 '], [0, '# ?/?', '0    '], [0.123, '# ????/????', '  123/1000'],
]));
describe('sections and conditions', () => {
  table([
    [5, '0;(0);"zero"', '5'], [-5, '0;(0);"zero"', '(5)'], [0, '0;(0);"zero"', 'zero'], ['x', '0;(0);"zero"', 'x'], ['x', '0;0;0;"<"@">"', '<x>'], ['x', '0;0;0;', ''], [5, ';;;', ''], [-5, ';;;', ''], [-5, '0;;', ''], [0, '0;-0', '0'], [-5, '+0;-0;0', '-5'],
    [15, '[>=10]"big";[<0]"neg";"mid"', 'big'], [-5, '[>=10]"big";[<0]"neg";"mid"', 'neg'], [5, '[>=10]"big";[<0]"neg";"mid"', 'mid'], [1234567, '[>=1000000]0.0,,"M";[>=1000]0.0,"K";0', '1.2M'], [1500, '[>=1000000]0.0,,"M";[>=1000]0.0,"K";0', '1.5K'], [12, '[>=1000000]0.0,,"M";[>=1000]0.0,"K";0', '12'], [5551234, '[<=9999999]###-####;(###) ###-####', '555-1234'], [1, '[=1]"yes";[=0]"no";0', 'yes'],
    ['abc', '_(@_)', ' abc '], [3, '@', '3'], ['a', '@@', 'aa'], [true, '0', 'TRUE'], [5, 'General" u"', '5 u'], [-5, 'General;General', '5'],
  ]);
  it('colours', () => {
    expect(formatValue(-5, '0;[Red]0')).toMatchObject({ text: '5', color: '#ff0000' }); expect(formatValue(5, '[Color 10]0').color).toBe('#008000'); expect(formatValue(5, '[Blue][>1]0;0').color).toBe('#0000ff'); expect(formatValue(5, '0').color).toBeUndefined();
  });
  it('accounting', () => {
    const c = '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)';
    expect(formatValue(1234.5, c)).toMatchObject({ text: ' $1,234.50 ', fillAt: 2, fill: ' ' }); expect(f(-1234.5, c)).toBe(' $(1,234.50)'); expect(f(0, c)).toBe(' $-   '); expect(f('x', c)).toBe(' x ');
  });
});
describe('dates and times', () => table([
  [45000, 'yyyy-mm-dd', '2023-03-15'], [45000, 'm/d/yy', '3/15/23'], [45000, 'dddd, mmmm d, yyyy', 'Wednesday, March 15, 2023'], [45000, 'ddd mmm', 'Wed Mar'], [45000, 'mmmmm', 'M'], [45000, 'yyy', '2023'], [45000, 'e', '2023'], [45000, 'bbbb', '2566'], [45000, '[$-407]d. mmmm yyyy', '15. März 2023'], [45000, '[$-40C]dddd', 'mercredi'], [45000, '[$-409]mmm', 'Mar'],
  [45000.75, 'm/d/yyyy h:mm', '3/15/2023 18:00'], [0.75, 'h:mm AM/PM', '6:00 PM'], [0, 'h:mm AM/PM', '12:00 AM'], [0.5, 'h A/P', '12 P'], [0.0423611, 'h:mm', '1:01'], [0.0423611, 'mm:ss', '01:00'], [0.0423611, 'hh:mm:ss', '01:01:00'], [45000.0423611, 'mm/dd hh:mm', '03/15 01:01'],
  [1.5, '[h]:mm', '36:00'], [1.5, '[hh]:mm:ss', '36:00:00'], [1.5, '[mm]:ss', '2160:00'], [0.001, '[ss].00', '86.40'], [0.001, '[s]', '86'], [12.3456 / 86400, 'ss.000', '12.346'], [59.9996 / 86400, 'mm:ss.00', '01:00.00'], [0.9999999, 'h:mm:ss', '0:00:00'], [0.4999999, 'h:mm', '12:00'], [45000.9999999, 'yyyy-mm-dd', '2023-03-15'],
  [0, 'm/d/yyyy', '1/0/1900'], [60, 'm/d/yyyy', '2/29/1900'], [61, 'm/d/yyyy', '3/1/1900'], [1, 'dddd', 'Sunday'], [-1, 'm/d/yyyy', '########'], [2958465, 'yyyy', '9999'], [2958466, 'yyyy', '########'], [45000, 'd "de" mmmm', '15 de March'], [45000, 'yyyy;@', '2023'],
]));
describe('General', () => {
  it.each([[0.1 + 0.2, '0.3'], [1 / 3, '0.333333333'], [1234567.891, '1234567.891'], [123456789.123, '123456789.1'], [12345678900.4, '12345678900'], [99999999999.9, '1E+11'], [1e11, '1E+11'], [99999999999, '99999999999'], [123456789012, '1.23457E+11'], [0.0001234, '0.0001234'], [0.00001234567, '1.23457E-05'], [1e-10, '1E-10'], [-1 / 3, '-0.333333333'], [-5, '-5'], [100.5, '100.5'], [1e300, '1E+300']])('%s', (v, t) => expect(generalNumber(v)).toBe(t));
  it('uses the locale', () => { const de = getLocale('de-DE'); expect(formatValue(1234.5, '#,##0.00', de).text).toBe('1.234,50'); expect(generalNumber(1.5, de)).toBe('1,5'); expect(formatValue(45000, 'mmmm', de).text).toBe('März'); });
});
it('kinds, decimals and rounding', () => {
  expect(['General', '0.00', '0%', '$0', 'm/d/yyyy', 'h:mm', 'm/d h:mm', '@', '# ?/?', '0E+0', '[h]:mm'].map(formatKind)).toEqual(['general', 'number', 'percent', 'currency', 'date', 'time', 'datetime', 'text', 'fraction', 'scientific', 'time']);
  expect([isDateFormat('yyyy'), isDateFormat('"day" 0'), isDateFormat('[Red]0')]).toEqual([true, false, false]);
  expect([adjustDecimals('0.00', 1), adjustDecimals('0.0', -1), adjustDecimals('#,##0.00;(#,##0.00)', -1), adjustDecimals(undefined, 1, 1.5), adjustDecimals('0%', 1)]).toEqual(['0.000', '0', '#,##0.0;(#,##0.0)', '0.00', '0.0%']);
  expect([toFixedDec(1.005, 2), toFixedDec(0.5, 0), toFixedDec(1e21, 1), toFixedDec(9.995, 2), toFixedDec(0, 2)]).toEqual(['1.01', '1', '1000000000000000000000.0', '10.00', '0.00']);
});
describe('typed input', () => {
  const y = new Date().getFullYear(), on = (m: number, d: number, yy = y) => ymdToSerial(yy, m, d);
  it.each<[string, unknown, string?]>([
    ['12', 12], [' 12 ', 12], ['-5', -5], ['+5', 5], ['(5)', -5], ['1,234', 1234, '#,##0'], ['1,234.5', 1234.5, '#,##0.00'], ['1,23', '1,23'], ['$1,234.50', 1234.5, '$#,##0.00'], ['($5)', -5, '$#,##0_);[Red]($#,##0)'], ['-$5', -5, '$#,##0_);[Red]($#,##0)'], ['5%', 0.05, '0%'], ['5.5%', 0.055, '0.00%'], ['1e5', 1e5, '0.00E+00'], ['1e400', '1e400'], ['5-', '5-'], ['1.2.3', '1.2.3'], ['1234567890123456789', 1234567890123450000],
    ['1 1/2', 1.5, '# ?/?'], ['0 3/4', 0.75, '# ?/?'], ['-1 1/2', -1.5, '# ?/?'], ['1 5/16', 1.3125, '# ??/??'],
    ['1/2', on(1, 2), 'd-mmm'], ['1/2/24', on(1, 2, 2024), 'm/d/yyyy'], ['1/2/1930', on(1, 2, 1930), 'm/d/yyyy'], ['1/2/29', on(1, 2, 2029), 'm/d/yyyy'], ['1/2/30', on(1, 2, 1930), 'm/d/yyyy'], ['13/1/2024', '13/1/2024'], ['2/30/2024', '2/30/2024'], ['2/29/2024', on(2, 29, 2024), 'm/d/yyyy'], ['2/29/1900', 60, 'm/d/yyyy'], ['1/2024', on(1, 1, 2024), 'mmm-yy'], ['1/32', on(1, 1, 1932), 'mmm-yy'], ['2024/1/13', on(1, 13, 2024), 'm/d/yyyy'], ['5-Jan-24', on(1, 5, 2024), 'd-mmm-yy'], ['Jan 5, 2024', on(1, 5, 2024), 'd-mmm-yy'], ['January 2024', on(1, 1, 2024), 'mmm-yy'], ['Jan 5', on(1, 5), 'd-mmm'], ['Jan-32', on(1, 1, 1932), 'mmm-yy'], ['12/31/1899', '12/31/1899'], ['March', 'March'],
    ['13:45', 0.572916666666667, 'h:mm'], ['1:30 PM', 0.5625, 'h:mm AM/PM'], ['1:30:15 pm', 0.562673611111111, 'h:mm:ss AM/PM'], ['5 PM', 17 / 24, 'h:mm AM/PM'], ['25:30', 1.0625, '[h]:mm:ss'], ['10:30:45.5', 0.43802662037037, 'mm:ss.0'], ['12:60', '12:60'], ['13:00 PM', '13:00 PM'], ['12:00 AM', 0, 'h:mm AM/PM'], ['1/2/2024 13:45', on(1, 2, 2024) + 0.572916666666667, 'm/d/yyyy h:mm'],
    ['TRUE', true], ['false', false], ["'123", '123'], ['', null], ['hello', 'hello'], ['-', '-'], ['$', '$'],
  ])('%s', (s, v, nf) => { const p = parseInput(s); if (typeof v === 'number') expect(p.v).toBeCloseTo(v, 9); else expect(p.v).toBe(v); expect(p.nf).toBe(nf); });
  it('locales', () => {
    const de = getLocale('de-DE');
    expect(parseInput('1.234,5', de).v).toBe(1234.5); expect(parseInput('2.1.2024', de).v).toBe(on(1, 2, 2024)); expect(parseInput('1.5', de).v).toBe('1.5'); expect(parseInput('5. März 2024', de).v).toBe(on(3, 5, 2024));
  });
  it('coercion of text', () => { expect([textToNumber('\u00a05'), textToNumber(' 5 '), textToNumber(''), textToNumber('10%'), textToNumber('12:00'), textToNumber('x1')]).toEqual([null, 5, null, 0.1, 0.5, null]); });
  it('editor text round-trips', () => { for (const v of [45000, 45000.75, 60, 61]) expect(parseInput(editableDate(v, true, v % 1 !== 0)).v).toBeCloseTo(v, 6); });
});
it('date serials', () => {
  expect([ymdToSerial(1900, 1, 1), ymdToSerial(1900, 2, 28), ymdToSerial(1900, 2, 29), ymdToSerial(1900, 3, 1), ymdToSerial(1900, 3, 0), ymdToSerial(2024, 2, 30), ymdToSerial(2024, 13, 1), ymdToSerial(9999, 12, 31)]).toEqual([1, 59, 60, 61, 60, 45352, 45658, 2958465]);
  for (let s = 1; s < 60000; s += 7) { const p = serialToParts(s); expect(ymdToSerial(p.y, p.m, p.d)).toBe(s); }
  const d = new Date(2024, 4, 6, 7, 8, 9); expect(serialToDate(dateToSerial(d)).getTime()).toBe(d.getTime()); expect(daysInMonth(2024, 2)).toBe(29);
});
