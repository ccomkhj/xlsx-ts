import { describe, expect, it } from 'vitest';
import { book, ev } from './helpers.js';
import { Workbook } from '../../src/core/workbook.js';
const cases = (l: [string, unknown][], wb?: Workbook) => it.each(l)('%s', (f, v) => { const x = ev(f, wb); if (typeof v === 'number' && !Number.isInteger(v)) expect(x).toBeCloseTo(v, 9); else expect(x).toEqual(v); });
describe('dates', () => cases([
  ['=DATE(2024,1,1)', 45292], ['=DATE(108,1,2)', 39449], ['=DATE(2008,14,2)', 39846], ['=DATE(2008,-3,2)', 39327], ['=DATE(2008,1,35)', 39482], ['=DATE(2008,1,-15)', 39432], ['=DATE(-1,1,1)', '#NUM!'], ['=DATE(10000,1,1)', '#NUM!'], ['=DATE(1900,2,29)', 60], ['=DATE(1900,3,1)', 61], ['=DATE(1900,1,0)', 0], ['=DATE(1900,1,-1)', '#NUM!'], ['=DATE(9999,12,31)', 2958465], ['=DATE(9999,12,32)', '#NUM!'],
  ['=YEAR(0)', 1900], ['=MONTH(0)', 1], ['=DAY(0)', 0], ['=DAY(60)', 29], ['=DAY(59)', 28], ['=YEAR("7/5/2008")', 2008], ['=MONTH(-1)', '#NUM!'], ['=YEAR(2958466)', '#NUM!'],
  ['=HOUR(0.75)', 18], ['=HOUR("7/18/2011 7:45")', 7], ['=MINUTE("12:45:30 PM")', 45], ['=SECOND("4:48:18 PM")', 18], ['=SECOND(0.5/86400)', 1], ['=TIME(12,0,0)', 0.5], ['=TIME(27,0,0)', 0.125], ['=TIME(0,750,0)', 0.520833333333333], ['=TIME(0,0,2000)', 0.0231481481481481], ['=TIME(-1,0,0)', '#NUM!'], ['=TIME(1,-30,0)', 0.0208333333333333], ['=TIME(32768,0,0)', '#NUM!'],
  ['=DATEVALUE("8/22/2011")', 40777], ['=DATEVALUE("22-MAY-2011")', 40685], ['=DATEVALUE("2011/02/23")', 40597], ['=DATEVALUE("8/22/2011 6:00")', 40777], ['=DATEVALUE("5")', '#VALUE!'], ['=DATEVALUE("x")', '#VALUE!'], ['=DATEVALUE(5)', '#VALUE!'], ['=TIMEVALUE("2:24 AM")', 0.1], ['=TIMEVALUE("22-Aug-2011 6:35 AM")', 0.274305555555556], ['=TIMEVALUE("1.5")', '#VALUE!'],
  ['=DAYS("15-MAR-2021","1-FEB-2021")', 42], ['=EDATE("15-Jan-11",1)', 40589], ['=EDATE("15-Jan-11",-1)', 40527], ['=EDATE("31-Jan-11",1)', 40602], ['=EOMONTH("1-Jan-11",1)', 40602], ['=EOMONTH("1-Jan-11",-3)', 40482], ['=EOMONTH(1,-1)', '#NUM!'], ['=EDATE(31,1)', 60],
  ['=TEXT(TODAY(),"yyyy")=TEXT(NOW(),"yyyy")', true], ['=NOW()-TODAY()<1', true],
]));
describe('differences', () => cases([
  ['=DATEDIF("1/1/2001","1/1/2003","Y")', 2], ['=DATEDIF("6/1/2001","8/15/2002","D")', 440], ['=DATEDIF("6/1/2001","8/15/2002","YD")', 75], ['=DATEDIF("6/1/2001","8/15/2002","M")', 14], ['=DATEDIF("6/1/2001","8/15/2002","YM")', 2], ['=DATEDIF("6/1/2001","8/15/2002","MD")', 14], ['=DATEDIF("1/31/2023","3/1/2023","MD")', -2], ['=DATEDIF("1/2/2024","1/1/2024","D")', '#NUM!'], ['=DATEDIF(1,2,"X")', '#NUM!'],
  ['=DAYS360("1/30/2011","2/1/2011")', 1], ['=DAYS360("1/1/2011","12/31/2011")', 360], ['=DAYS360("1/1/2011","2/1/2011")', 30], ['=DAYS360("1/31/2011","3/31/2011",TRUE)', 60], ['=DAYS360("1/29/2011","1/31/2011")', 2],
  ['=YEARFRAC("1/1/2012","7/30/2012")', 0.58055555555555], ['=YEARFRAC("1/1/2012","7/30/2012",1)', 0.57650273224043], ['=YEARFRAC("1/1/2012","7/30/2012",3)', 0.57808219178082], ['=YEARFRAC("1/1/2012","7/30/2012",2)', 0.58611111111111], ['=YEARFRAC("1/1/2012","7/30/2012",5)', '#NUM!'], ['=YEARFRAC("7/30/2012","1/1/2012",4)', 0.58055555555555],
  ['=YEARFRAC("2/28/2011","2/29/2012",0)', 1], ['=YEARFRAC("1/1/2000","1/1/2010",1)', 3653 / (4018 / 11)], ['=YEARFRAC("2/28/2012","2/28/2013",1)', 1 * 366 / 366],
]));
describe('weeks and working days', () => {
  cases([
    ['=WEEKDAY("2/14/2008")', 5], ['=WEEKDAY("2/14/2008",2)', 4], ['=WEEKDAY("2/14/2008",3)', 3], ['=WEEKDAY("2/14/2008",11)', 4], ['=WEEKDAY("2/14/2008",17)', 5], ['=WEEKDAY("2/14/2008",14)', 1], ['=WEEKDAY(1,9)', '#NUM!'], ['=WEEKDAY(1)', 1],
    ['=WEEKNUM("3/9/2012")', 10], ['=WEEKNUM("3/9/2012",2)', 11], ['=WEEKNUM("3/11/2012")', 11], ['=WEEKNUM("1/1/2021",21)', 53], ['=ISOWEEKNUM("3/9/2012")', 10], ['=ISOWEEKNUM("12/31/2024")', 1], ['=WEEKNUM(1,5)', '#NUM!'],
  ]);
  const wb = book({ A1: '11/22/2012', A2: '12/4/2012', A3: '1/21/2013', B1: '11/26/2008', B2: '12/4/2008', B3: '1/21/2009' });
  cases([
    ['=NETWORKDAYS("10/1/2012","3/1/2013")', 110], ['=NETWORKDAYS("10/1/2012","3/1/2013",A1)', 109], ['=NETWORKDAYS("10/1/2012","3/1/2013",A1:A3)', 107], ['=NETWORKDAYS("3/1/2013","10/1/2012")', -110], ['=NETWORKDAYS("1/6/2024","1/7/2024")', 0],
    ['=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31))', 22], ['=NETWORKDAYS.INTL(DATE(2006,2,28),DATE(2006,1,31))', -21], ['=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),7,{"2006/1/2","2006/1/16"})', 22], ['=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),"0010001",{"2006/1/2","2006/1/16"})', 20], ['=NETWORKDAYS.INTL(1,10,"1111111")', 0], ['=NETWORKDAYS.INTL(1,10,"11")', '#VALUE!'], ['=NETWORKDAYS.INTL(1,10,8)', '#NUM!'],
    ['=WORKDAY(DATE(2008,10,1),151)', 39933], ['=WORKDAY(DATE(2008,10,1),151,B1:B3)', 39938], ['=WORKDAY(DATE(2024,1,6),0)', 45297], ['=WORKDAY(DATE(2024,1,8),-1)', 45296], ['=WORKDAY(DATE(2024,1,6),1)', 45299],
    ['=WORKDAY.INTL(DATE(2012,1,1),30,0)', '#NUM!'], ['=WORKDAY.INTL(DATE(2012,1,1),90,11)', 41013], ['=TEXT(WORKDAY.INTL(DATE(2012,1,1),30,17),"m/dd/yyyy")', '2/05/2012'], ['=WORKDAY.INTL(1,1,"1111111")', '#VALUE!'],
  ], wb);
  it('WORKDAY agrees with a day by day count', () => {
    const h = book({ A1: 45300, A2: 45310, A3: 45350, A4: 45290 }), hol = new Set([45300, 45310, 45350, 45290]);
    for (const [s, n] of [[45292, 40], [45297, 3], [45300, 1], [45380, -60], [45310, -10], [45290, 5], [45299, 1]] as const) {
      let at = s, left = Math.abs(n); const d = Math.sign(n);
      while (left) { at += d; const w = (at - 1) % 7; if (w !== 0 && w !== 6 && !hol.has(at)) left--; }
      expect(ev(`=WORKDAY(${s},${n},A1:A4)`, h)).toBe(at);
      expect(ev(`=NETWORKDAYS(${s + d},${at},A1:A4)`, h)).toBe(n);
    }
  });
});
