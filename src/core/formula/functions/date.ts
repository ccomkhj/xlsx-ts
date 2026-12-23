import { dateToSerial, isLeap, daysInMonth as realDays, serialToParts, ymdToSerial } from '../../dates.js';
import { ERR } from '../../errors.js';
import { isDateFormat } from '../../numfmt.js';
import { parseInput } from '../../parseInput.js';
import { bool, eachValue, int, num, str } from '../coerce.js';
import type { EvalContext } from '../evaluate.js';
import { def } from '../registry.js';
import type { Scalar, Value } from '../values.js';

const MAX_SERIAL = 2958465; // 9999-12-31
const range = (n: number) => { if (!(n >= 0 && n < MAX_SERIAL + 1)) throw ERR.NUM; return n; };
/** Whole day of a date argument. */
const day = (v: Scalar | undefined) => Math.floor(range(num(v)));
/** 1900 counts as a leap year in Excel. */
const monthDays = (y: number, m: number) => (y === 1900 && m === 2 ? 29 : realDays(y, m));
const parts = (serial: number) => serialToParts(Math.floor(serial));
/** First day of a month, with month overflow. */
const monthStart = (y: number, m: number) => { const k = y * 12 + m - 1; const Y = Math.floor(k / 12); if (Y < 1900 || Y > 9999) throw ERR.NUM; return { y: Y, m: k - Y * 12 + 1, s: ymdToSerial(Y, k - Y * 12 + 1, 1) }; };

def('DATE', 'Date', 'year, month, day', 'Returns the serial number of a date', 's', ([y, m, d]) => {
  let Y = int(y);
  const M = int(m), D = int(d);
  if (Y < 0 || Y > 9999) throw ERR.NUM;
  if (Y < 1900) Y += 1900;
  const k = Y * 12 + M - 1, yy = Math.floor(k / 12);
  if (Math.abs(k) > 2e5 || Math.abs(D) > 4e6) throw ERR.NUM;
  return range(ymdToSerial(yy, k - yy * 12 + 1, 1) + D - 1);
});
def('YEAR', 'Date', 'serial_number', 'Returns the year of a date', 's', ([v]) => parts(day(v)).y);
def('MONTH', 'Date', 'serial_number', 'Returns the month of a date, 1 to 12', 's', ([v]) => parts(day(v)).m);
def('DAY', 'Date', 'serial_number', 'Returns the day of the month of a date', 's', ([v]) => parts(day(v)).d);
/** Seconds since midnight, rounded to a whole second as Excel does. */
const seconds = (v: Scalar) => { const n = range(num(v)); return Math.round((n - Math.floor(n)) * 86400) % 86400; };
def('HOUR', 'Date', 'serial_number', 'Returns the hour of a time, 0 to 23', 's', ([v]) => Math.floor(seconds(v) / 3600));
def('MINUTE', 'Date', 'serial_number', 'Returns the minute of a time, 0 to 59', 's', ([v]) => Math.floor(seconds(v) / 60) % 60);
def('SECOND', 'Date', 'serial_number', 'Returns the second of a time, 0 to 59', 's', ([v]) => seconds(v) % 60);
def('TIME', 'Date', 'hour, minute, second', 'Returns the serial number of a time', 's', ([h, m, s]) => {
  const a = [int(h), int(m), int(s)];
  if (a.some((x) => x > 32767)) throw ERR.NUM;
  const t = a[0] * 3600 + a[1] * 60 + a[2];
  if (t < 0) throw ERR.NUM;
  return (t % 86400) / 86400;
});
const now = () => dateToSerial(new Date());
def('NOW', 'Date', '', 'Returns the current date and time', 's', now, { volatile: true });
def('TODAY', 'Date', '', 'Returns the current date', 's', () => Math.floor(now()), { volatile: true });
const dated = (v: Scalar, cx: EvalContext) => {
  if (typeof v !== 'string') throw ERR.VALUE;
  const p = parseInput(v.trim(), cx.wb.locale);
  if (typeof p.v !== 'number' || !isDateFormat(p.nf)) throw ERR.VALUE;
  return p.v;
};
def('DATEVALUE', 'Date', 'date_text', 'Converts a date written as text to a serial number', 's', ([v], cx) => Math.floor(dated(v, cx)));
def('TIMEVALUE', 'Date', 'time_text', 'Converts a time written as text to a fraction of a day', 's', ([v], cx) => { const n = dated(v, cx); return n - Math.floor(n); });
def('DAYS', 'Date', 'end_date, start_date', 'Returns the number of days between two dates', 's', ([e, s]) => day(e) - day(s));
def('EDATE', 'Date', 'start_date, months', 'Returns the date a number of months before or after a date', 's', ([d, n]) => {
  const p = parts(day(d)), t = monthStart(p.y, p.m + int(n));
  return range(t.s + Math.min(p.d, monthDays(t.y, t.m)) - 1);
});
def('EOMONTH', 'Date', 'start_date, months', 'Returns the last day of the month a number of months before or after a date', 's', ([d, n]) => {
  const p = parts(day(d)), t = monthStart(p.y, p.m + int(n));
  return range(t.s + monthDays(t.y, t.m) - 1);
});
def('DATEDIF', 'Date', 'start_date, end_date, unit', 'Returns the days, months or years between two dates ("Y", "M", "D", "MD", "YM", "YD")', 's', ([a, b, u]) => {
  const s = day(a), e = day(b);
  if (s > e) throw ERR.NUM;
  const p = parts(s), q = parts(e), months = (q.y - p.y) * 12 + q.m - p.m - (q.d < p.d ? 1 : 0);
  switch (str(u).toUpperCase()) {
    case 'D': return e - s;
    case 'M': return months;
    case 'Y': return Math.floor(months / 12);
    case 'YM': return months % 12;
    case 'MD': { // days beyond whole months, measured from the month before the end date (may go negative, as in Excel)
      if (q.d >= p.d) return q.d - p.d;
      return q.d - p.d + (q.m === 1 ? 31 : monthDays(q.y, q.m - 1));
    }
    case 'YD': {
      const later = q.m > p.m || (q.m === p.m && q.d >= p.d);
      return ymdToSerial(later ? p.y : p.y + 1, q.m, q.d) - s;
    }
    default: throw ERR.NUM;
  }
});
/** Day count in a 30/360 year. `us` applies the NASD rules. */
function days360(s: number, e: number, us: boolean, feb: boolean): number {
  const p = parts(s), q = parts(e);
  let d1 = p.d, d2 = q.d;
  if (us) {
    const last1 = p.m === 2 && d1 === monthDays(p.y, 2);
    if (feb && last1) { if (q.m === 2 && d2 === monthDays(q.y, 2)) d2 = 30; } // YEARFRAC keeps a 31st after the end of February
    else if (d2 === 31 && (last1 || d1 >= 30)) d2 = 30;
    if (last1 || d1 === 31) d1 = 30;
  } else { d1 = Math.min(d1, 30); d2 = Math.min(d2, 30); }
  return (q.y - p.y) * 360 + (q.m - p.m) * 30 + d2 - d1;
}
def('DAYS360', 'Date', 'start_date, end_date, [method]', 'Returns the days between two dates in a 360-day year', 's', ([a, b, m]) => days360(day(a), day(b), !(m !== undefined && bool(m)), false));

export function yearFrac(s: number, e: number, basis: number): number {
  if (s > e) [s, e] = [e, s];
  if (s === e) return 0;
  switch (basis) {
    case 0: return days360(s, e, true, true) / 360;
    case 1: {
      const p = parts(s), q = parts(e);
      // up to one year apart: 366 when a 29 February falls inside, otherwise the average length of the years touched
      if (p.y === q.y || (q.y === p.y + 1 && (p.m > q.m || (p.m === q.m && p.d >= q.d)))) {
        const leapDay = p.y === q.y ? isLeap(p.y) : (isLeap(p.y) && s <= ymdToSerial(p.y, 2, 29)) || (isLeap(q.y) && e >= ymdToSerial(q.y, 2, 29));
        return (e - s) / (leapDay ? 366 : 365);
      }
      const years = q.y - p.y + 1;
      return (e - s) / ((ymdToSerial(q.y + 1, 1, 1) - ymdToSerial(p.y, 1, 1)) / years);
    }
    case 2: return (e - s) / 360;
    case 3: return (e - s) / 365;
    case 4: return days360(s, e, false, false) / 360;
    default: throw ERR.NUM;
  }
}
def('YEARFRAC', 'Date', 'start_date, end_date, [basis]', 'Returns the fraction of a year between two dates, by day-count basis 0 to 4', 's', ([a, b, m]) => {
  const k = m === undefined ? 0 : int(m);
  if (k < 0 || k > 4) throw ERR.NUM;
  return yearFrac(day(a), day(b), k);
});
/** 0 = Sunday. */
const dow = (s: number) => ((s - 1) % 7 + 7) % 7;
def('WEEKDAY', 'Date', 'serial_number, [return_type]', 'Returns the day of the week of a date as a number', 's', ([v, t]) => {
  const d = dow(day(v)), k = t === undefined ? 1 : int(t);
  if (k === 1) return d + 1;
  if (k === 2) return ((d + 6) % 7) + 1;
  if (k === 3) return (d + 6) % 7;
  if (k >= 11 && k <= 17) return ((d - (k - 10) + 7) % 7) + 1;
  throw ERR.NUM;
});
function isoWeek(s: number): number {
  const thursday = s - ((dow(s) + 6) % 7) + 3;
  const jan1 = ymdToSerial(thursday < 1 ? 1899 : parts(thursday).y, 1, 1);
  return Math.floor((thursday - jan1) / 7) + 1;
}
def('ISOWEEKNUM', 'Date', 'date', 'Returns the ISO 8601 week number of a date', 's', ([v]) => isoWeek(day(v)));
def('WEEKNUM', 'Date', 'serial_number, [return_type]', 'Returns the week number of a date in its year', 's', ([v, t]) => {
  const s = day(v), k = t === undefined ? 1 : int(t);
  if (k === 21) return isoWeek(s);
  const first = k === 1 ? 0 : k === 2 ? 1 : k >= 11 && k <= 17 ? (k - 10) % 7 : -1; // weekday that starts a week
  if (first < 0) throw ERR.NUM;
  const jan1 = ymdToSerial(parts(s).y, 1, 1);
  return Math.floor((s - jan1 + ((dow(jan1) - first + 7) % 7)) / 7) + 1;
});

// ---- working days -----------------------------------------------------------------------------------------------
/** Weekend flags indexed 0 = Sunday. */
function weekend(v: Scalar | undefined): boolean[] {
  if (v === undefined || v === null) return [true, false, false, false, false, false, true];
  if (typeof v === 'string') {
    if (!/^[01]{7}$/.test(v)) throw ERR.VALUE;
    return Array.from({ length: 7 }, (_, d) => v[(d + 6) % 7] === '1');
  }
  const k = int(v), f = new Array<boolean>(7).fill(false);
  if (k >= 1 && k <= 7) { f[(k + 5) % 7] = true; f[(k + 6) % 7] = true; } else if (k >= 11 && k <= 17) f[k - 11] = true; else throw ERR.NUM;
  return f;
}
function holidays(v: Value | undefined): Set<number> {
  const out = new Set<number>();
  if (v !== undefined) eachValue([v], (x) => { if (x !== null && x !== '') out.add(day(x)); });
  return out;
}
function networkdays(a: number, b: number, off: boolean[], hol: Set<number>): number {
  const sign = a <= b ? 1 : -1, lo = Math.min(a, b), hi = Math.max(a, b), weeks = Math.floor((hi - lo + 1) / 7);
  let n = weeks * off.filter((x) => !x).length;
  for (let s = lo + weeks * 7; s <= hi; s++) if (!off[dow(s)]) n++;
  for (const h of hol) if (h >= lo && h <= hi && !off[dow(h)]) n--;
  return n * sign || 0;
}
function workday(s: number, n: number, off: boolean[], hol: Set<number>): number {
  const per = off.filter((x) => !x).length;
  if (!per) throw ERR.VALUE;
  const step = n < 0 ? -1 : 1, live = [...hol].filter((h) => !off[dow(h)]).sort((a, b) => (a - b) * step);
  let left = Math.abs(n), at = s;
  const weeks = Math.max(0, Math.floor((left - 1) / per)); // whole weeks first, then day by day
  at += step * weeks * 7; left -= weeks * per;
  let k = 0;
  while (k < live.length && (live[k] - s) * step <= 0) k++;
  while (k < live.length && (live[k] - at) * step <= 0) { left++; k++; }
  while (left > 0) {
    at += step;
    if (at < 0 || at > MAX_SERIAL) throw ERR.NUM;
    if (!off[dow(at)] && !hol.has(at)) left--;
  }
  return range(at);
}
const STD = weekend(undefined);
def('NETWORKDAYS', 'Date', 'start_date, end_date, [holidays]', 'Returns the number of whole working days between two dates', 'ssa', ([a, b, h]) => networkdays(day(a), day(b), STD, holidays(h)));
def('NETWORKDAYS.INTL', 'Date', 'start_date, end_date, [weekend], [holidays]', 'Returns the number of working days between two dates with custom weekends', 'sssa', ([a, b, w, h]) => networkdays(day(a), day(b), weekend(w), holidays(h)));
def('WORKDAY', 'Date', 'start_date, days, [holidays]', 'Returns the date a number of working days before or after a date', 'ssa', ([a, n, h]) => workday(day(a), int(n), STD, holidays(h)));
def('WORKDAY.INTL', 'Date', 'start_date, days, [weekend], [holidays]', 'Returns the date a number of working days before or after a date with custom weekends', 'sssa', ([a, n, w, h]) => workday(day(a), int(n), weekend(w), holidays(h)));
