/** Excel 1900 date system, including the fictional 29 Feb 1900 (serial 60). */
const DAY = 86400000;
const EPOCH = Date.UTC(1899, 11, 30);

export interface DateParts { y: number; m: number; d: number; hh: number; mm: number; ss: number; ms: number; dow: number }

/** Serial for y/m/d; m and d may overflow as in DATE(). Does no year window adjustment. */
export function ymdToSerial(y: number, m: number, d: number): number {
  const t = new Date(0);
  t.setUTCFullYear(y, m - 1, 1);
  const s = Math.round((t.getTime() - EPOCH) / DAY);
  return (s < 61 ? s - 1 : s) + d - 1;
}
export function serialToParts(serial: number): DateParts {
  let day = Math.floor(serial);
  let ms = Math.round((serial - day) * DAY);
  if (ms >= DAY) { day++; ms -= DAY; }
  const t = { hh: Math.floor(ms / 3600000), mm: Math.floor(ms / 60000) % 60, ss: Math.floor(ms / 1000) % 60, ms: ms % 1000 };
  const dow = ((day - 1) % 7 + 7) % 7; // 0 = Sunday, matching Excel WEEKDAY()
  if (day === 60) return { y: 1900, m: 2, d: 29, ...t, dow };
  if (day === 0) return { y: 1900, m: 1, d: 0, ...t, dow };
  const dt = new Date(EPOCH + (day < 60 ? day + 1 : day) * DAY);
  return { y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate(), ...t, dow };
}
export const timeToFraction = (h: number, m: number, s: number) => (h * 3600 + m * 60 + s) / 86400;
/** JS Date (local wall-clock time) to serial. */
export function dateToSerial(d: Date): number {
  return ymdToSerial(d.getFullYear(), d.getMonth() + 1, d.getDate())
    + (d.getHours() * 3600000 + d.getMinutes() * 60000 + d.getSeconds() * 1000 + d.getMilliseconds()) / DAY;
}
export function serialToDate(s: number): Date {
  const p = serialToParts(s);
  return new Date(p.y, p.m - 1, p.d, p.hh, p.mm, p.ss, p.ms);
}
export const isLeap = (y: number) => (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
export const daysInMonth = (y: number, m: number) => [31, isLeap(y) ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][m - 1];
