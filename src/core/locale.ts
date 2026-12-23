export interface Locale {
  id: string; decimal: string; group: string; currency: string; currencyAfter?: boolean;
  dateOrder: 'mdy' | 'dmy' | 'ymd'; dateSep: string;
  months: string[]; monthsShort: string[]; days: string[]; daysShort: string[];
}
const range = (n: number) => Array.from({ length: n }, (_, i) => i);
function names(id: string) {
  const f = (o: Intl.DateTimeFormatOptions) => new Intl.DateTimeFormat(id, { ...o, timeZone: 'UTC' });
  const [ml, ms, dl, ds] = [f({ month: 'long' }), f({ month: 'short' }), f({ weekday: 'long' }), f({ weekday: 'short' })];
  return {
    months: range(12).map((m) => ml.format(Date.UTC(2023, m, 1))), monthsShort: range(12).map((m) => ms.format(Date.UTC(2023, m, 1))),
    days: range(7).map((d) => dl.format(Date.UTC(2023, 0, 1 + d))), daysShort: range(7).map((d) => ds.format(Date.UTC(2023, 0, 1 + d))),
  };
}
export const EN: Locale = {
  id: 'en-US', decimal: '.', group: ',', currency: '$', dateOrder: 'mdy', dateSep: '/',
  months: ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'],
  monthsShort: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
  days: ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
  daysShort: ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'],
};
const cache = new Map<string, Locale>([['en-US', EN]]);
/** Build a locale from the platform's Intl data, e.g. `getLocale('de-DE')`. */
export function getLocale(id: string, currency?: string): Locale {
  const key = id + '|' + (currency ?? '');
  let l = cache.get(currency ? key : id);
  if (l) return l;
  try {
    const parts = new Intl.NumberFormat(id).formatToParts(1234567.8);
    const order = new Intl.DateTimeFormat(id, { year: 'numeric', month: '2-digit', day: '2-digit' }).formatToParts(new Date(2023, 10, 25));
    const seq = order.filter((p) => p.type === 'day' || p.type === 'month' || p.type === 'year').map((p) => p.type[0]).join('');
    const cur = currency ?? '€';
    l = {
      id, decimal: parts.find((p) => p.type === 'decimal')?.value ?? '.', group: parts.find((p) => p.type === 'group')?.value ?? ',',
      currency: cur, currencyAfter: !/^en|^zh|^ja|^ko/.test(id),
      dateOrder: seq === 'dmy' ? 'dmy' : seq === 'ymd' ? 'ymd' : 'mdy', dateSep: order.find((p) => p.type === 'literal')?.value.trim() || '/', ...names(id),
    };
  } catch { l = EN; }
  cache.set(currency ? key : id, l);
  return l;
}
