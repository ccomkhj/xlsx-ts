import { errorFromCode } from './errors.js';
import { daysInMonth, serialToParts, timeToFraction, ymdToSerial } from './dates.js';
import { EN, type Locale } from './locale.js';
import type { Scalar } from './formula/values.js';

export interface ParsedInput { v: Scalar; /** Number format implied by how the value was typed. */ nf?: string; /** Entered with a leading apostrophe. */ text?: boolean }

const fullYear = (y: string) => (y.length <= 2 ? (+y < 30 ? 2000 + +y : 1900 + +y) : +y);
const CUR = '[$€£¥￥₹₩₽₺₫₴₪฿]', symbols = new Map<string, string>();
/** Pattern for the common symbols and the locale's own, such as `R$`, `Kč` or `CHF`. */
const money = (L: Locale) => { let p = symbols.get(L.currency); if (p === undefined) symbols.set(L.currency, (p = (L.currency.length > 1 ? L.currency.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '|' : '') + CUR)); return p; };

function month(name: string, L: Locale): number {
  const n = name.toLowerCase().replace(/\.$/, '');
  if (n.length < 3) return 0;
  for (const src of L === EN ? [L] : [L, EN]) for (let i = 0; i < 12; i++) {
    const full = src.months[i].toLowerCase(), short = src.monthsShort[i].toLowerCase().replace(/\.$/, '');
    if (n === short || n === full || (n === 'sept' && i === 8)) return i + 1;
  }
  return 0;
}
function mk(y: number, m: number, d: number): number | null {
  if (y < 1900 || y > 9999 || m < 1 || m > 12 || d < 1) return null;
  if (d > daysInMonth(y, m) && !(y === 1900 && m === 2 && d === 29)) return null;
  return ymdToSerial(y, m, d);
}
function parseDate(s: string, L: Locale): ParsedInput | null {
  let m: RegExpExecArray | null;
  const thisYear = new Date().getFullYear();
  const ok = (v: number | null, nf: string): ParsedInput | null => (v === null ? null : { v, nf });
  const short = L.dateOrder === 'mdy' ? 'm/d/yyyy' : L.dateOrder === 'dmy' ? `dd${L.dateSep}mm${L.dateSep}yyyy` : `yyyy${L.dateSep}mm${L.dateSep}dd`;
  if (L.dateSep[0] === '.' && /^\d{1,4}\.\s?\d{1,2}\.(?:\s?\d{1,4}\.?)?$/.test(s)) { // written with spaces or a closing dot, or without the year
    const p = s.split(/[.\s]+/).filter(Boolean).map(Number); if (p.length === 2) return L.dateOrder === 'dmy' ? ok(mk(thisYear, p[1], p[0]), 'd-mmm') : L.dateOrder === 'ymd' && p[0] < 13 ? ok(mk(thisYear, p[0], p[1]), 'd-mmm') : null;
    s = p.join('.');
  }
  if ((m = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(s))) return ok(mk(+m[1], +m[2], +m[3]), s.includes('-') ? 'yyyy-mm-dd' : short);
  if ((m = /^(\d{1,2})([-/.])(\d{1,2})\2(\d{4}|\d{2})$/.exec(s))) {
    if (m[2] === '.' && L.dateSep !== '.' && L.decimal === '.') return null;
    const [a, b] = [+m[1], +m[3]], y = fullYear(m[4]);
    return ok(L.dateOrder === 'mdy' && m[2] !== '.' ? mk(y, a, b) : mk(y, b, a), short);
  }
  if ((m = /^(\d{1,2})([-/])(\d{1,2})$/.exec(s))) {
    const a = +m[1], b = +m[3];
    const v = L.dateOrder === 'dmy' ? mk(thisYear, b, a) : mk(thisYear, a, b);
    // 1/32 cannot be a day, so it is January 1932
    return v !== null || m[3].length < 2 || b <= 31 ? ok(v, 'd-mmm') : ok(mk(fullYear(m[3]), a, 1), 'mmm-yy');
  }
  if ((m = /^(\d{1,2})[-/](\d{4})$/.exec(s))) return ok(mk(+m[2], +m[1], 1), 'mmm-yy');
  if ((m = /^(\d{1,2})(?:[-\s/]|\.\s?)?([\p{L}]{3,}\.?)(?:[-\s/,]+(\d{4}|\d{2}))?$/u.exec(s))) {
    const mo = month(m[2], L);
    if (mo) return m[3] ? ok(mk(fullYear(m[3]), mo, +m[1]), 'd-mmm-yy') : ok(mk(thisYear, mo, +m[1]), 'd-mmm');
  }
  if ((m = /^([\p{L}]{3,}\.?)[-\s]+(\d{1,2})(?:,?\s+(\d{4}))?$/u.exec(s))) {
    const mo = month(m[1], L);
    if (mo) {
      if (m[3]) return ok(mk(+m[3], mo, +m[2]), 'd-mmm-yy');
      const d = mk(thisYear, mo, +m[2]);
      return d !== null ? ok(d, 'd-mmm') : ok(mk(fullYear(m[2]), mo, 1), 'mmm-yy');
    }
  }
  if ((m = /^([\p{L}]{3,}\.?)[-\s/,]+(\d{4})$/u.exec(s))) { const mo = month(m[1], L); if (mo) return ok(mk(+m[2], mo, 1), 'mmm-yy'); }
  return null;
}
function parseTime(s: string): ParsedInput | null {
  const m = /^(\d{1,4}):(\d{1,2})(?::(\d{1,2})(\.\d+)?)?\s*(am|pm|a|p)?$/i.exec(s) ?? /^(\d{1,2})()()()\s*(am|pm)$/i.exec(s);
  if (!m) return null;
  let h = +m[1];
  const mi = +(m[2] || 0), se = +(m[3] || 0) + +(m[4] || 0), ap = m[5]?.[0].toLowerCase();
  if (mi > 59 || se >= 60) return null;
  if (ap) { if (h > 12 || h < 1) return null; h = (h % 12) + (ap === 'p' ? 12 : 0); }
  return { v: timeToFraction(h, mi, se), nf: h >= 24 ? '[h]:mm:ss' : m[4] && !ap ? 'mm:ss.0' : ap ? (m[3] ? 'h:mm:ss AM/PM' : 'h:mm AM/PM') : m[3] ? 'h:mm:ss' : 'h:mm' };
}

/** Excel keeps 15 significant digits of typed numbers; the rest become zeros. */
function toNumber(s: string): number {
  if (s.length <= 15) return +s;
  let n = 0, lead = true;
  return +s.replace(/^[^eE]*/, (m) => m.replace(/\d/g, (d) => { if (lead && d === '0') return d; lead = false; return ++n > 15 ? '0' : d; }));
}
function parseNumberLike(s: string, L: Locale): ParsedInput | null {
  const sign = (x: string) => (x.toLowerCase() === L.currency.toLowerCase() ? L.currency : x === '￥' ? '¥' : x), show = (x: string) => (x.length > 1 ? `"${x}${curAfter ? '' : ' '}"` : x);
  let t = s, neg = false, pct = false, cur = '', curAfter = false;
  let m = /^\((.+)\)$/.exec(t);
  if (m) { neg = true; t = m[1].trim(); if (/^[-+]/.test(t)) return null; }
  if ((m = /^([-+])\s*/.exec(t))) { if (m[1] === '-') neg = !neg; t = t.slice(m[0].length); }
  if ((m = new RegExp(`^(${money(L)})\\s*`, 'i').exec(t))) { cur = sign(m[1]); t = t.slice(m[0].length); if ((m = /^([-+])/.exec(t))) { if (m[1] === '-') neg = !neg; t = t.slice(1); } }
  else if ((m = new RegExp(`\\s*(${money(L)})$`, 'i').exec(t))) { cur = sign(m[1]); curAfter = true; t = t.slice(0, -m[0].length); }
  if (t.endsWith('%')) { pct = true; t = t.slice(0, -1).trimEnd(); } else if (t.startsWith('%')) { pct = true; t = t.slice(1).trimStart(); }
  const g = L.group === '\u202f' || L.group === '\u00a0' ? '[\u202f\u00a0 ]' : L.group === '.' ? '\\.' : L.group === "'" || L.group === '’' ? "['’]" : ',';
  const d = L.decimal === '.' ? '\\.' : L.decimal;
  let grouped = false, body = t;
  if (new RegExp(`^\\d{1,3}(?:${g}\\d{3})+(?:${d}\\d*)?$`).test(t) || (/^(en|hi|bn|gu|kn|ml|mr|pa|ta|te)-IN$/.test(L.id) && /^\d{1,2}(?:,\d\d)*,\d{3}(?:\.\d*)?$/.test(t))) { grouped = true; body = t.replace(new RegExp(g, 'g'), ''); }
  if (L.decimal !== '.') { if (body.includes('.') ) return null; body = body.replace(L.decimal, '.'); }
  if (/^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(body)) {
    let v = toNumber(body);
    if (!Number.isFinite(v)) return null;
    if (neg) v = -v;
    const dec = body.includes('.') && !/\.$/.test(body) && !/e/i.test(body);
    if (pct) return { v: +(v / 100).toPrecision(15), nf: dec ? '0.00%' : '0%' };
    if (cur) { const n = dec ? '#,##0.00' : '#,##0'; if (neg && cur === '$' && !curAfter) return { v, nf: `$${n}_);[Red]($${n})` }; return { v, nf: curAfter ? `${n} ${show(cur)}` : `${show(cur)}${n}` }; }
    if (/e/i.test(body)) return { v, nf: '0.00E+00' };
    return grouped ? { v, nf: dec ? '#,##0.00' : '#,##0' } : { v };
  }
  if (!cur && !pct && (m = /^(\d+)\s+(\d{1,3})\/(\d{1,3})$/.exec(t)) && +m[3]) {
    const v = +m[1] + +m[2] / +m[3];
    return { v: neg ? -v : v, nf: m[3].length > 1 ? '# ??/??' : '# ?/?' };
  }
  return null;
}
/** Interpret typed text the way Excel does: number, percent, currency, fraction, date, time, boolean, error, or text. */
export function parseInput(raw: string, L: Locale = EN): ParsedInput {
  if (raw === '') return { v: null };
  if (raw[0] === "'") return { v: raw.slice(1), text: true };
  const s = raw.trim();
  if (s === '' || s.length > 60) return { v: raw };
  const c = s.charCodeAt(0);
  if (c === 35) { const e = errorFromCode(s); return { v: e ?? raw }; }
  const n = parseNumeric(s, L);
  if (n) return n;
  const u = s.toUpperCase();
  if (u === 'TRUE' || u === 'FALSE') return { v: u === 'TRUE' };
  return { v: raw };
}
function parseNumeric(s: string, L: Locale): ParsedInput | null {
  if (!/\d/.test(s)) return null;
  const n = parseNumberLike(s, L);
  if (n) return n;
  const tm = parseTime(s);
  if (tm) return tm;
  const d = parseDate(s, L);
  if (d) return d;
  const k = /^(.+?)[\sT]+(\d{1,2}(?::\d{1,2}){1,2}(?:\.\d+)?\s*(?:[ap]m?)?)Z?$/i.exec(s);
  if (k) {
    const a = parseDate(k[1].trim(), L), b = parseTime(k[2]);
    if (a && b) return { v: (a.v as number) + (b.v as number), nf: `${/yyyy/.test(a.nf!) ? a.nf : 'm/d/yyyy'} h:mm` };
  }
  return null;
}
const fast = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/;
let ambient: Locale = EN;
/** @internal Locale for text met while calculating. Returns the one before. */
export const useLocale = (L: Locale): Locale => { const was = ambient; ambient = L; return was; };
/** Numeric value of text as VALUE() and implicit coercion see it, or null. */
export function textToNumber(s: string, L: Locale = ambient): number | null {
  if (fast.test(s)) { const n = toNumber(s); return Number.isFinite(n) ? n : null; }
  const t = s.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, ''); // a no-break space makes it text, as in Excel
  if (t === '' || t.length > 60 || !/\d/.test(t) || /^\u00a0|\u00a0$/.test(t)) return null;
  return (parseNumeric(t, L)?.v as number | undefined) ?? null;
}
/** Text shown in the editor for a date/time number, so that re-entering it round-trips. */
export function editableDate(v: number, hasDate: boolean, hasTime: boolean, L: Locale = EN): string {
  const p = serialToParts(v), z = (n: number) => String(n).padStart(2, '0');
  const parts = { m: L.dateOrder === 'mdy' ? String(p.m) : z(p.m), d: L.dateOrder === 'mdy' ? String(p.d) : z(p.d), y: String(p.y) } as Record<string, string>;
  const date = [...L.dateOrder].map((k) => parts[k]).join(L.dateSep);
  const time = `${p.hh}:${z(p.mm)}:${z(p.ss)}`;
  return hasDate && (hasTime || v % 1 !== 0) ? `${date} ${time}` : hasDate ? date : time;
}
