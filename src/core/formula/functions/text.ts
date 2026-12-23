import { MAX_COLS, MAX_ROWS } from '../../address.js';
import { CellError, ERR } from '../../errors.js';
import { formatValue, toFixedDec } from '../../numfmt.js';
import { textToNumber } from '../../parseInput.js';
import { bool, eachValue, int, matrix, num, scalar, str, wildcard } from '../coerce.js';
import type { EvalContext } from '../evaluate.js';
import { alias, def } from '../registry.js';
import { SafeRegExp } from '../safeRegex.js';
import { RangeVal, type Matrix, type Scalar, type Value } from '../values.js';

const MAX_TEXT = 32767;
const long = (s: string) => { if (s.length > MAX_TEXT) throw ERR.VALUE; return s; };
/** Value of an optional argument; an empty slot (`f(a,,c)`) also takes the default. */
const opt = <T>(v: Scalar | undefined, f: (v: Scalar) => T, d: T): T => (v === undefined || v === null ? d : f(v));
/** Lower-case without ever changing the length, so positions stay valid. */
const fold = (s: string) => { const l = s.toLowerCase(); return l.length === s.length ? l : [...s].map((c) => { const x = c.toLowerCase(); return x.length === c.length ? x : c; }).join(''); };
/** Case mapping that never expands (ß stays ß), as in Excel. */
const mapCase = (s: string, up: boolean) => { const l = up ? s.toUpperCase() : s.toLowerCase(); return l.length === s.length ? l : [...s].map((c) => { const x = up ? c.toUpperCase() : c.toLowerCase(); return x.length === c.length ? x : c; }).join(''); };
/** Matrix of an argument; whole-row/column references are clipped to the used extent. */
const grid = (v: Value): Matrix => matrix(v, v instanceof RangeVal && (v.rows === MAX_ROWS || v.cols === MAX_COLS));

// ---- characters -------------------------------------------------------------------------------------------------
const CP1252 = '\u20ac\u0081\u201a\u0192\u201e\u2026\u2020\u2021\u02c6\u2030\u0160\u2039\u0152\u008d\u017d\u008f\u0090\u2018\u2019\u201c\u201d\u2022\u2013\u2014\u02dc\u2122\u0161\u203a\u0153\u009d\u017e\u0178';
def('CHAR', 'Text', 'number', 'Returns the character for a code from 1 to 255 of the Windows character set', 's', ([n]) => {
  const c = int(n);
  if (c < 1 || c > 255) throw ERR.VALUE;
  return c >= 128 && c < 160 ? CP1252[c - 128] : String.fromCharCode(c);
});
def('CODE', 'Text', 'text', 'Returns the numeric code of the first character in a text', 's', ([t]) => {
  const s = str(t);
  if (!s) throw ERR.VALUE;
  const c = s.charCodeAt(0), i = CP1252.indexOf(s[0]);
  return i >= 0 ? 128 + i : c < 256 ? c : 63;
});
def('UNICHAR', 'Text', 'number', 'Returns the Unicode character for a code point', 's', ([n]) => {
  const c = int(n);
  if (c < 1 || c > 0x10ffff) throw ERR.VALUE;
  if (c >= 0xd800 && c <= 0xdfff) throw ERR.NA;
  return String.fromCodePoint(c);
});
def('UNICODE', 'Text', 'text', 'Returns the code point of the first character in a text', 's', ([t]) => { const s = str(t); if (!s) throw ERR.VALUE; return s.codePointAt(0)!; });
def('CLEAN', 'Text', 'text', 'Removes non-printable control characters from a text', 's', ([t]) => str(t).replace(/[\u0000-\u001f]/g, ''));
def('TRIM', 'Text', 'text', 'Removes spaces around a text and collapses repeated spaces between words', 's', ([t]) => str(t).replace(/ +/g, ' ').replace(/^ | $/g, ''));
def('LOWER', 'Text', 'text', 'Converts a text to lowercase', 's', ([t]) => mapCase(str(t), false));
def('UPPER', 'Text', 'text', 'Converts a text to uppercase', 's', ([t]) => mapCase(str(t), true));
def('PROPER', 'Text', 'text', 'Capitalises the first letter of each word and lowers the rest', 's', ([t]) =>
  str(t).replace(/\p{L}+/gu, (w) => { const c = String.fromCodePoint(w.codePointAt(0)!); return mapCase(c, true) + mapCase(w.slice(c.length), false); }));
def('EXACT', 'Text', 'text1, text2', 'Checks whether two texts are identical, including case', 's', ([a, b]) => str(a) === str(b));
def('REPT', 'Text', 'text, number_times', 'Repeats a text a number of times', 's', ([t, n]) => {
  const s = str(t), k = int(n);
  if (k < 0 || s.length * k > MAX_TEXT) throw ERR.VALUE;
  return s.repeat(k);
});
def('T', 'Text', 'value', 'Returns the value when it is text, otherwise an empty text', 'a', ([v]) => { const x = scalar(v); if (x instanceof CellError) throw x; return typeof x === 'string' ? x : ''; });

// ---- byte-oriented variants count two bytes per wide character only in Chinese, Japanese and Korean locales, like Excel
const dbcs = (cx: EvalContext) => /^(zh|ja|ko)/.test(cx.wb.locale.id);
const width = (c: string) => { const u = c.charCodeAt(0); return u > 0xff && !(u >= 0xff61 && u <= 0xff9f) ? 2 : 1; };
/** One entry per byte: the character at its first byte and '' at its second. */
const bytes = (s: string): string[] => [...s].flatMap((c) => c.length > 1 ? [c, '', '', ''] : width(c) === 2 ? [c, ''] : [c]);
const joinBytes = (b: string[], from: number, to: number): string => { // half characters become a space
  let out = '';
  for (let i = Math.max(0, from); i < Math.min(b.length, to); i++) out += b[i] === '' ? (i === from ? ' ' : '') : b[i + 1] === '' && i + 1 >= to ? ' ' : b[i];
  return out;
};
const lenB = (s: string) => bytes(s).length;

def('LEN', 'Text', 'text', 'Returns the number of characters in a text', 's', ([t]) => str(t).length);
def('LENB', 'Text', 'text', 'Returns the number of bytes used by a text', 's', ([t], cx) => dbcs(cx) ? lenB(str(t)) : str(t).length);
const count = (n: Scalar | undefined) => { const k = n === undefined ? 1 : int(n); if (k < 0) throw ERR.VALUE; return k; };
def('LEFT', 'Text', 'text, [num_chars]', 'Returns the first characters of a text', 's', ([t, n]) => str(t).slice(0, count(n)));
def('LEFTB', 'Text', 'text, [num_bytes]', 'Returns the first bytes of a text', 's', ([t, n], cx) => dbcs(cx) ? joinBytes(bytes(str(t)), 0, count(n)) : str(t).slice(0, count(n)));
const right = (s: string, k: number) => (k >= s.length ? s : s.slice(s.length - k));
def('RIGHT', 'Text', 'text, [num_chars]', 'Returns the last characters of a text', 's', ([t, n]) => right(str(t), count(n)));
def('RIGHTB', 'Text', 'text, [num_bytes]', 'Returns the last bytes of a text', 's', ([t, n], cx) => { const s = str(t), k = count(n); if (!dbcs(cx)) return right(s, k); const b = bytes(s); return joinBytes(b, Math.max(0, b.length - k), b.length); });
const span = (a: Scalar, n: Scalar): [number, number] => { const i = int(a), k = int(n); if (i < 1 || k < 0) throw ERR.VALUE; return [i - 1, k]; };
def('MID', 'Text', 'text, start_num, num_chars', 'Returns characters from the middle of a text', 's', ([t, a, n]) => { const s = str(t), [i, k] = span(a, n); return s.substr(i, k); });
def('MIDB', 'Text', 'text, start_num, num_bytes', 'Returns bytes from the middle of a text', 's', ([t, a, n], cx) => { const s = str(t), [i, k] = span(a, n); return dbcs(cx) ? joinBytes(bytes(s), i, i + k) : s.substr(i, k); });
def('REPLACE', 'Text', 'old_text, start_num, num_chars, new_text', 'Replaces part of a text, by position, with another text', 's', ([t, a, n, w]) => { const s = str(t), [i, k] = span(a, n); return long(s.slice(0, i) + str(w) + s.slice(i + k)); });
def('REPLACEB', 'Text', 'old_text, start_num, num_bytes, new_text', 'Replaces part of a text, by byte position, with another text', 's', ([t, a, n, w], cx) => {
  const s = str(t), [i, k] = span(a, n);
  if (!dbcs(cx)) return long(s.slice(0, i) + str(w) + s.slice(i + k));
  const b = bytes(s); return long(joinBytes(b, 0, i) + str(w) + joinBytes(b, i + k, b.length));
});
const startAt = (v: Scalar | undefined, len: number) => { const n = v === undefined ? 1 : int(v); if (n < 1 || n > len + 1) throw ERR.VALUE; return n - 1; };
function find(needle: string, hay: string, from: number): number { const i = hay.indexOf(needle, from); if (i < 0) throw ERR.VALUE; return i + 1; }
function search(needle: string, hay: string, from: number): number {
  const re = wildcard(needle);
  if (!re) return find(fold(needle), fold(hay), from);
  const i = re.find(hay, from);
  if (i < 0) throw ERR.VALUE;
  return i + 1;
}
const inBytes = (f: typeof find) => ([a, t, n]: Scalar[], cx: EvalContext) => {
  const s = str(t);
  if (!dbcs(cx)) return f(str(a), s, startAt(n, s.length));
  const from = startAt(n, lenB(s));
  let i = 0; for (let w = 0; w < from && i < s.length; i++) w += lenB(s[i]);
  return lenB(s.slice(0, f(str(a), s, i) - 1)) + 1;
};
def('FIND', 'Text', 'find_text, within_text, [start_num]', 'Finds one text within another (case-sensitive) and returns its position', 's', ([a, t, n]) => { const s = str(t); return find(str(a), s, startAt(n, s.length)); });
def('SEARCH', 'Text', 'find_text, within_text, [start_num]', 'Finds one text within another, ignoring case and allowing wildcards', 's', ([a, t, n]) => { const s = str(t); return search(str(a), s, startAt(n, s.length)); });
def('FINDB', 'Text', 'find_text, within_text, [start_num]', 'Finds one text within another (case-sensitive) and returns its byte position', 's', inBytes(find));
def('SEARCHB', 'Text', 'find_text, within_text, [start_num]', 'Finds one text within another, ignoring case, and returns its byte position', 's', inBytes(search));
def('SUBSTITUTE', 'Text', 'text, old_text, new_text, [instance_num]', 'Replaces occurrences of a text with another text', 's', ([t, a, b, n]) => {
  const s = str(t), o = str(a), w = str(b);
  if (n === undefined) return o ? long(s.split(o).join(w)) : s;
  let k = int(n);
  if (k < 1) throw ERR.VALUE;
  if (!o) return s;
  for (let i = s.indexOf(o); i >= 0; i = s.indexOf(o, i + o.length)) if (--k === 0) return long(s.slice(0, i) + w + s.slice(i + o.length));
  return s;
});

// ---- joining and splitting --------------------------------------------------------------------------------------
def('CONCATENATE', 'Text', 'text1, [text2], ...', 'Joins several texts into one', 's', (a) => long(a.map(str).join('')));
def('CONCAT', 'Text', 'text1, [text2], ...', 'Joins the texts of several values, ranges and arrays', 'a', (a) => { let s = ''; eachValue(a, (v) => { s += str(v); if (s.length > MAX_TEXT) throw ERR.VALUE; }); return s; });
def('TEXTJOIN', 'Text', 'delimiter, ignore_empty, text1, [text2], ...', 'Joins texts with a delimiter between them, optionally skipping empty ones', 'asa', ([d, ig, ...rest]) => {
  if (d instanceof CellError) throw d;
  const ds = grid(d).flat().map(str), skip = opt(ig, bool, true);
  let out = '', n = 0;
  const add = (v: Scalar) => {
    const s = str(v);
    if (skip && s === '') return;
    if (n) out += ds[(n - 1) % ds.length];
    out += s; n++;
    if (out.length > MAX_TEXT) throw ERR.VALUE;
  };
  if (skip) eachValue(rest, add);
  else for (const v of rest) for (const r of grid(v)) r.forEach(add);
  return out;
});
const esc = (s: string) => s.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&');
/** Delimiters as one expression; the longest wins where several match. Null when a delimiter is empty. */
function delimiters(v: Value, ci: boolean): RegExp | null {
  const l = grid(v).flat().map(str);
  if (l.some((x) => x === '')) return null;
  return new RegExp(l.sort((a, b) => b.length - a.length).map(esc).join('|'), ci ? 'gi' : 'g');
}
const mode01 = (v: Scalar | undefined) => { const m = opt(v, int, 0); if (m !== 0 && m !== 1) throw ERR.VALUE; return m === 1; };
const around = (after: boolean) => ([t, d, n, mm, me, nf]: any[]): Value => {
  if (d instanceof CellError) throw d;
  const s = str(t), k = opt(n, int, 1), ci = mode01(mm), end = mode01(me);
  if (k === 0 || (s.length > 0 && Math.abs(k) > s.length)) throw ERR.VALUE;
  const re = delimiters(d, ci);
  if (!re) return (k > 0) === after ? s : '';
  const hits: [number, number][] = [];
  for (const m of s.matchAll(re)) hits.push([m.index!, m.index! + m[0].length]);
  if (end) { if (k > 0) hits.push([s.length, s.length]); else hits.unshift([0, 0]); }
  const h = hits[k > 0 ? k - 1 : hits.length + k];
  if (!h) { if (nf === undefined || nf === null) throw ERR.NA; return nf; }
  return after ? s.slice(h[1]) : s.slice(0, h[0]);
};
def('TEXTBEFORE', 'Text', 'text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found]', 'Returns the text that comes before a delimiter', 'sasssa', around(false));
def('TEXTAFTER', 'Text', 'text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found]', 'Returns the text that comes after a delimiter', 'sasssa', around(true));
def('TEXTSPLIT', 'Text', 'text, col_delimiter, [row_delimiter], [ignore_empty], [match_mode], [pad_with]', 'Splits a text into columns and rows at delimiters', 'saassa', ([t, cd, rd, ig, mm, pad]) => {
  const s = str(t), skip = opt(ig, bool, false), ci = mode01(mm);
  if (cd instanceof CellError) throw cd;
  if (rd instanceof CellError) throw rd;
  if (cd === null && (rd === undefined || rd === null)) throw ERR.VALUE;
  const re = (d: Value | undefined) => { if (d === undefined || d === null) return null; const r = delimiters(d, ci); if (!r) throw ERR.VALUE; return r; };
  const c = re(cd), r = re(rd);
  const cut = (x: string, by: RegExp | null) => { const l = by ? x.split(by) : [x]; return skip ? l.filter((y) => y !== '') : l; };
  const rows = cut(s, r).map((x) => cut(x, c)).filter((x) => x.length);
  if (!rows.length) throw ERR.CALC;
  const w = Math.max(...rows.map((x) => x.length)), p = pad === undefined || pad === null ? ERR.NA : scalar(pad);
  return rows.map((x) => Array.from({ length: w }, (_, j) => (j < x.length ? x[j] : p)));
});

// ---- conversion -------------------------------------------------------------------------------------------------
def('TEXT', 'Text', 'value, format_text', 'Formats a number or date as text with a number format code', 's', ([v, f], cx) => {
  const code = str(f);
  if (typeof v === 'boolean') return str(v);
  let x: Scalar = v ?? 0;
  if (typeof x === 'string') { const n = textToNumber(x, cx.wb.locale); if (n !== null) x = n; }
  if (code === '') return '';
  if (/^general$/i.test(code) && typeof x === 'string') return x;
  const s = formatValue(x, code, cx.wb.locale).text;
  if (typeof x === 'number' && s === '########') throw ERR.VALUE;
  return s;
});
def('VALUE', 'Text', 'text', 'Converts a text that represents a number, date or time to a number', 's', ([v], cx) => {
  if (typeof v === 'boolean') throw ERR.VALUE;
  if (typeof v !== 'string') return num(v);
  const n = textToNumber(v, cx.wb.locale);
  if (n === null) throw ERR.VALUE;
  return n;
});
def('NUMBERVALUE', 'Text', 'text, [decimal_separator], [group_separator]', 'Converts text to a number using the separators you give', 's', ([t, d, g], cx) => {
  const dec = d === undefined ? cx.wb.locale.decimal : str(d)[0], grp = g === undefined ? cx.wb.locale.group : str(g)[0];
  if (!dec || (g !== undefined && !grp) || dec === grp) throw ERR.VALUE;
  let s = str(t).replace(/[ \t\r\n]/g, '');
  if (s === '') return 0;
  const pct = /%*$/.exec(s)![0].length;
  if (pct) s = s.slice(0, -pct);
  const i = s.indexOf(dec);
  let whole = i < 0 ? s : s.slice(0, i);
  const frac = i < 0 ? '' : s.slice(i + 1);
  if (grp) whole = whole.split(grp).join('');
  const x = whole + (i < 0 ? '' : '.' + frac);
  const n = /^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(x) ? +x : null;
  if (n === null || !Number.isFinite(n)) throw ERR.VALUE;
  return pct ? +(n / Math.pow(100, pct)).toPrecision(15) : n;
});
const quote = (v: Scalar) => (typeof v === 'string' ? `"${v.replace(/"/g, '""')}"` : v instanceof CellError ? v.code : str(v));
const plain = (v: Scalar) => (v instanceof CellError ? v.code : str(v));
const strict = (f: Scalar | undefined) => { const n = f === undefined ? 0 : int(f); if (n !== 0 && n !== 1) throw ERR.VALUE; return n === 1; };
def('VALUETOTEXT', 'Text', 'value, [format]', 'Returns the text of any value; format 1 adds quotes to texts', 'es', ([v, f]) => (strict(f) ? quote(v) : plain(v)));
def('ARRAYTOTEXT', 'Text', 'array, [format]', 'Returns the text of all values in an array; format 1 gives array constant syntax', 'as', ([a, f]) => {
  const m = grid(a);
  return long(strict(f) ? `{${m.map((r) => r.map(quote).join(',')).join(';')}}` : m.map((r) => r.map(plain).join(', ')).join(', '));
});
function fixed(n: number, d: number, group: string): string {
  if (d > 127) throw ERR.VALUE;
  let s: string;
  if (d >= 0) s = toFixedDec(Math.abs(n), d);
  else { const k = Math.pow(10, -d); s = toFixedDec(Math.abs(n) / k, 0); if (s !== '0') s += '0'.repeat(-d); }
  return group ? s.replace(/^\d+/, (x) => x.replace(/\B(?=(\d{3})+(?!\d))/g, group)) : s;
}
const nonzero = (s: string) => /[1-9]/.test(s);
def('FIXED', 'Text', 'number, [decimals], [no_commas]', 'Rounds a number to a number of decimals and returns it as text', 's', ([n, d, nc], cx) => {
  const x = num(n), s = fixed(x, d === undefined ? 2 : int(d), nc !== undefined && bool(nc) ? '' : ',');
  return localise((x < 0 && nonzero(s) ? '-' : '') + s, cx);
});
def('DOLLAR', 'Text', 'number, [decimals]', 'Converts a number to text in currency format', 's', ([n, d], cx) => {
  const x = num(n), L = cx.wb.locale, s = localise(fixed(x, d === undefined ? 2 : int(d), ','), cx), neg = x < 0 && nonzero(s);
  if (L.currencyAfter) return `${neg ? '-' : ''}${s} ${L.currency}`;
  return neg ? `(${L.currency}${s})` : L.currency + s;
});
const localise = (s: string, cx: EvalContext) => { const L = cx.wb.locale; return L.decimal === '.' && L.group === ',' ? s : s.replace(/[.,]/g, (c) => (c === '.' ? L.decimal : L.group)); };

const THAI = ['ศูนย์', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า'], THAI10 = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น', 'แสน'];
function thai(s: string): string {
  s = s.replace(/^0+/, '');
  if (s.length > 6) return thai(s.slice(0, -6)) + 'ล้าน' + thai(s.slice(-6));
  let out = '';
  for (let i = 0; i < s.length; i++) {
    const d = +s[i], p = s.length - 1 - i;
    if (!d) continue;
    if (p === 1) out += (d === 1 ? '' : d === 2 ? 'ยี่' : THAI[d]) + 'สิบ';
    else if (p === 0 && d === 1 && s.length > 1) out += 'เอ็ด';
    else out += THAI[d] + THAI10[p];
  }
  return out;
}
def('BAHTTEXT', 'Text', 'number', 'Spells a number in Thai as an amount of baht', 's', ([n]) => {
  const x = num(n), [a, b] = toFixedDec(Math.abs(x), 2).split('.'), baht = thai(a), st = thai(b);
  if (!baht && !st) return 'ศูนย์บาทถ้วน';
  return (x < 0 ? 'ลบ' : '') + (baht ? baht + 'บาท' : '') + (st ? st + 'สตางค์' : 'ถ้วน');
});

// ---- full-width and half-width ----------------------------------------------------------------------------------
const HALF = '｡｢｣､･ｦｧｨｩｪｫｬｭｮｯｰｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜﾝﾞﾟ';
const FULL = '。「」、・ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン゛゜';
const toHalf = new Map<string, string>(), toFull = new Map<string, string>();
[...HALF].forEach((h, i) => { toHalf.set(FULL[i], h); toFull.set(h, FULL[i]); });
for (const c of 'カキクケコサシスセソタチツテトハヒフヘホ') { const f = String.fromCharCode(c.charCodeAt(0) + 1), h = toHalf.get(c)! + 'ﾞ'; toHalf.set(f, h); toFull.set(h, f); }
for (const c of 'ハヒフヘホ') { const f = String.fromCharCode(c.charCodeAt(0) + 2), h = toHalf.get(c)! + 'ﾟ'; toHalf.set(f, h); toFull.set(h, f); }
toHalf.set('ヴ', 'ｳﾞ'); toFull.set('ｳﾞ', 'ヴ'); toHalf.set('\u3000', ' '); toFull.set(' ', '\u3000');
def('ASC', 'Text', 'text', 'Converts full-width letters and katakana to half-width', 's', ([t]) =>
  str(t).replace(/[\uff01-\uff5e\u3000-\u30ff]/g, (c) => c >= '\uff01' ? String.fromCharCode(c.charCodeAt(0) - 0xfee0) : toHalf.get(c) ?? c));
def('DBCS', 'Text', 'text', 'Converts half-width letters and katakana to full-width', 's', ([t]) =>
  str(t).replace(/[ｶ-ﾄﾊ-ﾎｳ]ﾞ|[ﾊ-ﾎ]ﾟ|[\uff61-\uff9f ]/g, (c) => toFull.get(c) ?? [...c].map((x) => toFull.get(x) ?? x).join('')).replace(/[!-~]/g, (c) => String.fromCharCode(c.charCodeAt(0) + 0xfee0)));
alias('JIS', 'DBCS', 'Text');
def('PHONETIC', 'Text', 'reference', 'Returns the phonetic (furigana) text of a cell, or its own text when it has none', 'a', ([v]) => { const x = scalar(v); if (x instanceof CellError) throw x; return typeof x === 'string' ? x : ''; });

// ---- regular expressions ----------------------------------------------------------------------------------------
const POSIX: Record<string, string> = { alpha: 'a-zA-Z', digit: '0-9', alnum: 'a-zA-Z0-9', upper: 'A-Z', lower: 'a-z', space: '\\s', blank: ' \\t', punct: '!-\\/:-@\\[-`\\{-~', xdigit: '0-9A-Fa-f', word: '\\w', cntrl: '\\x00-\\x1f\\x7f', print: ' -~', graph: '!-~', ascii: '\\x00-\\x7f' };
/** Rewrite PCRE2 syntax to what `RegExp` understands in unicode mode. */
function translate(p: string): { src: string; flags: string } {
  let out = '', flags = '', i = 0, inClass = false, free = false;
  const lead = /^\(\?([imsxn]+)\)/.exec(p);
  if (lead) { i = lead[0].length; for (const f of lead[1]) { if ('ims'.includes(f)) flags += f; else if (f === 'x') free = true; else throw ERR.VALUE; } }
  while (i < p.length) {
    const c = p[i];
    if (c === '\\') {
      const n = p[i + 1];
      if (n === undefined) throw ERR.VALUE;
      i += 2;
      if (n === 'Q') { const e = p.indexOf('\\E', i); out += esc(p.slice(i, e < 0 ? undefined : e)); i = e < 0 ? p.length : e + 2; continue; }
      if (n === 'E') continue;
      if (n === 'x') {
        const m = /^(?:\{([0-9a-f]+)\}|([0-9a-f]{0,2}))/i.exec(p.slice(i))!;
        out += `\\u{${m[1] ?? (m[2] || '0')}}`; i += m[0].length; continue;
      }
      if (n === 'h') { out += inClass ? ' \\t\\u00a0\\u2000-\\u200a\\u202f\\u3000' : '[ \\t\\u00a0\\u2000-\\u200a\\u202f\\u3000]'; continue; }
      if (n === 'v') { out += inClass ? '\\n\\v\\f\\r\\u0085\\u2028\\u2029' : '[\\n\\v\\f\\r\\u0085\\u2028\\u2029]'; continue; }
      if (n === 'e') { out += '\\x1b'; continue; }
      if (n === 'a') { out += '\\x07'; continue; }
      if (n === 'p' || n === 'P') { const m = /^(?:\{(\^?)([^}]+)\}|([A-Z]))/.exec(p.slice(i)); if (!m) throw ERR.VALUE; i += m[0].length; const nm = m[2] ?? m[3]; out += `\\${m[1] ? 'P' : n}{${/^(?:L|M|N|P|S|Z|C)[a-z]?$|=|^(?:Alphabetic|Any|ASCII|Emoji)/.test(nm) ? nm : 'Script=' + nm}}`; continue; }
      if (inClass) { out += 'dDwWsSbnrtf0'.includes(n) || /[\^$\\.*+?()[\]{}|/-]/.test(n) ? '\\' + n : n; continue; }
      if (n === 'A') { out += '(?<![\\s\\S])'; continue; }
      if (n === 'z') { out += '(?![\\s\\S])'; continue; }
      if (n === 'Z') { out += '(?=\\n?(?![\\s\\S]))'; continue; }
      if (n === 'R') { out += '(?:\\r\\n|[\\n\\v\\f\\r\\u0085\\u2028\\u2029])'; continue; }
      if (n === 'N') { out += '[^\\n]'; continue; }
      if (n === 'g') { const m = /^\{?(\d+)\}?/.exec(p.slice(i)); if (!m) throw ERR.VALUE; i += m[0].length; out += `(?:\\${m[1]})`; continue; }
      if ('KGCX'.includes(n)) throw ERR.VALUE;
      out += /[dDwWsSbBnrtfk\d]/.test(n) || /[\^$\\.*+?()[\]{}|/]/.test(n) ? '\\' + n : n;
      continue;
    }
    if (inClass) {
      if (c === '[' && p[i + 1] === ':') { const m = /^\[:(\^?)([a-z]+):\]/.exec(p.slice(i)); if (m) { const s = POSIX[m[2]]; if (!s || m[1]) throw ERR.VALUE; out += s; i += m[0].length; continue; } }
      if (c === ']') inClass = false;
      out += c === '[' ? '\\[' : c; i++; continue;
    }
    if (c === '[') { inClass = true; out += c; i++; if (p[i] === '^') { out += '^'; i++; } if (p[i] === ']') { out += '\\]'; i++; } continue; }
    if (free && /\s/.test(c)) { i++; continue; }
    if (free && c === '#') { const e = p.indexOf('\n', i); i = e < 0 ? p.length : e + 1; continue; }
    if (c === '(' && p[i + 1] === '?') {
      const r = p.slice(i);
      let m: RegExpExecArray | null;
      if ((m = /^\(\?#[^)]*\)/.exec(r))) { i += m[0].length; continue; }
      if (r.startsWith('(?P<')) { out += '(?<'; i += 4; continue; }
      if ((m = /^\(\?P=(\w+)\)/.exec(r))) { out += `\\k<${m[1]}>`; i += m[0].length; continue; }
      if (r.startsWith('(?>')) { out += '(?:'; i += 3; continue; }
      if ((m = /^\(\?'(\w+)'/.exec(r))) { out += `(?<${m[1]}>`; i += m[0].length; continue; }
      if (!/^\(\?(?::|=|!|<|[ims]*(?:-[ims]+)?:)/.test(r)) throw ERR.VALUE;
      out += '(?'; i += 2; continue;
    }
    if (c === '{') { const m = /^\{(\d*)(,?)(\d*)\}/.exec(p.slice(i)); if (m && (m[1] || m[3])) { out += `{${m[1] || 0}${m[2]}${m[3]}}`; i += m[0].length; if (p[i] === '+') i++; } else { out += '\\{'; i++; } continue; }
    if (c === '}' || c === ']') { out += '\\' + c; i++; continue; }
    if (c === '*' || c === '+' || c === '?') { out += c; i++; if (p[i] === '+') i++; else if (p[i] === '?') { out += '?'; i++; } continue; } // possessive quantifiers behave greedily
    out += c; i++;
  }
  return { src: out, flags };
}
const regexCache = new Map<string, RegExp | null>();
/** Compile an Excel (PCRE2) pattern, or throw #VALUE!. The result is global and stateful: reset `lastIndex`. */
export function regex(pattern: string, ignoreCase: boolean): RegExp {
  const key = (ignoreCase ? 'i' : 'c') + pattern;
  let re = regexCache.get(key);
  if (re === undefined) {
    try { const { src, flags } = translate(pattern); re = new SafeRegExp(src, [...new Set('gu' + flags + (ignoreCase ? 'i' : ''))].join('')); } catch { re = null; }
    if (regexCache.size > 500) regexCache.clear();
    regexCache.set(key, re);
  }
  if (!re) throw ERR.VALUE;
  re.lastIndex = 0;
  return re;
}
def('REGEXTEST', 'Text', 'text, pattern, [case_sensitivity]', 'Checks whether any part of a text matches a regular expression', 's', ([t, p, c]) => regex(str(p), mode01(c)).test(str(t)));
def('REGEXEXTRACT', 'Text', 'text, pattern, [return_mode], [case_sensitivity]', 'Extracts the text that matches a regular expression: 0 first match, 1 all matches, 2 capture groups', 's', ([t, p, m, c]) => {
  const re = regex(str(p), mode01(c)), s = str(t), mode = opt(m, int, 0);
  if (mode < 0 || mode > 2) throw ERR.VALUE;
  if (mode === 1) { const l = [...s.matchAll(re)].map((x) => x[0]); if (!l.length) throw ERR.NA; return [l]; }
  const h = re.exec(s);
  if (!h) throw ERR.NA;
  return mode === 0 ? h[0] : h.length > 1 ? [h.slice(1).map((x) => x ?? '')] : h[0];
});
def('REGEXREPLACE', 'Text', 'text, pattern, replacement, [occurrence], [case_sensitivity]', 'Replaces text that matches a regular expression; $1 inserts a capture group', 's', ([t, p, r, n, c]) => {
  const re = regex(str(p), mode01(c)), s = str(t), w = str(r), k = opt(n, int, 0);
  const hits = [...s.matchAll(re)], pick = k > 0 ? hits[k - 1] : k < 0 ? hits[hits.length + k] : null;
  if (k && !pick) return s;
  let out = '', at = 0;
  for (const h of pick ? [pick] : hits) {
    out += s.slice(at, h.index) + w.replace(/\$(?:\$|(\d{1,2})|\{(\w+)\})|\\(\d)/g, (x, a?: string, b?: string, d?: string) => {
      const g = a ?? b ?? d;
      if (g === undefined) return '$';
      if (/^\d+$/.test(g)) { if (+g >= h.length) { if (g.length > 1 && +g[0] < h.length) return (h[+g[0]] ?? '') + g.slice(1); throw ERR.VALUE; } return h[+g] ?? ''; }
      return h.groups?.[g] ?? '';
    });
    at = h.index! + h[0].length;
  }
  return long(out + s.slice(at));
});
