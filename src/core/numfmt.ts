import { CellError } from './errors.js';
import { serialToParts } from './dates.js';
import { EN, getLocale, type Locale } from './locale.js';
import type { Scalar } from './formula/values.js';

export interface Formatted {
  text: string;
  /** Colour from a `[Red]`-style section tag. */
  color?: string;
  /** Position in `text` where a `*x` fill expands, and the fill character. */
  fillAt?: number; fill?: string;
}
type Tok =
  | { t: 'lit'; s: string } | { t: 'fill'; s: string } | { t: 'pad'; s: string } | { t: 'at' } | { t: 'gen' }
  | { t: 'num'; s: string } | { t: 'dot' } | { t: 'comma' } | { t: 'pct' } | { t: 'exp'; s: string } | { t: 'slash' }
  | { t: 'date'; s: string } | { t: 'elapsed'; s: string } | { t: 'ampm'; s: string } | { t: 'frac'; n: number };
interface Section {
  toks: Tok[]; color?: string; cond?: { op: string; v: number };
  kind: 'num' | 'date' | 'text' | 'gen' | 'frac';
  int: string; dec: string; scale: number; group: boolean; pct: number; exp?: string; secDec: number; h12: boolean;
  /** Fixed denominator, e.g. 8 in `# ?/8`. */ den?: number;
  /** Language of month and day names from `[$-407]`. */ lang?: string;
}
const COLORS: Record<string, string> = { black: '#000000', blue: '#0000ff', cyan: '#00ffff', green: '#00ff00', magenta: '#ff00ff', red: '#ff0000', white: '#ffffff', yellow: '#ffff00' };
const INDEXED = ['#000000', '#ffffff', '#ff0000', '#00ff00', '#0000ff', '#ffff00', '#ff00ff', '#00ffff', '#800000', '#008000', '#000080', '#808000', '#800080', '#008080', '#c0c0c0', '#808080',
  '#9999ff', '#993366', '#ffffcc', '#ccffff', '#660066', '#ff8080', '#0066cc', '#ccccff', '#000080', '#ff00ff', '#ffff00', '#00ffff', '#800080', '#800000', '#008080', '#0000ff',
  '#00ccff', '#ccffff', '#ccffcc', '#ffff99', '#99ccff', '#ff99cc', '#cc99ff', '#ffcc99', '#3366ff', '#33cccc', '#99cc00', '#ffcc00', '#ff9900', '#ff6600', '#666699', '#969696', '#003366', '#339966', '#003300', '#333300', '#993300', '#993366', '#333399', '#333333'];

/** Windows language ids that occur in `[$-...]` tags. */
const LCID: Record<number, string> = {
  0x401: 'ar-SA', 0x402: 'bg-BG', 0x403: 'ca-ES', 0x404: 'zh-TW', 0x405: 'cs-CZ', 0x406: 'da-DK', 0x407: 'de-DE', 0x408: 'el-GR', 0x409: 'en-US', 0x40a: 'es-ES', 0xc0a: 'es-ES', 0x40b: 'fi-FI', 0x40c: 'fr-FR', 0x40d: 'he-IL', 0x40e: 'hu-HU', 0x40f: 'is-IS',
  0x410: 'it-IT', 0x411: 'ja-JP', 0x412: 'ko-KR', 0x413: 'nl-NL', 0x414: 'nb-NO', 0x415: 'pl-PL', 0x416: 'pt-BR', 0x418: 'ro-RO', 0x419: 'ru-RU', 0x41a: 'hr-HR', 0x41b: 'sk-SK', 0x41d: 'sv-SE', 0x41e: 'th-TH', 0x41f: 'tr-TR', 0x421: 'id-ID', 0x422: 'uk-UA',
  0x424: 'sl-SI', 0x425: 'et-EE', 0x426: 'lv-LV', 0x427: 'lt-LT', 0x42a: 'vi-VN', 0x439: 'hi-IN', 0x804: 'zh-CN', 0x807: 'de-CH', 0x809: 'en-GB', 0x80a: 'es-MX', 0x80c: 'fr-BE', 0x816: 'pt-PT', 0xc07: 'de-AT', 0xc09: 'en-AU', 0xc0c: 'fr-CA', 0x1009: 'en-CA', 0x4009: 'en-IN',
};
function splitSections(code: string): string[] {
  const out: string[] = [];
  let cur = '', q = false, b = false;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (ch === '\\' && !q) { cur += ch + (code[++i] ?? ''); continue; }
    if (ch === '"') q = !q;
    else if (!q && ch === '[') b = true;
    else if (!q && ch === ']') b = false;
    if (ch === ';' && !q && !b) { out.push(cur); cur = ''; } else cur += ch;
  }
  out.push(cur);
  return out;
}
function parseSection(s: string): Section {
  const toks: Tok[] = [];
  const sec: Section = { toks, kind: 'num', int: '', dec: '', scale: 0, group: false, pct: 0, secDec: 0, h12: false };
  let isDate = false, hasNum = false;
  const lit = (x: string) => { const l = toks[toks.length - 1]; if (l?.t === 'lit') l.s += x; else toks.push({ t: 'lit', s: x }); };
  let i = 0;
  const fractional = () => { const f = /^\.(0+)/.exec(s.slice(i)); if (f) { toks.push({ t: 'frac', n: f[1].length }); sec.secDec = f[1].length; i += f[0].length; } };
  while (i < s.length) {
    const ch = s[i], rest = s.slice(i);
    let m: RegExpExecArray | null;
    if (ch === '"') { const e = s.indexOf('"', i + 1); lit(s.slice(i + 1, e < 0 ? undefined : e)); i = e < 0 ? s.length : e + 1; continue; }
    if (ch === '\\') { lit(s[i + 1] ?? ''); i += 2; continue; }
    if (ch === '_') { toks.push({ t: 'pad', s: s[i + 1] ?? ' ' }); i += 2; continue; }
    if (ch === '*') { toks.push({ t: 'fill', s: s[i + 1] ?? ' ' }); i += 2; continue; }
    if (ch === '[') {
      const e = s.indexOf(']', i);
      if (e < 0) { lit(ch); i++; continue; }
      const b = s.slice(i + 1, e), lo = b.toLowerCase();
      i = e + 1;
      if (COLORS[lo]) sec.color = COLORS[lo];
      else if ((m = /^color\s*(\d+)$/i.exec(b))) sec.color = INDEXED[+m[1] - 1];
      else if ((m = /^(<=|>=|<>|<|>|=)\s*(-?[\d.]+)$/.exec(b))) sec.cond = { op: m[1], v: +m[2] };
      else if (/^(h+|m+|s+)$/i.test(b)) { toks.push({ t: 'elapsed', s: lo }); isDate = true; if (lo[0] === 's') fractional(); }
      else if (b[0] === '$') { const c = b.slice(1).split('-')[0]; if (c) lit(c); const id = LCID[parseInt(b.split('-').pop()!, 16) & 0xffff]; if (id && b.includes('-')) sec.lang = id; }
      continue;
    }
    if ((m = /^general/i.exec(rest))) { toks.push({ t: 'gen' }); i += 7; continue; }
    if ((m = /^(am\/pm|a\/p)/i.exec(rest))) { toks.push({ t: 'ampm', s: m[0] }); sec.h12 = true; isDate = true; i += m[0].length; continue; }
    if ((m = /^(y+|m+|d+|h+|s+|e+(?![+-])|b{2,4})/i.exec(rest)) && !(/^e/i.test(rest) && hasNum)) {
      toks.push({ t: 'date', s: m[0].toLowerCase().replace(/^e+$/, 'yyyy') }); isDate = true; i += m[0].length;
      if (/^s/i.test(m[0])) fractional();
      continue;
    }
    if (hasNum && (m = /^e[+-][0#?]+/i.exec(rest))) { sec.exp = m[0]; toks.push({ t: 'exp', s: m[0] }); i += m[0].length; continue; }
    if (ch === '/' && hasNum && !isDate && (m = /^\/\s*([1-9]\d*)/.exec(rest))) { toks.push({ t: 'slash' }, { t: 'num', s: m[1] }); sec.den = +m[1]; i += m[0].length; continue; }
    if ((m = /^[0#?]+/.exec(rest))) { toks.push({ t: 'num', s: m[0] }); hasNum = true; i += m[0].length; continue; }
    if (ch === '.') { toks.push({ t: 'dot' }); i++; continue; }
    if (ch === ',') { toks.push({ t: 'comma' }); i++; continue; }
    if (ch === '%') { sec.pct++; toks.push({ t: 'pct' }); i++; continue; }
    if (ch === '@') { toks.push({ t: 'at' }); i++; continue; }
    if (ch === '/' && hasNum && !isDate) { toks.push({ t: 'slash' }); i++; continue; }
    lit(ch); i++;
  }
  if (isDate) {
    sec.kind = 'date';
    // `m` after hours or before seconds means minutes
    const d = toks.filter((t): t is Extract<Tok, { t: 'date' | 'elapsed' }> => t.t === 'date' || t.t === 'elapsed');
    d.forEach((t, i) => {
      if (t.t === 'date' && t.s[0] === 'm' && t.s.length <= 2 && ((i > 0 && d[i - 1].s[0] === 'h') || (i < d.length - 1 && d[i + 1].s[0] === 's'))) t.s = t.s.replace(/m/g, 'n');
    });
    for (let i = 0; i < toks.length; i++) { const t = toks[i]; if (t.t === 'dot') toks[i] = { t: 'lit', s: '.' }; else if (t.t === 'comma') toks[i] = { t: 'lit', s: ',' }; else if (t.t === 'num') toks[i] = { t: 'lit', s: t.s }; }
    return sec;
  }
  if (toks.some((t) => t.t === 'gen')) { sec.kind = 'gen'; return sec; }
  if (toks.some((t) => t.t === 'at')) { sec.kind = 'text'; return sec; }
  if (toks.some((t) => t.t === 'slash')) { sec.kind = 'frac'; return sec; }
  // number layout: digits before/after the dot, commas as grouping or scaling
  let seenDot = false, lastNum = -1;
  toks.forEach((t, i) => { if (t.t === 'num') lastNum = i; });
  toks.forEach((t, i) => {
    if (t.t === 'dot' ) { if (seenDot) toks[i] = { t: 'lit', s: '.' }; seenDot = true; }
    else if (t.t === 'num' && !toks.slice(0, i).some((x) => x.t === 'exp')) { if (seenDot) sec.dec += t.s; else sec.int += t.s; }
    else if (t.t === 'comma') {
      if (lastNum < 0) toks[i] = { t: 'lit', s: ',' };
      else if (i > lastNum || (toks[i + 1]?.t === 'dot' && !seenDot) || (toks[i + 1]?.t === 'comma' && !toks.slice(i).some((x) => x.t === 'num'))) sec.scale++;
      else if (toks.slice(0, i).some((x) => x.t === 'num')) sec.group = true;
    }
  });
  return sec;
}
const cache = new Map<string, Section[]>();
function sections(code: string): Section[] {
  let s = cache.get(code);
  if (!s) { s = splitSections(code).map(parseSection); if (cache.size > 2000) cache.clear(); cache.set(code, s); }
  return s;
}
/** Date/time, number or text nature of a format code. */
export function formatKind(code: string | undefined): 'general' | 'number' | 'percent' | 'currency' | 'date' | 'time' | 'datetime' | 'text' | 'fraction' | 'scientific' {
  if (!code || /^general$/i.test(code)) return 'general';
  const s = sections(code)[0];
  if (s.kind === 'date') {
    const d = s.toks.some((t) => t.t === 'date' && /[ymd]/.test(t.s)), h = s.toks.some((t) => t.t === 'elapsed' || (t.t === 'date' && /[hns]/.test(t.s)));
    return d && h ? 'datetime' : d ? 'date' : 'time';
  }
  if (s.kind === 'text') return 'text';
  if (s.kind === 'frac') return 'fraction';
  if (s.kind === 'gen') return 'general';
  if (s.pct) return 'percent';
  if (s.exp) return 'scientific';
  return /[$€£¥₹₩₽₺]/.test(code) ? 'currency' : 'number';
}
export const isDateFormat = (code: string | undefined) => { const k = formatKind(code); return k === 'date' || k === 'time' || k === 'datetime'; };

/** General display, limited to about 11 characters as in a default-width Excel cell. */
export function generalNumber(n: number, L: Locale = EN, digits = 11): string {
  if (n === 0) return '0';
  const a = Math.abs(n);
  let s: string;
  if (Number.isInteger(n) && a < 1e11) s = String(n);
  else if (a >= 1e11 || a < 1e-9) s = sci(n, 5);
  else {
    const intLen = a >= 1 ? Math.floor(Math.log10(a)) + 1 : 1;
    s = toFixedDec(a, Math.max(0, Math.min(digits - 1 - intLen, 20)));
    if (s.includes('.')) s = s.replace(/\.?0+$/, '');
    if (s.length > 11 && !s.includes('.')) s = sci(a, 5);
    else if (a < 1e-4 && +s !== +a.toPrecision(digits - 1)) s = sci(a, 5);
    if (n < 0) s = '-' + s;
  }
  return L.decimal === '.' ? s : s.replace('.', L.decimal);
}
/** A General number shortened to fit: fewer decimals first, then scientific notation. `fits` measures a text; null when nothing fits. */
export function fitNumber(n: number, L: Locale, fits: (t: string) => boolean): string | null {
  let last = ''; for (let d = 11; d > 1; d--) { const t = generalNumber(n, L, d); if (t !== last && fits(t) && (Math.abs(n) < 1 ? /[1-9]/.test(t) : true)) return t; last = t; }
  for (let d = 5; d >= 0; d--) { const t = sci(n, d), q = L.decimal === '.' ? t : t.replace('.', L.decimal); if (fits(q)) return q; } return Math.abs(n) < 0.5 && fits('0') ? '0' : null;
}
function sci(n: number, d: number): string {
  const [m, e] = n.toExponential(d).split('e');
  const x = +e;
  return `${m.includes('.') ? m.replace(/\.?0+$/, '') : m}E${x < 0 ? '-' : '+'}${String(Math.abs(x)).padStart(2, '0')}`;
}
/** The 15 significant decimal digits Excel works with: a = d[0].d[1..] x 10^e. */
function decimal(a: number): { d: string; e: number } {
  if (a === 0) return { d: '0', e: 0 };
  const s = a.toExponential(14);
  return { d: s[0] + s.slice(2, 16), e: +s.slice(17) };
}
/** Round (half away from zero) to `dec` places. Returns integer and fraction digits. */
function place(d: string, e: number, dec: number): [string, string] {
  const n = e + 1 + dec; // digits kept
  let t: string;
  if (n < 0) t = '0';
  else if (n >= d.length) t = d + '0'.repeat(n - d.length);
  else {
    let k = BigInt(d.slice(0, n) || '0');
    if (d.charCodeAt(n) >= 53) k += 1n;
    t = k.toString();
  }
  t = t.replace(/^0+(?=\d)/, '').padStart(dec + 1, '0');
  return dec ? [t.slice(0, -dec), t.slice(-dec)] : [t, ''];
}
/** Decimal rounding of a non-negative number on its 15 digits, so 1.005 to 2 places gives 1.01 as Excel does. */
export function toFixedDec(a: number, d: number): string {
  const { d: ds, e } = decimal(a), [i, f] = place(ds, e, d);
  return f ? i + '.' + f : i;
}
/** Closest fraction to 0 <= f < 1 with denominator up to `max`. */
function nearest(f: number, max: number): [number, number] {
  let n = 0, d = 1, best = Infinity;
  const tryIt = (p: number, q: number) => { const e = Math.abs(f - p / q); if (e < best - 1e-14) { best = e; n = p; d = q; } };
  if (max <= 99) { for (let q = 1; q <= max && best > 1e-13; q++) tryIt(Math.round(f * q), q); return [n, d]; }
  // continued fraction with the last semiconvergent
  let [p0, q0, p1, q1] = [0, 1, 1, 0], x = f;
  for (let i = 0; i < 40; i++) {
    const a = Math.floor(x + 1e-9), q2 = q0 + a * q1;
    if (q2 > max) { const k = Math.floor((max - q0) / q1); tryIt(p1, q1); tryIt(p0 + k * p1, q0 + k * q1); return [n, d]; }
    [p0, q0, p1, q1] = [p1, q1, p0 + a * p1, q2];
    if (Math.abs(f - p1 / q1) < 1e-13 || x - a < 1e-9) break;
    x = 1 / (x - a);
  }
  return [p1, q1];
}
function fraction(a: number, sec: Section): string {
  const toks = sec.toks, sl = toks.findIndex((t) => t.t === 'slash');
  const nums = toks.map((t, i) => (t.t === 'num' ? i : -1)).filter((i) => i >= 0);
  const denI = nums.find((i) => i > sl) ?? -1, numI = nums.filter((i) => i < sl).pop() ?? -1;
  const whole = nums.filter((i) => i < numI), hasInt = whole.length > 0;
  let ip = hasInt ? Math.floor(a) : 0, n: number, d: number;
  const f = a - ip;
  if (sec.den) { d = sec.den; n = Math.round(+(f * d).toPrecision(15)); }
  else {
    const max = Math.pow(10, Math.min(7, (toks[denI] as { s: string } | undefined)?.s.length ?? 1)) - 1;
    const w = Math.floor(f); // improper fractions such as ?/?
    [n, d] = nearest(f - w, max); n += w * d;
  }
  if (hasInt && n === d) { ip++; n = 0; }
  const blank = hasInt && n === 0;
  let out = '';
  toks.forEach((t, i) => {
    if (t.t === 'num') {
      if (whole.includes(i)) { if (i === whole[whole.length - 1]) out += ip === 0 && n !== 0 && !t.s.includes('0') ? (t.s.includes('?') ? ' '.repeat(t.s.length) : '') : String(ip).padStart(t.s.replace(/#/g, '').length, t.s.includes('0') ? '0' : ' '); }
      else if (i === numI) out += blank ? ' '.repeat(t.s.length) : String(n).padStart(t.s.replace(/#/g, '').length, t.s.includes('0') ? '0' : ' ');
      else if (i === denI) out += sec.den ? (blank ? ' '.repeat(t.s.length) : String(sec.den)) : blank ? ' '.repeat(t.s.length) : t.s.includes('0') ? String(d).padStart(t.s.length, '0') : t.s.includes('?') ? String(d).padEnd(t.s.length) : String(d);
    } else if (t.t === 'slash') out += blank ? ' ' : '/';
    else if (t.t === 'lit') out += t.s;
    else if (t.t === 'pad') out += ' ';
  });
  return out;
}
function dateText(v: number, sec: Section, L: Locale): Formatted {
  const N = sec.lang ? getLocale(sec.lang) : L;
  const unit = sec.secDec ? Math.pow(10, sec.secDec) : 1;
  // times are rounded to a whole second (or the decimals shown) before being split, even when only h:mm is shown
  if (sec.toks.some((t) => t.t === 'elapsed' || t.t === 'ampm' || (t.t === 'date' && /[hns]/.test(t.s)))) v = Math.round(v * 86400 * unit) / (86400 * unit);
  const p = serialToParts(v), z = (n: number, w = 2) => String(n).padStart(w, '0');
  const total = Math.round(v * 86400 * 1000) / 1000;
  let text = '', fillAt: number | undefined, fill: string | undefined;
  for (const t of sec.toks) {
    if (t.t === 'lit') text += t.s;
    else if (t.t === 'pad') text += ' ';
    else if (t.t === 'fill') { fillAt = text.length; fill = t.s; }
    else if (t.t === 'ampm') { const am = p.hh < 12; text += t.s.length === 3 ? (am ? t.s[0] : t.s[2]) : am ? 'AM' : 'PM'; }
    else if (t.t === 'frac') text += L.decimal + z(Math.floor((p.ms / 1000) * unit + 1e-6), t.n);
    else if (t.t === 'elapsed') {
      const n = t.s[0] === 'h' ? Math.floor(total / 3600) : t.s[0] === 'm' ? Math.floor(total / 60) : Math.floor(total);
      text += z(n, t.s.length);
    } else if (t.t === 'date') {
      const n = t.s.length;
      switch (t.s[0]) {
        case 'y': text += n <= 2 ? z(p.y % 100) : z(p.y, 4); break;
        case 'b': text += n <= 2 ? z((p.y + 543) % 100) : z(p.y + 543, 4); break;
        case 'm': text += n === 1 ? p.m : n === 2 ? z(p.m) : n === 3 ? N.monthsShort[p.m - 1] : n === 5 ? N.months[p.m - 1][0] : N.months[p.m - 1]; break;
        case 'd': text += n === 1 ? p.d : n === 2 ? z(p.d) : n === 3 ? N.daysShort[p.dow] : N.days[p.dow]; break;
        case 'h': { const h = sec.h12 ? p.hh % 12 || 12 : p.hh; text += n === 1 ? h : z(h); break; }
        case 'n': text += n === 1 ? p.mm : z(p.mm); break;
        case 's': text += n === 1 ? p.ss : z(p.ss); break;
      }
    }
  }
  return { text, color: sec.color, fillAt, fill };
}
function numberText(v: number, sec: Section, sign: boolean, L: Locale): Formatted {
  const a = Math.abs(v);
  if (sec.kind === 'frac') return { text: (sign ? '-' : '') + fraction(a, sec), color: sec.color };
  let { d, e } = decimal(a), ex = '';
  if (a !== 0) e += 2 * sec.pct - 3 * sec.scale;
  const nd = sec.dec.length;
  let ip: string, dp: string;
  if (sec.exp) {
    const w = Math.max(1, sec.int.length);
    let x = a === 0 ? 0 : Math.floor(e / w) * w;
    [ip, dp] = place(d, e - x, nd);
    if (a !== 0 && ip.length > w) { x += w; [ip, dp] = place(d, e - x, nd); }
    ex = 'E' + (x < 0 ? '-' : sec.exp[1] === '+' ? '+' : '') + String(Math.abs(x)).padStart(sec.exp.slice(2).replace(/#/g, '').length, '0');
  } else [ip, dp] = place(d, e, nd);
  if (ip === '0') ip = ''; // zero shows only through 0 placeholders
  // decimals: # drops trailing zeros, ? turns them into spaces
  const decs = [...dp];
  for (let i = nd - 1; i >= 0 && sec.dec[i] !== '0' && dp[i] === '0'; i--) decs[i] = sec.dec[i] === '?' ? ' ' : '';
  const nInt = sec.int.length, hasNum = nInt + nd > 0;
  let text = sign ? '-' : '', fillAt: number | undefined, fill: string | undefined, k = 0, j = 0, dot = false, exp = false, shown = false;
  const digit = (q: number, mask: string) => { // q = position counted from the units digit
    const ch = q < ip.length ? ip[ip.length - 1 - q] : mask === '0' ? '0' : mask === '?' ? ' ' : '';
    text += ch;
    if (ch && ch !== ' ') shown = true;
    if (sec.group && q > 0 && q % 3 === 0 && ch) text += shown ? L.group : ' ';
  };
  for (const t of sec.toks) {
    switch (t.t) {
      case 'lit': text += t.s; break;
      case 'pad': text += ' '; break;
      case 'fill': fillAt = text.length; fill = t.s; break;
      case 'pct': text += '%'; break;
      case 'exp': text += ex; exp = true; break;
      case 'dot': if (hasNum && !dot && !nInt) text += ip; text += hasNum ? L.decimal : '.'; dot = true; break;
      case 'num':
        if (exp) break;
        for (const m of t.s) {
          if (dot) { text += decs[j++]; continue; }
          if (k === 0) for (let q = ip.length - 1; q >= nInt; q--) digit(q, '#');
          digit(nInt - 1 - k++, m);
        }
        break;
    }
  }
  return { text, color: sec.color, fillAt, fill };
}
const testCond = (c: { op: string; v: number }, v: number) => c.op === '<' ? v < c.v : c.op === '>' ? v > c.v : c.op === '<=' ? v <= c.v : c.op === '>=' ? v >= c.v : c.op === '=' ? v === c.v : v !== c.v;

/** Render a value through an Excel number format code. */
export function formatValue(v: Scalar, code?: string, L: Locale = EN): Formatted {
  if (v === null) return { text: '' };
  if (typeof v === 'boolean') return { text: v ? 'TRUE' : 'FALSE' };
  if (v instanceof CellError) return { text: v.code };
  if (!code || code === 'General') return { text: typeof v === 'number' ? generalNumber(v, L) : v };
  const secs = sections(code);
  if (typeof v === 'string') {
    const ts = secs.length >= 4 ? secs[3] : secs.find((s) => s.kind === 'text');
    if (!ts) return { text: v };
    let text = '', fillAt: number | undefined, fill: string | undefined;
    for (const t of ts.toks) if (t.t === 'at') text += v; else if (t.t === 'lit') text += t.s; else if (t.t === 'pad') text += ' '; else if (t.t === 'fill') { fillAt = text.length; fill = t.s; }
    return { text, color: ts.color, fillAt, fill };
  }
  const nums = secs.length >= 4 ? secs.slice(0, 3) : secs.length > 1 && secs[secs.length - 1].kind === 'text' ? secs.slice(0, -1) : secs;
  let sec = nums[0], strip = false;
  if (nums.some((s) => s.cond)) {
    let hit = nums.findIndex((s) => s.cond && testCond(s.cond, v));
    if (hit < 0) { hit = nums.findIndex((s, i) => !s.cond && (i > 0 || nums.length === 1)); if (hit < 0) return { text: '#'.repeat(8) }; }
    sec = nums[hit];
    strip = !!sec.cond && /^</.test(sec.cond.op) && sec.cond.v <= 0;
  } else if (v < 0 && nums.length > 1) { sec = nums[1]; strip = true; }
  else if (v === 0 && nums.length > 2) sec = nums[2];
  if (sec.kind === 'date') {
    if (v < 0 || v >= 2958466) return { text: '#'.repeat(8), color: sec.color };
    return dateText(v, sec, L);
  }
  if (sec.kind === 'text') { const g = generalNumber(v, L); return { text: sec.toks.map((t) => (t.t === 'at' ? g : t.t === 'lit' ? t.s : '')).join(''), color: sec.color }; }
  if (sec.kind === 'gen') { const g = generalNumber(strip ? Math.abs(v) : v, L); return { text: sec.toks.map((t) => (t.t === 'gen' ? g : t.t === 'lit' ? t.s : t.t === 'pad' ? ' ' : '')).join(''), color: sec.color }; }
  return numberText(v, sec, v < 0 && !strip, L);
}
/** Increase or decrease the decimals shown by a format code (the ribbon's .0/.00 buttons). */
export function adjustDecimals(code: string | undefined, delta: number, sample?: number): string {
  let c = code && !/^general$/i.test(code) ? code : '';
  if (!c) { const d = sample !== undefined ? (generalNumber(sample).split('.')[1]?.length ?? 0) : 0; c = d ? '0.' + '0'.repeat(d) : '0'; }
  return splitSections(c).map((s) => {
    if (parseSection(s).kind === 'date') return s;
    const m = /([0#?](?:[0#?,]*))(\.([0#?]*))?/.exec(s);
    if (!m) return s;
    const n = Math.max(0, Math.min(30, (m[3]?.length ?? 0) + delta));
    return s.slice(0, m.index) + m[1] + (n ? '.' + '0'.repeat(n) : '') + s.slice(m.index + m[0].length);
  }).join(';');
}
export const BUILTIN_FORMATS: Record<number, string> = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
  14: 'm/d/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'm/d/yyyy h:mm',
  37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)',
  41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)', 42: '_($* #,##0_);_($* (#,##0);_($* "-"_);_(@_)', 43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)', 44: '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
  45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 48: '##0.0E+0', 49: '@',
};
