import { getFunction } from './registry.js';
import { colIndex, MAX_COLS, MAX_ROWS } from '../address.js';
import { errorFromCode } from '../errors.js';
import type { Operand, Ref, SItem, SRef, Token } from './ast.js';

export interface LexContext {
  /** Host cell; relative references are stored as offsets from it. */
  r: number; c: number;
  /** Resolve a sheet name to an id, or undefined. */
  sheetId?(name: string): number | undefined;
}

const WS = /[ \t\r\n\u00a0]+/y;
const NUM = /(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/y;
const STR = /"(?:[^"]|"")*"?/y;
const ERRT = /#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!|CIRC!|GETTING_DATA)/iy;
const SHEET = /(?:'((?:[^']|'')+)'|([\w.\u0080-\uffff]+(?::[\w.\u0080-\uffff]+)?))!/y;
const CELL = /(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})(?![\w.(\u0080-\uffff]|!)/y;
const COLS = /(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\w.(\u0080-\uffff]|!)/y;
const ROWS = /(\$?)([1-9]\d{0,6}):(\$?)([1-9]\d{0,6})(?![\w.(\u0080-\uffff]|!)/y;
/** Trimmed references: `A1:.A100`, `A.:.C`. */
const TRIM = /(\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6}|\$?[A-Za-z]{1,3}|\$?[1-9]\d{0,6})(\.:\.?|:\.)(\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6}|\$?[A-Za-z]{1,3}|\$?[1-9]\d{0,6})(?![\w.(\u0080-\uffff]|!)/y;
const FUNC = /[A-Za-z_\u0080-\uffff][\w.\u0080-\uffff]*(?=\()/y;
/** `SUM (A1)`: the space goes away, as in Excel. */
const FUNC_SPACE = /[A-Za-z][\w.]*\s+(?=\()/y;
const NAME = /[A-Za-z_\\\u0080-\uffff][\w.?\\\u0080-\uffff]*/y;
const EXT = /(?:'\[[^\]]+\](?:[^']|'')*'|\[[^\]]+\][\w.\u0080-\uffff]*)!(?:\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|[\w.]+)/y;

const ITEMS: Record<string, SItem> = { '#all': 'All', '#data': 'Data', '#headers': 'Headers', '#totals': 'Totals', '#this row': 'ThisRow' };

function matchBracket(s: string, i: number): number {
  let depth = 0;
  for (; i < s.length; i++) {
    const ch = s[i];
    if (ch === "'") { i++; continue; }
    if (ch === '[') depth++;
    else if (ch === ']' && --depth === 0) return i + 1;
  }
  return -1;
}
const unesc = (s: string) => s.replace(/'(.)/g, '$1');
const escCol = (s: string) => s.replace(/[[\]#'@]/g, "'$&");

export function parseStructured(table: string, body: string): SRef | null {
  // body is the text between the outer brackets
  const out: SRef = { t: 'sref', table, items: [] };
  let s = body.trim();
  if (s === '') return out;
  if (s[0] === '@') {
    out.items.push('ThisRow');
    s = s.slice(1).trim();
    if (s === '') return out;
    if (s[0] !== '[') { out.c1 = unesc(s); return out; }
  }
  if (s[0] !== '[') {
    const item = ITEMS[s.toLowerCase()];
    if (item) out.items.push(item); else out.c1 = unesc(s);
    return out;
  }
  let i = 0, colon = false;
  while (i < s.length) {
    if (s[i] === '[') {
      const e = matchBracket(s, i);
      if (e < 0) return null;
      const part = s.slice(i + 1, e - 1);
      const item = ITEMS[part.trim().toLowerCase()];
      if (item) out.items.push(item);
      else if (colon) out.c2 = unesc(part);
      else if (out.c1 === undefined) out.c1 = unesc(part);
      else return null;
      i = e;
    } else if (s[i] === ':') { colon = true; i++; }
    else if (s[i] === ',' || s[i] === ' ') i++;
    else return null;
  }
  return out;
}
export function structuredText(o: SRef): string {
  const simple = (c: string) => /^[\w\u0080-\uffff]+$/.test(c);
  const thisRow = o.items.length === 1 && o.items[0] === 'ThisRow';
  if (thisRow) {
    if (o.c1 === undefined) return `${o.table}[@]`;
    if (o.c2 !== undefined) return `${o.table}[@[${escCol(o.c1)}]:[${escCol(o.c2)}]]`;
    return simple(o.c1) ? `${o.table}[@${o.c1}]` : `${o.table}[@[${escCol(o.c1)}]]`;
  }
  const items = o.items.map((i) => (i === 'ThisRow' ? '#This Row' : '#' + i));
  if (o.c1 === undefined) return items.length === 1 ? `${o.table}[${items[0]}]` : items.length ? `${o.table}[${items.map((i) => `[${i}]`).join(',')}]` : `${o.table}[]`;
  const cols = o.c2 !== undefined ? `[${escCol(o.c1)}]:[${escCol(o.c2)}]` : `[${escCol(o.c1)}]`;
  if (!items.length) return o.c2 !== undefined ? `${o.table}[${cols}]` : `${o.table}[${escCol(o.c1)}]`;
  return `${o.table}[${items.map((i) => `[${i}]`).join(',')},${cols}]`;
}

/** Tokenise formula source (without the leading `=`). Never throws: unknown characters become `bad` tokens. */
export function tokenize(src: string, cx: LexContext): Token[] {
  const out: Token[] = [];
  let i = 0;
  const test = (re: RegExp, at = i) => { re.lastIndex = at; return re.exec(src); };
  const push = (k: Token['k'], len: number, extra?: Partial<Token>) => {
    out.push({ k, s: src.slice(i, i + len), start: i, end: i + len, ...extra });
    i += len;
  };
  const refAt = (at: number, sheet: Pick<Ref, 'sheet' | 'sheet2' | 'sheetName'>): { o: Ref; len: number } | null => {
    let m = test(TRIM, at);
    if (m) {
      const [t, x] = tokenize(`${m[1]}:${m[3]}`, cx), o = t?.o;
      if (!x && o?.t === 'ref' && o.kind !== 'cell') return { len: m[0].length, o: { ...o, ...sheet, trim: m[2] === '.:' ? 1 : m[2] === ':.' ? 2 : 3 } };
    }
    m = test(CELL, at);
    if (m) {
      const c1 = colIndex(m[2]), r1 = +m[4] - 1;
      if (c1 < MAX_COLS && r1 < MAX_ROWS) {
        const ac1 = !!m[1], ar1 = !!m[3];
        const a = { ar1, ac1, r1: ar1 ? r1 : r1 - cx.r, c1: ac1 ? c1 : c1 - cx.c };
        const end = at + m[0].length;
        if (src[end] === ':') {
          const n = test(CELL, end + 1);
          if (n && colIndex(n[2]) < MAX_COLS && +n[4] <= MAX_ROWS) {
            const ac2 = !!n[1], ar2 = !!n[3], c2 = colIndex(n[2]), r2 = +n[4] - 1;
            // normalise corners, carrying each flag with its coordinate
            const rs = r1 <= r2 ? [r1, ar1, r2, ar2] as const : [r2, ar2, r1, ar1] as const;
            const cs = c1 <= c2 ? [c1, ac1, c2, ac2] as const : [c2, ac2, c1, ac1] as const;
            return { len: m[0].length + 1 + n[0].length, o: { t: 'ref', kind: 'area', ...sheet,
              r1: rs[1] ? rs[0] : rs[0] - cx.r, ar1: rs[1], r2: rs[3] ? rs[2] : rs[2] - cx.r, ar2: rs[3],
              c1: cs[1] ? cs[0] : cs[0] - cx.c, ac1: cs[1], c2: cs[3] ? cs[2] : cs[2] - cx.c, ac2: cs[3] } };
          }
        }
        return { len: m[0].length, o: { t: 'ref', kind: 'cell', ...sheet, ...a, r2: a.r1, c2: a.c1, ar2: ar1, ac2: ac1 } };
      }
    }
    if ((m = test(COLS, at))) {
      let a = colIndex(m[2]), b = colIndex(m[4]), fa = !!m[1], fb = !!m[3];
      if (a > b) [a, b, fa, fb] = [b, a, fb, fa];
      if (b < MAX_COLS) return { len: m[0].length, o: { t: 'ref', kind: 'cols', ...sheet, r1: 0, r2: MAX_ROWS - 1, ar1: true, ar2: true,
        c1: fa ? a : a - cx.c, ac1: fa, c2: fb ? b : b - cx.c, ac2: fb } };
    }
    if ((m = test(ROWS, at))) {
      let a = +m[2] - 1, b = +m[4] - 1, fa = !!m[1], fb = !!m[3];
      if (a > b) [a, b, fa, fb] = [b, a, fb, fa];
      if (b < MAX_ROWS) return { len: m[0].length, o: { t: 'ref', kind: 'rows', ...sheet, c1: 0, c2: MAX_COLS - 1, ac1: true, ac2: true,
        r1: fa ? a : a - cx.r, ar1: fa, r2: fb ? b : b - cx.r, ar2: fb } };
    }
    return null;
  };
  const operand = (len: number, o: Operand) => push('operand', len, { o });

  while (i < src.length) {
    const ch = src[i];
    let m = test(WS);
    if (m) { push('ws', m[0].length); continue; }
    const prev = out[out.length - 1];
    if (ch === '"') {
      m = test(STR)!;
      const raw = m[0], closed = raw.length > 1 && raw.endsWith('"');
      push('str', raw.length, { v: raw.slice(1, closed ? -1 : undefined).replace(/""/g, '"') });
      if (!closed) out[out.length - 1].s += '"';
      continue;
    }
    if (ch === '#') {
      if ((m = test(ERRT))) { push('err', m[0].length, { v: errorFromCode(m[0])! }); out[out.length - 1].s = m[0].toUpperCase(); continue; }
      if (prev && (prev.k === 'operand' || prev.k === ')')) { push('op', 1); continue; }
      push('bad', 1); continue;
    }
    if (ch === "'" || ch === '[') {
      if ((m = test(EXT))) { operand(m[0].length, { t: 'ext', text: m[0] }); continue; }
    }
    if (ch === '[') {
      const e = matchBracket(src, i);
      const o = e > 0 ? parseStructured('', src.slice(i + 1, e - 1)) : null;
      if (o) operand(e - i, o); else push('bad', 1);
      continue;
    }
    if ((m = test(SHEET))) {
      const len = m[0].length;
      const full = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2];
      let sheet: Pick<Ref, 'sheet' | 'sheet2' | 'sheetName'>;
      const id = cx.sheetId?.(full);
      if (id !== undefined) sheet = { sheet: id };
      else {
        const k = full.indexOf(':');
        const a = k > 0 ? cx.sheetId?.(full.slice(0, k)) : undefined, b = k > 0 ? cx.sheetId?.(full.slice(k + 1)) : undefined;
        sheet = a !== undefined && b !== undefined ? { sheet: a, sheet2: b } : { sheet: -1, sheetName: full };
      }
      const r = refAt(i + len, sheet);
      if (r) { operand(len + r.len, r.o); continue; }
      const e = test(/#REF!/iy, i + len);
      if (e) { operand(len + 5, { t: 'ref', kind: 'cell', ...sheet, r1: 0, c1: 0, r2: 0, c2: 0, ar1: true, ac1: true, ar2: true, ac2: true, dead: true }); continue; }
      const n = test(NAME, i + len);
      if (n) { operand(len + n[0].length, { t: 'name', name: n[0], sheet: sheet.sheet ?? undefined, sheetName: sheet.sheetName }); continue; }
      push('bad', len); continue;
    }
    if ((m = test(FUNC)) || ((m = test(FUNC_SPACE)) && getFunction(m[0].trim()) && !refAt(i, { sheet: null }))) {
      const s = m[0].trimEnd().toUpperCase().replace(/^(?:_XLFN\.|_XLWS\.|_XLL\.|_XLUDF\.)+/, '');
      push('func', m[0].length); out[out.length - 1].s = s; continue;
    }
    const r = refAt(i, { sheet: null });
    if (r) { operand(r.len, r.o); continue; }
    if ((m = test(NUM))) { push('num', m[0].length, { v: +m[0] }); continue; }
    if ((m = test(NAME))) {
      const up = m[0].toUpperCase();
      if (up === 'TRUE' || up === 'FALSE') { push('bool', m[0].length, { v: up === 'TRUE' }); out[out.length - 1].s = up; continue; }
      const nm = m[0].replace(/^_xlpm\./i, '');
      if (src[i + m[0].length] === '[') {
        const e = matchBracket(src, i + m[0].length);
        const o = e > 0 ? parseStructured(nm, src.slice(i + m[0].length + 1, e - 1)) : null;
        if (o) { operand(e - i, o); continue; }
      }
      operand(m[0].length, { t: 'name', name: nm }); continue;
    }
    const two = src.substr(i, 2);
    if (two === '<>' || two === '<=' || two === '>=') { push('op', 2); continue; }
    if ('+-*/^&=<>%@:'.includes(ch)) { push('op', 1); continue; }
    if (ch === '(' || ch === ')' || ch === '{' || ch === '}' || ch === ',' || ch === ';') { push(ch, 1); continue; }
    push('bad', 1);
  }
  return out;
}
