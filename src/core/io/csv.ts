import { MAX_COLS, MAX_ROWS, type Range } from '../address.js';
import { displayText } from '../display.js';
import { CellError } from '../errors.js';
import type { Scalar } from '../formula/values.js';
import { parseInput } from '../parseInput.js';
import type { Sheet } from '../sheet.js';
import type { Workbook } from '../workbook.js';

/** Pick the delimiter that splits the first records most consistently, ignoring quoted text. */
function detect(text: string): string {
  const head = text.slice(0, 65536), sep = /^sep=(.)\r?\n/i.exec(head);
  if (sep) return sep[1];
  let best = ',', score = 0;
  for (const d of [',', ';', '\t', '|']) {
    const counts: number[] = []; let n = 0, q = false;
    for (let i = 0; i < head.length && counts.length < 50; i++) {
      const c = head[i];
      if (c === '"') q = !q;
      else if (q) continue;
      else if (c === d) n++;
      else if (c === '\n' || (c === '\r' && head[i + 1] !== '\n')) { counts.push(n); n = 0; }
    }
    if (n || !counts.length) counts.push(n);
    const used = counts.filter((x) => x > 0);
    if (!used.length) continue;
    const mode = used.slice().sort((a, b) => a - b)[used.length >> 1], same = counts.filter((x) => x === mode).length / counts.length, s = same * 10 + Math.min(mode, 20) / 20;
    if (s > score) { score = s; best = d; }
  }
  return best;
}
export interface CsvParseOptions { /** One character, or `auto` (default) to detect comma, semicolon, tab or pipe. */ delimiter?: string | 'auto' }
/** Parse RFC 4180 text. Lenient about stray quotes, line endings (CRLF, LF, CR), a byte order mark and an Excel `sep=` line. */
export function parseCsv(text: string, opts: CsvParseOptions = {}): string[][] {
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  const d = !opts.delimiter || opts.delimiter === 'auto' ? detect(text) : opts.delimiter, dc = d.charCodeAt(0), n = text.length, rows: string[][] = [];
  let i = 0, row: string[] = [];
  const m = /^sep=.\r?\n/i.exec(text);
  if (m) i = m[0].length;
  if (i >= n) return rows;
  for (;;) {
    let field: string;
    if (text.charCodeAt(i) === 34) {
      field = '';
      for (i++; ;) {
        const e = text.indexOf('"', i);
        if (e < 0) { field += text.slice(i); i = n; break; }
        field += text.slice(i, e);
        if (text.charCodeAt(e + 1) === 34) { field += '"'; i = e + 2; continue; }
        i = e + 1;
        break;
      }
      // text after the closing quote belongs to the field
      const s = i;
      while (i < n) { const c = text.charCodeAt(i); if (c === dc || c === 10 || c === 13) break; i++; }
      if (i > s) field += text.slice(s, i);
    } else {
      const s = i;
      while (i < n) { const c = text.charCodeAt(i); if (c === dc || c === 10 || c === 13) break; i++; }
      field = text.slice(s, i);
    }
    row.push(field);
    if (i >= n) { rows.push(row); return rows; }
    const c = text.charCodeAt(i++);
    if (c === dc) continue;
    if (c === 13 && text.charCodeAt(i) === 10) i++;
    rows.push(row);
    row = [];
    if (i >= n) return rows;
  }
}
export interface CsvOptions { delimiter?: string; eol?: string; /** Prefix a byte order mark, which Excel needs to recognise UTF-8. */ bom?: boolean; /** Defuse text that spreadsheet programs would run as a formula. */ escapeFormulas?: boolean }
/** Text of a number: never a formula. */
class Shown { constructor(readonly text: string) {} }
export function toCsv(rows: readonly (readonly (string | number | boolean | null | undefined)[])[], opts: CsvOptions = {}): string {
  const d = opts.delimiter ?? ',', eol = opts.eol ?? '\r\n', special = new RegExp(`["\\r\\n${d.replace(/[\\\]^-]/g, '\\$&')}]|^\\s|\\s$`);
  const field = (v: string | number | boolean | null | undefined): string => {
    if (v === null || v === undefined) return '';
    if ((v as unknown) instanceof Shown) { const s = (v as unknown as Shown).text; return special.test(s) ? `"${s.replace(/"/g, '""')}"` : s; }
    let s = typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v);
    if (opts.escapeFormulas && typeof v === 'string' && /^[=+\-@\t\r]/.test(s) && !/^[+-]?[\d.,]+%?$/.test(s)) s = "'" + s;
    return special.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  };
  // a single empty field would read back as no record at all
  return (opts.bom ? '\ufeff' : '') + rows.map((r) => (r.length === 1 && (r[0] === '' || r[0] === null || r[0] === undefined) ? '""' : r.map(field).join(d))).join(eol);
}
export interface SheetCsvOptions extends CsvOptions { range?: Range; /** Write what the cell shows (default) rather than the raw value. */ formatted?: boolean }
export function sheetToCsv(sheet: Sheet, opts: SheetCsvOptions = {}): string {
  const u = sheet.usedRange(), g = opts.range ?? (u && { ...u, r1: 0, c1: 0 });
  if (!g || !u) return '';
  const r2 = Math.min(g.r2, u.r2), c2 = Math.min(g.c2, u.c2), rows: (string | number | boolean | null)[][] = [];
  for (let r = g.r1; r <= r2; r++) {
    const row: (string | number | boolean | null)[] = [];
    for (let c = g.c1; c <= c2; c++) { const v = sheet.value(r, c); if (opts.escapeFormulas && typeof v === 'number') { const t = opts.formatted !== false ? displayText(sheet, r, c) : v; row.push(typeof t === 'string' ? new Shown(t) as unknown as string : t); continue; } row.push(opts.formatted !== false ? displayText(sheet, r, c) : v instanceof CellError ? v.code : v); }
    rows.push(row);
  }
  return toCsv(rows, opts);
}

/** Type a CSV field. Identifiers survive: leading zeros and more than 15 digits stay text. */
export function csvValue(s: string, wb: Workbook): { v: Scalar; nf?: string } {
  if (s === '') return { v: null };
  const t = s.trim();
  if (/^[-+]?0\d/.test(t) && !/[:/]/.test(t) && !/^0\d[-.]\d/.test(t)) return { v: s };
  if (/^[-+]?\d+$/.test(t) && t.replace(/^[-+]?0*/, '').length > 15) return { v: s };
  if (s[0] === "'" || s[0] === '=') return { v: s };
  const p = parseInput(s, wb.locale);
  return { v: p.v, nf: p.nf };
}
/** Write CSV text into a sheet from `at` (default A1), as one undo step. Formula-like text is kept as text. */
export function csvToSheet(wb: Workbook, sheet: Sheet, text: string, opts: CsvParseOptions & { at?: { r: number; c: number } } = {}): Range | null {
  const rows = parseCsv(text, opts), at = opts.at ?? { r: 0, c: 0 };
  let cols = 0;
  wb.transact('Import CSV', () => {
    for (let i = 0; i < rows.length && at.r + i < MAX_ROWS; i++) for (let j = 0; j < rows[i].length && at.c + j < MAX_COLS; j++) {
      const { v, nf } = csvValue(rows[i][j], wb), r = at.r + i, c = at.c + j;
      if (j >= cols) cols = j + 1;
      if (v === null && !sheet.cell(r, c)) continue;
      const s = sheet.styleId(r, c);
      wb.putCell(sheet, r, c, v === null && !s ? undefined : { v, s: nf && !wb.styles.get(s).nf ? wb.styles.patch(s, { nf }) : s });
    }
  });
  return rows.length && cols ? { r1: at.r, c1: at.c, r2: Math.min(MAX_ROWS, at.r + rows.length) - 1, c2: Math.min(MAX_COLS, at.c + cols) - 1 } : null;
}
