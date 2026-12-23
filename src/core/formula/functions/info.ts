import { colName, quoteSheet } from '../../address.js';
import { CellError, ERR, type ErrorCode } from '../../errors.js';
import { formatKind } from '../../numfmt.js';
import { num, scalar, str } from '../coerce.js';
import type { EvalContext } from '../evaluate.js';
import { def } from '../registry.js';
import { isMatrix, isRef, LambdaVal, RangeVal, UnionVal, type Scalar, type Value } from '../values.js';
import { single } from './lookup.js';

const is = (name: string, desc: string, f: (v: Scalar) => boolean) => def(name, 'Information', 'value', desc, 'e', ([v]) => f(v));
const err = (v: Scalar) => v instanceof CellError;
is('ISBLANK', 'Checks whether a cell is empty', (v) => v === null);
is('ISERR', 'Checks whether a value is any error except #N/A', (v) => err(v) && (v as CellError).code !== '#N/A');
is('ISERROR', 'Checks whether a value is an error', err);
is('ISNA', 'Checks whether a value is the #N/A error', (v) => err(v) && (v as CellError).code === '#N/A');
is('ISLOGICAL', 'Checks whether a value is TRUE or FALSE', (v) => typeof v === 'boolean');
is('ISNUMBER', 'Checks whether a value is a number', (v) => typeof v === 'number');
is('ISTEXT', 'Checks whether a value is text', (v) => typeof v === 'string');
is('ISNONTEXT', 'Checks whether a value is anything but text; empty cells count', (v) => typeof v !== 'string');
const parity = (v: Scalar) => { if (typeof v === 'boolean') throw ERR.VALUE; return Math.abs(Math.trunc(num(v))) % 2; };
def('ISEVEN', 'Information', 'number', 'Checks whether a number is even', 's', ([v]) => parity(v) === 0);
def('ISODD', 'Information', 'number', 'Checks whether a number is odd', 's', ([v]) => parity(v) === 1);
def('ISREF', 'Information', 'value', 'Checks whether a value is a reference', 'a', ([v]) => isRef(v));
def('ISFORMULA', 'Information', 'reference', 'Checks whether a cell contains a formula', 'a', ([v]) => {
  if (v instanceof CellError) throw v;
  const a = single(v);
  if (!a) throw ERR.VALUE;
  const one = (i: number, j: number) => !!a.sheet.cell(a.r1 + i, a.c1 + j)?.f;
  if (a.rows === 1 && a.cols === 1) return one(0, 0);
  return Array.from({ length: a.usedRows }, (_, i) => Array.from({ length: a.usedCols }, (_, j) => one(i, j)));
});
def('NA', 'Information', '', 'Returns the #N/A error', 's', () => ERR.NA);
def('N', 'Information', 'value', 'Converts a value to a number: TRUE is 1 and text is 0', 'a', ([v]) => { const x = scalar(v); if (x instanceof CellError) throw x; return typeof x === 'number' ? x : x === true ? 1 : 0; });
const CODES: Partial<Record<ErrorCode, number>> = { '#NULL!': 1, '#DIV/0!': 2, '#VALUE!': 3, '#REF!': 4, '#NAME?': 5, '#NUM!': 6, '#N/A': 7, '#GETTING_DATA': 8, '#SPILL!': 9, '#CALC!': 14 };
def('ERROR.TYPE', 'Information', 'error_val', 'Returns a number for each kind of error, or #N/A when there is none', 'e', ([v]) => (v instanceof CellError && CODES[v.code]) || ERR.NA);
def('TYPE', 'Information', 'value', 'Returns the type of a value: 1 number, 2 text, 4 logical, 16 error, 64 array, 128 function', 'a', ([v]: Value[]) => {
  if (v instanceof LambdaVal) return 128;
  if (v instanceof RangeVal && v.rows === 1 && v.cols === 1) v = v.at(0, 0);
  if (v instanceof CellError) return 16;
  if (isMatrix(v) || isRef(v)) return v instanceof UnionVal ? 16 : 64;
  return typeof v === 'string' ? 2 : typeof v === 'boolean' ? 4 : 1;
});
def('SHEET', 'Information', '[value]', 'Returns the number of the referenced sheet', 'a', ([v], cx) => {
  if (v instanceof CellError) throw v;
  const s = v === undefined ? cx.sheet : isRef(v) ? (v instanceof RangeVal ? v : v.areas[0]).sheet : cx.wb.sheet(str(scalar(v)));
  if (!s) throw ERR.NA;
  return cx.wb.sheets.indexOf(s) + 1;
});
def('SHEETS', 'Information', '[reference]', 'Returns the number of sheets in a reference or the workbook', 'a', ([v], cx) => {
  if (v === undefined) return cx.wb.sheets.length;
  if (v instanceof CellError) throw v;
  if (!isRef(v)) throw ERR.NA;
  return new Set((v instanceof RangeVal ? [v] : v.areas).map((a) => a.sheet)).size;
});

/** Format letter code of CELL("format"). */
function formatCode(nf: string | undefined): string {
  const kind = formatKind(nf), c = nf ?? '', first = c.split(';')[0], dec = /\.([0#?]+)/.exec(first)?.[1].length ?? 0;
  const tail = (/\[(red|blue|green|cyan|magenta|yellow|white|black|color\s*\d+)\]/i.test(c.split(';').slice(1).join(';')) ? '-' : '') + (/^[^"\\;]*\(/.test(first.replace(/_./g, '').replace(/\*./g, '')) ? '()' : '');
  switch (kind) {
    case 'percent': return `P${dec}${tail}`;
    case 'scientific': return `S${dec}${tail}`;
    case 'currency': return `C${dec}${tail}`;
    case 'number': return (/,(?=[0#?])/.test(first) ? ',' : 'F') + dec + tail;
    case 'date': return /d/i.test(c) ? (/y/i.test(c) ? (/mmm/i.test(c) ? 'D1' : 'D4') : /mmm/i.test(c) ? 'D2' : 'D5') : 'D3';
    case 'datetime': return 'D4';
    case 'time': return /[ap]\/?[mp]/i.test(c) ? (/s/i.test(c) ? 'D6' : 'D7') : /s/i.test(c) ? 'D8' : 'D9';
    default: return 'G';
  }
}
function cellInfo(kind: string, a: RangeVal, cx: EvalContext): Value {
  const { sheet, r1: r, c1: c } = a, st = sheet.style(r, c), v = () => sheet.read(r, c), neg = (st.nf ?? '').split(';')[1] ?? '';
  switch (kind) {
    case 'address': return (sheet === cx.sheet ? '' : quoteSheet(sheet.name) + '!') + `$${colName(c)}$${r + 1}`;
    case 'col': return c + 1;
    case 'row': return r + 1;
    case 'color': return /\[(red|blue|green|cyan|magenta|yellow|white|black|color\s*\d+)\]/i.test(neg) ? 1 : 0;
    case 'contents': return v();
    case 'filename': return `[${cx.wb.meta.props?.title ?? 'Book1'}.xlsx]${sheet.name}`;
    case 'format': return formatCode(st.nf);
    case 'parentheses': return /\(/.test((st.nf ?? '').split(';')[0].replace(/_./g, '')) ? 1 : 0;
    case 'prefix': { if (typeof v() !== 'string') return ''; return st.align === 'right' ? '"' : st.align === 'center' ? '^' : st.align === 'fill' ? '\\' : "'"; }
    case 'protect': return st.locked === false ? 0 : 1;
    case 'type': { const x = v(); return x === null ? 'b' : typeof x === 'string' ? 'l' : 'v'; }
    case 'width': { const w = sheet.colGeom.size(c); return [[Math.max(0, Math.round((w - 5) / 7)), sheet.colInfo.get(c)?.size === undefined]]; }
    default: throw ERR.VALUE;
  }
}
def('CELL', 'Information', 'info_type, [reference]', 'Returns information about the address, formatting or contents of a cell', 'sa', ([t, ref], cx) => {
  if (ref instanceof CellError) throw ref;
  const a = ref === undefined ? new RangeVal(cx.sheet, cx.r, cx.c, cx.r, cx.c) : single(ref);
  if (!a) throw ERR.VALUE;
  return cellInfo(str(t).trim().toLowerCase(), a, cx);
}, { volatile: true });
def('INFO', 'Information', 'type_text', 'Returns information about the current environment', 's', ([t], cx) => {
  switch (str(t).trim().toLowerCase()) {
    case 'directory': return '/';
    case 'numfile': return cx.wb.sheets.filter((s) => !s.meta.hidden).length;
    case 'origin': return '$A:$A$1';
    case 'osversion': return 'Web';
    case 'recalc': return cx.wb.meta.calc.mode === 'manual' ? 'Manual' : 'Automatic';
    case 'release': return '16.0';
    case 'system': return 'pcdos';
    default: throw ERR.VALUE;
  }
}, { volatile: true });
