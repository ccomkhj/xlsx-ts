import { getFunction, listFunctions, type FnSpec } from '../core/formula/registry.js';
import type { Sheet } from '../core/sheet.js';
import type { Workbook } from '../core/workbook.js';
import { tokenize } from './refs.js';

export interface FnContext { spec: FnSpec; /** Zero-based argument at the caret. */ arg: number; open: number }
/** Innermost function call around the caret. */
export function fnContext(text: string, caret: number): FnContext | null {
  if (text[0] !== '=') return null; const st: { name: string | null; arg: number; open: number; brace?: boolean }[] = []; let last: string | null = null;
  for (const t of tokenize(text)) {
    if (t.from >= caret) break; if (t.kind === 'str' && t.to > caret) break;
    if (t.kind === 'fn') { last = t.text; continue; } if (t.kind === 'ws') continue;
    if (t.text === '(') st.push({ name: last, arg: 0, open: t.from }); else if (t.text === '{') st.push({ name: null, arg: 0, open: t.from, brace: true }); else if (t.text === ')' || t.text === '}') st.pop(); else if ((t.text === ',' || t.text === ';') && st.length) st[st.length - 1].arg++;
    last = null;
  }
  for (let i = st.length - 1; i >= 0; i--) if (st[i].name) { const spec = getFunction(st[i].name!.toUpperCase().replace(/^_XLFN\.(_XLWS\.)?/, '')); return spec ? { spec, arg: st[i].arg, open: st[i].open } : null; }
  return null;
}
/** Parameter names, and which one the argument index belongs to (repeating groups wrap around). */
export function paramsOf(f: FnSpec, arg: number): { names: string[]; at: number } {
  const names = f.sig.split(',').map((x) => x.trim()).filter(Boolean), dots = names.indexOf('...'), n = dots >= 0 ? dots : names.length;
  if (arg < n) return { names, at: arg }; if (dots < 0) return { names, at: -1 }; const rep = Math.max(1, f.repeat); return { names, at: n - rep + ((arg - n) % rep) };
}
export interface Suggestion { kind: 'fn' | 'name' | 'table' | 'column'; label: string; desc?: string; insert: string; from: number; to: number }
let all: FnSpec[] | null = null; let count = 0;
export function suggest(wb: Workbook, sheet: Sheet, r: number, c: number, text: string, caret: number): Suggestion[] {
  if (text[0] !== '=') return [];
  const before = text.slice(0, caret), br = /(?:([A-Za-z_\u0080-\uffff][\w.\u0080-\uffff]*)|(^|[^\w\]]))\[(@?)\[?([^\][]*)$/.exec(before);
  if (br && !inStr(before)) {
    const t = br[1] ? wb.tableByName(br[1]) : sheet.tableAt(r, c); if (!t) return []; const q = br[4].toLowerCase(), from = caret - br[4].length, dbl = before[from - 1] === '[' && /[@[]/.test(before[from - 2] ?? '');
    const cols = t.columns.filter((x) => x.name.toLowerCase().startsWith(q)).map((x): Suggestion => { const nm = x.name.replace(/[[\]#'@]/g, "'$&"), wrap = br[3] === '@' && !dbl && !/^\w+$/.test(nm); return { kind: 'column', label: x.name, desc: x.type, insert: (wrap ? `[${nm}]` : nm) + (dbl ? ']]' : ']'), from, to: caret }; });
    const items = br[3] ? [] : ['#All', '#Data', '#Headers', '#Totals', '@'].filter((x) => x.toLowerCase().startsWith(q)).map((x): Suggestion => ({ kind: 'column', label: x === '@' ? '@ - This Row' : x, insert: x === '@' ? '@' : x + ']', from, to: caret }));
    return [...cols, ...items].slice(0, 60);
  }
  const m = /[A-Za-z_\u0080-\uffff][\w.\u0080-\uffff]*$/.exec(before); if (!m || inStr(before) || /[\w!$'"]/.test(before[m.index - 1] ?? '') || /^[\w(]/.test(text.slice(caret))) return [];
  const q = m[0].toUpperCase(), from = m.index, out: Suggestion[] = [];
  for (const n of wb.meta.names) if (!n.hidden && n.name.toUpperCase().startsWith(q) && (n.scope === undefined || n.scope === sheet.id)) out.push({ kind: 'name', label: n.name, desc: '=' + n.ref, insert: n.name, from, to: caret });
  for (const s of wb.sheets) for (const t of s.meta.tables) if (t.name.toUpperCase().startsWith(q)) out.push({ kind: 'table', label: t.name, desc: s.name, insert: t.name, from, to: caret });
  const list = listFunctions(); if (!all || count !== list.length) { all = list; count = list.length; }
  const fn = all.filter((f) => f.name.startsWith(q)).sort((a, b) => rank(b) - rank(a) || a.name.length - b.name.length || (a.name < b.name ? -1 : 1));
  if (fn.length < 6 && q.length > 2) for (const f of all) if (!f.name.startsWith(q) && f.name.includes(q)) fn.push(f);
  for (const f of fn.slice(0, 60)) out.push({ kind: 'fn', label: f.name, desc: f.desc, insert: f.name + '(', from, to: caret });
  return out.length === 1 && out[0].label.toUpperCase() === q && out[0].kind !== 'fn' ? [] : out;
}
const COMMON = new Set('SUM AVERAGE COUNT COUNTA MAX MIN IF IFS IFERROR SUMIF SUMIFS COUNTIF COUNTIFS AVERAGEIF XLOOKUP VLOOKUP INDEX MATCH FILTER SORT UNIQUE LET LAMBDA TEXT DATE TODAY NOW ROUND CONCAT TEXTJOIN LEFT RIGHT MID TRIM SEQUENCE AND OR NOT SUMPRODUCT PIVOTBY GROUPBY'.split(' '));
const rank = (f: FnSpec) => (COMMON.has(f.name) ? 2 : f.category === 'Compatibility' ? 0 : 1);
const inStr = (t: string) => (t.match(/"/g)?.length ?? 0) % 2 === 1;
