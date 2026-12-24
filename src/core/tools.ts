import { cellRange, intersects, type Range } from './address.js';
import { displayText, editText } from './display.js';
import { deleteAxis, EditError, refuseParts, setFormula, setInput, setValue, splits } from './edit.js';
import { CellError } from './errors.js';
import type { Scalar } from './formula/values.js';
import { parseInput } from './parseInput.js';
import type { Sheet } from './sheet.js';
import { isFilterActive, reapplyFilters } from './sortfilter.js';
import { updateTable, dataRange } from './tables.js';
import type { Workbook } from './workbook.js';

export interface FindOptions { matchCase?: boolean; entire?: boolean; regex?: boolean; /** Defaults to what the cell shows; `any` also looks at its formula or typed value. */ lookIn?: 'any' | 'values' | 'formulas' | 'comments'; within?: 'sheet' | 'workbook' | 'selection'; ranges?: Range[]; byColumns?: boolean }
export interface FindHit { sheet: Sheet; r: number; c: number }
export function findPattern(q: string, o: FindOptions): RegExp | null {
  if (!q) return null;
  let src: string;
  if (o.regex) src = q;
  else { src = ''; for (let i = 0; i < q.length; i++) { const ch = q[i]; if (ch === '~' && '*?~'.includes(q[i + 1] ?? ' ')) src += '\\' + q[++i]; else if (ch === '*') src += '[\\s\\S]*'; else if (ch === '?') src += '[\\s\\S]'; else src += ch.replace(/[.+^${}()|[\]\\/]/g, '\\$&'); } }
  try { return new RegExp(o.entire ? `^(?:${src})$` : src, o.matchCase ? 'g' : 'gi'); } catch { return null; }
}
const cellText = (s: Sheet, r: number, c: number, look: FindOptions['lookIn']) => {
  if (look === 'comments') { const x = s.cell(r, c)?.x; return [x?.note, ...(x?.thread?.entries.map((e) => e.text) ?? [])].filter(Boolean).join('\n'); }
  return look === 'formulas' ? editText(s, r, c) : displayText(s, r, c);
};
export function findAll(wb: Workbook, sheet: Sheet, q: string, o: FindOptions = {}, limit = 100000): FindHit[] {
  const re = findPattern(q, o), out: FindHit[] = [];
  if (!re) return out;
  for (const s of o.within === 'workbook' ? wb.sheets.filter((x) => !x.meta.hidden) : [sheet]) {
    const hits: FindHit[] = [];
    for (const g of o.within === 'selection' && o.ranges ? o.ranges : [{ r1: 0, c1: 0, r2: s.rowCount, c2: s.colCount }]) s.each(g, (x, r, c) => { if (hits.length + out.length >= limit || (x.v === null && !x.f && !x.x)) return; const has = (k: FindOptions['lookIn']) => { re.lastIndex = 0; const t = cellText(s, r, c, k); return t !== '' && re.test(t); }; if (o.lookIn === 'any' ? has('values') || has('formulas') : has(o.lookIn)) hits.push({ sheet: s, r, c }); });
    if (o.byColumns) hits.sort((a, b) => a.c - b.c || a.r - b.r);
    out.push(...hits);
  }
  return out;
}
export function replaceIn(hits: FindHit[], q: string, rep: string, o: FindOptions = {}): number {
  const re = findPattern(q, { ...o, entire: false });
  if (!re || !hits.length) return 0;
  let n = 0;
  hits[0].sheet.wb.transact('Replace', () => {
    for (const h of hits) {
      const x = h.sheet.cell(h.r, h.c);
      if (!x || x.p) continue;
      const src = editText(h.sheet, h.r, h.c);
      re.lastIndex = 0;
      let end = -1; const t = o.regex ? src.replace(re, rep) : src.replace(re, (m: string, at: number) => { if (!m && at === end) return ''; end = at + m.length; return rep; }); // `*` takes everything, and not the empty end once more
      if (t !== src) { try { setInput(h.sheet, h.r, h.c, t); n++; } catch (e) { if (hits.length === 1) throw e; } }
    }
  });
  return n;
}
/** Go To Special. */
export type SpecialKind = 'blanks' | 'constants' | 'formulas' | 'errors' | 'numbers' | 'text' | 'logicals' | 'comments' | 'lastCell' | 'visible' | 'cf' | 'validation' | 'rowDiff' | 'colDiff';
export function goToSpecial(s: Sheet, g: Range, kind: SpecialKind): Range[] {
  const u = s.usedRange();
  if (kind === 'lastCell') return u ? [cellRange(u.r2, u.c2)] : [];
  if (kind === 'cf') return s.meta.cf.flatMap((k) => k.ranges);
  if (kind === 'validation') return s.meta.dv.flatMap((k) => k.ranges);
  if (!u) return [];
  const one = g.r1 === g.r2 && g.c1 === g.c2, a = one ? u : { r1: g.r1, c1: g.c1, r2: Math.min(g.r2, u.r2), c2: Math.min(g.c2, u.c2) };
  const test = (r: number, c: number): boolean => {
    const x = s.cell(r, c), v = x?.v ?? null;
    switch (kind) {
      case 'blanks': return v === null && !x?.f; case 'constants': return v !== null && !x!.f && !x!.p; case 'formulas': return !!x?.f; case 'errors': return v instanceof CellError;
      case 'numbers': return typeof v === 'number' && !x!.f; case 'text': return typeof v === 'string' && !x!.f; case 'logicals': return typeof v === 'boolean'; case 'comments': return !!(x?.x?.note || x?.x?.thread);
      case 'visible': return !s.isRowHidden(r) && !s.colInfo.get(c)?.hidden; case 'rowDiff': return displayText(s, r, c) !== displayText(s, r, g.c1); case 'colDiff': return displayText(s, r, c) !== displayText(s, g.r1, c);
      default: return false;
    }
  };
  return collect(a, test);
}
/** Cells passing a test, grouped into rectangles. */
export function collect(a: Range, test: (r: number, c: number) => boolean): Range[] {
  const done: Range[] = []; let open: Range[] = [];
  for (let r = a.r1; r <= a.r2; r++) {
    const runs: Range[] = [];
    for (let c = a.c1; c <= a.c2; c++) if (test(r, c)) { const l = runs[runs.length - 1]; if (l && l.c2 === c - 1) l.c2 = c; else runs.push({ r1: r, r2: r, c1: c, c2: c }); }
    const next: Range[] = [];
    for (const x of runs) { const m = open.find((o) => o.c1 === x.c1 && o.c2 === x.c2); if (m) { m.r2 = r; next.push(m); } else next.push(x); }
    done.push(...open.filter((o) => !next.includes(o)));
    open = next;
  }
  return [...done, ...open];
}
export interface SplitOptions { delimiters?: string[]; merge?: boolean; widths?: number[]; text?: boolean; /** Top-left cell of the result; the text itself by default. */ to?: { r: number; c: number } }
const cutText = (t: string, o: SplitOptions): string[] => {
  if (o.widths) { const parts = []; let a = 0; for (const w of [...o.widths, t.length]) { parts.push(t.slice(a, Math.max(a, w)).trim()); a = Math.max(a, w); } return parts; }
  const ds = o.delimiters?.length ? o.delimiters : [','], parts = []; let cur = '', q = false;
  for (let i = 0; i < t.length; i++) { const ch = t[i]; if (ch === '"' && (q || cur === '')) { if (q && t[i + 1] === '"') { cur += '"'; i++; } else q = !q; } else if (!q && ds.includes(ch)) { if (!(o.merge && cur === '')) parts.push(cur); cur = ''; } else cur += ch; }
  parts.push(cur); return parts;
};
/** Cells with content that Text to Columns would replace, other than the text being split. */
export function textToColumnsHits(s: Sheet, g: Range, o: SplitOptions): number {
  const to = o.to ?? { r: g.r1, c: g.c1 }; let n = 0;
  for (let r = g.r1; r <= Math.min(g.r2, s.rowCount - 1); r++) { const t = displayText(s, r, g.c1); if (t) cutText(t, o).forEach((_, i) => { const x = s.cell(to.r + r - g.r1, to.c + i); if (x && (x.v !== null || x.f) && !(to.c + i === g.c1 && to.r === g.r1)) n++; }); } return n;
}
export function textToColumns(s: Sheet, g: Range, o: SplitOptions) {
  const to = o.to ?? { r: g.r1, c: g.c1 };
  const texts: string[] = []; for (let r = g.r1; r <= Math.min(g.r2, s.rowCount - 1); r++) texts.push(displayText(s, r, g.c1));
  const wide = Math.max(1, ...texts.map((t) => (t ? cutText(t, o).length : 1))); if (texts.length) refuseParts(s, [{ r1: to.r, c1: to.c, r2: to.r + texts.length - 1, c2: to.c + wide - 1 }]);
  s.wb.transact('Text to Columns', () => {
    texts.forEach((t, k) => { if (t) cutText(t, o).forEach((p, i) => { const r = to.r + k, c = to.c + i; if (o.text) setValue(s, r, c, p, '@'); else { const v = parseInput(p.trim(), s.wb.locale); setValue(s, r, c, v.v, v.nf); } }); });
  });
}
export function removeDuplicates(s: Sheet, g: Range, cols: number[], header: boolean): { removed: number; kept: number } {
  let removed = 0, kept = 0; refuseParts(s, [g]);
  s.wb.transact('Remove Duplicates', () => {
    const seen = new Set<string>(), keep: number[] = [], r1 = g.r1 + (header ? 1 : 0), r2 = Math.min(g.r2, s.rowCount - 1);
    for (let r = r1; r <= r2; r++) { const k = cols.map((c) => displayText(s, r, c).toLowerCase()).join('\u0001'); if (seen.has(k)) removed++; else { seen.add(k); keep.push(r); kept++; } }
    if (!removed) return;
    const t = s.meta.tables.find((x) => x.ref.c1 === g.c1 && x.ref.c2 === g.c2 && x.ref.r1 <= r1 && x.ref.r2 >= r2);
    const snap = keep.map((r) => { const row = []; for (let c = g.c1; c <= g.c2; c++) { const x = s.cell(r, c); row.push(x && { v: x.p ? null : x.v, f: x.f, s: x.s, x: x.x }); } return row; });
    for (let i = 0; i < r2 - r1 + 1; i++) for (let c = g.c1; c <= g.c2; c++) { const x = snap[i]?.[c - g.c1]; if (x || s.cell(r1 + i, c)) s.wb.putCell(s, r1 + i, c, x); }
    if (t && t.ref.r2 === r2 && !t.totals) updateTable(s, t.id, { ref: { ...t.ref, r2: Math.max(dataRange(t).r1, r2 - removed) } });
    if ((isFilterActive(s.meta.filter) && intersects(s.meta.filter!.ref, g)) || s.meta.tables.some((x) => isFilterActive(x.filter) && intersects(x.ref, g))) reapplyFilters(s);
  });
  return { removed, kept };
}
/** Find the input value that makes a formula cell reach a target. */
export function goalSeek(s: Sheet, target: { r: number; c: number }, want: number, by: { r: number; c: number }): { found: boolean; input: number; value: number } {
  if (!s.cell(target.r, target.c)?.f) throw new EditError('The set cell must contain a formula.');
  if (s.cell(by.r, by.c)?.f) throw new EditError('The changing cell must contain a value, not a formula.');
  const wb = s.wb, x0 = Number(s.value(by.r, by.c) ?? 0) || 0;
  const f = (x: number): number => { setValue(s, by.r, by.c, x); const v = s.read(target.r, target.c); return typeof v === 'number' ? v - want : NaN; };
  let best = { x: x0, y: Infinity };
  wb.transact('Goal Seek', () => {
    const tol = Math.max(1e-9, Math.abs(want) * 1e-10), test = (x: number) => { const y = f(x); if (Math.abs(y) < Math.abs(best.y)) best = { x, y }; return y; };
    for (const start of [x0, x0 || 1, 1, -1, 100, 0.1]) {
      let a = start, ya = test(a), b = a + (Math.abs(a) * 0.01 || 0.01), yb = test(b);
      for (let i = 0; i < 100 && Math.abs(best.y) > tol; i++) { if (!Number.isFinite(ya) || !Number.isFinite(yb) || ya === yb) break; const c = b - (yb * (b - a)) / (yb - ya); a = b; ya = yb; b = c; yb = test(b); }
      if (Math.abs(best.y) <= tol) break;
      // bracket and bisect when the secant steps diverge
      let lo = NaN, hi = NaN, yl = 0;
      const pts = [0, ...Array.from({ length: 40 }, (_, i) => (i % 2 ? -1 : 1) * Math.pow(2, Math.floor(i / 2) - 5))].map((d) => start + d).sort((p, q) => p - q);
      let pp = NaN, py = NaN; for (const p of pts) { const y = test(p); if (Number.isFinite(py) && Number.isFinite(y) && py * y <= 0) { lo = pp; hi = p; yl = py; break; } pp = p; py = y; }
      if (!Number.isNaN(lo)) for (let i = 0; i < 200 && Math.abs(best.y) > tol; i++) { const m = (lo + hi) / 2, y = test(m); if (yl * y <= 0) hi = m; else { lo = m; yl = y; } }
      if (Math.abs(best.y) <= tol) break;
    }
    const near = Math.round(best.x * 1e6) / 1e6;
    if (near !== best.x && Math.abs(f(near)) <= Math.max(Math.abs(best.y), tol)) best = { x: near, y: 0 };
    f(best.x);
  });
  const v = s.value(target.r, target.c); return { found: Math.abs(best.y) < Math.max(1e-3, Math.abs(want) * 1e-6), input: best.x, value: typeof v === 'number' ? v : NaN };
}
/** Rows of a list, below its header, that Data > Subtotal added. */
const subtotalRows = (s: Sheet, g: Range) => { const l: [number, number][] = []; for (let r = g.r1 + 1; r <= Math.min(g.r2, s.rowCount - 1); r++) for (let c = g.c1; c <= g.c2; c++) { const a = s.cell(r, c)?.f?.ast; if (a?.t === 'call' && a.name === 'SUBTOTAL') { l.push([r, r]); break; } } return l; };
/** Take the subtotals out of a list again, with their outline. Returns the number of rows removed. */
export function removeSubtotals(s: Sheet, g: Range): number {
  const l = subtotalRows(s, g); if (!l.length) return 0;
  s.wb.transact('Remove Subtotals', () => { for (let r = g.r1 + 1; r <= Math.min(g.r2, s.rowCount - 1); r++) { const d = s.rowInfo.get(r); if (d?.level) s.wb.putDim(s, 'row', r, { level: undefined, hidden: undefined }); } deleteAxis(s, 'row', l); });
  return l.length;
}
/** Data > Subtotal: insert SUBTOTAL rows at each change in a column, with outline groups. `g` includes the header row. Subtotals already there are replaced unless `keep` is set. */
export function insertSubtotals(s: Sheet, g: Range, groupCol: number, fn: number, cols: number[], keep = false) {
  if (!keep && subtotalRows(s, g).length) { s.wb.transact('Subtotal', () => { insertSubtotals(s, { ...g, r2: g.r2 - removeSubtotals(s, g) }, groupCol, fn, cols, true); }); return; }
  if (s.meta.tables.some((t) => intersects(t.ref, g))) throw new EditError('Subtotals can\'t be added inside a table. Convert it to a range first.');
  if (s.meta.merges.some((m) => m.r1 < m.r2 && m.r1 <= g.r2 && m.r2 > g.r1)) throw new EditError("We can't do that to a merged cell.");
  splits(s, 'row', Array.from({ length: Math.max(1, Math.min(g.r2, s.rowCount - 1) - g.r1) }, (_, i): [number, number] => [g.r1 + i + 1.5, g.r1 + i + 1.5]));
  if (Math.min(g.r2, s.rowCount - 1) <= g.r1) throw new EditError('Select a list with a header row and at least one row of data.');
  s.wb.transact('Subtotal', () => {
    const wb = s.wb, L = (c: number) => { let n = c + 1, t = ''; while (n > 0) { t = String.fromCharCode(65 + ((n - 1) % 26)) + t; n = Math.floor((n - 1) / 26); } return t; };
    let r = g.r1 + 1, end = Math.min(g.r2, s.rowCount - 1), start = r;
    const names: Record<number, string> = { 9: 'Total', 1: 'Average', 3: 'Count', 2: 'Count', 4: 'Max', 5: 'Min' };
    const put = (row: number, a: number, b: number, label: string) => { setValue(s, row, groupCol, label); wb.putCell(s, row, groupCol, { v: label, s: wb.styles.patch(s.styleId(row, groupCol), { bold: true }) }); for (const c of cols) { setFormula(s, row, c, `SUBTOTAL(${fn},${L(c)}${a + 1}:${L(c)}${b + 1})`); const x = s.cell(row, c)!; wb.putCell(s, row, c, { v: null, f: x.f, s: wb.styles.patch(x.s, { bold: true, nf: s.style(a, c).nf ?? null }) }); } };
    while (r <= end) {
      const last = r === end || displayText(s, r + 1, groupCol) !== displayText(s, r, groupCol);
      if (last) { const label = displayText(s, r, groupCol); wb.spliceAxis(s, 'row', r + 1, 1); put(r + 1, start, r, `${label} ${names[fn] ?? 'Total'}`); for (let i = start; i <= r; i++) wb.putDim(s, 'row', i, { level: 2 }); wb.putDim(s, 'row', r + 1, { level: 1 }); end++; r += 2; start = r; } else r++;
    }
    wb.spliceAxis(s, 'row', end + 1, 1); put(end + 1, g.r1 + 1, end, `Grand ${names[fn] ?? 'Total'}`);
  });
}
export function deleteBlankRows(s: Sheet, g: Range) { const spans: [number, number][] = []; for (let r = g.r1; r <= Math.min(g.r2, s.rowCount - 1); r++) if (!s.rows[r]?.some((x) => x && (x.v !== null || x.f))) spans.push([r, r]); deleteAxis(s, 'row', spans); return spans.length; }
/** Quick statistics for the status bar. */
export function selectionStats(s: Sheet, ranges: Range[], budget = 2_000_000) {
  let count = 0, nums = 0, sum = 0, min = Infinity, max = -Infinity, seen = 0; const vals = { nf: undefined as string | undefined };
  for (const g of ranges) s.each(g, (x, r, c) => {
    if (x.v === null || seen++ > budget || s.rowInfo.get(r)?.filtered || s.rowInfo.get(r)?.hidden || s.colInfo.get(c)?.hidden) return;
    count++;
    if (typeof x.v === 'number') { nums++; sum += x.v; if (x.v < min) min = x.v; if (x.v > max) max = x.v; vals.nf ??= s.style(r, c).nf; }
  });
  return { count, nums, sum: +sum.toPrecision(15), avg: nums ? sum / nums : 0, min, max, nf: vals.nf };
}
export type { Scalar };
