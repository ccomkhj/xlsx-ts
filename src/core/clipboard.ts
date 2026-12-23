import { cellRange, contains, inRange, intersects, MAX_COLS, MAX_ROWS, sameRange, type Axis, type Range } from './address.js';
import { displayText, editText, fieldAt } from './display.js';
import { clipToUsed, computedCells, computedError, dropPivots, EditError, isFullCols, isFullRows, moveRange, patchExtra, placeRule, refuseParts, setInput, setValue } from './edit.js';
import { CellError } from './errors.js';
import { binScalar } from './formula/evaluate.js';
import type { BinOp } from './formula/ast.js';
import type { Scalar } from './formula/values.js';
import type { Cell, CellExtra, CfRule, TableColumn, Validation } from './model.js';
import { parseInput } from './parseInput.js';
import type { Sheet } from './sheet.js';
import type { Style, StylePatch } from './style.js';
import { afterTableEdit, joinTables } from './tables.js';
import { uid, type Workbook } from './workbook.js';

/** One copied cell. Formulas travel as text plus their origin so they can be pasted into any workbook. */
export interface ClipCell { /** Part of an array whose formula is copied too. */ p?: boolean; /** Size of a Ctrl+Shift+Enter array. */ cse?: { rows: number; cols: number }; v: Scalar; f?: string; s?: Style; x?: CellExtra; t: string }
export interface Clip {
  id: string; wb: Workbook; sheet: Sheet; ranges: Range[]; cut: boolean;
  /** Origin row/column of every copied row and column (hidden filtered rows are left out). */
  rows: number[]; cols: number[]; cells: (ClipCell | null)[][];
  merges: Range[]; widths: (number | undefined)[]; cf: CfRule[]; dv: Validation[];
  /** Set when whole rows or columns were copied: their own sizes and styles travel too. */
  full?: Axis; lines?: { size?: number; s?: Style }[];
}
export type PasteMode = 'all' | 'values' | 'formulas' | 'formats' | 'valuesFormats' | 'formulasFormats' | 'noBorders' | 'widths' | 'comments' | 'validation' | 'link';
export interface PasteOptions { mode?: PasteMode; op?: 'none' | 'add' | 'subtract' | 'multiply' | 'divide'; skipBlanks?: boolean; transpose?: boolean }

/** Snapshot cells of rows and columns in any order, such as records as a view shows them. */
export function copyCells(s: Sheet, rows: number[], cols: number[]): Clip {
  const cells = rows.map((r) => cols.map((c): ClipCell | null => { const x = s.cell(r, c), st = s.styleId(r, c); return !x && !st ? null : { v: x?.v ?? null, s: st ? s.wb.styles.get(st) : undefined, x: x?.x, t: displayText(s, r, c) }; }));
  return { id: uid(), wb: s.wb, sheet: s, ranges: [cellRange(rows[0], cols[0])], cut: false, rows, cols, cells, merges: [], widths: cols.map((c) => s.colInfo.get(c)?.size), cf: [], dv: [] };
}
/** Put a copied cell into a field of a record. Full values are kept, not what the format shows, and links stay with their records. */
export function pasteField(s: Sheet, r: number, c: number, x: ClipCell | null) {
  const f = fieldAt(s, r, c), ty = f?.type, v = x?.v ?? null, date = ty === 'date' || ty === 'datetime' || ty === 'duration';
  if (ty === 'attachment') return; // files are attached by the caller
  if (v === null || v instanceof CellError) { setValue(s, r, c, ty === 'checkbox' ? false : null); return; }
  if (ty === 'link') { setInput(s, r, c, String(v)); if (x!.x?.links && s.value(r, c) === v) patchExtra(s, r, c, { links: x!.x.links }); return; }
  if (typeof v === 'number' && (!ty || date || isNumberField(ty))) { setValue(s, r, c, ty === 'date' ? Math.floor(v) : v, !ty && !s.style(r, c).nf ? x!.s?.nf : undefined); return; }
  if (typeof v === 'string' && (!ty || isTextField(ty))) { setValue(s, r, c, v); return; }
  if (typeof v === 'boolean' && (!ty || ty === 'checkbox')) { setValue(s, r, c, v); return; }
  setInput(s, r, c, x!.t);
}
const isTextField = (t: string) => /^(text|longText|email|url|phone|barcode)$/.test(t);
const isNumberField = (t: string) => /^(number|currency|percent|rating|progress)$/.test(t);
/** Snapshot ranges for pasting. Multiple areas must share the same rows or the same columns. */
export function copy(s: Sheet, ranges0: Range[], cut = false): Clip {
  const ranges = ranges0.map((g) => clipToUsed(s, g));
  if (cut && ranges.length > 1) throw new EditError("This action won't work on multiple selections.");
  const sameRows = ranges.every((g) => g.r1 === ranges[0].r1 && g.r2 === ranges[0].r2), sameCols = ranges.every((g) => g.c1 === ranges[0].c1 && g.c2 === ranges[0].c2);
  if (!sameRows && !sameCols) throw new EditError("This action won't work on multiple selections.");
  const uniq = (a: number[]) => [...new Set(a)].sort((x, y) => x - y);
  const span = (a: number, b: number) => Array.from({ length: b - a + 1 }, (_, i) => a + i);
  let rows = uniq(sameRows ? span(ranges[0].r1, ranges[0].r2) : ranges.flatMap((g) => span(g.r1, g.r2)));
  const cols = uniq(sameRows ? ranges.flatMap((g) => span(g.c1, g.c2)) : span(ranges[0].c1, ranges[0].c2));
  if (rows.length * cols.length > 4_000_000) throw new EditError('That selection is too large to copy.');
  if (!cut && rows.length > 1) { const vis = rows.filter((r) => !s.rowInfo.get(r)?.filtered); if (vis.length) rows = vis; }
  const atRow = new Set(rows), atCol = new Set(cols), cells = rows.map((r) => cols.map((c): ClipCell | null => {
    const x = s.cell(r, c), st = s.styleId(r, c);
    if (!x && !st) return null; const k = x?.f?.cse, whole = !!k && atRow.has(r + k.rows - 1) && atCol.has(c + k.cols - 1);
    return { ...(x?.p && atRow.has(x.p.r) && atCol.has(x.p.c) && (!x.p.cell.f?.cse || (atRow.has(x.p.r + x.p.cell.f.cse.rows - 1) && atCol.has(x.p.c + x.p.cell.f.cse.cols - 1))) && { p: true }), ...(whole && { cse: k }), v: x?.v ?? null, f: x?.f ? s.wb.formulaText(s, r, c)!.slice(1) : undefined, s: st ? s.wb.styles.get(st) : undefined, x: x?.x, t: displayText(s, r, c) };
  }));
  const box = { r1: rows[0], r2: rows[rows.length - 1], c1: cols[0], c2: cols[cols.length - 1] };
  const full: Axis | undefined = ranges0.every(isFullCols) ? 'col' : ranges0.every(isFullRows) ? 'row' : undefined, info = full === 'col' ? s.colInfo : s.rowInfo;
  return {
    ...(full && { full, lines: (full === 'col' ? cols : rows).map((i) => { const d = info.get(i); return { size: full === 'col' || d?.fixed ? d?.size : undefined, s: d?.s ? s.wb.styles.get(d.s) : undefined }; }) }),
    id: uid(), wb: s.wb, sheet: s, ranges, cut, rows, cols, cells, merges: s.meta.merges.filter((m) => m.r1 >= box.r1 && m.r2 <= box.r2 && m.c1 >= box.c1 && m.c2 <= box.c2),
    widths: cols.map((c) => s.colInfo.get(c)?.size), cf: s.meta.cf.filter((k) => k.ranges.some((g) => intersects(g, box))), dv: s.meta.dv.filter((k) => k.ranges.some((g) => intersects(g, box))),
  };
}
const quote = (t: string) => (/[\t\n\r"]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t);
export const clipToText = (c: Clip) => c.cells.map((row) => row.map((x) => quote(x?.t ?? '')).join('\t')).join('\r\n');
const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
export const styleCss = (st: Style): string => {
  let o = '';
  if (st.bold) o += 'font-weight:700;'; if (st.italic) o += 'font-style:italic;';
  if (st.underline || st.strike) o += `text-decoration:${[st.underline && 'underline', st.strike && 'line-through'].filter(Boolean).join(' ')};`;
  if (st.color) o += `color:${st.color};`; if (st.bg) o += `background:${st.bg};`; if (st.size) o += `font-size:${st.size}pt;`; if (st.font) o += `font-family:${st.font.replace(/"/g, "'")};`;
  if (st.align && st.align !== 'general') o += `text-align:${st.align};`; if (st.valign) o += `vertical-align:${st.valign};`; if (st.wrap) o += 'white-space:pre-wrap;';
  for (const [k, n] of [['bt', 'top'], ['br', 'right'], ['bb', 'bottom'], ['bl', 'left']] as const) { const b = st[k]; if (b) o += `border-${n}:${b.style === 'medium' ? '2px' : b.style === 'thick' ? '3px' : '1px'} ${/dash/i.test(b.style) ? 'dashed' : b.style === 'dotted' || b.style === 'hair' ? 'dotted' : b.style === 'double' ? 'double' : 'solid'} ${b.color ?? '#000'};`; }
  return o;
};
/** HTML for other apps. A JSON payload lets another instance of this library paste formulas and formats losslessly. */
export function clipToHtml(c: Clip): string {
  const small = c.cells.length * (c.cells[0]?.length ?? 0) <= 20000;
  const payload = small ? encodeURIComponent(JSON.stringify({ id: c.id, rows: c.rows, cols: c.cols, widths: c.widths, merges: c.merges, cells: c.cells.map((r) => r.map((x) => x && { v: x.v instanceof CellError ? { e: x.v.code } : x.v, f: x.f, p: x.p, cse: x.cse, s: x.s, x: x.x?.files?.some((f) => f.url.length > 5000) ? { ...x.x, files: undefined } : x.x, t: x.t })) })) : encodeURIComponent(JSON.stringify({ id: c.id }));
  const skip = new Set<string>(), span = new Map<string, string>();
  for (const m of c.merges) { span.set(`${m.r1},${m.c1}`, ` rowspan="${m.r2 - m.r1 + 1}" colspan="${m.c2 - m.c1 + 1}"`); for (let r = m.r1; r <= m.r2; r++) for (let k = m.c1; k <= m.c2; k++) if (r !== m.r1 || k !== m.c1) skip.add(`${r},${k}`); }
  let h = `<meta charset="utf-8"><table data-xlsxts="${payload}" style="border-collapse:collapse">`;
  c.cells.forEach((row, i) => {
    h += '<tr>';
    row.forEach((x, j) => {
      const k = `${c.rows[i]},${c.cols[j]}`;
      if (skip.has(k)) return;
      const css = x?.s ? styleCss(x.s) : '', link = x?.x?.link, t = esc(x?.t ?? '').replace(/\n/g, '<br>');
      h += `<td${span.get(k) ?? ''}${css ? ` style="${esc(css)}"` : ''}>${link ? `<a href="${esc(link.url)}">${t}</a>` : t}</td>`;
    });
    h += '</tr>';
  });
  return h + '</table>';
}
export const parseTsv = (text: string): string[][] => {
  const rows: string[][] = [[]];
  let i = 0, cur = '';
  const t = text.replace(/\r\n?/g, '\n').replace(/\n$/, '');
  while (i < t.length) {
    if (t[i] === '"' && cur === '') {
      const m = /^"((?:[^"]|"")*)"(?=[\t\n]|$)/.exec(t.slice(i, i + 100000));
      if (m) { cur = m[1].replace(/""/g, '"'); i += m[0].length; if (i >= t.length) break; if (t[i] !== '\t' && t[i] !== '\n') continue; }
    }
    if (t[i] === '\t') { rows[rows.length - 1].push(cur); cur = ''; } else if (t[i] === '\n') { rows[rows.length - 1].push(cur); cur = ''; rows.push([]); } else cur += t[i];
    i++;
  }
  rows[rows.length - 1].push(cur);
  return rows;
};
export interface PasteResult { range: Range }
interface Area { out: Range; H: number; W: number; reps: [number, number]; /** Target rows when a filter hides some of them. */ rows: number[] | null; /** Merged cell that takes a single value. */ into: Range | null }
/** Where an H×W block lands on a selection: repeated when the selection is a multiple of it, and only on rows a filter shows. */
function areaFor(s: Sheet, t: Range, H: number, W: number, full?: Axis): Area {
  const into = H === 1 && W === 1 ? s.meta.merges.find((m) => sameRange(m, t)) ?? null : null; if (into) t = cellRange(t.r1, t.c1);
  if (full === 'col' && t.r1 === 0) H = Math.max(H, s.rowCount); if (full === 'row' && t.c1 === 0) W = Math.max(W, s.colCount);
  const fill = (used: number, n: number) => Math.max(1, Math.ceil(used / n)) * n;
  const r2 = isFullCols(t) ? t.r1 + (full === 'col' ? H : fill(s.rowCount - t.r1, H)) - 1 : t.r2, c2 = isFullRows(t) ? t.c1 + (full === 'row' ? W : fill(s.colCount - t.c1, W)) - 1 : t.c2;
  const hides = (a: number, b: number) => { for (const [r, d] of s.rowInfo) if (d.filtered && r >= a && r <= b) return true; return false; }, shown = (r: number) => !s.rowInfo.get(r)?.filtered;
  let th = r2 - t.r1 + 1; const some = hides(t.r1, Math.max(r2, t.r1 + H - 1)); if (some && th > 1) { th = 0; for (let r = t.r1; r <= r2; r++) if (shown(r)) th++; }
  const tw = c2 - t.c1 + 1, reps: [number, number] = [th && th % H === 0 ? th / H : 1, tw % W === 0 ? tw / W : 1], n = H * reps[0]; let rows: number[] | null = null;
  if (some) { rows = []; for (let r = t.r1; rows.length < n && r < MAX_ROWS; r++) if (shown(r)) rows.push(r); }
  const out = { r1: rows?.[0] ?? t.r1, c1: t.c1, r2: rows ? rows[rows.length - 1] : t.r1 + n - 1, c2: t.c1 + W * reps[1] - 1 };
  if (out.r2 >= MAX_ROWS || out.c2 >= MAX_COLS || (rows && rows.length < n)) throw new EditError("The data won't fit in the worksheet from this position.");
  return { out, H, W, reps, rows, into };
}
/** The cells a paste would change. */
export function pasteArea(s: Sheet, target: Range, clip: Clip, o: PasteOptions = {}): Range {
  if (clip.cut) { const g = clip.ranges[0]; return { r1: target.r1, c1: target.c1, r2: target.r1 + g.r2 - g.r1, c2: target.c1 + g.c2 - g.c1 }; }
  return areaFor(s, target, o.transpose ? clip.cols.length : clip.rows.length, o.transpose ? clip.rows.length : clip.cols.length, o.transpose ? undefined : clip.full).out;
}
/** Sizes and styles of whole rows or columns. */
export function putLines(s: Sheet, clip: Clip, at: number, n: number, size: boolean) {
  clip.lines?.length && Array.from({ length: n }, (_, i) => { const l = clip.lines![i % clip.lines!.length]; s.wb.putDim(s, clip.full!, at + i, { s: l.s ? s.wb.styles.intern(l.s) : undefined, ...(size && (clip.full === 'col' || l.size !== undefined) ? { size: l.size, ...(clip.full === 'row' ? { fixed: true } : {}) } : {}) }); });
}
/** Paste an internal clip at a target selection. */
export function paste(s: Sheet, target: Range, clip: Clip, o: PasteOptions = {}): PasteResult {
  const mode = o.mode ?? 'all', wb = s.wb;
  if (clip.cut && mode === 'all' && !o.transpose && clip.wb === wb) {
    const q = clip.ranges[0], whole = clip.full === 'col' ? target.r1 === 0 : clip.full === 'row' && target.c1 === 0, g = !whole ? q : clip.full === 'col' ? { ...q, r2: Math.max(q.r2, s.rowCount - 1) } : { ...q, c2: Math.max(q.c2, s.colCount - 1) };
    wb.transact('Move', () => { moveRange(clip.sheet, g, s, target.r1, target.c1); if (whole) putLines(s, clip, clip.full === 'col' ? target.c1 : target.r1, clip.lines!.length, true); });
    return { range: { r1: target.r1, c1: target.c1, r2: target.r1 + g.r2 - g.r1, c2: target.c1 + g.c2 - g.c1 } };
  }
  const { out, H, W, reps, rows, into } = areaFor(s, target, o.transpose ? clip.cols.length : clip.rows.length, o.transpose ? clip.rows.length : clip.cols.length, o.transpose ? undefined : clip.full);
  const merged = s.meta.merges.some((m) => intersects(m, out)), reshape = mode === 'all' || mode === 'noBorders' || mode === 'formats';
  if (reshape && s.meta.merges.some((m) => m !== into && intersects(m, out) && !(m.r1 >= out.r1 && m.r2 <= out.r2 && m.c1 >= out.c1 && m.c2 <= out.c2))) throw new EditError("We can't do that to a merged cell.");
  if ((mode === 'all' || mode === 'noBorders') && clip.merges.length && s.meta.tables.some((t) => intersects(t.ref, out))) throw new EditError("Merged cells can't be pasted into a table.");
  if (mode !== 'widths' && mode !== 'validation' && mode !== 'comments' && mode !== 'formats') refuseParts(s, [out], true);
  const src = (i: number, j: number): ClipCell | null => (o.transpose ? clip.cells[j]?.[i] : clip.cells[i]?.[j]) ?? null;
  const origin = (i: number, j: number): [number, number] => (o.transpose ? [clip.rows[j], clip.cols[i]] : [clip.rows[i], clip.cols[j]]);
  wb.transact('Paste', () => {
    if (mode === 'widths') { for (let j = 0; j < W * reps[1]; j++) wb.putDim(s, 'col', out.c1 + j, { size: clip.widths[j % W] }); return; }
    if (mode === 'validation') { pasteRules(s, clip, out, H, W, reps, false, true); return; }
    if (mode !== 'formats' && mode !== 'comments') dropPivots(s, [out]);
    const join = mode === 'all' || mode === 'noBorders' || mode === 'values' || mode === 'formulas' || mode === 'valuesFormats' || mode === 'formulasFormats' ? joinTables(s, out) : null;
    const styleIds = new Map<Style, number>(), fixed = mode === 'formats' || mode === 'comments' ? null : computedCells(s, out); let kept: TableColumn | null = null, wrote = false;
    const compiled = new Map<string, ReturnType<Workbook['compile']>>();
    // sources that are still intact share their compiled formula; otherwise recompile from text
    const formulaFor = (x: ClipCell, i: number, j: number) => {
      const [r, c] = origin(i, j), k = `${r},${c}`;
      let f = compiled.get(k);
      if (!f) {
        try { f = wb.compile(x.f!, r, c); } catch { return null; }
        if (clip.wb === wb && clip.sheet !== s) { /* unqualified references follow the destination sheet, as in Excel */ }
        if (o.transpose) f = f.mapRefs((q) => ({ ...q, r1: q.ar1 && q.ac1 ? q.r1 : q.ac1 ? q.r1 : q.c1, c1: q.ar1 && q.ac1 ? q.c1 : q.ar1 ? q.c1 : q.r1, r2: q.ar2 && q.ac2 ? q.r2 : q.ac2 ? q.r2 : q.c2, c2: q.ar2 && q.ac2 ? q.c2 : q.ar2 ? q.c2 : q.r2, ...(q.kind === 'area' || q.kind === 'cell' ? {} : {}) }));
        if (x.cse) f = f.withCse(o.transpose ? { rows: x.cse.cols, cols: x.cse.rows } : x.cse);
        compiled.set(k, f);
      }
      return f;
    };
    for (let i = 0; i < H * reps[0]; i++) for (let j = 0; j < W * reps[1]; j++) {
      const r = rows ? rows[i] : out.r1 + i, c = out.c1 + j, x = src(i % H, j % W);
      if (merged && !reshape) { const m = s.mergeAt(r, c); if (m && (m.r1 !== r || m.c1 !== c)) continue; }
      const q0 = fixed?.(r, c); if (q0) { kept = q0; continue; } wrote = true;
      if (o.skipBlanks && (!x || (x.v === null && !x.f))) continue;
      const old = s.cell(r, c), oldId = s.styleId(r, c);
      if (mode === 'link') { const [or, oc] = origin(i % H, j % W); if (clip.wb === wb && or !== undefined && oc !== undefined) wb.putCell(s, r, c, { v: null, f: wb.compile((clip.sheet === s ? '' : `'${clip.sheet.name.replace(/'/g, "''")}'!`) + cellRef(or, oc), r, c), s: oldId }); continue; }
      if (mode === 'comments') { if (x?.x?.note || x?.x?.thread) wb.putCell(s, r, c, { v: old?.p ? null : old?.v ?? null, f: old?.f, s: oldId, x: { ...old?.x, note: x.x.note, thread: x.x.thread } }); continue; }
      let st = oldId;
      if (mode === 'all' || mode === 'formats' || mode === 'noBorders') {
        const base = x?.s ?? EMPTY;
        let id = styleIds.get(base);
        if (id === undefined) styleIds.set(base, (id = wb.styles.intern(mode === 'noBorders' ? { ...base, bt: undefined, bb: undefined, bl: undefined, br: undefined } : base)));
        st = id;
      } else if (mode === 'valuesFormats' || mode === 'formulasFormats') st = wb.styles.patch(oldId, { nf: x?.s?.nf ?? null } as StylePatch);
      if (mode === 'formats') { if (old || st) wb.putCell(s, r, c, { v: old?.p ? null : old?.v ?? null, f: old?.f, s: st, x: old?.x }); continue; }
      const withF = mode !== 'values' && mode !== 'valuesFormats';
      let v: Scalar = withF && x?.p && (!o.op || o.op === 'none') ? null : x?.v ?? null, f = withF && x?.f ? formulaFor(x, i % H, j % W) ?? undefined : undefined;
      if (o.op && o.op !== 'none') {
        const sym = ({ add: '+', subtract: '-', multiply: '*', divide: '/' } as const)[o.op];
        if (f || old?.f) { const a = old?.f ? `(${wb.formulaText(s, r, c)!.slice(1)})` : lit(old?.v ?? null), b = f ? `(${f.text({ r, c, sheetName: wb.sheetNameOf })})` : lit(v); f = wb.compile(`${a}${sym}${b}`, r, c); v = null; }
        else { const num = (q: Scalar) => { if (typeof q !== 'string') return q; const p = parseInput(q, wb.locale).v; return typeof p === 'number' ? p : undefined; }, a = num(old?.v ?? null), b = num(v); if (a === undefined || b === undefined) continue; /* numbers stored as text take part, words don't */ v = binScalar(sym as BinOp, a, b); f = undefined; }
      }
      // a pasted record is a new one: it doesn't take over the identity of the copied one
      const extra = mode === 'all' || mode === 'noBorders' ? x?.x && { ...x.x, rid: old?.x?.rid } : old?.x && { ...old.x, files: undefined, rich: undefined, links: mode === 'values' ? x?.x?.links : undefined };
      const xx = extra && Object.values(extra).some((q) => q !== undefined) ? extra : undefined;
      if (v === null && !f && !st && !xx) { if (old) wb.putCell(s, r, c, undefined); continue; }
      wb.putCell(s, r, c, { v: f ? null : v, f, s: st, x: xx });
    }
    if (kept && !wrote) throw computedError(kept);
    if (reshape) {
      const add: Range[] = [];
      if (!rows) for (const m of clip.merges) {
        const i1 = clip.rows.indexOf(m.r1), j1 = clip.cols.indexOf(m.c1), h = clip.rows.filter((r) => r >= m.r1 && r <= m.r2).length, w = clip.cols.filter((c) => c >= m.c1 && c <= m.c2).length;
        if (i1 < 0 || j1 < 0) continue;
        for (let a = 0; a < reps[0]; a++) for (let b = 0; b < reps[1]; b++) { const r = out.r1 + a * H + (o.transpose ? j1 : i1), c = out.c1 + b * W + (o.transpose ? i1 : j1); add.push({ r1: r, c1: c, r2: r + (o.transpose ? w : h) - 1, c2: c + (o.transpose ? h : w) - 1 }); }
      }
      const keep = s.meta.merges.filter((m) => m === into || !intersects(m, out));
      if (add.length || keep.length !== s.meta.merges.length) wb.setMeta(s, 'merges', [...keep, ...add]);
      if (!o.transpose && !rows) pasteRules(s, clip, out, H, W, reps, true, mode === 'all');
      if (clip.full && !o.transpose && (clip.full === 'col' ? target.r1 : target.c1) === 0) putLines(s, clip, clip.full === 'col' ? out.c1 : out.r1, clip.full === 'col' ? W * reps[1] : H * reps[0], mode !== 'formats');
      else if (!clip.full && !rows) { // one cell on whole rows or columns also formats their empty cells
        const line = (axis: Axis, a: number, b: number, of: (i: number) => ClipCell | null) => { for (let i = a; i <= b; i++) { const st = of(i - a)?.s, id = st ? wb.styles.intern(st) : 0; if (((axis === 'col' ? s.colInfo : s.rowInfo).get(i)?.s ?? 0) !== id) wb.putDim(s, axis, i, { s: id || undefined }); } };
        if (isFullCols(target) && H === 1) line('col', out.c1, out.c2, (j) => src(0, j % W)); else if (isFullRows(target) && W === 1) line('row', out.r1, out.r2, (i) => src(i % H, 0));
      }
    }
    join?.(); afterTableEdit(s, out);
    if (clip.cut && clip.wb === wb) for (const g of clip.ranges) { const list: [number, number][] = []; clip.sheet.each(g, (x, r, c) => { if (!(clip.sheet === s && inRange(out, r, c)) && !x.p) list.push([r, c]); }); for (const [r, c] of list) setValue(clip.sheet, r, c, null); }
  });
  return { range: out };
}
const EMPTY: Style = {};
const lit = (v: Scalar) => (v === null ? '0' : typeof v === 'string' ? `"${v.replace(/"/g, '""')}"` : v instanceof CellError ? v.code : typeof v === 'number' && v < 0 ? `(${v})` : String(v).toUpperCase());
const cellRef = (r: number, c: number) => { let n = c + 1, t = ''; while (n > 0) { t = String.fromCharCode(65 + ((n - 1) % 26)) + t; n = Math.floor((n - 1) / 26); } return t + (r + 1); };
function pasteRules(s: Sheet, clip: Clip, out: Range, H: number, W: number, reps: number[], cf: boolean, dv: boolean) {
  const box = { r1: clip.rows[0], c1: clip.cols[0], r2: clip.rows[clip.rows.length - 1], c2: clip.cols[clip.cols.length - 1] };
  if (clip.rows.length !== box.r2 - box.r1 + 1 || clip.cols.length !== box.c2 - box.c1 + 1) return;
  const place = (g: Range): Range[] => {
    const q = { r1: Math.max(g.r1, box.r1), r2: Math.min(g.r2, box.r2), c1: Math.max(g.c1, box.c1), c2: Math.min(g.c2, box.c2) };
    if (q.r1 > q.r2 || q.c1 > q.c2) return [];
    const o: Range[] = [];
    for (let a = 0; a < reps[0]; a++) for (let b = 0; b < reps[1]; b++) o.push({ r1: out.r1 + a * H + q.r1 - box.r1, r2: out.r1 + a * H + q.r2 - box.r1, c1: out.c1 + b * W + q.c1 - box.c1, c2: out.c1 + b * W + q.c2 - box.c1 });
    return o;
  };
  const sub = (a: Range[], b: Range) => a.flatMap((g) => (intersects(g, b) ? cutOut(g, b) : [g]));
  const merge = <T extends { id: string; ranges: Range[] }>(own: T[], add: T[]): T[] => {
    const next = own.map((k) => (k.ranges.some((g) => intersects(g, out)) ? { ...k, ranges: sub(k.ranges, out), was: k } : k)).filter((k) => k.ranges.length).map((k: any) => { if (!k.was) return k; return placeRule(s.wb, k.was, k.ranges); });
    for (const k of add) {
      const rs = k.ranges.flatMap(place);
      if (!rs.length) continue;
      const i = next.findIndex((n) => n.id === k.id);
      if (i >= 0) next[i] = { ...next[i], ranges: [...next[i].ranges, ...rs] };
      else {
        // formulas are relative to the first range's corner: re-anchor them at the new position
        const from = k.ranges[0], to = rs[0], fix = (t: any) => { if (typeof t !== 'string') return t; try { const f = s.wb.compile(t, from.r1, from.c1); return f.text({ r: from.r1 + (to.r1 - out.r1) - (Math.max(from.r1, box.r1) - box.r1) + out.r1 - box.r1, c: from.c1 + (to.c1 - out.c1) - (Math.max(from.c1, box.c1) - box.c1) + out.c1 - box.c1, sheetName: s.wb.sheetNameOf }); } catch { return t; } };
        const c: any = { ...k, id: clip.sheet === s ? k.id : uid(), ranges: rs };
        for (const p of ['f1', 'f2', 'formula']) if (p in c) c[p] = fix(c[p]);
        next.push(c);
      }
    }
    return next;
  };
  if (cf && (clip.cf.length || s.meta.cf.some((k) => k.ranges.some((g) => intersects(g, out))))) s.wb.setMeta(s, 'cf', merge(s.meta.cf, clip.cf));
  if (dv && (clip.dv.length || s.meta.dv.some((k) => k.ranges.some((g) => intersects(g, out))))) s.wb.setMeta(s, 'dv', merge(s.meta.dv, clip.dv));
}
function cutOut(a: Range, b: Range): Range[] {
  const x = { r1: Math.max(a.r1, b.r1), r2: Math.min(a.r2, b.r2), c1: Math.max(a.c1, b.c1), c2: Math.min(a.c2, b.c2) }, o: Range[] = [];
  if (x.r1 > a.r1) o.push({ ...a, r2: x.r1 - 1 }); if (x.r2 < a.r2) o.push({ ...a, r1: x.r2 + 1 });
  if (x.c1 > a.c1) o.push({ ...x, c1: a.c1, c2: x.c1 - 1 }); if (x.c2 < a.c2) o.push({ ...x, c1: x.c2 + 1, c2: a.c2 });
  return o;
}
/** Paste text from outside: a grid of strings, typed as if entered by hand. */
export function pasteText(s: Sheet, target: Range, rows: string[][], raw = false): PasteResult {
  const { out, H, W, rows: to } = areaFor(s, target, rows.length, rows.reduce((m, r) => Math.max(m, r.length), 1)), h = to ? to.length : out.r2 - out.r1 + 1, w = out.c2 - out.c1 + 1, merged = s.meta.merges.some((m) => intersects(m, out));
  refuseParts(s, [out], true); s.wb.transact('Paste', () => {
    dropPivots(s, [out]);
    const join = joinTables(s, out), fixed = computedCells(s, out); let kept: TableColumn | null = null, wrote = false;
    for (let i = 0; i < h; i++) for (let c = out.c1; c <= out.c2; c++) {
      const r = to ? to[i] : out.r1 + i, t = rows[i % H][(c - out.c1) % W] ?? ''; if (merged) { const m = s.mergeAt(r, c); if (m && (m.r1 !== r || m.c1 !== c)) continue; } const q0 = fixed?.(r, c); if (q0) { kept = q0; continue; } wrote = true;
      if (h * w > 2000 && !s.meta.tables.length) { const p = raw || t[0] === '=' ? { v: t, nf: undefined } : parseInput(t, s.wb.locale); if (t[0] !== '=') { setValue(s, r, c, t === '' ? null : p.v, s.style(r, c).nf ? undefined : p.nf); continue; } }
      try { setInput(s, r, c, t, { raw }); } catch { setValue(s, r, c, t); }
    }
    if (kept && !wrote) throw computedError(kept); join(); afterTableEdit(s, out);
  });
  return { range: out };
}
const isSize = (k: any) => !!k && [k.rows, k.cols].every((n) => Number.isInteger(n) && n > 0 && n <= 20000);
/** Read a clip that another instance of the library put on the system clipboard. */
export function clipFromHtml(html: string, wb: Workbook, sheet: Sheet): Clip | { id: string } | null {
  const m = /data-xlsxts="([^"]+)"/.exec(html);
  if (!m) return null;
  try {
    const p = JSON.parse(decodeURIComponent(m[1]));
    if (!Array.isArray(p.cells)) return typeof p.id === 'string' ? { id: p.id } : null;
    const revive = (v: any): Scalar => (v && typeof v === 'object' ? new CellError(v.e) : v ?? null);
    const safe = (x: any) => { if (x?.link && !/^(https?:|mailto:|tel:|#)/i.test(x.link.url)) { const { link, ...r } = x; void link; return r; } return x; };
    const cells = p.cells.map((r: any[]) => r.map((x) => x && { v: revive(x.v), f: typeof x.f === 'string' ? x.f : undefined, ...(x.p === true && { p: true }), ...(typeof x.f === 'string' && isSize(x.cse) && { cse: { rows: x.cse.rows, cols: x.cse.cols } }), s: x.s, x: safe(x.x), t: String(x.t ?? '') }));
    return { id: String(p.id), wb, sheet, cut: false, ranges: [cellRange(p.rows[0], p.cols[0])], rows: p.rows.map(Number), cols: p.cols.map(Number), cells, merges: p.merges ?? [], widths: p.widths ?? [], cf: [], dv: [] };
  } catch { return null; }
}
export { editText };
