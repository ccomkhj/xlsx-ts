import { cellRange, inRange, intersects, MAX_COLS, MAX_ROWS, type Range } from './address.js';
import { displayText, editText } from './display.js';
import { clipToUsed, EditError, moveRange, setInput, setValue } from './edit.js';
import { CellError } from './errors.js';
import { binScalar } from './formula/evaluate.js';
import type { BinOp } from './formula/ast.js';
import type { Scalar } from './formula/values.js';
import type { Cell, CellExtra, CfRule, Validation } from './model.js';
import { parseInput } from './parseInput.js';
import type { Sheet } from './sheet.js';
import type { Style, StylePatch } from './style.js';
import { afterTableEdit } from './tables.js';
import { uid, type Workbook } from './workbook.js';

/** One copied cell. Formulas travel as text plus their origin so they can be pasted into any workbook. */
export interface ClipCell { v: Scalar; f?: string; s?: Style; x?: CellExtra; t: string }
export interface Clip {
  id: string; wb: Workbook; sheet: Sheet; ranges: Range[]; cut: boolean;
  /** Origin row/column of every copied row and column (hidden filtered rows are left out). */
  rows: number[]; cols: number[]; cells: (ClipCell | null)[][];
  merges: Range[]; widths: (number | undefined)[]; cf: CfRule[]; dv: Validation[];
}
export type PasteMode = 'all' | 'values' | 'formulas' | 'formats' | 'valuesFormats' | 'formulasFormats' | 'noBorders' | 'widths' | 'comments' | 'validation' | 'link';
export interface PasteOptions { mode?: PasteMode; op?: 'none' | 'add' | 'subtract' | 'multiply' | 'divide'; skipBlanks?: boolean; transpose?: boolean }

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
  const cells = rows.map((r) => cols.map((c): ClipCell | null => {
    const x = s.cell(r, c), st = s.styleId(r, c);
    if (!x && !st) return null;
    return { v: x?.v ?? null, f: x?.f ? s.wb.formulaText(s, r, c)!.slice(1) : undefined, s: st ? s.wb.styles.get(st) : undefined, x: x?.x, t: displayText(s, r, c) };
  }));
  const box = { r1: rows[0], r2: rows[rows.length - 1], c1: cols[0], c2: cols[cols.length - 1] };
  return {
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
  const payload = small ? encodeURIComponent(JSON.stringify({ id: c.id, rows: c.rows, cols: c.cols, widths: c.widths, merges: c.merges, cells: c.cells.map((r) => r.map((x) => x && { v: x.v instanceof CellError ? { e: x.v.code } : x.v, f: x.f, s: x.s, x: x.x?.files?.some((f) => f.url.length > 5000) ? { ...x.x, files: undefined } : x.x, t: x.t })) })) : encodeURIComponent(JSON.stringify({ id: c.id }));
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
/** Paste an internal clip at a target selection. */
export function paste(s: Sheet, target: Range, clip: Clip, o: PasteOptions = {}): PasteResult {
  const mode = o.mode ?? 'all', wb = s.wb;
  if (clip.cut && mode === 'all' && !o.transpose && clip.wb === wb) {
    const g = clip.ranges[0];
    moveRange(clip.sheet, g, s, target.r1, target.c1);
    return { range: { r1: target.r1, c1: target.c1, r2: target.r1 + g.r2 - g.r1, c2: target.c1 + g.c2 - g.c1 } };
  }
  const H = o.transpose ? clip.cols.length : clip.rows.length, W = o.transpose ? clip.rows.length : clip.cols.length;
  const tg = clipToUsedTarget(target, H, W);
  const th = tg.r2 - tg.r1 + 1, tw = tg.c2 - tg.c1 + 1;
  const ry = th % H === 0 ? th / H : 1, rx = tw % W === 0 ? tw / W : 1;
  const reps = th === 1 && tw === 1 ? [1, 1] : [ry, rx];
  const out: Range = { r1: tg.r1, c1: tg.c1, r2: tg.r1 + H * reps[0] - 1, c2: tg.c1 + W * reps[1] - 1 };
  if (out.r2 >= MAX_ROWS || out.c2 >= MAX_COLS) throw new EditError("The data won't fit in the worksheet from this position.");
  if (s.meta.merges.some((m) => intersects(m, out) && !(m.r1 >= out.r1 && m.r2 <= out.r2 && m.c1 >= out.c1 && m.c2 <= out.c2))) throw new EditError("We can't do that to a merged cell.");
  if ((mode === 'all' || mode === 'noBorders') && clip.merges.length && s.meta.tables.some((t) => intersects(t.ref, out))) throw new EditError("Merged cells can't be pasted into a table.");
  const src = (i: number, j: number) => (o.transpose ? clip.cells[j][i] : clip.cells[i][j]);
  const origin = (i: number, j: number): [number, number] => (o.transpose ? [clip.rows[j], clip.cols[i]] : [clip.rows[i], clip.cols[j]]);
  wb.transact('Paste', () => {
    if (mode === 'widths') { for (let j = 0; j < W * reps[1]; j++) wb.putDim(s, 'col', out.c1 + j, { size: clip.widths[j % W] }); return; }
    if (mode === 'validation') { pasteRules(s, clip, out, H, W, reps, false, true); return; }
    const styleIds = new Map<Style, number>();
    const compiled = new Map<string, ReturnType<Workbook['compile']>>();
    // sources that are still intact share their compiled formula; otherwise recompile from text
    const formulaFor = (x: ClipCell, i: number, j: number) => {
      const [r, c] = origin(i, j), k = `${r},${c}`;
      let f = compiled.get(k);
      if (!f) {
        try { f = wb.compile(x.f!, r, c); } catch { return null; }
        if (clip.wb === wb && clip.sheet !== s) { /* unqualified references follow the destination sheet, as in Excel */ }
        if (o.transpose) f = f.mapRefs((q) => ({ ...q, r1: q.ar1 && q.ac1 ? q.r1 : q.ac1 ? q.r1 : q.c1, c1: q.ar1 && q.ac1 ? q.c1 : q.ar1 ? q.c1 : q.r1, r2: q.ar2 && q.ac2 ? q.r2 : q.ac2 ? q.r2 : q.c2, c2: q.ar2 && q.ac2 ? q.c2 : q.ar2 ? q.c2 : q.r2, ...(q.kind === 'area' || q.kind === 'cell' ? {} : {}) }));
        compiled.set(k, f);
      }
      return f;
    };
    for (let i = 0; i < H * reps[0]; i++) for (let j = 0; j < W * reps[1]; j++) {
      const r = out.r1 + i, c = out.c1 + j, x = src(i % H, j % W);
      if (o.skipBlanks && (!x || (x.v === null && !x.f))) continue;
      const old = s.cell(r, c), oldId = s.styleId(r, c);
      if (mode === 'link') { const [or, oc] = origin(i % H, j % W); if (clip.wb === wb) wb.putCell(s, r, c, { v: null, f: wb.compile((clip.sheet === s ? '' : `'${clip.sheet.name.replace(/'/g, "''")}'!`) + cellRef(or, oc), r, c), s: oldId }); continue; }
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
      let v: Scalar = x?.v ?? null, f = withF && x?.f ? formulaFor(x, i % H, j % W) ?? undefined : undefined;
      if (o.op && o.op !== 'none') {
        const sym = ({ add: '+', subtract: '-', multiply: '*', divide: '/' } as const)[o.op];
        if (f || old?.f) { const a = old?.f ? `(${wb.formulaText(s, r, c)!.slice(1)})` : lit(old?.v ?? null), b = f ? `(${f.text({ r, c, sheetName: wb.sheetNameOf })})` : lit(v); f = wb.compile(`${a}${sym}${b}`, r, c); v = null; }
        else { if (typeof old?.v === 'string') continue; v = binScalar(sym as BinOp, old?.v ?? null, v); f = undefined; }
      }
      const extra = mode === 'all' || mode === 'noBorders' ? x?.x : old?.x && { ...old.x, files: undefined, rich: undefined };
      const xx = extra && Object.values(extra).some((q) => q !== undefined) ? extra : undefined;
      if (v === null && !f && !st && !xx) { if (old) wb.putCell(s, r, c, undefined); continue; }
      wb.putCell(s, r, c, { v: f ? null : v, f, s: st, x: xx });
    }
    if (mode === 'all' || mode === 'noBorders' || mode === 'formats') {
      const add: Range[] = [];
      if (!o.transpose || true) for (const m of clip.merges) {
        const i1 = clip.rows.indexOf(m.r1), j1 = clip.cols.indexOf(m.c1), h = clip.rows.filter((r) => r >= m.r1 && r <= m.r2).length, w = clip.cols.filter((c) => c >= m.c1 && c <= m.c2).length;
        if (i1 < 0 || j1 < 0) continue;
        for (let a = 0; a < reps[0]; a++) for (let b = 0; b < reps[1]; b++) { const r = out.r1 + a * H + (o.transpose ? j1 : i1), c = out.c1 + b * W + (o.transpose ? i1 : j1); add.push({ r1: r, c1: c, r2: r + (o.transpose ? w : h) - 1, c2: c + (o.transpose ? h : w) - 1 }); }
      }
      const keep = s.meta.merges.filter((m) => !intersects(m, out));
      if (add.length || keep.length !== s.meta.merges.length) wb.setMeta(s, 'merges', [...keep, ...add]);
      if (!o.transpose) pasteRules(s, clip, out, H, W, reps, true, mode === 'all');
    }
    afterTableEdit(s, out);
    if (clip.cut && clip.wb === wb) for (const g of clip.ranges) { const list: [number, number][] = []; clip.sheet.each(g, (x, r, c) => { if (!(clip.sheet === s && inRange(out, r, c)) && !x.p) list.push([r, c]); }); for (const [r, c] of list) setValue(clip.sheet, r, c, null); }
  });
  return { range: out };
}
const EMPTY: Style = {};
const lit = (v: Scalar) => (v === null ? '0' : typeof v === 'string' ? `"${v.replace(/"/g, '""')}"` : v instanceof CellError ? v.code : typeof v === 'number' && v < 0 ? `(${v})` : String(v).toUpperCase());
const cellRef = (r: number, c: number) => { let n = c + 1, t = ''; while (n > 0) { t = String.fromCharCode(65 + ((n - 1) % 26)) + t; n = Math.floor((n - 1) / 26); } return t + (r + 1); };
/** Whole-column/row targets collapse to the clip's size. */
const clipToUsedTarget = (t: Range, h: number, w: number): Range => ({ r1: t.r1, c1: t.c1, r2: t.r2 - t.r1 + 1 >= MAX_ROWS ? t.r1 + h - 1 : t.r2, c2: t.c2 - t.c1 + 1 >= MAX_COLS ? t.c1 + w - 1 : t.c2 });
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
    const next = own.map((k) => (k.ranges.some((g) => intersects(g, out)) ? { ...k, ranges: sub(k.ranges, out) } : k)).filter((k) => k.ranges.length);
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
  const H = rows.length, W = Math.max(...rows.map((r) => r.length));
  const tg = clipToUsedTarget(target, H, W), one = H === 1 && W === 1;
  const h = one || (tg.r2 - tg.r1 + 1) % H === 0 ? Math.max(H, tg.r2 - tg.r1 + 1) : H, w = one || (tg.c2 - tg.c1 + 1) % W === 0 ? Math.max(W, tg.c2 - tg.c1 + 1) : W;
  const out = { r1: tg.r1, c1: tg.c1, r2: Math.min(MAX_ROWS - 1, tg.r1 + h - 1), c2: Math.min(MAX_COLS - 1, tg.c1 + w - 1) };
  s.wb.transact('Paste', () => {
    for (let r = out.r1; r <= out.r2; r++) for (let c = out.c1; c <= out.c2; c++) {
      const t = rows[(r - out.r1) % H][(c - out.c1) % W] ?? '';
      if (h * w > 2000 && !s.meta.tables.length) { const p = raw || t[0] === '=' ? { v: t, nf: undefined } : parseInput(t, s.wb.locale); if (t[0] !== '=') { setValue(s, r, c, t === '' ? null : p.v, s.style(r, c).nf ? undefined : p.nf); continue; } }
      try { setInput(s, r, c, t, { raw }); } catch { setValue(s, r, c, t); }
    }
    afterTableEdit(s, out);
  });
  return { range: out };
}
/** Read a clip that another instance of the library put on the system clipboard. */
export function clipFromHtml(html: string, wb: Workbook, sheet: Sheet): Clip | { id: string } | null {
  const m = /data-xlsxts="([^"]+)"/.exec(html);
  if (!m) return null;
  try {
    const p = JSON.parse(decodeURIComponent(m[1]));
    if (!Array.isArray(p.cells)) return typeof p.id === 'string' ? { id: p.id } : null;
    const revive = (v: any): Scalar => (v && typeof v === 'object' ? new CellError(v.e) : v ?? null);
    const safe = (x: any) => { if (x?.link && !/^(https?:|mailto:|tel:|#)/i.test(x.link.url)) { const { link, ...r } = x; void link; return r; } return x; };
    const cells = p.cells.map((r: any[]) => r.map((x) => x && { v: revive(x.v), f: typeof x.f === 'string' ? x.f : undefined, s: x.s, x: safe(x.x), t: String(x.t ?? '') }));
    return { id: String(p.id), wb, sheet, cut: false, ranges: [cellRange(p.rows[0], p.cols[0])], rows: p.rows.map(Number), cols: p.cols.map(Number), cells, merges: p.merges ?? [], widths: p.widths ?? [], cf: [], dv: [] };
  } catch { return null; }
}
export { editText };
