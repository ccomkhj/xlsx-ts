import { cellRange, colName, contains, inRange, intersects, MAX_COLS, MAX_ROWS, parseRange, quoteSheet, rangeName, sameRange, type Axis, type Range } from '../core/address.js';
import { copy as copyClip, paste as pasteClip, putLines, type Clip } from '../core/clipboard.js';
import { dateToSerial } from '../core/dates.js';
import { cellFormat, fieldAt, valueToEdit } from '../core/display.js';
import * as E from '../core/edit.js';
import { ensureOptions, isReadOnlyField, isTextField, linksOf, setLinks, splitMulti } from '../core/fields.js';
import { fillDir, flashFill } from '../core/fill.js';
import { decorate, type Decoration, type DecorateOptions } from '../core/decorate.js';
import { setBackground, setTheme, type ThemeChoice } from '../core/themes.js';
import type { Attachment, ChartSpec, ChartType, CommentEntry, Drawing, Pivot, SheetMeta, Table, TableView } from '../core/model.js';
import { adjustDecimals } from '../core/numfmt.js';
import { recommendChart, recommendCharts } from '../core/chartData.js';
import { pivotDetails, pivotFields, pivotGroup, refreshPivots, savePivot } from '../core/pivot.js';
import { duplicateSheet } from '../core/sheets.js';
import type { Sheet } from '../core/sheet.js';
import { clearAllFilters, filterAt, reapplyFilters, setColumnFilter, sortFiltered, sortRange, toggleSheetFilter } from '../core/sortfilter.js';
import type { Border, StylePatch } from '../core/style.js';
import * as T from '../core/tables.js';
import { deleteBlankRows, goToSpecial } from '../core/tools.js';
import { validationAt } from '../core/validation.js';
import { uid } from '../core/workbook.js';
import { COMMANDS, KEEP_EDIT, type Controller, type Pos } from './controller.js';
import { rangeOfRef, refsIn } from './refs.js';

type Cmd = (c: Controller, arg?: any) => void;
const add = (o: Record<string, Cmd>) => Object.assign(COMMANDS, o);
let lastPatch = { key: '', at: 0 };
const at = (c: Controller, p?: Partial<Pos>) => ({ r: p?.r ?? c.sel.active.r, c: p?.c ?? c.sel.active.c });
const toggle = (k: 'bold' | 'italic' | 'strike'): Cmd => (c) => c.format({ [k]: c.activeStyle[k] ? null : true }, k[0].toUpperCase() + k.slice(1));
const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
/** Table under the cursor, or one given by id. */
export const tableOf = (c: Controller, id?: string): Table | null => (id ? c.sheet.meta.tables.find((t) => t.id === id) ?? null : c.sheet.tableAt(c.sel.active.r, c.sel.active.c));
export const viewOf = (c: Controller): { table: Table; view: TableView } | null => { const v = c.viewOf.get(c.sheet.id); if (!v) return null; const table = c.sheet.meta.tables.find((t) => t.id === v.table), view = table?.views?.find((x) => x.id === v.view); return table && view ? { table, view } : null; };
const spans = (c: Controller, axis: Axis) => E.spansOf(c.sel.ranges, axis);
const need = (c: Controller, what: string) => c.allowed(what);
/** Sheet name prefix always included: used for objects that live outside cells. */
export const absRef = (s: Sheet, g: Range) => `${quoteSheet(s.name)}!${rangeName(g, true)}`;

add({
  undo: (c) => { if (c.readOnly) return; if (!c.wb.undo()) return; c.clip = null; c.notify(); },
  redo: (c) => { if (c.readOnly) return; if (c.wb.redo()) { c.clip = null; c.notify(); } else COMMANDS.repeat(c); },
  repeat: (c) => { const f = c.lastCommand; if (f) c.together(() => { if (c.guard()) c.run(f, true); }); },
  cut: (c) => { const k = c.copy(true); if (k) c.writeClipboard(k); }, copy: (c) => { if (c.drawing) { copyDrawing(c); return; } const k = c.copy(); if (k) c.writeClipboard(k); },
  paste: (c) => { if (drawClip && !c.clip) pasteDrawing(c); else void c.readClipboard(); }, pasteValues: (c) => { if (c.clip) c.paste({ mode: 'values' }); else void c.readClipboard(true); },
  pasteAs: (c, o) => c.paste(o), pasteSpecial: (c) => { if (c.clip) c.openDialog('pasteSpecial'); else c.toast('Copy cells first, then choose Paste Special.'); },
  painter: (c, sticky) => c.startPainter(!!sticky),
  copyTo: (c, { src, dst }) => { pasteClip(c.sheet, dst, copyClip(c.sheet, [src])); },
  /** End of a drag with the right button. */
  dropCells: (c, { src, dst, move, mode }: { src: Range; dst: Range; move?: boolean; mode?: 'values' | 'formats' | 'link' }) => {
    const g = E.clipToUsed(c.sheet, src); if (!c.guard(move ? [g, dst] : [dst])) return;
    c.run(() => { if (move) E.moveRange(c.sheet, g, c.sheet, dst.r1, dst.c1); else pasteClip(c.sheet, cellRange(dst.r1, dst.c1), copyClip(c.sheet, [src]), { mode }); c.selectRange(dst); });
  },
  /** Drag with Shift: put cells between others. */
  insertMoved: (c, { src, at: p, dir, copy }: { src: Range; at: Pos; dir: 'down' | 'right'; copy?: boolean }) => { if (c.guard()) c.run(() => insertClip(c, copyClip(c.sheet, [src], !copy), p, dir)); },
  copyAsImage: (c) => c.toast('Use the browser screenshot tool to copy a picture.'),

  // ---- format
  bold: toggle('bold'), italic: toggle('italic'), strike: toggle('strike'),
  underline: (c, kind) => c.format({ underline: kind === 'double' ? (c.activeStyle.underline === 'double' ? null : 'double') : c.activeStyle.underline ? null : true }, 'Underline'),
  style: (c, p: StylePatch) => c.format(p),
  fontSize: (c, n) => { n = Math.max(1, Math.min(409, +n)); if (n) c.format({ size: n === 11 ? null : n }, 'Font Size'); },
  growFont: (c) => { const s = c.activeStyle.size ?? c.look.skin?.size ?? 11; COMMANDS.fontSize(c, SIZES.find((x) => x > s) ?? s + 10); }, shrinkFont: (c) => { const s = c.activeStyle.size ?? c.look.skin?.size ?? 11; COMMANDS.fontSize(c, [...SIZES].reverse().find((x) => x < s) ?? Math.max(1, s - 1)); },
  align: (c, a) => c.format({ align: c.activeStyle.align === a ? null : a }, 'Align'), valign: (c, a) => c.format({ valign: a === 'bottom' ? null : a }, 'Align'),
  indent: (c, d) => { const s = c.activeStyle; c.format({ indent: Math.max(0, (s.indent ?? 0) + d) || null, ...(d > 0 && (!s.align || s.align === 'center') ? { align: 'left' } : {}) }, 'Indent'); },
  wrap: (c) => c.format({ wrap: c.activeStyle.wrap ? null : true }, 'Wrap Text'), rotate: (c, a) => c.format({ rotate: a || null }, 'Orientation'),
  numFmt: (c, code) => c.format({ nf: code || null }, 'Number Format'),
  decimals: (c, d) => { const { r, c: k } = c.sel.active, v = c.sheet.value(r, k); c.format({ nf: adjustDecimals(c.activeFormat, d, typeof v === 'number' ? v : undefined) }, 'Decimals'); },
  borders: (c, { kind, border }: { kind: E.BorderKind; border?: Border }) => { if (need(c, 'formatCells')) c.run(() => E.setBorders(c.sheet, c.sel.ranges, kind, border), true); },
  merge: (c, mode: 'all' | 'center' | 'across' | 'none' | 'toggle' = 'toggle') => {
    if (!c.guard() || !need(c, 'formatCells')) return; const s = c.sheet, all = [s, ...c.grouped], ranges = c.sel.ranges, on = s.meta.merges.some((m) => ranges.some((g) => intersects(g, m)));
    if (mode === 'none' || (mode === 'toggle' && on)) { c.together(() => { if (c.guard()) c.run(() => E.unmergeCells(c.sheet, ranges)); }); return; }
    if (all.some((q) => ranges.some((g) => T_over(q, g)))) { c.toast("You can't merge cells inside a table.", 'error'); return; }
    let extra = 0; for (const q of all) for (const g of ranges) { let n = 0; q.each(g, (x) => { if (x.v !== null) n++; }); extra = Math.max(extra, n); }
    const go = () => c.together(() => { if (c.guard()) c.run(() => { E.mergeCells(c.sheet, ranges, mode === 'toggle' ? 'center' : mode); c.selectRange(c.range); }); });
    if (extra > 1 && mode !== 'across') c.openDialog('confirm', { title: 'Merge cells', text: 'Merging cells only keeps the upper-left value and discards the others.', ok: 'Merge', onOk: go }); else go();
  },
  clear: (c, what: 'contents' | 'formats' | 'comments' | 'links' | 'all' = 'contents') => {
    if (c.drawing) { c.removeDrawing(c.drawing); return; }
    if (!c.guard()) return;
    c.run(() => { const s = c.sheet, g = c.sel.ranges; if (what === 'contents') c.onGroup('Clear', (t) => E.clearContents(t, g)); else if (what === 'formats') c.onGroup('Clear Formats', (t) => E.clearFormats(t, g)); else if (what === 'all') c.onGroup('Clear All', (t) => E.clearAll(t, g)); else s.wb.transact('Clear', () => { for (const q of g) s.each(E.clipToUsed(s, q), (x, r, k) => { if (what === 'links' ? x.x?.link : x.x?.note || x.x?.thread) E.patchExtra(s, r, k, what === 'links' ? { link: undefined } : { note: undefined, thread: undefined }); }); }); }, true);
  },

  // ---- rows, columns, cells
  insertRows: (c, side?: 'below') => { if (!need(c, 'insertRows')) return; c.run(() => c.wb.transact('Insert Rows', () => { for (const [a, b] of [...spans(c, 'row')].reverse()) E.insertAxis(c.sheet, 'row', side === 'below' ? b + 1 : a, Math.min(b - a + 1, 100000)); }), true); },
  insertCols: (c, side?: 'right') => { if (!need(c, 'insertCols')) return; c.run(() => c.wb.transact('Insert Columns', () => { for (const [a, b] of [...spans(c, 'col')].reverse()) E.insertAxis(c.sheet, 'col', side === 'right' ? b + 1 : a, Math.min(b - a + 1, 5000)); }), true); },
  deleteRows: (c) => { if (need(c, 'deleteRows') && c.guard()) { c.run(() => { E.deleteAxis(c.sheet, 'row', E.shownSpans(c.sheet, spans(c, 'row'))); clampSel(c); }, true); } },
  deleteCols: (c) => { if (need(c, 'deleteCols') && c.guard()) { c.run(() => { E.deleteAxis(c.sheet, 'col', spans(c, 'col')); clampSel(c); }, true); } },
  /** Ctrl+Shift+Plus: insert copied or blank cells; whole rows/columns directly. */
  insertCells: (c, dir?: 'down' | 'right') => {
    const g = c.range, k = c.ants;
    if (k && (k.full || dir)) { if (need(c, k.full === 'col' ? 'insertCols' : k.full ? 'insertRows' : 'insertCells') && c.guard([cellRange(g.r1, g.c1)])) c.run(() => { insertClip(c, k, { r: g.r1, c: g.c1 }, dir ?? (k.full === 'col' ? 'right' : 'down')); c.clip = null; }); return; }
    if (E.isFullRows(g)) { COMMANDS.insertRows(c); return; } if (E.isFullCols(g)) { COMMANDS.insertCols(c); return; }
    const t = k ? null : tableOf(c); if (t && contains(t.ref, g)) { const d = T.dataRange(t), at = Math.max(g.r1, d.r1), n = Math.min(g.r2, d.r2) - at + 1; if (n < 1 || !c.guard([g]) || !need(c, 'insertRows')) return; c.run(() => c.wb.transact('Insert Table Rows', () => { for (let i = 0; i < n; i++) T.addRecord(c.sheet, t.id, {}, at); })); return; }
    if (!dir) { c.openDialog('insertCells', { mode: 'insert' }); return; } if (c.guard()) c.run(() => { E.shiftCells(c.sheet, c.range, dir); }, true);
  },
  deleteCells: (c, dir?: 'up' | 'left') => {
    const g = c.range; if (E.isFullRows(g)) { COMMANDS.deleteRows(c); return; } if (E.isFullCols(g)) { COMMANDS.deleteCols(c); return; }
    const t = tableOf(c); if (t && contains(t.ref, g)) { const d = T.dataRange(t), cols = g.r1 <= d.r1 && g.r2 >= d.r2 && d.r2 > d.r1; if (!cols) { COMMANDS.deleteRecords(c); return; } if (g.c1 === d.c1 && g.c2 === d.c2) { COMMANDS.deleteRecords(c); return; } if (c.guard([g])) c.run(() => c.wb.transact('Delete Table Columns', () => { for (const q of t.columns.slice(g.c1 - d.c1, g.c2 - d.c1 + 1)) T.deleteColumn(c.sheet, t.id, q.id); })); return; }
    if (!dir) { c.openDialog('insertCells', { mode: 'delete' }); return; } if (c.guard()) c.run(() => { E.shiftCells(c.sheet, c.range, dir); }, true);
  },
  hide: (c, axis: Axis) => { if (need(c, axis === 'row' ? 'formatRows' : 'formatCols')) c.run(() => E.setHidden(c.sheet, axis, spans(c, axis), true)); },
  unhide: (c, axis: Axis) => { if (need(c, axis === 'row' ? 'formatRows' : 'formatCols')) c.run(() => E.setHidden(c.sheet, axis, spans(c, axis).map(([a, b]): [number, number] => (a === b ? [Math.max(0, a - 1), b + 1] : [a, b])), false)); },
  sizeDialog: (c, axis: Axis) => c.openDialog('size', { axis }),
  setSize: (c, { axis, size }: { axis: Axis; size: number }) => { if (need(c, axis === 'row' ? 'formatRows' : 'formatCols')) c.run(() => E.setSize(c.sheet, axis, spans(c, axis), size)); },
  autofit: (c, axis: Axis) => { const v = c.view; if (!v || !need(c, axis === 'row' ? 'formatRows' : 'formatCols')) return; const s = c.sheet, d = c.data; c.run(() => s.wb.transact('AutoFit', () => { if (axis === 'row') for (const g of c.sel.ranges) { const q = E.clipToUsed(s, g); v.autoRowHeight(s, q.r1, q.r2, true); } else for (const g of c.sel.ranges) { const q = E.clipToUsed(s, g); for (let k = q.c1; k <= q.c2; k++) { const w = v.neededWidth(s, k, E.isFullCols(g) ? 0 : q.r1, E.isFullCols(g) ? undefined : q.r2); if (w) E.setSize(s, 'col', [[k, k]], w); } } })); void d; },
  group: (c, axis?: Axis) => { const a = axis ?? (E.isFullCols(c.range) ? 'col' : 'row'); if (need(c, a === 'row' ? 'formatRows' : 'formatCols')) c.run(() => E.groupAxis(c.sheet, a, spans(c, a), 1)); },
  ungroup: (c, axis?: Axis) => { const a = axis ?? (E.isFullCols(c.range) ? 'col' : 'row'); if (need(c, a === 'row' ? 'formatRows' : 'formatCols')) c.run(() => E.groupAxis(c.sheet, a, spans(c, a), -1)); },
  outline: (c, show: boolean) => { if (c.sheet.meta.protection && !(need(c, 'formatRows') && need(c, 'formatCols'))) return; c.run(() => { for (const axis of ['row', 'col'] as const) { const m = axis === 'row' ? c.sheet.rowInfo : c.sheet.colInfo; if ([...m.values()].some((d) => d.level)) E.showOutlineLevel(c.sheet, axis, show ? 8 : 1); } }); },
  deleteBlankRows: (c) => { if (c.guard()) c.run(() => deleteBlankRows(c.sheet, E.clipToUsed(c.sheet, c.range))); },

  // ---- editing
  openCell: (c) => {
    { const { r, c: k } = c.sel.active, p = pivotAt(c); if (p && drillDown(c, p, r, k)) return; if (p && !c.readOnly && pivotGroup(c.sheet, r, k)) { COMMANDS.pivotGroup(c); return; } }
    const { r, c: k } = c.sel.active, f = fieldAt(c.sheet, r, k), cell = c.sheet.cell(r, k);
    if (f?.type === 'attachment' || (cell?.x?.files && !f)) { if (cell?.x?.files?.length) { c.viewer = { files: cell.x.files, index: 0 }; c.notify(); } else COMMANDS.attach(c, { r, c: k }); return; }
    if (f?.type === 'checkbox' || cell?.x?.checkbox) { COMMANDS.toggleCheck(c, { r, c: k }); return; } if (f?.type === 'rating') return; if (f?.type === 'button') { COMMANDS.pressButton(c, { r, c: k }); return; }
    if (f && /^(singleSelect|multiSelect|user|link|date|datetime)$/.test(f.type ?? '')) { COMMANDS.openList(c); return; }
    c.startEdit({ mode: 'edit' });
  },
  /** Alt+Down: validation list, select options, date picker, filter menu, or values already in the column. */
  openList: (c) => {
    const s = c.sheet, { r, c: k } = c.sel.active, v = c.view; if (!v) return; v.scrollIntoView(r, k);
    const b = v.box(s.mergeAt(r, k) ?? cellRange(r, k)), p = v.pointer.client(b.x, b.y + b.h), w = b.w;
    if (filterAt(s, r, k)) { c.openMenu({ type: 'filter', ...p, r, c: k }); return; }
    const tt = s.tableAt(r, k); if (tt?.totals && r === tt.ref.r2) { const col = tt.columns[k - tt.ref.c1]; if (c.guard([cellRange(r, k)])) c.openMenu({ type: 'custom', ...p, items: TOTALS.map(([fn, label]) => ({ label, on: (col.total ?? 'none') === fn || undefined, run: () => COMMANDS.setTotal(c, { table: tt.id, col: col.id, fn }) })) }); return; }
    const f = fieldAt(s, r, k); if (!c.canEdit(r, k)) return;
    if (f && /^(singleSelect|multiSelect|user|link)$/.test(f.type ?? '')) { c.openMenu({ type: 'choices', ...p, w, r, c: k }); return; }
    if (f?.type === 'date' || f?.type === 'datetime') { c.openMenu({ type: 'date', ...p, r, c: k }); return; }
    const dv = validationAt(s, r, k); if (dv?.type === 'list') { c.openMenu({ type: 'list', ...p, w, r, c: k, rule: dv }); return; } if (dv?.type === 'date') { c.openMenu({ type: 'date', ...p, r, c: k }); return; }
    c.openMenu({ type: 'pick', ...p, w, r, c: k });
  },
  setCell: (c, { r, c: k, v, text }: { r: number; c: number; v?: any; text?: string }) => { if (c.canEdit(r, k)) c.run(() => { if (text !== undefined) E.setInput(c.sheet, r, k, text); else E.setValue(c.sheet, r, k, v, cellFormat(c.sheet, r, k) ? undefined : undefined); T.afterTableEdit(c.sheet, cellRange(r, k)); }); },
  toggleCheck: (c, p?: Pos) => {
    const s = c.sheet, q = at(c, p); if (!c.guard([cellRange(q.r, q.c)])) return; const on = !(s.value(q.r, q.c) === true), many = c.isSelected(q.r, q.c) && !c.single;
    c.run(() => s.wb.transact('Checkbox', () => { const g = many ? c.sel.ranges.map((x) => E.clipToUsed(s, x)) : [cellRange(q.r, q.c)]; E.refuseParts(s, g); for (const x of g) for (let r = x.r1; r <= x.r2; r++) for (let k = x.c1; k <= x.c2; k++) if ((s.cell(r, k)?.x?.checkbox || fieldAt(s, r, k)?.type === 'checkbox') && !s.isRowHidden(r)) { E.setValue(s, r, k, on); T.afterTableEdit(s, cellRange(r, k)); } }));
  },
  setRating: (c, { n, ...p }) => { const q = at(c, p); if (c.canEdit(q.r, q.c)) c.run(() => c.wb.transact('Rating', () => { E.setValue(c.sheet, q.r, q.c, c.sheet.value(q.r, q.c) === n ? null : n); T.afterTableEdit(c.sheet, cellRange(q.r, q.c)); })); },
  setChoices: (c, { r, c: k, names }: { r: number; c: number; names: string[] }) => { const f = fieldAt(c.sheet, r, k); if (!f || !c.canEdit(r, k)) return; c.run(() => c.wb.transact('Edit', () => { const n = /Select$/.test(f.type!) ? ensureOptions(c.sheet, f, names) : names; if (f.type === 'link') setLinks(c.sheet, f, r, k, n); else E.setValue(c.sheet, r, k, n.length ? n.join(', ') : null); T.afterTableEdit(c.sheet, cellRange(r, k)); })); },
  attach: async (c, p?: Pos) => { const q = at(c, p), s = c.sheet; if (!c.guard([cellRange(q.r, q.c)])) return; const f = await c.pickFiles(fieldAt(s, q.r, q.c)?.options?.accept); if (f.length) await c.attachFiles(f, q, s); c.focus(); },
  dropFiles: (c, { files, r, c: k }: { files: File[] } & Pos) => {
    const sheetFile = files.length === 1 && /\.(xlsx|xlsm|csv|tsv)$/i.test(files[0].name), f = fieldAt(c.sheet, r, k);
    if (f?.type === 'attachment' || c.sheet.cell(r, k)?.x?.files) { void c.attachFiles(files, { r, c: k }); return; }
    if (sheetFile) { c.openDialog('dropFile', { file: files[0], r, c: k }); return; }
    if (files.length === 1 && files[0].type.startsWith('image/')) { c.openDialog('dropFile', { file: files[0], image: true, r, c: k }); return; }
    void c.attachFiles(files, { r, c: k });
  },
  pressButton: (c, p?: Pos) => {
    const q = at(c, p), t = c.sheet.tableAt(q.r, q.c), f = fieldAt(c.sheet, q.r, q.c); if (!t || !f) return;
    c.options.onButton?.({ sheet: c.sheet, table: t, row: q.r, column: f.name });
    const u = f.options?.buttonUrl; if (u) COMMANDS.followLink(c, { url: u.replace(/\{([^}]+)\}/g, (_, n) => { const i = t.columns.findIndex((x) => x.name.toLowerCase() === n.trim().toLowerCase()); return i < 0 ? '' : encodeURIComponent(c.text(q.r, t.ref.c1 + i)); }) });
  },
  followLink: (c, { url }: { url: string }) => {
    if (url[0] === '#') { if (!c.goTo(url.slice(1))) c.toast('Reference isn\'t valid.', 'error'); return; }
    if (/^(https?:|mailto:|tel:)/i.test(url)) window.open(url, '_blank', 'noopener,noreferrer'); else if (/^[\w.-]+\.[a-z]{2,}([/?#]|$)/i.test(url)) window.open('https://' + url, '_blank', 'noopener,noreferrer'); else c.toast("This link can't be opened.", 'error');
  },
  openLinked: (c, { r, c: k, name, index }: { r: number; c: number; name: string; index?: number }) => {
    const f = fieldAt(c.sheet, r, k), t = f?.options?.table ? c.wb.tableByName(f.options.table) : null; if (!t) return; const sh = t.sheet, d = T.dataRange(t);
    const l = linksOf(c.sheet, f!, r, k), q = (index !== undefined ? l[index] : undefined) ?? l.find((x) => x.name === name); if (q && q.row >= d.r1 && q.row <= d.r2) { c.record = { sheet: sh, table: t.id, row: q.row }; c.notify(); return; }
    c.toast(`"${name}" isn't in ${t.name}.`);
  },
  insertDate: (c) => c.startEdit({ text: today(c.sheet) }), insertTime: (c) => c.startEdit({ text: now() }),
  /** Ctrl+' copies the formula above, Ctrl+Shift+" its value. */
  copyAbove: (c, value: boolean) => { const { r, c: k } = c.sel.active; if (!r) return; const s = c.sheet, x = s.cell(r - 1, k); c.startEdit({ text: !value && x?.f ? s.wb.formulaText(s, r - 1, k)! : valueToEdit(x?.v ?? null, cellFormat(s, r - 1, k), s, isTextField(fieldAt(s, r, k)?.type)) }); },
  fill: (c, dir: 'down' | 'right' | 'up' | 'left') => {
    const area = () => { const g = c.range; return !c.single ? g : dir === 'down' && g.r1 ? { ...g, r1: g.r1 - 1 } : dir === 'right' && g.c1 ? { ...g, c1: g.c1 - 1 } : null; }, g = area();
    if (g && c.guard([g])) c.run(() => { const q = area(); if (q) fillDir(c.sheet, E.clipToUsed(c.sheet, q), dir); }, true);
  },
  flashFill: (c) => { const { r, c: k } = c.sel.active; if (c.guard()) c.run(() => { const n = flashFill(c.sheet, r, k); c.toast(n ? `Flash Fill filled ${n} cell${n > 1 ? 's' : ''}.` : "Flash Fill couldn't see a pattern. Type one or two examples next to your data first.", n ? 'success' : 'info'); }); },
  fillSeries: (c) => c.openDialog('fillSeries'),
  autoSum: (c, fn = 'SUM') => {
    if (!c.guard()) return; const { r, c: k } = c.sel.active;
    if (c.single) { // show the guess in the editor, as Excel does
      const s = c.sheet, g = E.sumGuess(s, r, k) ?? '', text = '=' + E.sumText(s, g, fn);
      const t = s.tableAt(r, k); if (t?.totals && t.ref.r2 === r) { const m: Record<string, any> = { SUM: 'sum', AVERAGE: 'average', COUNT: 'countNums', MAX: 'max', MIN: 'min' }; c.run(() => T.setTotal(s, t.id, t.columns[k - t.ref.c1].id, m[fn] ?? 'sum')); return; }
      c.startEdit({ text, caret: text.length - 1, mode: 'edit' }); return;
    }
    c.run(() => { const g = E.autoSum(c.sheet, c.range, fn); if (g) c.selectRange(g); });
  },
  /** Quick Analysis: a column beside the selection with each row's running total or share of the total. */
  quickTotal: (c, kind: 'running' | 'percent') => {
    const s = c.sheet, g0 = c.data, g = guessHeader(s, g0) ? { ...g0, r1: g0.r1 + 1 } : g0, k = g.c2, to = { r1: g.r1, r2: g.r2, c1: k + 1, c2: k + 1 }, a = colName(k); if (!c.guard([to])) return;
    let full = false; s.each(to, (x) => { if (x.v !== null || x.f) full = true; }); if (full) { c.toast('The column to the right already has data.', 'error'); return; }
    c.run(() => s.wb.transact('Quick Analysis', () => { for (let r = g.r1; r <= g.r2; r++) E.setFormula(s, r, k + 1, kind === 'running' ? `SUM(${a}$${g.r1 + 1}:${a}${r + 1})` : `${a}${r + 1}/SUM(${a}$${g.r1 + 1}:${a}$${g.r2 + 1})`, kind === 'percent' ? '0.0%' : s.style(r, k).nf); if (g !== g0) E.setValue(s, g0.r1, k + 1, kind === 'running' ? 'Running total' : '% of total'); T.afterTableEdit(s, to); }));
  },
  insertFunction: (c, name?: string) => { if (name) c.insertFunction(name); else c.openDialog('insertFunction'); },

  // ---- data
  sort: (c, desc: boolean) => {
    if (!need(c, 'sort')) return; const s = c.sheet, { r, c: k } = c.sel.active;
    for (const t of s.meta.tables) if (inRange(t.ref, r, k)) { if (!c.guard([T.dataRange(t)])) return; c.run(() => { if (t.filter) sortFiltered(s, { filter: { ...t.filter, ref: t.ref }, table: t, body: T.dataRange(t) }, k, desc); else sortRange(s, T.dataRange(t), [{ col: k, desc }]); }); return; }
    const f = s.meta.filter; if (f && inRange(f.ref, r, k)) { if (c.guard([{ ...f.ref, r1: f.ref.r1 + 1 }])) c.run(() => sortFiltered(s, { filter: f, body: { ...f.ref, r1: f.ref.r1 + 1 } }, k, desc)); return; }
    sortArea(c, (g) => { if (c.guard([g])) c.run(() => { const header = guessHeader(s, g); sortRange(s, header ? { ...g, r1: g.r1 + 1 } : g, [{ col: Math.max(g.c1, Math.min(g.c2, k)), desc }]); }); });
  },
  sortDialog: (c) => { if (!need(c, 'sort')) return; const t = tableOf(c); if (t) COMMANDS.sortDialogFor(c, T.dataRange(t)); else sortArea(c, (g) => COMMANDS.sortDialogFor(c, g)); },
  sortDialogFor: (c, g: Range) => { const s = c.sheet, t = tableOf(c); const header = t ? false : guessHeader(s, g); if (!t) c.selectRange(g); c.openDialog('sort', { range: g, header, table: t?.id }); },
  toggleFilter: (c) => { if (!need(c, 'filter')) return; c.run(() => { const t = tableOf(c); if (t) toggleSheetFilter(c.sheet, t.ref); else toggleSheetFilter(c.sheet, c.range); }); },
  /** Keep the records that match the active cell's value, fill or font color. */
  filterByCell: (c, by: 'value' | 'bg' | 'font' = 'value') => {
    if (!need(c, 'filter')) return; const s = c.sheet, { r, c: k } = c.sel.active;
    c.run(() => s.wb.transact('Filter', () => {
      const t = s.tableAt(r, k); if (t && !t.filter) T.updateTable(s, t.id, { filter: { ref: t.ref, cols: {} } });
      if (!t && !(s.meta.filter && inRange(s.meta.filter.ref, r, k))) { if (s.value(r, k) === null) throw new E.EditError('Select a cell inside your data first.'); if (s.meta.filter) toggleSheetFilter(s, cellRange(r, k)); toggleSheetFilter(s, s.currentRegion(r, k)); }
      const q = filterAt(s, t ? t.ref.r1 : s.meta.filter!.ref.r1, k); if (!q) return; const st = s.style(r, k);
      setColumnFilter(s, q, k - q.filter.ref.c1, by === 'value' ? { values: [c.text(r, k)] } : { color: { kind: by, color: (by === 'bg' ? st.bg : st.color) ?? null } });
    }));
  },
  clearFilters: (c) => { if (need(c, 'filter')) c.run(() => clearAllFilters(c.sheet)); }, reapplyFilters: (c) => { if (need(c, 'filter')) c.run(() => reapplyFilters(c.sheet)); },
  textToColumns: (c) => { if (c.range.c1 !== c.range.c2) c.toast('Select one column at a time.'); else c.openDialog('textToColumns'); },
  removeDuplicates: (c) => { const s = c.sheet, { r, c: k } = c.sel.active, t = s.tableAt(r, k), g = t ? T.dataRange(t) : c.single ? s.currentRegion(r, k) : E.clipToUsed(s, c.range); if (!t) c.selectRange(g); c.openDialog('removeDuplicates', { range: g, header: t ? false : guessHeader(s, g), table: t?.id }); },
  validation: (c) => { if (c.guard()) c.openDialog('validation'); }, goalSeek: (c) => c.openDialog('goalSeek'), subtotal: (c) => { const g = c.single ? c.sheet.currentRegion(c.sel.active.r, c.sel.active.c) : c.data; c.selectRange(g); c.openDialog('subtotal', { range: g }); },
  refresh: (c) => { if (c.readOnly) { c.guard(); return; } c.run(() => { const x = { refreshed: 0, errors: [] as { message: string }[] }; for (const s of c.wb.sheets) if (s.meta.pivots.length) { if (s.meta.protection && !s.meta.protection.allow?.pivot) x.errors.push({ message: `The PivotTables on "${s.name}" were not refreshed because the sheet is protected.` }); else { const q = refreshPivots(c.wb, s); x.refreshed += q.refreshed; x.errors.push(...q.errors); } } c.toast(x.errors.length ? x.errors[0].message : x.refreshed ? `Refreshed ${x.refreshed} PivotTable${x.refreshed > 1 ? 's' : ''}.` : 'There is nothing to refresh.', x.errors.length ? 'error' : 'info'); }); },
  whatIf: (c) => c.openDialog('goalSeek'),

  // ---- formulas
  names: (c) => c.openDialog('names'), defineName: (c) => c.openDialog('defineName', { ref: absRef(c.sheet, c.range) }), createNames: (c) => c.openDialog('createNames'), pasteName: (c) => { if (c.wb.meta.names.length) c.openDialog('pasteName'); },
  showFormulas: (c) => c.run(() => c.wb.setMeta(c.sheet, 'showFormulas', !c.sheet.meta.showFormulas)),
  calcNow: (c) => { c.wb.recalc(true); c.notify(); }, calcMode: (c, mode: 'auto' | 'manual') => c.run(() => { c.wb.setWb('calc', { ...c.wb.meta.calc, mode }); if (mode === 'auto') c.wb.recalc(); }),
  tracePrecedents: (c) => {
    const s = c.sheet, { r, c: k } = c.sel.active, t = s.cell(r, k)?.f ? s.wb.formulaText(s, r, k)! : ''; if (!t) { c.toast('Select a cell with a formula first.'); return; }
    const from = refsIn(t).map((x) => rangeOfRef(c.wb, s, x.text, r, k)).filter(Boolean) as (Range & { sheet: Sheet })[]; c.traces = [...c.traces, ...from.map((g) => ({ from: { sheet: g.sheet, g }, to: { sheet: s, g: cellRange(r, k) } }))]; c.notify();
  },
  traceDependents: (c) => {
    const s = c.sheet, { r, c: k } = c.sel.active, seen = new Set<string>(), out: Controller['traces'] = [];
    s.deps.query(r, k, (e) => { for (const n of e.nodes) { const q = `${n.sheet.id}|${n.r}|${n.c}`; if (!seen.has(q) && out.length < 200) { seen.add(q); out.push({ from: { sheet: s, g: cellRange(r, k) }, to: { sheet: n.sheet, g: cellRange(n.r, n.c) } }); } } });
    if (!out.length) c.toast('No formulas refer to this cell.'); c.traces = [...c.traces, ...out]; c.notify();
  },
  removeArrows: (c) => { c.traces = []; c.notify(); },
  selectPrecedents: (c) => { const s = c.sheet, { r, c: k } = c.sel.active, t = s.cell(r, k)?.f ? s.wb.formulaText(s, r, k)! : '', g = (refsIn(t).map((x) => rangeOfRef(c.wb, s, x.text, r, k)).filter(Boolean) as (Range & { sheet: Sheet })[]).filter((x) => x.sheet === s); if (g.length) c.selectRanges(g.map(({ r1, c1, r2, c2 }) => ({ r1, c1, r2, c2 }))); else c.toast('No cells were found.'); },
  selectDependents: (c) => { const out: Range[] = []; c.sheet.deps.query(c.sel.active.r, c.sel.active.c, (e) => { for (const n of e.nodes) if (n.sheet === c.sheet) out.push(cellRange(n.r, n.c)); }); if (out.length) c.selectRanges(out); else c.toast('No cells were found.'); },
  goTo: (c) => c.openDialog('goTo'), goToSpecial: (c, kind) => { if (!kind) { c.openDialog('goToSpecial'); return; } const g = goToSpecial(c.sheet, c.single ? c.sheet.usedRange() ?? c.range : c.range, kind); if (g.length) c.selectRanges(g); else c.toast('No cells were found.'); },
  find: (c) => c.openPanel('find', { replace: false }), replace: (c) => c.openPanel('find', { replace: true }),

  // ---- insert
  insertTable: (c) => { if (tableOf(c)) { c.toast('This is already a table.'); return; } if (c.guard()) { const g = c.single ? c.sheet.currentRegion(c.sel.active.r, c.sel.active.c) : c.data; c.openDialog('createTable', { range: g, header: guessHeader(c.sheet, g, true) }); } },
  insertChart: (c, type?: ChartType) => insertChart(c, type), addChart: (c, { spec, beside }: { spec: ChartSpec; beside?: Range }) => c.addDrawing({ id: uid(), kind: 'chart', chart: spec, anchor: spot(c, 520, 320, beside), name: name(c, 'Chart') }),
  recommendedCharts: (c) => { if (!need(c, 'objects')) return; const g = chartRange(c); try { c.openDialog('recommendedCharts', { charts: recommendCharts(c.wb, c.sheet, g), range: g }); } catch (e) { c.toast(e instanceof Error ? e.message : 'Select the data for the chart first.', 'error'); } },
  /** Ctrl+Q: formatting, totals, charts and tables for the selected data. */
  quickAnalysis: (c) => { const v = c.view; if (!v || c.readOnly) return; if (c.single) c.selectRange(c.sheet.currentRegion(c.sel.active.r, c.sel.active.c), c.sel.active); if (c.single) { c.toast('Select the data to analyze first.'); return; } const g = c.data, b = v.box({ r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2 }); c.openMenu({ type: 'quick', ...v.pointer.client(Math.min(b.x + b.w, v.width - 40), Math.min(b.y + b.h, v.height - 40)) }); }, insertPivot: (c) => { const t = tableOf(c), g = c.single ? c.sheet.currentRegion(c.sel.active.r, c.sel.active.c) : c.data; c.openDialog('pivot', { source: t ? t.name : absRef(c.sheet, g) }); },
  insertSparkline: (c, type = 'line') => c.openDialog('sparkline', { kind: type, data: c.single ? '' : rangeName(c.data) }),
  insertLink: (c) => { if (c.guard([cellRange(c.sel.active.r, c.sel.active.c)])) c.openDialog('link'); },
  comment: (c) => { if (!c.readOnly) c.openPanel('comments', { focus: { ...c.sel.active } }); }, comments: (c) => c.togglePanel('comments'),
  note: (c) => { if (c.guard([cellRange(c.sel.active.r, c.sel.active.c)])) c.openDialog('note', { ...c.sel.active }); },
  insertCheckbox: (c) => { if (!c.guard()) return; const s = c.sheet, on = !!s.cell(c.sel.active.r, c.sel.active.c)?.x?.checkbox; c.run(() => s.wb.transact('Checkbox', () => { E.refuseParts(s, c.sel.ranges); for (const g of c.sel.ranges.map((x) => E.clipToUsed(s, x))) for (let r = g.r1; r <= g.r2; r++) for (let k = g.c1; k <= g.c2; k++) { const v = s.value(r, k); if (!on && typeof v !== 'boolean' && !s.cell(r, k)?.f) E.setValue(s, r, k, false); E.patchExtra(s, r, k, { checkbox: on ? undefined : true }); } })); },
  insertImage: async (c) => { if (!need(c, 'objects')) return; const f = await c.pickFiles('image/*'); for (const x of f) await placeImage(c, x, c.sel.active); c.focus(); },
  placeImage: (c, { file, r, c: k }) => { void placeImage(c, file, { r, c: k }); },
  /** Open the field list of the PivotTable at the selection. */
  pivotFields: (c) => { const p = pivotAt(c); if (!p) { c.toast('Select a cell in a PivotTable first.', 'error'); return; } c.ui = { ...c.ui, fields: true }; c.openPanel('pivot', { id: p.id }); },
  /** Close or open the group at the selection. */
  pivotGroup: (c) => { const g = pivotGroup(c.sheet, c.sel.active.r, c.sel.active.c); if (g && c.guard([c.sheet.meta.pivots.find((p) => p.id === g.pivot.id)!.extent!])) c.run(() => c.wb.transact(g.collapsed ? 'Expand' : 'Collapse', () => { savePivot(c.wb, c.sheet, g.toggle()); })); },
  /** Ask which fields of the table or PivotTable at the selection get a slicer. */
  insertSlicer: (c) => {
    const { r, c: k } = c.sel.active, t = tableOf(c), p = c.sheet.meta.pivots.find((q) => q.extent && inRange(q.extent, r, k)); if (!need(c, 'objects')) return;
    if (!t && !p) { c.toast('Select a cell in a table or PivotTable first.', 'error'); return; }
    let fields: { field: string; name: string }[] = []; try { fields = t ? t.columns.map((x) => ({ field: x.id, name: x.name })) : pivotFields(c.wb, p!.source, c.sheet).map((x) => ({ field: x.name, name: x.name })); } catch (e) { c.toast(e instanceof Error ? e.message : 'The source is not valid.', 'error'); return; }
    c.openDialog('slicer', { of: t ? { table: t.id } : { pivots: [p!.id] }, fields, beside: t ? t.ref : p!.extent });
  },
  addSlicers: (c, { of, fields, beside }: { of: { table?: string; pivots?: string[] }; fields: { field: string; name: string }[]; beside?: Range }) => {
    if (!need(c, 'objects') || !fields.length) return;
    const at = spot(c, 180, 220, beside), x = c.sheet.colGeom.offset(at.c) + at.dx, y = c.sheet.rowGeom.offset(at.r) + at.dy, list: Drawing[] = fields.map((f, i) => ({ id: uid(), kind: 'slicer', name: `${f.name} slicer`, slicer: { ...of, field: f.field }, anchor: anchorAt(c.sheet, x + (i % 3) * 196, y + Math.floor(i / 3) * 236, 180, 220) }));
    c.run(() => c.wb.transact('Insert Slicer', () => c.wb.setMeta(c.sheet, 'drawings', [...c.sheet.meta.drawings, ...list]))); c.drawing = list[list.length - 1].id; c.notify();
  },
  slicerOptions: (c, id = c.drawing) => { const d = c.sheet.meta.drawings.find((q) => q.id === id); if (d?.kind === 'slicer') c.openDialog('slicerOptions', { id }); },
  insertShape: (c, shape: Extract<Drawing, { kind: 'shape' }>['shape'] = 'rect') => { if (!need(c, 'objects')) return; const line = shape === 'line' || shape === 'arrow'; c.addDrawing({ id: uid(), kind: 'shape', shape, anchor: spot(c, line ? 160 : 180, line ? 60 : 100), name: name(c, shape === 'text' ? 'Text Box' : 'Shape'), ...(shape === 'text' ? { text: 'Text', fill: 'theme:0', stroke: '#b9c0c6' } : line ? { stroke: accentRef(c), strokeWidth: 2 } : { fill: c.look.skin ? 'theme:4:0.8' : '#cfe8dc', stroke: accentRef(c), strokeWidth: 1.5, text: '' }) }); },
  symbol: (c) => c.openDialog('symbol'),

  // ---- objects
  drawingOrder: (c, front: boolean) => { const id = c.drawing; if (id) c.run(() => c.wb.transact('Order', () => { const l = c.sheet.meta.drawings, d = l.find((x) => x.id === id)!, o = l.filter((x) => x !== d); c.wb.setMeta(c.sheet, 'drawings', front ? [...o, d] : [d, ...o]); })); c.drawing = id; c.notify(); },
  duplicateDrawing: (c) => { copyDrawing(c, true); pasteDrawing(c); }, editChart: (c, id = c.drawing) => { if (id && need(c, 'objects')) { c.drawing = id; c.openPanel('chart', { id }); } },

  // ---- tables and databases
  createTable: (c, { range, header, fields }: { range: Range; header: boolean; fields?: any }) => c.run(() => { const t = T.createTable(c.sheet, range, { header, fields }); c.selectCell(t.ref.r1, t.ref.c1, false); }),
  tableStyle: (c, style: string | undefined) => { const t = tableOf(c); if (t) c.run(() => T.updateTable(c.sheet, t.id, { style })); }, tableOption: (c, p: Partial<Table>) => { const t = tableOf(c); if (t) c.run(() => T.updateTable(c.sheet, t.id, p)); },
  totalsRow: (c) => { const t = tableOf(c); if (t && c.guard([t.ref])) c.run(() => T.setTotalsRow(c.sheet, t.id, !t.totals)); }, setTotal: (c, { table, col, fn }) => c.run(() => T.setTotal(c.sheet, table, col, fn)),
  convertToRange: (c) => { const t = tableOf(c); if (t && need(c, 'convert')) c.openDialog('confirm', { title: 'Convert to range', text: 'Convert the table to a normal range? Field types, views and structured references are removed.', ok: 'Convert', onOk: () => c.run(() => { c.viewOf.delete(c.sheet.id); T.removeTable(c.sheet, t.id); }) }); },
  resizeTable: (c, { id, ref }) => { if (c.guard([ref])) c.run(() => T.resizeTable(c.sheet, id, ref)); }, renameTable: (c, { id, name: n }) => c.run(() => T.renameTable(c.sheet, id, n)),
  addRecord: (c, { table, values, row, open }: { table?: string; values?: any; row?: number; open?: boolean } = {}) => {
    const t = tableOf(c, table); if (!t || c.readOnly || !need(c, 'insertRows')) return; let r = -1; c.run(() => { r = T.addRecord(c.sheet, t.id, values ?? {}, row); c.lastRecord = r; if (!viewOf(c)) c.selectCell(r, t.ref.c1); }); if (open && r >= 0) { c.record = { sheet: c.sheet, table: t.id, row: r }; c.notify(); }
  },
  deleteRecords: (c, { table, rows }: { table?: string; rows?: number[] } = {}) => { const t = tableOf(c, table); if (!t || !c.guard([t.ref]) || !need(c, 'deleteRows')) return; const d = T.dataRange(t), rs = rows ?? c.sel.ranges.flatMap((g) => { const o: number[] = []; for (let r = Math.max(g.r1, d.r1); r <= Math.min(g.r2, d.r2); r++) if (!c.sheet.rowInfo.get(r)?.filtered) o.push(r); return o; }); if (rs.length) c.run(() => { T.deleteRecords(c.sheet, t.id, [...new Set(rs)]); c.record = null; }); },
  duplicateRecord: (c, { table, row }: { table: string; row: number }) => { const t = tableOf(c, table); if (!t || !need(c, 'insertRows')) return; c.run(() => c.wb.transact('Duplicate Record', () => { const s = c.sheet; const n = T.addRecord(s, t.id, {}, row + 1); t.columns.forEach((k, i) => { if (isReadOnlyField(k.type) || k.formula || c.uniqueColumns?.().includes(k.id)) return; const x = s.cell(row, t.ref.c1 + i); if (!x?.f) c.wb.putCell(s, n, t.ref.c1 + i, x ? { v: x.v, s: x.s, x: x.x && { ...x.x, thread: undefined, rid: undefined } } : undefined); }); c.lastRecord = n; })); },
  addField: (c, o: { table?: string; at?: number; x?: number; y?: number } = {}) => { const t = tableOf(c, o.table); if (t && need(c, 'fields')) c.openDialog('field', { table: t.id, at: o.at }); },
  editField: (c, o: { table?: string; col?: string } = {}) => { const t = tableOf(c, o.table); if (t && need(c, 'fields')) c.openDialog('field', { table: t.id, col: o.col ?? t.columns[c.sel.active.c - t.ref.c1]?.id }); },
  deleteField: (c, o: { table?: string; col?: string } = {}) => { const t = tableOf(c, o.table), id = o.col ?? t?.columns[c.sel.active.c - t.ref.c1]?.id; if (t && id && c.guard([t.ref])) c.run(() => T.deleteColumn(c.sheet, t.id, id)); },
  expandRecord: (c, o: { table?: string; row?: number } = {}) => { const t = tableOf(c, o.table); if (!t) return; const d = T.dataRange(t), r = o.row ?? c.sel.active.r; if (r >= d.r1 && r <= d.r2) { c.record = { sheet: c.sheet, table: t.id, row: r }; c.notify(); } },
  closeRecord: (c) => { c.record = null; c.notify(); c.focus(); },
  showView: (c, v: { table: string; view: string } | null) => { if (v) c.viewOf.set(c.sheet.id, v); else c.viewOf.delete(c.sheet.id); c.menu = null; c.viewSearch = ''; if (c.panel && c.panel.type !== 'comments') c.panel = null; c.notify(); },
  addView: (c, { table, type, name: n }: { table?: string; type: TableView['type']; name?: string }) => {
    let t = tableOf(c, table) ?? c.sheet.meta.tables[0]; if (!t) { c.toast('Create a table first (Insert › Table).'); return; } const has = t.views ?? [], id = uid(), find = (...k: string[]) => t!.columns.find((x) => k.includes(x.type ?? ''))?.id, label = { grid: 'Grid', kanban: 'Kanban', gallery: 'Gallery', calendar: 'Calendar', form: 'Form', timeline: 'Timeline' }[type];
    let nm = n ?? label; for (let i = 2; has.some((x) => x.name === nm); i++) nm = `${n ?? label} ${i}`;
    const dates = t.columns.filter((x) => /^(date|datetime|createdTime)$/.test(x.type ?? ''));
    const v: TableView = { id, name: nm, type, ...(type === 'kanban' || type === 'gallery' ? { hidden: t.columns.slice(1).filter((x) => x.type !== 'attachment').slice(5).map((x) => x.id) } : {}), ...(type === 'kanban' ? { stackBy: find('singleSelect', 'user', 'checkbox') } : {}), ...(type === 'gallery' || type === 'kanban' ? { cover: find('attachment') } : {}), ...(type === 'calendar' ? { dateColumn: dates[0]?.id } : {}), ...(type === 'timeline' ? { dateColumn: dates[0]?.id, endColumn: dates[1]?.id } : {}) };
    c.run(() => T.setViews(c.sheet, t!.id, [...has, v])); COMMANDS.showView(c, { table: t.id, view: id });
  },
  updateView: (c, { table, view, patch }: { table: string; view: string; patch: Partial<TableView> }) => {
    const t = tableOf(c, table); if (!t || c.readOnly) return; const key = view + Object.keys(patch), now = Date.now(), go = () => T.setViews(c.sheet, t.id, (t.views ?? []).map((v) => (v.id === view ? { ...v, ...patch } : v)));
    // typing in a filter or dragging a width is one undo step
    const same = lastPatch.key === key && now - lastPatch.at < 1500 && c.wb.undoStack[c.wb.undoStack.length - 1]?.label === 'Edit View' && !c.wb.canRedo; lastPatch = { key, at: now }; c.run(() => { if (same) c.wb.amend(go); else c.wb.transact('Edit View', go); });
  },
  setViews: (c, { table, views }: { table: string; views: TableView[] }) => { const t = tableOf(c, table); if (t && !c.readOnly) c.run(() => T.setViews(c.sheet, t.id, views)); },
  removeView: (c, { table, view }) => { const t = tableOf(c, table); if (t && !c.readOnly) { c.run(() => T.setViews(c.sheet, t.id, (t.views ?? []).filter((v) => v.id !== view))); if (c.viewOf.get(c.sheet.id)?.view === view) COMMANDS.showView(c, null); } },

  // ---- comments
  addComment: (c, { r, c: k, text, sheet = c.sheet }: { r: number; c: number; text: string; sheet?: Sheet }) => { if (c.readOnly || !text.trim()) return; const old = sheet.cell(r, k)?.x?.thread, e: CommentEntry = { id: uid(), author: c.wb.user, text: text.trim(), at: new Date().toISOString() }; c.run(() => E.patchExtra(sheet, r, k, { thread: { ...old, resolved: undefined, entries: [...(old?.entries ?? []), e] } })); },
  resolveComment: (c, { r, c: k, on }) => { const t = c.sheet.cell(r, k)?.x?.thread; if (t && !c.readOnly) c.run(() => E.patchExtra(c.sheet, r, k, { thread: { ...t, resolved: on || undefined } })); },
  deleteComment: (c, { r, c: k, id, sheet = c.sheet }: { r: number; c: number; id?: string; sheet?: Sheet }) => { const t = sheet.cell(r, k)?.x?.thread; if (!t || c.readOnly) return; const e = id ? t.entries.filter((x) => x.id !== id) : []; c.run(() => E.patchExtra(sheet, r, k, { thread: e.length ? { ...t, entries: e } : undefined })); },
  setNote: (c, { r, c: k, text }) => c.run(() => E.patchExtra(c.sheet, r, k, { note: text.trim() || undefined })),

  // ---- sheets
  /** Select sheets together: `toggle` adds or removes one, `to` takes all up to one, `all` every visible sheet, `none` ends it. */
  groupSheets: (c, o: { toggle?: number; to?: number; all?: boolean; none?: boolean }) => {
    if (c.edit && !c.commit()) return; const v = c.wb.sheets.filter((s) => !s.meta.hidden), g = new Set(c.group.size ? c.group : [c.sheet.id]);
    if (o.none) g.clear(); else if (o.all) for (const s of v) g.add(s.id); else if (o.to !== undefined) { g.clear(); const a = v.indexOf(c.sheet), b = v.findIndex((s) => s.id === o.to); for (let i = Math.min(a, b); i <= Math.max(a, b); i++) g.add(v[i].id); }
    else if (o.toggle !== undefined) { if (!g.has(o.toggle)) g.add(o.toggle); else if (g.size > 1) { g.delete(o.toggle); if (o.toggle === c.sheet.id) { const n = v.find((s) => g.has(s.id)); if (n) c.activate(n); } } }
    c.group = g.size > 1 ? g : new Set(); c.notify();
  },
  pageSetup: (c) => { if (need(c, 'formatCells')) c.openDialog('pageSetup'); },
  setPage: (c, p: Partial<NonNullable<SheetMeta['print']>>) => { if (!need(c, 'formatCells')) return; c.run(() => { const n: any = { ...c.sheet.meta.print, ...p }; for (const k in n) if (n[k] === undefined || n[k] === false || n[k] === '') delete n[k]; c.wb.setMeta(c.sheet, 'print', Object.keys(n).length ? n : undefined); }, true); },
  printArea: (c, on: boolean) => { c.exec('setPage', { area: on ? E.clipToUsed(c.sheet, c.range) : undefined, areas: on && c.sel.ranges.length > 1 ? c.sel.ranges.filter((g) => g !== c.range).map((g) => E.clipToUsed(c.sheet, g)) : undefined }); c.toast(on ? 'Print area set.' : 'The whole sheet will be printed.'); },
  /** Start a new printed page above the selected row or left of a selected column, or `clear` every break. */
  pageBreak: (c, how: 'toggle' | 'clear' = 'toggle') => { const r = c.sel.active.r, b = c.sheet.meta.print?.breaks ?? []; if (how === 'clear') { c.exec('setPage', { breaks: undefined, colBreaks: undefined }); return; } const g = c.range; if (g.r1 === 0 && g.r2 >= MAX_ROWS - 1 && g.c1 > 0) { const k = c.sheet.meta.print?.colBreaks ?? [], n = k.includes(g.c1) ? k.filter((x) => x !== g.c1) : [...k, g.c1].sort((x, y) => x - y); c.exec('setPage', { colBreaks: n.length ? n : undefined }); c.toast(k.includes(g.c1) ? 'Page break removed.' : `A new page starts at column ${colName(g.c1)}.`); return; } if (!r) { c.toast('Select a cell below the first row.'); return; } const n = b.includes(r) ? b.filter((x) => x !== r) : [...b, r].sort((x, y) => x - y); c.exec('setPage', { breaks: n.length ? n : undefined }); c.toast(b.includes(r) ? 'Page break removed.' : `A new page starts at row ${r + 1}.`); },
  addSheet: (c, side?: 'left') => { if (!structure(c)) return; c.run(() => { const s = c.wb.addSheet(undefined, c.wb.sheets.indexOf(c.sheet) + (side === 'left' ? 0 : 1)); c.activate(s); }); }, deleteSheet: (c, id?: number) => { if (!structure(c)) return; const s = id === undefined ? c.sheet : c.wb.sheetById(id)!, go = () => c.run(() => c.wb.removeSheet(s)); if (s.usedRange()) c.openDialog('confirm', { title: 'Delete sheet', text: `Delete "${s.name}"? You can bring it back with Undo.`, ok: 'Delete', danger: true, onOk: go }); else go(); },
  renameSheet: (c, { id, name: n }: { id: number; name: string }) => { if (structure(c)) c.run(() => c.wb.renameSheet(c.wb.sheetById(id)!, n)); }, duplicateSheet: (c, id?: number) => { if (structure(c)) c.run(() => { const s = duplicateSheet(id === undefined ? c.sheet : c.wb.sheetById(id)!); c.activate(s); }); },
  moveSheet: (c, { id, to }: { id: number; to: number }) => { if (structure(c)) c.run(() => c.wb.moveSheet(c.wb.sheets.findIndex((s) => s.id === id), to)); }, tabColor: (c, { id, color }: { id: number; color?: string }) => c.run(() => c.wb.setMeta(c.wb.sheetById(id)!, 'tabColor', color)),
  hideSheet: (c, id: number) => { if (!structure(c)) return; if (c.wb.sheets.filter((s) => !s.meta.hidden).length < 2) { c.toast('A workbook must contain at least one visible sheet.', 'error'); return; } c.run(() => c.wb.setMeta(c.wb.sheetById(id)!, 'hidden', true)); }, unhideSheet: (c, id?: number) => { if (!structure(c)) return; if (id === undefined) c.openDialog('unhideSheet'); else c.run(() => { const s = c.wb.sheetById(id)!; c.wb.setMeta(s, 'hidden', undefined); c.activate(s); }); },

  // ---- view
  freeze: (c, how: 'panes' | 'row' | 'col' | 'none' | { r: number; c: number }) => {
    const s = c.sheet, v = c.view, a = c.sel.active, to = typeof how === 'object' ? how : { r: how === 'panes' ? a.r : how === 'row' ? 1 : 0, c: how === 'panes' ? a.c : how === 'col' ? 1 : 0 };
    if (v && v.height > 120) {
      const rows = s.rowGeom.offset(to.r) * v.zoom > v.height - 70, cols = s.colGeom.offset(to.c) * v.zoom > v.width - 100;
      if (rows || cols) { c.toast(rows ? `Rows 1 to ${to.r} don't fit in the window, so they can't stay in view. Select a cell nearer the top.` : `Columns A to ${colName(to.c - 1)} don't fit in the window, so they can't stay in view. Select a cell nearer the left edge.`, 'error', { label: rows ? 'Freeze top row' : 'Freeze first column', run: () => COMMANDS.freeze(c, rows ? 'row' : 'col') }); return; }
    }
    c.run(() => {
      const x = v ? v.scrollX + v.frozenW / v.zoom : 0, y = v ? v.scrollY + v.frozenH / v.zoom : 0; E.setFreeze(s, to.r, to.c);
      v?.scrollTo(x - s.colGeom.offset(to.c), y - s.rowGeom.offset(to.r)); // what is on screen stays where it is
    });
  },
  design: (c) => { if (c.readOnly) return; c.togglePanel('design'); },
  theme: (c, t: ThemeChoice | null) => { c.run(() => setTheme(c.wb, t)); },
  decorate: (c, o: Decoration | null | ({ how: Decoration | null } & DecorateOptions)) => { const { how, ...x } = o && typeof o === 'object' ? o : { how: o }, g = blockOf(c); if (!c.guard([g]) || !c.allowed('formatCells')) return; c.run(() => decorate(c.sheet, g, how, x)); },
  background: async (c, src?: string | null) => { if (c.readOnly) return; let u = src; if (u === undefined) { const [f] = await c.pickFiles('image/*', false); if (!f) return; try { u = (await c.toAttachment(f)).url; } catch (e) { c.toast(e instanceof Error ? e.message : 'That image could not be read.', 'error'); return; } } c.run(() => setBackground(c.sheet, u!, c.sheet.meta.background?.strength)); },
  backgroundStrength: (c, k: number) => { const b = c.sheet.meta.background; if (b) c.run(() => setBackground(c.sheet, b.src, k)); },
  gridlines: (c) => c.run(() => c.wb.setMeta(c.sheet, 'gridlines', !c.sheet.meta.gridlines)), headings: (c) => c.run(() => c.wb.setMeta(c.sheet, 'headings', !c.sheet.meta.headings)), showZeros: (c) => c.run(() => c.wb.setMeta(c.sheet, 'showZeros', c.sheet.meta.showZeros === false ? undefined : false)),
  zoom: (c, z: number) => c.view?.setZoom(z), zoomToSelection: (c) => { const v = c.view; if (!v) return; const g = c.data, w = c.sheet.colGeom.offset(g.c2 + 1) - c.sheet.colGeom.offset(g.c1), h = c.sheet.rowGeom.offset(g.r2 + 1) - c.sheet.rowGeom.offset(g.r1); v.setZoom(Math.min((v.width - v.x0 - 20) / w, (v.height - v.y0 - 20) / h)); v.scrollTo(c.sheet.colGeom.offset(g.c1) - v.frozenW / v.zoom, c.sheet.rowGeom.offset(g.r1) - v.frozenH / v.zoom); },
  protect: (c) => c.openDialog('protect'), protectWorkbook: (c) => c.openDialog('protectWorkbook'), formatCells: (c, tab) => { if (need(c, 'formatCells')) c.openDialog('formatCells', { tab: tab ?? 'number' }); }, conditional: (c, rule) => { if (need(c, 'formatCells')) c.openDialog('cfRule', { rule }); }, manageRules: (c) => c.openDialog('cfManager'),
  shortcuts: (c) => c.openDialog('shortcuts'), stats: (c) => c.openDialog('stats'),
});
KEEP_EDIT.add('formatCells'); KEEP_EDIT.delete('formatCells');

const T_over = (s: Sheet, g: Range) => s.meta.tables.some((t) => intersects(t.ref, g));
function structure(c: Controller) { if (c.readOnly) { c.toast('This spreadsheet is read-only.'); return false; } if (c.wb.meta.protected) { c.toast('The workbook structure is protected.', 'error'); return false; } return true; }
function clampSel(c: Controller) { const g = c.range; c.selectRange({ r1: Math.min(g.r1, MAX_ROWS - 1), c1: Math.min(g.c1, MAX_COLS - 1), r2: Math.min(g.r2, MAX_ROWS - 1), c2: Math.min(g.c2, MAX_COLS - 1) }, c.sel.active); }
const p2 = (n: number) => String(n).padStart(2, '0');
/** Today as it is typed in this workbook's locale. */
export const today = (s: Sheet) => { return valueToEdit(Math.floor(dateToSerial(new Date())), 'm/d/yyyy', s); };
const now = () => { const d = new Date(), h = d.getHours() % 12 || 12; return `${h}:${p2(d.getMinutes())} ${d.getHours() < 12 ? 'AM' : 'PM'}`; };
void splitMulti; void sameRange;
const TOTALS = [['none', 'None'], ['sum', 'Sum'], ['average', 'Average'], ['countNums', 'Count numbers'], ['count', 'Count'], ['max', 'Max'], ['min', 'Min'], ['stdDev', 'StdDev'], ['var', 'Var']] as const;
/** Header guess: the first row is text and differs in kind or style from the rows below. */
export function guessHeader(s: Sheet, g: Range, dflt = false): boolean {
  if (g.r1 === g.r2) return false; let text = 0, n = 0, diff = false;
  for (let c = g.c1; c <= Math.min(g.c2, g.c1 + 50); c++) { const a = s.value(g.r1, c), b = s.value(g.r1 + 1, c); if (a === null) continue; n++; if (typeof a === 'string') text++; else return false; if (b !== null && typeof b !== 'string') diff = true; if (!!s.style(g.r1, c).bold !== !!s.style(g.r1 + 1, c).bold || s.style(g.r1, c).bg !== s.style(g.r1 + 1, c).bg) diff = true; }
  return n > 0 && text === n && (diff || dflt || distinctFirst(s, g));
}
function distinctFirst(s: Sheet, g: Range) { // all-text data: treat as a header when no header text repeats below
  for (let c = g.c1; c <= g.c2; c++) { const h = s.value(g.r1, c); for (let r = g.r1 + 1; r <= Math.min(g.r2, g.r1 + 200); r++) if (s.value(r, c) === h && h !== null) return false; } return g.c2 > g.c1 && g.r2 - g.r1 > 2;
}
/** Make room at a cell and put copied or cut cells there; a cut closes the gap it leaves. */
export function insertClip(c: Controller, k: Clip, p: Pos, dir: 'down' | 'right') {
  const s = c.sheet, src = k.ranges[0], vert = k.full ? k.full === 'row' : dir === 'down', axis: Axis = vert ? 'row' : 'col', n = vert ? k.rows.length : k.cols.length, at = vert ? p.r : p.c;
  const a = vert ? src.r1 : src.c1, b = vert ? src.r2 : src.c2, same = k.sheet === s, move = (g: Range, d: number): Range => (vert ? { ...g, r1: g.r1 + d, r2: g.r2 + d } : { ...g, c1: g.c1 + d, c2: g.c2 + d });
  const hole: Range = k.full ? (vert ? { r1: at, r2: at + n - 1, c1: 0, c2: MAX_COLS - 1 } : { c1: at, c2: at + n - 1, r1: 0, r2: MAX_ROWS - 1 }) : { r1: p.r, c1: p.c, r2: p.r + k.rows.length - 1, c2: p.c + k.cols.length - 1 };
  const lane = !!k.full || (vert ? src.c1 === hole.c1 && src.c2 === hole.c2 : src.r1 === hole.r1 && src.r2 === hole.r2), cross = vert ? src.c1 <= hole.c2 && src.c2 >= hole.c1 : src.r1 <= hole.r2 && src.r2 >= hole.r1;
  if (k.cut && same && lane && at >= a && at <= b + 1) return; // already there
  if (k.cut && same && !lane && cross && b >= at) throw new E.EditError("The cells can't be inserted here because they would move while making room.");
  c.wb.transact(k.cut ? 'Insert Cut Cells' : 'Insert Copied Cells', () => {
    if (k.full) E.insertAxis(s, axis, at, n); else E.shiftCells(s, hole, dir);
    let to = hole;
    if (!k.cut) pasteClip(s, cellRange(k.full === 'col' ? 0 : hole.r1, k.full === 'row' ? 0 : hole.c1), k);
    else {
      const moved = same && lane && a >= at ? move(src, n) : src, g = k.full === 'row' ? { ...moved, c1: 0, c2: Math.max(0, k.sheet.colCount - 1) } : k.full ? { ...moved, r1: 0, r2: Math.max(0, k.sheet.rowCount - 1) } : moved;
      E.moveRange(k.sheet, g, s, k.full === 'col' ? 0 : hole.r1, k.full === 'row' ? 0 : hole.c1); if (k.full) { putLines(s, k, at, n, true); E.deleteAxis(k.sheet, axis, [vert ? [moved.r1, moved.r2] : [moved.c1, moved.c2]]); } else E.shiftCells(k.sheet, moved, vert ? 'up' : 'left');
      if (same && lane && a < at) to = move(hole, -n);
    }
    c.selectRange(to);
  });
}
/** The cells to sort. A selection inside a wider list asks whether the rest of each row should move along. */
function sortArea(c: Controller, go: (g: Range) => void) {
  const s = c.sheet, { r, c: k } = c.sel.active; if (c.single) { go(s.currentRegion(r, k)); return; }
  const g = E.clipToUsed(s, c.range); let at: Pos | null = s.value(r, k) !== null ? { r, c: k } : null; if (!at) s.each(g, (x, i, j) => { if (!at && x.v !== null) at = { r: i, c: j }; });
  const q = at ? s.currentRegion((at as Pos).r, (at as Pos).c) : g; if (q.c1 >= g.c1 && q.c2 <= g.c2) { go(E.isFullCols(c.range) && at ? q : g); return; }
  c.openDialog('sortWarning', { go: (wide: boolean) => { if (wide) c.selectRange(q, { r: Math.max(q.r1, Math.min(q.r2, r)), c: k }); go(wide ? q : g); } });
}

// ---- drawings -----------------------------------------------------------------------------------------------------
const name = (c: Controller, base: string) => `${base} ${c.sheet.meta.drawings.length + 1}`;
/** A free spot near the middle of the viewport, away from the selected data when possible. */
export function spot(c: Controller, w: number, h: number, beside?: Range) {
  const s = c.sheet, v = c.view, z = v?.zoom ?? 1, vx = (v?.scrollX ?? 0) + (v?.frozenW ?? 0) / z, vy = (v?.scrollY ?? 0) + (v?.frozenH ?? 0) / z, W = ((v?.width ?? 900) - (v?.x0 ?? 0) - (v?.frozenW ?? 0)) / z, H = ((v?.height ?? 600) - (v?.y0 ?? 0) - (v?.frozenH ?? 0)) / z;
  let x = vx + Math.max(20, (W - w) / 2), y = vy + Math.max(20, (H - h) / 2);
  if (beside) { const r = s.colGeom.offset(beside.c2 + 1) + 24; if (r + w < vx + W + 40) { x = r; y = Math.max(vy + 12, Math.min(s.rowGeom.offset(beside.r1), vy + Math.max(12, H - h - 12))); } }
  const n = s.meta.drawings.length % 8; if (s.meta.drawings.some((d) => Math.abs(s.colGeom.offset(d.anchor.c) + d.anchor.dx - x) < 8 && Math.abs(s.rowGeom.offset(d.anchor.r) + d.anchor.dy - y) < 8)) { x += 18 * n; y += 18 * n; }
  return anchorAt(s, x, y, w, h);
}
export function anchorAt(s: Sheet, x: number, y: number, w: number, h: number) { const c = s.colGeom.indexAt(Math.max(0, x)), r = s.rowGeom.indexAt(Math.max(0, y)); return { r, c, dx: Math.max(0, x) - s.colGeom.offset(c), dy: Math.max(0, y) - s.rowGeom.offset(r), w, h }; }
/** The cells to decorate: the selection, or the block around a single cell. */
export const blockOf = (c: Controller): Range => { const { r, c: k } = c.sel.active; return c.single ? c.sheet.tableAt(r, k)?.ref ?? c.sheet.currentRegion(r, k) : E.clipToUsed(c.sheet, c.range); };
const chartRange = (c: Controller): Range => { const { r, c: k } = c.sel.active; return c.single ? c.sheet.tableAt(r, k)?.ref ?? c.sheet.currentRegion(r, k) : c.data; };
function insertChart(c: Controller, type?: ChartType) {
  if (!need(c, 'objects')) return; const s = c.sheet, g = chartRange(c);
  let spec: ChartSpec; try { spec = recommendChart(c.wb, s, g, type ? { type } : {}); } catch (e) { c.toast(e instanceof Error ? e.message : 'Select the data for the chart first.', 'error'); return; }
  c.addDrawing({ id: uid(), kind: 'chart', chart: spec, anchor: spot(c, 520, 320, g), name: name(c, 'Chart') });
}
async function placeImage(c: Controller, f: File, p: Pos) {
  try { const a: Attachment = await c.toAttachment(f), w0 = a.width ?? 240, h0 = a.height ?? 180, k = Math.min(1, 480 / w0, 360 / h0); c.addDrawing({ id: uid(), kind: 'image', src: a.url, alt: f.name, anchor: { r: p.r, c: p.c, dx: 4, dy: 4, w: Math.max(16, w0 * k), h: Math.max(16, h0 * k) }, name: name(c, 'Picture') }); } catch (e) { c.toast(e instanceof Error ? e.message : 'That image could not be read.', 'error'); }
}
const accentRef = (c: Controller) => (c.look.skin ? 'theme:4' : '#117a55');
let drawClip: Drawing | null = null;
/** The PivotTable at the active cell. */
export const pivotAt = (c: Controller) => c.sheet.meta.pivots.find((q) => q.extent && inRange(q.extent, c.sel.active.r, c.sel.active.c));
export function copyDrawing(c: Controller, quiet = false) { const d = c.sheet.meta.drawings.find((x) => x.id === c.drawing); if (d) { drawClip = d; c.clip = null; if (!quiet) void navigator.clipboard?.writeText('').catch(() => {}); c.notify(); } }
/** Lands at the selected cell, or beside the original while that is still selected. */
export function pasteDrawing(c: Controller): boolean { const d = drawClip; if (!d || !need(c, 'objects')) return false; const a = d.anchor, anchor = c.drawing ? { ...a, dx: a.dx + 16, dy: a.dy + 16 } : { ...a, r: c.sel.active.r, c: c.sel.active.c, dx: 0, dy: 0 }; c.addDrawing({ ...d, id: uid(), anchor }); drawClip = { ...d, anchor }; return true; }
export const clearDrawClip = () => { drawClip = null; };
export const hasDrawClip = () => !!drawClip;
/** Double-clicking a pivot value lists the records behind it on a new sheet. */
export function drillDown(c: Controller, p: Pivot, r: number, k: number): boolean { const d = pivotDetails(c.wb, c.sheet, p, r, k); if (!d || !d.rows.length || !structure(c)) return !!d?.rows.length; c.run(() => c.wb.transact('Show Details', () => { const n = c.wb.addSheet(undefined, c.wb.sheets.indexOf(c.sheet)), { source: s, rows } = d; s.headers.forEach((h, i) => c.wb.putCell(n, 0, i, { v: h, s: c.wb.styles.intern({ bold: true }) })); rows.slice(0, 50000).forEach((row, i) => s.headers.forEach((_, j) => { const x = s.sheet.cell(row, s.body.c1 + j); if (x && x.v !== null) c.wb.putCell(n, i + 1, j, { v: x.v, s: s.sheet.styleId(row, s.body.c1 + j) }); })); for (let j = 0; j < s.headers.length; j++) { const w = c.view?.neededWidth(n, j, 0, Math.min(rows.length, 1000)); if (w) E.setSize(n, 'col', [[j, j]], w); } c.activate(n); })); return true; }
