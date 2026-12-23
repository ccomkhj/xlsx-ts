import { cellRange, colName, inRange, intersects, MAX_COLS, MAX_ROWS, quoteSheet, rangeName, sameRange, type Axis, type Range } from '../core/address.js';
import { copy as copyClip, paste as pasteClip } from '../core/clipboard.js';
import { dateToSerial } from '../core/dates.js';
import { cellFormat, fieldAt } from '../core/display.js';
import * as E from '../core/edit.js';
import { ensureOptions, isReadOnlyField, splitMulti } from '../core/fields.js';
import { fillDir, flashFill } from '../core/fill.js';
import type { Attachment, ChartSpec, ChartType, CommentEntry, Drawing, Pivot, Table, TableView } from '../core/model.js';
import { adjustDecimals } from '../core/numfmt.js';
import { recommendChart } from '../core/chartData.js';
import { pivotDetails, refreshPivots } from '../core/pivot.js';
import { duplicateSheet } from '../core/sheets.js';
import type { Sheet } from '../core/sheet.js';
import { clearAllFilters, filterAt, reapplyFilters, sortFiltered, sortRange, toggleSheetFilter } from '../core/sortfilter.js';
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
  redo: (c) => { if (c.readOnly) return; if (c.wb.redo()) { c.clip = null; c.notify(); } else if (c.lastCommand) c.run(c.lastCommand); },
  repeat: (c) => { if (c.lastCommand) c.run(c.lastCommand); },
  cut: (c) => { const k = c.copy(true); if (k) c.writeClipboard(k); }, copy: (c) => { if (c.drawing) { copyDrawing(c); return; } const k = c.copy(); if (k) c.writeClipboard(k); },
  paste: (c) => { if (drawClip && !c.clip) pasteDrawing(c); else void c.readClipboard(); }, pasteValues: (c) => { if (c.clip) c.paste({ mode: 'values' }); else void c.readClipboard(true); },
  pasteAs: (c, o) => c.paste(o), pasteSpecial: (c) => { if (c.clip) c.openDialog('pasteSpecial'); else c.toast('Copy cells first, then choose Paste Special.'); },
  painter: (c, sticky) => c.startPainter(!!sticky),
  copyTo: (c, { src, dst }) => { pasteClip(c.sheet, dst, copyClip(c.sheet, [src])); },
  copyAsImage: (c) => c.toast('Use the browser screenshot tool to copy a picture.'),

  // ---- format
  bold: toggle('bold'), italic: toggle('italic'), strike: toggle('strike'),
  underline: (c, kind) => c.format({ underline: kind === 'double' ? (c.activeStyle.underline === 'double' ? null : 'double') : c.activeStyle.underline ? null : true }, 'Underline'),
  style: (c, p: StylePatch) => c.format(p),
  fontSize: (c, n) => { n = Math.max(1, Math.min(409, +n)); if (n) c.format({ size: n === 11 ? null : n }, 'Font Size'); },
  growFont: (c) => { const s = c.activeStyle.size ?? 11; COMMANDS.fontSize(c, SIZES.find((x) => x > s) ?? s + 10); }, shrinkFont: (c) => { const s = c.activeStyle.size ?? 11; COMMANDS.fontSize(c, [...SIZES].reverse().find((x) => x < s) ?? Math.max(1, s - 1)); },
  align: (c, a) => c.format({ align: c.activeStyle.align === a ? null : a }, 'Align'), valign: (c, a) => c.format({ valign: a === 'bottom' ? null : a }, 'Align'),
  indent: (c, d) => { const s = c.activeStyle; c.format({ indent: Math.max(0, (s.indent ?? 0) + d) || null, ...(d > 0 && (!s.align || s.align === 'center') ? { align: 'left' } : {}) }, 'Indent'); },
  wrap: (c) => c.format({ wrap: c.activeStyle.wrap ? null : true }, 'Wrap Text'), rotate: (c, a) => c.format({ rotate: a || null }, 'Orientation'),
  numFmt: (c, code) => c.format({ nf: code || null }, 'Number Format'),
  decimals: (c, d) => { const { r, c: k } = c.sel.active, v = c.sheet.value(r, k); c.format({ nf: adjustDecimals(c.activeFormat, d, typeof v === 'number' ? v : undefined) }, 'Decimals'); },
  borders: (c, { kind, border }: { kind: E.BorderKind; border?: Border }) => { if (need(c, 'formatCells')) c.run(() => E.setBorders(c.sheet, c.sel.ranges, kind, border), true); },
  merge: (c, mode: 'all' | 'center' | 'across' | 'none' | 'toggle' = 'toggle') => {
    if (!c.guard() || !need(c, 'formatCells')) return; const s = c.sheet, ranges = c.sel.ranges, on = s.meta.merges.some((m) => ranges.some((g) => intersects(g, m)));
    if (mode === 'none' || (mode === 'toggle' && on)) { c.run(() => E.unmergeCells(s, ranges)); return; }
    if (ranges.some((g) => T_over(s, g))) { c.toast("You can't merge cells inside a table.", 'error'); return; }
    let extra = 0; for (const g of ranges) { let n = 0; s.each(g, (x) => { if (x.v !== null) n++; }); extra = Math.max(extra, n); }
    const go = () => c.run(() => { E.mergeCells(s, ranges, mode === 'toggle' ? 'center' : mode); c.selectRange(c.range); });
    if (extra > 1 && mode !== 'across') c.openDialog('confirm', { title: 'Merge cells', text: 'Merging cells only keeps the upper-left value and discards the others.', ok: 'Merge', onOk: go }); else go();
  },
  clear: (c, what: 'contents' | 'formats' | 'comments' | 'links' | 'all' = 'contents') => {
    if (c.drawing) { c.removeDrawing(c.drawing); return; }
    const s = c.sheet, g = c.sel.ranges; if (!c.guard()) return;
    c.run(() => { if (what === 'contents') E.clearContents(s, g); else if (what === 'formats') E.clearFormats(s, g); else if (what === 'all') E.clearAll(s, g); else s.wb.transact('Clear', () => { for (const q of g) s.each(E.clipToUsed(s, q), (x, r, k) => { if (what === 'links' ? x.x?.link : x.x?.note || x.x?.thread) E.patchExtra(s, r, k, what === 'links' ? { link: undefined } : { note: undefined, thread: undefined }); }); }); }, true);
  },

  // ---- rows, columns, cells
  insertRows: (c, side?: 'below') => { if (!need(c, 'insertRows')) return; const sp = spans(c, 'row'); c.run(() => c.wb.transact('Insert Rows', () => { for (const [a, b] of [...sp].reverse()) E.insertAxis(c.sheet, 'row', side === 'below' ? b + 1 : a, Math.min(b - a + 1, 100000)); }), true); },
  insertCols: (c, side?: 'right') => { if (!need(c, 'insertCols')) return; const sp = spans(c, 'col'); c.run(() => c.wb.transact('Insert Columns', () => { for (const [a, b] of [...sp].reverse()) E.insertAxis(c.sheet, 'col', side === 'right' ? b + 1 : a, Math.min(b - a + 1, 5000)); }), true); },
  deleteRows: (c) => { if (need(c, 'deleteRows') && c.guard()) { const sp = spans(c, 'row'); c.run(() => { E.deleteAxis(c.sheet, 'row', sp); clampSel(c); }, true); } },
  deleteCols: (c) => { if (need(c, 'deleteCols') && c.guard()) { const sp = spans(c, 'col'); c.run(() => { E.deleteAxis(c.sheet, 'col', sp); clampSel(c); }, true); } },
  /** Ctrl+Shift+Plus: insert copied or blank cells; whole rows/columns directly. */
  insertCells: (c, dir?: 'down' | 'right') => {
    const g = c.range; if (E.isFullRows(g)) { insertCopied(c, 'row') || COMMANDS.insertRows(c); return; } if (E.isFullCols(g)) { insertCopied(c, 'col') || COMMANDS.insertCols(c); return; }
    if (!dir) { c.openDialog('insertCells', { mode: 'insert' }); return; } if (c.guard()) c.run(() => { E.shiftCells(c.sheet, g, dir); }, true);
  },
  deleteCells: (c, dir?: 'up' | 'left') => {
    const g = c.range; if (E.isFullRows(g)) { COMMANDS.deleteRows(c); return; } if (E.isFullCols(g)) { COMMANDS.deleteCols(c); return; }
    if (!dir) { c.openDialog('insertCells', { mode: 'delete' }); return; } if (c.guard()) c.run(() => { E.shiftCells(c.sheet, g, dir); }, true);
  },
  hide: (c, axis: Axis) => { if (need(c, axis === 'row' ? 'formatRows' : 'formatCols')) c.run(() => E.setHidden(c.sheet, axis, spans(c, axis), true)); },
  unhide: (c, axis: Axis) => { if (need(c, axis === 'row' ? 'formatRows' : 'formatCols')) c.run(() => E.setHidden(c.sheet, axis, spans(c, axis).map(([a, b]): [number, number] => (a === b ? [Math.max(0, a - 1), b + 1] : [a, b])), false)); },
  sizeDialog: (c, axis: Axis) => c.openDialog('size', { axis }),
  setSize: (c, { axis, size }: { axis: Axis; size: number }) => { if (need(c, axis === 'row' ? 'formatRows' : 'formatCols')) c.run(() => E.setSize(c.sheet, axis, spans(c, axis), size)); },
  autofit: (c, axis: Axis) => { const v = c.view; if (!v || !need(c, axis === 'row' ? 'formatRows' : 'formatCols')) return; const s = c.sheet, d = c.data; c.run(() => s.wb.transact('AutoFit', () => { if (axis === 'row') for (const g of c.sel.ranges) { const q = E.clipToUsed(s, g); v.autoRowHeight(s, q.r1, q.r2, true); } else for (const g of c.sel.ranges) { const q = E.clipToUsed(s, g); for (let k = q.c1; k <= q.c2; k++) { const w = v.neededWidth(s, k, E.isFullCols(g) ? 0 : q.r1, E.isFullCols(g) ? undefined : q.r2); if (w) E.setSize(s, 'col', [[k, k]], w); } } })); void d; },
  group: (c, axis?: Axis) => { const a = axis ?? (E.isFullCols(c.range) ? 'col' : 'row'); if (need(c, a === 'row' ? 'formatRows' : 'formatCols')) c.run(() => E.groupAxis(c.sheet, a, spans(c, a), 1)); },
  ungroup: (c, axis?: Axis) => { const a = axis ?? (E.isFullCols(c.range) ? 'col' : 'row'); if (need(c, a === 'row' ? 'formatRows' : 'formatCols')) c.run(() => E.groupAxis(c.sheet, a, spans(c, a), -1)); },
  outline: (c, show: boolean) => c.run(() => { for (const axis of ['row', 'col'] as const) { const m = axis === 'row' ? c.sheet.rowInfo : c.sheet.colInfo; if ([...m.values()].some((d) => d.level)) E.showOutlineLevel(c.sheet, axis, show ? 8 : 1); } }),
  deleteBlankRows: (c) => { if (c.guard()) c.run(() => deleteBlankRows(c.sheet, E.clipToUsed(c.sheet, c.range))); },

  // ---- editing
  openCell: (c) => {
    { const { r, c: k } = c.sel.active, p = c.sheet.meta.pivots.find((q) => q.extent && inRange(q.extent, r, k)); if (p && drillDown(c, p, r, k)) return; }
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
    const f = fieldAt(s, r, k); if (!c.canEdit(r, k)) return;
    if (f && /^(singleSelect|multiSelect|user|link)$/.test(f.type ?? '')) { c.openMenu({ type: 'choices', ...p, w, r, c: k }); return; }
    if (f?.type === 'date' || f?.type === 'datetime') { c.openMenu({ type: 'date', ...p, r, c: k }); return; }
    const dv = validationAt(s, r, k); if (dv?.type === 'list') { c.openMenu({ type: 'list', ...p, w, r, c: k, rule: dv }); return; } if (dv?.type === 'date') { c.openMenu({ type: 'date', ...p, r, c: k }); return; }
    c.openMenu({ type: 'pick', ...p, w, r, c: k });
  },
  setCell: (c, { r, c: k, v, text }: { r: number; c: number; v?: any; text?: string }) => { if (c.canEdit(r, k)) c.run(() => { if (text !== undefined) E.setInput(c.sheet, r, k, text); else E.setValue(c.sheet, r, k, v, cellFormat(c.sheet, r, k) ? undefined : undefined); T.afterTableEdit(c.sheet, cellRange(r, k)); }); },
  toggleCheck: (c, p?: Pos) => {
    const s = c.sheet, q = at(c, p); if (!c.guard([cellRange(q.r, q.c)])) return; const on = !(s.value(q.r, q.c) === true), many = c.isSelected(q.r, q.c) && !c.single;
    c.run(() => s.wb.transact('Checkbox', () => { const g = many ? c.sel.ranges.map((x) => E.clipToUsed(s, x)) : [cellRange(q.r, q.c)]; for (const x of g) for (let r = x.r1; r <= x.r2; r++) for (let k = x.c1; k <= x.c2; k++) if ((s.cell(r, k)?.x?.checkbox || fieldAt(s, r, k)?.type === 'checkbox') && !s.isRowHidden(r)) { E.setValue(s, r, k, on); T.afterTableEdit(s, cellRange(r, k)); } }));
  },
  setRating: (c, { n, ...p }) => { const q = at(c, p); if (c.canEdit(q.r, q.c)) c.run(() => c.wb.transact('Rating', () => { E.setValue(c.sheet, q.r, q.c, c.sheet.value(q.r, q.c) === n ? null : n); T.afterTableEdit(c.sheet, cellRange(q.r, q.c)); })); },
  setChoices: (c, { r, c: k, names }: { r: number; c: number; names: string[] }) => { const f = fieldAt(c.sheet, r, k); if (!f || !c.canEdit(r, k)) return; c.run(() => c.wb.transact('Edit', () => { const n = /Select$/.test(f.type!) ? ensureOptions(c.sheet, f, names) : names; E.setValue(c.sheet, r, k, n.length ? n.join(', ') : null); T.afterTableEdit(c.sheet, cellRange(r, k)); })); },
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
  openLinked: (c, { r, c: k, name }) => {
    const f = fieldAt(c.sheet, r, k), t = f?.options?.table ? c.wb.tableByName(f.options.table) : null; if (!t) return; const sh = t.sheet, d = T.dataRange(t);
    for (let i = d.r1; i <= d.r2; i++) if (c.wb && String(sh.value(i, d.c1) ?? '').toLowerCase() === String(name).toLowerCase()) { c.record = { sheet: sh, table: t.id, row: i }; c.notify(); return; }
    c.toast(`"${name}" isn't in ${t.name}.`);
  },
  insertDate: (c) => c.startEdit({ text: today() }), insertTime: (c) => c.startEdit({ text: now() }),
  /** Ctrl+' copies the formula above, Ctrl+Shift+" its value. */
  copyAbove: (c, value: boolean) => { const { r, c: k } = c.sel.active; if (!r) return; const s = c.sheet, x = s.cell(r - 1, k); if (!c.startEdit({ text: value ? (x ? (x.v === null ? '' : String(typeof x.v === 'boolean' ? String(x.v).toUpperCase() : x.v)) : '') : x?.f ? s.wb.formulaText(s, r - 1, k)! : x?.v != null ? String(x.v) : '' })) return; },
  fill: (c, dir: 'down' | 'right' | 'up' | 'left') => { let g = c.range; if (c.single) { if (dir === 'down' && g.r1) g = { ...g, r1: g.r1 - 1 }; else if (dir === 'right' && g.c1) g = { ...g, c1: g.c1 - 1 }; else return; } if (c.guard([g])) c.run(() => fillDir(c.sheet, E.clipToUsed(c.sheet, g), dir), true); },
  flashFill: (c) => { const { r, c: k } = c.sel.active; if (c.guard()) c.run(() => { const n = flashFill(c.sheet, r, k); c.toast(n ? `Flash Fill filled ${n} cell${n > 1 ? 's' : ''}.` : "Flash Fill couldn't see a pattern. Type one or two examples next to your data first.", n ? 'success' : 'info'); }); },
  fillSeries: (c) => c.openDialog('fillSeries'),
  autoSum: (c, fn = 'SUM') => {
    if (!c.guard()) return; const { r, c: k } = c.sel.active;
    if (c.single) { // show the guess in the editor, as Excel does
      const s = c.sheet, num = (a: number, b: number) => a >= 0 && b >= 0 && typeof s.value(a, b) === 'number'; let a = r - 1; while (num(a, k)) a--; let b = k - 1; while (num(r, b)) b--;
      const g = a < r - 1 ? rangeName({ r1: a + 1, c1: k, r2: r - 1, c2: k }) : b < k - 1 ? rangeName({ r1: r, c1: b + 1, r2: r, c2: k - 1 }) : '', text = `=${fn}(${g})`;
      const t = s.tableAt(r, k); if (t?.totals && t.ref.r2 === r) { const m: Record<string, any> = { SUM: 'sum', AVERAGE: 'average', COUNT: 'countNums', MAX: 'max', MIN: 'min' }; c.run(() => T.setTotal(s, t.id, t.columns[k - t.ref.c1].id, m[fn] ?? 'sum')); return; }
      c.startEdit({ text, caret: text.length - 1, mode: 'edit' }); return;
    }
    c.run(() => { const g = E.autoSum(c.sheet, c.range, fn); if (g) c.selectRange(g); });
  },
  insertFunction: (c, name?: string) => { if (name) c.insertFunction(name); else c.openDialog('insertFunction'); },

  // ---- data
  sort: (c, desc: boolean) => {
    if (!need(c, 'sort')) return; const s = c.sheet, { r, c: k } = c.sel.active;
    for (const t of s.meta.tables) if (inRange(t.ref, r, k)) { if (!c.guard([T.dataRange(t)])) return; c.run(() => { if (t.filter) sortFiltered(s, { filter: { ...t.filter, ref: t.ref }, table: t, body: T.dataRange(t) }, k, desc); else sortRange(s, T.dataRange(t), [{ col: k, desc }]); }); return; }
    const f = s.meta.filter; if (f && inRange(f.ref, r, k)) { c.run(() => sortFiltered(s, { filter: f, body: { ...f.ref, r1: f.ref.r1 + 1 } }, k, desc)); return; }
    const one = c.single, g = one ? s.currentRegion(r, k) : E.clipToUsed(s, c.range); if (!c.guard([g])) return;
    c.run(() => { const header = guessHeader(s, g); sortRange(s, header ? { ...g, r1: g.r1 + 1 } : g, [{ col: k, desc }]); });
  },
  sortDialog: (c) => { if (!need(c, 'sort')) return; const s = c.sheet, { r, c: k } = c.sel.active, t = s.tableAt(r, k), g = t ? T.dataRange(t) : c.single ? s.currentRegion(r, k) : E.clipToUsed(s, c.range); const header = t ? false : guessHeader(s, g); if (!t) c.selectRange(g); c.openDialog('sort', { range: g, header, table: t?.id }); },
  toggleFilter: (c) => { if (!need(c, 'filter')) return; c.run(() => { const t = tableOf(c); if (t) T.updateTable(c.sheet, t.id, { filter: t.filter ? null : { ref: t.ref, cols: {} } }); else toggleSheetFilter(c.sheet, c.range); }); },
  clearFilters: (c) => c.run(() => clearAllFilters(c.sheet)), reapplyFilters: (c) => c.run(() => reapplyFilters(c.sheet)),
  textToColumns: (c) => { if (c.range.c1 !== c.range.c2) c.toast('Select one column at a time.'); else c.openDialog('textToColumns'); },
  removeDuplicates: (c) => { const s = c.sheet, { r, c: k } = c.sel.active, t = s.tableAt(r, k), g = t ? T.dataRange(t) : c.single ? s.currentRegion(r, k) : E.clipToUsed(s, c.range); if (!t) c.selectRange(g); c.openDialog('removeDuplicates', { range: g, header: t ? false : guessHeader(s, g), table: t?.id }); },
  validation: (c) => { if (c.guard()) c.openDialog('validation'); }, goalSeek: (c) => c.openDialog('goalSeek'), subtotal: (c) => { const g = c.single ? c.sheet.currentRegion(c.sel.active.r, c.sel.active.c) : c.data; c.selectRange(g); c.openDialog('subtotal', { range: g }); },
  refresh: (c) => c.run(() => { const x = refreshPivots(c.wb); c.toast(x.errors.length ? x.errors[0].message : x.refreshed ? `Refreshed ${x.refreshed} PivotTable${x.refreshed > 1 ? 's' : ''}.` : 'There is nothing to refresh.', x.errors.length ? 'error' : 'info'); }),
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
  insertChart: (c, type?: ChartType) => insertChart(c, type), insertPivot: (c) => { const t = tableOf(c), g = c.single ? c.sheet.currentRegion(c.sel.active.r, c.sel.active.c) : c.data; c.openDialog('pivot', { source: t ? t.name : absRef(c.sheet, g) }); },
  insertSparkline: (c, type = 'line') => c.openDialog('sparkline', { kind: type, data: c.single ? '' : rangeName(c.data) }),
  insertLink: (c) => { if (c.guard([cellRange(c.sel.active.r, c.sel.active.c)])) c.openDialog('link'); },
  comment: (c) => { if (!c.readOnly) c.openPanel('comments', { focus: { ...c.sel.active } }); }, comments: (c) => c.togglePanel('comments'),
  note: (c) => { if (c.guard([cellRange(c.sel.active.r, c.sel.active.c)])) c.openDialog('note', { ...c.sel.active }); },
  insertCheckbox: (c) => { if (!c.guard()) return; const s = c.sheet, on = !!s.cell(c.sel.active.r, c.sel.active.c)?.x?.checkbox; c.run(() => s.wb.transact('Checkbox', () => { for (const g of c.sel.ranges.map((x) => E.clipToUsed(s, x))) for (let r = g.r1; r <= g.r2; r++) for (let k = g.c1; k <= g.c2; k++) { const v = s.value(r, k); if (!on && typeof v !== 'boolean' && !s.cell(r, k)?.f) E.setValue(s, r, k, false); E.patchExtra(s, r, k, { checkbox: on ? undefined : true }); } })); },
  insertImage: async (c) => { if (!need(c, 'objects')) return; const f = await c.pickFiles('image/*'); for (const x of f) await placeImage(c, x, c.sel.active); c.focus(); },
  placeImage: (c, { file, r, c: k }) => { void placeImage(c, file, { r, c: k }); },
  insertShape: (c, shape: Extract<Drawing, { kind: 'shape' }>['shape'] = 'rect') => { if (!need(c, 'objects')) return; const line = shape === 'line' || shape === 'arrow'; c.addDrawing({ id: uid(), kind: 'shape', shape, anchor: spot(c, line ? 160 : 180, line ? 60 : 100), name: name(c, shape === 'text' ? 'Text Box' : 'Shape'), ...(shape === 'text' ? { text: 'Text', fill: '#ffffff', stroke: '#b9c0c6' } : line ? { stroke: '#117a55', strokeWidth: 2 } : { fill: '#cfe8dc', stroke: '#117a55', strokeWidth: 1.5, text: '' }) }); },
  symbol: (c) => c.openDialog('symbol'),

  // ---- objects
  drawingOrder: (c, front: boolean) => { const id = c.drawing; if (id) c.run(() => c.wb.transact('Order', () => { const l = c.sheet.meta.drawings, d = l.find((x) => x.id === id)!, o = l.filter((x) => x !== d); c.wb.setMeta(c.sheet, 'drawings', front ? [...o, d] : [d, ...o]); })); c.drawing = id; c.notify(); },
  duplicateDrawing: (c) => { copyDrawing(c, true); pasteDrawing(c); }, editChart: (c, id = c.drawing) => { if (id) { c.drawing = id; c.openPanel('chart', { id }); } },

  // ---- tables and databases
  createTable: (c, { range, header, fields }: { range: Range; header: boolean; fields?: any }) => c.run(() => { const t = T.createTable(c.sheet, range, { header, fields }); c.selectCell(t.ref.r1, t.ref.c1, false); }),
  tableStyle: (c, style: string | undefined) => { const t = tableOf(c); if (t) c.run(() => T.updateTable(c.sheet, t.id, { style })); }, tableOption: (c, p: Partial<Table>) => { const t = tableOf(c); if (t) c.run(() => T.updateTable(c.sheet, t.id, p)); },
  totalsRow: (c) => { const t = tableOf(c); if (t && c.guard([t.ref])) c.run(() => T.setTotalsRow(c.sheet, t.id, !t.totals)); }, setTotal: (c, { table, col, fn }) => c.run(() => T.setTotal(c.sheet, table, col, fn)),
  convertToRange: (c) => { const t = tableOf(c); if (t) c.openDialog('confirm', { title: 'Convert to range', text: 'Convert the table to a normal range? Field types, views and structured references are removed.', ok: 'Convert', onOk: () => c.run(() => { c.viewOf.delete(c.sheet.id); T.removeTable(c.sheet, t.id); }) }); },
  resizeTable: (c, { id, ref }) => { if (c.guard([ref])) c.run(() => T.resizeTable(c.sheet, id, ref)); }, renameTable: (c, { id, name: n }) => c.run(() => T.renameTable(c.sheet, id, n)),
  addRecord: (c, { table, values, row, open }: { table?: string; values?: any; row?: number; open?: boolean } = {}) => {
    const t = tableOf(c, table); if (!t || c.readOnly || !need(c, 'insertRows')) return; let r = -1; c.run(() => { r = T.addRecord(c.sheet, t.id, values ?? {}, row); c.lastRecord = r; if (!viewOf(c)) c.selectCell(r, t.ref.c1); }); if (open && r >= 0) { c.record = { sheet: c.sheet, table: t.id, row: r }; c.notify(); }
  },
  deleteRecords: (c, { table, rows }: { table?: string; rows?: number[] } = {}) => { const t = tableOf(c, table); if (!t || !c.guard([t.ref]) || !need(c, 'deleteRows')) return; const d = T.dataRange(t), rs = rows ?? c.sel.ranges.flatMap((g) => { const o: number[] = []; for (let r = Math.max(g.r1, d.r1); r <= Math.min(g.r2, d.r2); r++) o.push(r); return o; }); if (rs.length) c.run(() => { T.deleteRecords(c.sheet, t.id, [...new Set(rs)]); c.record = null; }); },
  duplicateRecord: (c, { table, row }: { table: string; row: number }) => { const t = tableOf(c, table); if (!t || c.readOnly) return; c.run(() => c.wb.transact('Duplicate Record', () => { const s = c.sheet; const n = T.addRecord(s, t.id, {}, row + 1); t.columns.forEach((k, i) => { if (isReadOnlyField(k.type) || k.formula) return; const x = s.cell(row, t.ref.c1 + i); if (x && !x.f) c.wb.putCell(s, n, t.ref.c1 + i, { v: x.v, s: x.s, x: x.x && { ...x.x, thread: undefined } }); }); c.lastRecord = n; })); },
  addField: (c, o: { table?: string; at?: number; x?: number; y?: number } = {}) => { const t = tableOf(c, o.table); if (t && !c.readOnly) c.openDialog('field', { table: t.id, at: o.at }); },
  editField: (c, o: { table?: string; col?: string } = {}) => { const t = tableOf(c, o.table); if (t && !c.readOnly) c.openDialog('field', { table: t.id, col: o.col ?? t.columns[c.sel.active.c - t.ref.c1]?.id }); },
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
  addSheet: (c) => { if (!structure(c)) return; c.run(() => { const s = c.wb.addSheet(undefined, c.wb.sheets.indexOf(c.sheet) + 1); c.activate(s); }); }, deleteSheet: (c, id?: number) => { if (!structure(c)) return; const s = id === undefined ? c.sheet : c.wb.sheetById(id)!, go = () => c.run(() => c.wb.removeSheet(s)); if (s.usedRange()) c.openDialog('confirm', { title: 'Delete sheet', text: `Delete "${s.name}"? You can bring it back with Undo.`, ok: 'Delete', danger: true, onOk: go }); else go(); },
  renameSheet: (c, { id, name: n }: { id: number; name: string }) => { if (structure(c)) c.run(() => c.wb.renameSheet(c.wb.sheetById(id)!, n)); }, duplicateSheet: (c, id?: number) => { if (structure(c)) c.run(() => { const s = duplicateSheet(id === undefined ? c.sheet : c.wb.sheetById(id)!); c.activate(s); }); },
  moveSheet: (c, { id, to }: { id: number; to: number }) => { if (structure(c)) c.run(() => c.wb.moveSheet(c.wb.sheets.findIndex((s) => s.id === id), to)); }, tabColor: (c, { id, color }: { id: number; color?: string }) => c.run(() => c.wb.setMeta(c.wb.sheetById(id)!, 'tabColor', color)),
  hideSheet: (c, id: number) => { if (!structure(c)) return; if (c.wb.sheets.filter((s) => !s.meta.hidden).length < 2) { c.toast('A workbook must contain at least one visible sheet.', 'error'); return; } c.run(() => c.wb.setMeta(c.wb.sheetById(id)!, 'hidden', true)); }, unhideSheet: (c, id?: number) => { if (id === undefined) c.openDialog('unhideSheet'); else c.run(() => { const s = c.wb.sheetById(id)!; c.wb.setMeta(s, 'hidden', undefined); c.activate(s); }); },

  // ---- view
  freeze: (c, how: 'panes' | 'row' | 'col' | 'none') => { const { r, c: k } = c.sel.active; c.run(() => { E.setFreeze(c.sheet, how === 'panes' ? r : how === 'row' ? 1 : 0, how === 'panes' ? k : how === 'col' ? 1 : 0); c.view?.scrollTo(0, 0); }); },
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
const today = () => { const d = new Date(); return `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()}`; }, now = () => { const d = new Date(), h = d.getHours() % 12 || 12; return `${h}:${p2(d.getMinutes())} ${d.getHours() < 12 ? 'AM' : 'PM'}`; };
void dateToSerial; void splitMulti; void sameRange; void colName;
/** Header guess: the first row is text and differs in kind or style from the rows below. */
export function guessHeader(s: Sheet, g: Range, dflt = false): boolean {
  if (g.r1 === g.r2) return false; let text = 0, n = 0, diff = false;
  for (let c = g.c1; c <= Math.min(g.c2, g.c1 + 50); c++) { const a = s.value(g.r1, c), b = s.value(g.r1 + 1, c); if (a === null) continue; n++; if (typeof a === 'string') text++; else return false; if (b !== null && typeof b !== 'string') diff = true; if (!!s.style(g.r1, c).bold !== !!s.style(g.r1 + 1, c).bold || s.style(g.r1, c).bg !== s.style(g.r1 + 1, c).bg) diff = true; }
  return n > 0 && text === n && (diff || dflt || distinctFirst(s, g));
}
function distinctFirst(s: Sheet, g: Range) { // all-text data: treat as a header when no header text repeats below
  for (let c = g.c1; c <= g.c2; c++) { const h = s.value(g.r1, c); for (let r = g.r1 + 1; r <= Math.min(g.r2, g.r1 + 200); r++) if (s.value(r, c) === h && h !== null) return false; } return g.c2 > g.c1 && g.r2 - g.r1 > 2;
}
function insertCopied(c: Controller, axis: Axis): boolean {
  const k = c.clip; if (!k || !k.ranges.every((g) => (axis === 'row' ? E.isFullRows(g) : E.isFullCols(g)))) return false; if (!need(c, axis === 'row' ? 'insertRows' : 'insertCols')) return true;
  const g = c.range, n = axis === 'row' ? k.rows.length : k.cols.length, p = axis === 'row' ? g.r1 : g.c1;
  c.run(() => c.wb.transact('Insert Copied Cells', () => { E.insertAxis(c.sheet, axis, p, n); if (k.cut) { const src = k.ranges[0], sh = k.sheet === c.sheet && (axis === 'row' ? src.r1 >= p : src.c1 >= p) ? n : 0, q = axis === 'row' ? { ...src, r1: src.r1 + sh, r2: src.r2 + sh, c2: Math.max(0, k.sheet.colCount - 1) } : { ...src, c1: src.c1 + sh, c2: src.c2 + sh, r2: Math.max(0, k.sheet.rowCount - 1) }; E.moveRange(k.sheet, q, c.sheet, axis === 'row' ? p : 0, axis === 'row' ? 0 : p); E.deleteAxis(k.sheet, axis, [axis === 'row' ? [q.r1, q.r2] : [q.c1, q.c2]]); c.clip = null; } else pasteClip(c.sheet, axis === 'row' ? cellRange(p, 0) : cellRange(0, p), k); }));
  return true;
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
function insertChart(c: Controller, type?: ChartType) {
  if (!need(c, 'objects')) return; const s = c.sheet, { r, c: k } = c.sel.active, t = s.tableAt(r, k), g = c.single ? (t ? t.ref : s.currentRegion(r, k)) : c.data;
  let spec: ChartSpec; try { spec = recommendChart(c.wb, s, g, type ? { type } : {}); } catch (e) { c.toast(e instanceof Error ? e.message : 'Select the data for the chart first.', 'error'); return; }
  c.addDrawing({ id: uid(), kind: 'chart', chart: spec, anchor: spot(c, 520, 320, g), name: name(c, 'Chart') });
}
async function placeImage(c: Controller, f: File, p: Pos) {
  try { const a: Attachment = await c.toAttachment(f), w0 = a.width ?? 240, h0 = a.height ?? 180, k = Math.min(1, 480 / w0, 360 / h0); c.addDrawing({ id: uid(), kind: 'image', src: a.url, alt: f.name, anchor: { r: p.r, c: p.c, dx: 4, dy: 4, w: Math.max(16, w0 * k), h: Math.max(16, h0 * k) }, name: name(c, 'Picture') }); } catch (e) { c.toast(e instanceof Error ? e.message : 'That image could not be read.', 'error'); }
}
let drawClip: Drawing | null = null;
export function copyDrawing(c: Controller, quiet = false) { const d = c.sheet.meta.drawings.find((x) => x.id === c.drawing); if (d) { drawClip = d; c.clip = null; if (!quiet) void navigator.clipboard?.writeText('').catch(() => {}); c.notify(); } }
export function pasteDrawing(c: Controller): boolean { const d = drawClip; if (!d || !need(c, 'objects')) return false; const { anchor: a } = d; c.addDrawing({ ...d, id: uid(), anchor: { ...a, dx: a.dx + 16, dy: a.dy + 16 } }); drawClip = { ...d, anchor: { ...a, dx: a.dx + 16, dy: a.dy + 16 } }; return true; }
export const clearDrawClip = () => { drawClip = null; };
export const hasDrawClip = () => !!drawClip;
/** Double-clicking a pivot value lists the records behind it on a new sheet. */
export function drillDown(c: Controller, p: Pivot, r: number, k: number): boolean { const d = pivotDetails(c.wb, c.sheet, p, r, k); if (!d || !d.rows.length) return false; c.run(() => c.wb.transact('Show Details', () => { const n = c.wb.addSheet(undefined, c.wb.sheets.indexOf(c.sheet)), { source: s, rows } = d; s.headers.forEach((h, i) => c.wb.putCell(n, 0, i, { v: h, s: c.wb.styles.intern({ bold: true }) })); rows.slice(0, 50000).forEach((row, i) => s.headers.forEach((_, j) => { const x = s.sheet.cell(row, s.body.c1 + j); if (x && x.v !== null) c.wb.putCell(n, i + 1, j, { v: x.v, s: s.sheet.styleId(row, s.body.c1 + j) }); })); c.activate(n); })); return true; }
