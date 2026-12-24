import { cellImage, imageHost } from './grid/cellImage.js';
import type { Skin, ThemeChoice } from '../core/themes.js';
import type { Palette } from '../core/tables.js';
import type { SheetCsvOptions } from '../core/io/csv.js';
import { cellRange, colName, contains, inRange, intersects, MAX_COLS, MAX_ROWS, normRange, parseRange, quoteSheet, rangeName, sameRange, shiftRange, type Axis, type Range } from '../core/address.js';
import type { Collab } from '../core/collab.js';
import type { StoreSession } from '../core/store.js';
import { clipFromHtml, clipToHtml, clipToText, copy as copyClip, parseTsv, paste as pasteClip, pasteArea, pasteText, type Clip, type PasteOptions } from '../core/clipboard.js';
import { CfEngine } from '../core/cf.js';
import { cellFormat, displayText, editText, fieldAt } from '../core/display.js';
import * as E from '../core/edit.js';
import { isError } from '../core/errors.js';
import { isReadOnlyField } from '../core/fields.js';
import { autoFill, type FillMode } from '../core/fill.js';
import { pivotCaption, savePivot } from '../core/pivot.js';
import { walkAst, type Formula } from '../core/formula/formula.js';
import { FormulaSyntaxError } from '../core/formula/parser.js';
import { getFunction } from '../core/formula/registry.js';
import type { Attachment, Cell, Drawing, Table, Validation } from '../core/model.js';
import { parseInput } from '../core/parseInput.js';
import type { Sheet } from '../core/sheet.js';
import type { StylePatch } from '../core/style.js';
import { setSlicer } from '../core/slicer.js';
import { dataRange } from '../core/tables.js';
import { checkValidation } from '../core/validation.js';
import { sortedTo, uid, type Op, type Place, type Sorted, type Workbook } from '../core/workbook.js';
import type { GridView } from './grid/view.js';

export interface Pos { r: number; c: number }
export interface Selection { ranges: Range[]; active: Pos; /** Fixed corner of the last range. */ anchor: Pos }
export interface EditState {
  sheet: Sheet; r: number; c: number; text: string; caret: number; selEnd: number;
  /** `enter`: arrows commit; `edit`: arrows move the caret (F2). */
  mode: 'enter' | 'edit'; where: 'cell' | 'bar'; original: string;
  /** Text range of the reference being pointed at with mouse or arrows. */
  point?: { from: number; to: number; sheet: Sheet; anchor: Pos; focus: Pos };
  /** Entry that AutoComplete filled in, spelled as in the column. */
  auto?: string;
}
export type DialogState = { type: string; [k: string]: any };
export type PanelState = { type: string; [k: string]: any } | null;
export interface MenuState { x: number; y: number; type: string; [k: string]: any }
export interface Toast { id: string; text: string; kind: 'info' | 'error' | 'success'; action?: { label: string; run: () => void } }
export interface RemoteCursor { id: string; name: string; color: string; sheet: string; ranges: Range[] }

export interface ControllerOptions {
  readOnly?: boolean;
  /** Only the cells are shown, inside another page. */
  cells?: boolean; headings?: boolean; /** The columns are the app's own. */ fixedColumns?: boolean;
  /** Store an uploaded file and return where it can be fetched. Defaults to an in-memory data URL. */
  uploadFile?: (file: File) => Promise<{ url: string; thumbnail?: string } | string>;
  maxFileSize?: number;
  /** Pictures that `IMAGE` formulas load from other sites. By default each site is loaded once the user asks for it. */
  cellImages?: boolean | ((url: string) => boolean);
  /** New entries under a list take over its format, its formulas and its totals. On by default. */
  extendLists?: boolean;
  onButton?: (e: { sheet: Sheet; table: Table; row: number; column: string }) => void;
  onError?: (message: string) => void;
  /** Ctrl+S. */
  onSave?: () => void;
  /** File › Open replaced the workbook. */
  onOpen?: (wb: Workbook, name: string) => void; /** Why no file can be opened here, if so. */ openBlocked?: string;
  printTitle?: string; csv?: SheetCsvOptions;
}
const REF_BEFORE = /(^=|[-+*/^&=<>,;(:{@\s!])$/;
const REF = "(?:(?:'(?:[^']|'')+'|[\\w.]+)!)?\\$?[A-Za-z]{1,3}\\$?\\d{1,7}(?::\\$?[A-Za-z]{1,3}\\$?\\d{1,7})?";
/** An unchanged entry still changes the cell when its format was switched to or from text. */
const rereads = (s: Sheet, r: number, c: number, text: string): boolean => { const x = s.cell(r, c); return !!x && !x.f && text !== '' && (cellFormat(s, r, c) === '@' ? typeof x.v === 'number' : typeof x.v === 'string' && text !== editText(s, r, c)); };
const A_REF = new RegExp(`^(?:${REF}|\\$?[A-Za-z]{1,3}:\\$?[A-Za-z]{1,3}|\\$?\\d{1,7}:\\$?\\d{1,7}|\\w+\\[[^\\]]*\\])$`), REF_END = new RegExp(`${REF}$`);

/** What a spreadsheet of this page last put on the clipboard. */
let written: { text: string; html: string } | null = null;
/** All interactive state of one spreadsheet instance: selection, editing, clipboard, dialogs. UI components subscribe to it. */
const GRIDS = new WeakMap<Workbook, Controller[]>();
export class Controller {
  sheet: Sheet;
  sel: Selection = { ranges: [cellRange(0, 0)], active: { r: 0, c: 0 }, anchor: { r: 0, c: 0 } };
  edit: EditState | null = null;
  /** Columns that a copied record leaves empty, for bound rows. */ uniqueColumns?: () => string[];
  clip: Clip | null = null;
  dialog: DialogState | null = null;
  panel: PanelState = null;
  menu: MenuState | null = null;
  toasts: Toast[] = [];
  drawing: string | null = null;
  /** Whether the grid has keyboard focus. */
  focused = false;
  painter: { clip: Clip; sticky: boolean } | null = null;
  lastPaste: { range: Range; target: Range; sheet: Sheet; clip: Clip | null } | null = null;
  lastFill: { src: Range; dst: Range; sheet: Sheet } | null = null;
  /** Arrow tracing overlay. */
  traces: { from: { sheet: Sheet; g: Range }; to: { sheet: Sheet; g: Range } }[] = [];
  extend: 'off' | 'extend' | 'add' = 'off';
  endMode = false;
  cursors: RemoteCursor[] = []; collab: Collab | null = null; store: StoreSession | null = null;
  /** Table views chosen per sheet: null shows the spreadsheet grid. */
  viewOf = new Map<number, { table: string; view: string } | null>();
  viewer: { files: Attachment[]; index: number } | null = null;
  /** Text in the search box of the active record view. */
  viewSearch = '';
  /** Sheet row of the record added last. */ lastRecord = -1;
  recalcMs = 0;
  /** Used for downloads. */
  fileName = '';
  /** Chrome state. */
  ui = { tab: 'Home', ribbon: true, bar: true, /** Show the field list beside a PivotTable that is selected. */ fields: true, /** Record views start with the ribbon collapsed. */ viewRibbon: false };
  get ribbonOpen() { return this.viewOf.get(this.sheet.id) ? this.ui.viewRibbon : this.ui.ribbon; }
  set ribbonOpen(on: boolean) { this.ui = this.viewOf.get(this.sheet.id) ? { ...this.ui, viewRibbon: on } : { ...this.ui, ribbon: on }; }
  view: GridView | null = null;
  input: HTMLTextAreaElement | null = null;
  bar: HTMLTextAreaElement | null = null;
  root: HTMLElement | null = null;
  lastCommand: (() => void) | null = null;
  tick = 0;
  /** Why the start document could not be opened. */ failed = '';
  private open: { sheet: Sheet; table: string; at: Place; id: number } | null = null; private opened = 0;
  /** The record shown in the record dialog. It stays the same record when rows are inserted, deleted or sorted. */
  get record(): { sheet: Sheet; table: string; row: number; id: number; at: Place } | null { const o = this.open; return !o || o.at.gone ? null : { sheet: o.sheet, table: o.table, row: o.at.r, id: o.id, at: o.at }; }
  set record(v: { sheet: Sheet; table: string; row: number } | null) { this.open?.at.release(); this.open = v && { sheet: v.sheet, table: v.table, at: this.wb.place(v.sheet, v.row, v.sheet.meta.tables.find((t) => t.id === v.table)?.ref.c1 ?? 0), id: ++this.opened }; }

  private cfs = new WeakMap<Sheet, CfEngine>();
  private scrolls = new Map<number, { x: number; y: number; sel: Selection }>();
  private listeners = new Set<() => void>();
  private off: () => void;
  private tabStart: number | null = null;
  /** Where the cursor would be without merged cells: moving through one returns to the same column or row. */ private lane: Pos | null = null;
  /** Id of a cut that was pasted; its text on the system clipboard is used up. */ private spent = '';
  /** The copied range still has its marching outline: no cell was changed since. */ private clipLive = false;
  get ants(): Clip | null { return this.clipLive ? this.clip : null; }

  constructor(readonly wb: Workbook, public options: ControllerOptions = {}) {
    this.sheet = wb.sheets.find((s) => !s.meta.hidden) ?? wb.sheets[0];
    this.sel = this.home();
    const l = GRIDS.get(wb) ?? []; GRIDS.set(wb, l); l.push(this); this.lead();
    wb.checks.add(this.protect); const off = wb.on('change', (e) => {
      if (e.source === 'remote') for (const o of e.ops) if (o.t === 'splice' && o.sheet === this.sheet.id) this.follow(o.axis, o.at, o.n); else if (o.t === 'cells' && o.sorted && o.sheet === this.sheet.id) this.followSort(o.sorted);
      if (this.clip && !this.pasting && (e.source === 'user' || e.source === 'remote')) {
        if (e.ops.some((o) => o.t === 'splice' || o.t === 'delSheet')) this.clip = null; // positions changed
        else if (e.source === 'user' && this.clipLive && e.ops.some((o) => o.t === 'cells' && !o.auto && o.ch.some(([, , x, y]) => (x?.v ?? null) !== (y?.v ?? null) || x?.f !== y?.f))) { this.clipLive = false; if (this.clip.cut) this.clip = null; }
      }
      if (!wb.sheets.includes(this.sheet) || (this.sheet.meta.hidden && wb.sheets.some((s) => !s.meta.hidden))) { this.sheet = wb.sheets.find((s) => !s.meta.hidden) ?? wb.sheets[0]; this.edit = null; this.sel = this.home(); this.scrolls.clear(); this.view?.scrollTo(0, 0); }
      if (this.drawing && !this.sheet.meta.drawings.some((d) => d.id === this.drawing)) this.drawing = null;
      this.notify();
    }); this.off = () => { off(); wb.checks.delete(this.protect); };
  }
  private home(): Selection { return { ranges: [this.sheet.mergeAt(0, 0) ?? cellRange(0, 0)], active: { r: 0, c: 0 }, anchor: { r: 0, c: 0 } }; }
  /** Keep the selection and an open editor on the same content when someone else inserts or deletes lines. */
  private follow(axis: Axis, at: number, n: number) {
    const mv = (p: Pos): Pos => { const i = axis === 'row' ? p.r : p.c, k = n > 0 ? (i >= at ? i + n : i) : i < at ? i : Math.max(at, i + n); return axis === 'row' ? { r: k, c: p.c } : { r: p.r, c: k }; };
    const active = mv(this.sel.active), ranges = this.sel.ranges.map((g) => shiftRange(g, axis, at, n) ?? cellRange(active.r, active.c));
    this.sel = { ...this.sel, ranges: ranges.some((g) => inRange(g, active.r, active.c)) ? ranges : [cellRange(active.r, active.c)], active, anchor: mv(this.sel.anchor) };
    if (this.edit && this.edit.sheet === this.sheet) { const i = axis === 'row' ? this.edit.r : this.edit.c; if (n < 0 && i >= at && i < at - n) { this.edit = null; this.toast(`The ${axis} you were typing in was deleted.`); } else this.edit = { ...this.edit, ...mv(this.edit) }; } this.clip = null;
  }
  /** An open editor stays with its cell when someone else sorts; one selected cell does too. */
  private followSort(p: Sorted) {
    const to = sortedTo(p), mv = (q: Pos): Pos => { const [i, k] = p.axis === 'row' ? [q.r, q.c] : [q.c, q.r]; return k < p.lo || k > p.hi ? q : p.axis === 'row' ? { r: to(i), c: q.c } : { r: q.r, c: to(i) }; };
    if (this.edit && this.edit.sheet === this.sheet) this.edit = { ...this.edit, ...mv(this.edit) }; if (this.single) { const a = mv(this.sel.active); this.sel = { ranges: [cellRange(a.r, a.c)], active: a, anchor: a }; } this.clip = null;
  }
/** Several grids can show one workbook: undo restores the selection in the one used last. */
  private lead() {
    const wb = this.wb; if (wb.captureState === this.capture) return; wb.captureState = this.capture;
    wb.restoreState = (s) => {
      const st = s as { sheet: number; sel: Selection } | undefined, sh = st && wb.sheetById(st.sheet);
      if (st && sh) { if (sh !== this.sheet) this.activate(sh); this.sel = st.sel; this.reveal(this.sel.active); }
    };
  }
  private capture = () => ({ sheet: this.sheet.id, sel: this.sel });
  dispose() { this.off(); const wb = this.wb, l = GRIDS.get(wb)!; if (l.includes(this)) l.splice(l.indexOf(this), 1); if (wb.captureState === this.capture) { wb.captureState = wb.restoreState = undefined; l[l.length - 1]?.lead(); } this.listeners.clear(); }
  subscribe = (f: () => void) => { this.listeners.add(f); return () => { this.listeners.delete(f); }; };
  /** Re-render UI and repaint the grid. */
  notify() { if (this.within) return; this.tick++; this.view?.invalidate(); for (const f of [...this.listeners]) f(); }
  cf(s: Sheet = this.sheet) { let e = this.cfs.get(s); if (!e) this.cfs.set(s, (e = new CfEngine(s))); return e; }
  get readOnly() { return !!this.options.readOnly; }

  // ---- feedback ----------------------------------------------------------------------------------------------
  toast(text: string, kind: Toast['kind'] = 'info', action?: Toast['action']) {
    if (kind === 'error') this.refused = true;
    const t: Toast = { id: uid(), text, kind, action };
    this.toasts = [...this.toasts.slice(-2), t]; this.notify();
    setTimeout(() => { this.toasts = this.toasts.filter((x) => x !== t); this.notify(); }, kind === 'error' ? 6000 : 4000);
  }
  /** Run a mutation, turning engine errors into messages. */
  run(fn: () => void, repeatable = false): boolean {
    this.lead(); const was = this.wb.version, outer = this.acting; try { const a = performance.now(); this.acting = true; try { fn(); } finally { this.acting = outer; } this.recalcMs = performance.now() - a; if (repeatable) this.lastCommand = fn; else if (this.wb.version !== was) this.lastCommand = null; this.notify(); return true; }
    catch (e) {
      if (e instanceof E.EditError || e instanceof FormulaSyntaxError || (e instanceof Error && !(e instanceof TypeError) && !(e instanceof ReferenceError))) { this.options.onError?.(e.message); this.toast(e.message, 'error'); return false; }
      throw e;
    }
  }
  private acting = false;
  /** What a protected sheet or a read-only spreadsheet keeps commands from changing besides the cells. Changes made in code are free. */
  private protect = (ops: readonly Op[]) => {
    if (!this.acting) return; const no = () => { throw new E.EditError('This sheet is protected. Unprotect it on the Review tab to make changes.'); };
    if (this.readOnly && ops.some((o) => o.t !== 'dims' && !(o.t === 'meta' && /^(zoom|freeze|gridlines|headings|showFormulas|showZeros)$/.test(o.k)))) throw new E.EditError('This spreadsheet is read-only.');
    const lifted = new Set(ops.flatMap((o) => (o.t === 'meta' && o.k === 'protection' ? [o.sheet] : [])));
    for (const o of ops) {
      if (o.t !== 'meta' || o.auto || lifted.has(o.sheet)) continue; const p = this.wb.sheetById(o.sheet)?.meta.protection; if (!p) continue; const may = (k: keyof NonNullable<typeof p.allow>) => { if (!p.allow?.[k]) no(); }, js = JSON.stringify, filter = (a: any, b: any) => { if (js(a?.cols) !== js(b?.cols) || !a !== !b) may('filter'); else if (js(a?.sort) !== js(b?.sort)) may('sort'); };
      if (o.k === 'drawings') may('objects'); else if (o.k === 'pivots') may('pivot'); else if (o.k === 'filter') filter(o.a, o.b);
      else if (o.k === 'tables') { const a = (o.a ?? []) as Table[], b = (o.b ?? []) as Table[]; if (a.length !== b.length) no(); for (const t of b) { const w = a.find((x) => x.id === t.id); if (!w) { no(); return; } filter(w.filter, t.filter); const look = (x: Table) => js([x.name, x.style, x.banded, x.firstCol, x.lastCol, x.bandedCols, x.header, x.totals, x.columns.map((c) => [c.name, c.type, c.formula, c.total])]); if (look(w) !== look(t) && !(w.columns.length !== t.columns.length && (p.allow?.insertCols || p.allow?.deleteCols))) no(); } }
    }
  };
  /** Check read-only mode and sheet protection before changing ranges. */
  guard(ranges: Range[] = this.sel.ranges, sheet = this.sheet): boolean {
    if (this.readOnly) { this.toast('This spreadsheet is read-only.'); return false; }
    if (E.isLocked(sheet, ranges)) { this.toast('This sheet is protected. Unprotect it on the Review tab to make changes.', 'error'); return false; }
    return true;
  }
  allowed(what: string): boolean {
    if (this.readOnly) { this.toast('This spreadsheet is read-only.'); return false; }
    const p = this.sheet.meta.protection;
    if (p && !(p.allow as any)?.[what]) { this.toast('This sheet is protected. Unprotect it on the Review tab to make changes.', 'error'); return false; }
    return true;
  }
  openDialog(type: string, props: Record<string, unknown> = {}) { this.dialog = { ...props, type }; this.menu = null; this.notify(); }
  closeDialog() { this.dialog = null; this.notify(); this.focus(); }
  openPanel(type: string, props: Record<string, unknown> = {}) { this.panel = { ...props, type }; this.menu = null; this.notify(); }
  togglePanel(type: string, props: Record<string, unknown> = {}) { if (this.panel?.type === type) { this.panel = null; this.notify(); this.focus(); } else this.openPanel(type, props); }
  openMenu(m: MenuState) { this.menu = m; this.notify(); }
  closeMenu() { if (this.menu) { this.menu = null; this.notify(); } }
  private away = false;
  /** The user went on elsewhere on the page: keep what was typed. A formula that isn't complete stays open. */
  leave() {
    const e = this.edit; if (!e) return; if (e.text.length > 1 && e.text[0] === '=') try { this.wb.compile(e.text.slice(1), e.r, e.c); } catch { return; }
    this.away = true; try { this.commit(); } finally { this.away = false; }
  }
  focus() { if (this.away) return; const t = this.edit?.where === 'bar' ? this.bar : this.input; t?.focus({ preventScroll: true }); }

  // ---- sheets ------------------------------------------------------------------------------------------------
  activate(s: Sheet) {
    if (s === this.sheet) return;
    if (this.edit && this.edit.text[0] === '=' && this.canPoint()) { this.saveScroll(); this.sheet = s; this.loadScroll(); this.notify(); return; }
    if (this.edit && !this.commit()) return;
    this.saveScroll(); this.sheet = s; this.loadScroll(); this.drawing = null; this.traces = []; this.leaveGroup(); this.notify();
  }
  private saveScroll() { if (this.view) this.scrolls.set(this.sheet.id, { x: this.view.scrollX, y: this.view.scrollY, sel: this.sel }); }
  private loadScroll() {
    const m = this.scrolls.get(this.sheet.id);
    this.sel = m?.sel ?? this.home();
    this.view?.scrollTo(m?.x ?? 0, m?.y ?? 0);
  }
  nextSheet(d: 1 | -1) { const v = this.wb.sheets.filter((s) => !s.meta.hidden), i = v.indexOf(this.sheet) + d; if (v[i]) this.activate(v[i]); }

  // ---- only the cells, inside another page ----
  get cells() { return !!this.options.cells; }
  /** A theme shown for a moment, while the pointer is on it in a list; `null` is no theme. */ preview: ThemeChoice | null | undefined;
  /** Look in effect, and the colours that `theme:4` and the like stand for on screen. */ look: { name: string; skin: Skin | null; /** Themes to choose from. */ list: ThemeChoice[]; dark: boolean } = { name: '', skin: null, list: [], dark: false };
  private pal: Palette | undefined; get palette(): Palette | undefined { return this.pal ?? this.wb.meta.theme; } set palette(p: Palette | undefined) { this.pal = p; }
  get canAddColumns() { return !this.options.fixedColumns; }
  /** The user has been in the cells. */ touched = false;
  /** In use: the cells, or something that belongs to them, have the keyboard. */
  get busy() { return this.focused || !!this.edit || !!this.menu || !!this.dialog || !!this.painter; }
  private more = new WeakMap<Sheet, Pos>(); private used: { s: Sheet; v: number; at: Pos } | null = null;
  /** Last row and column with content, or that the user asked for. */
  private content(): Pos {
    const s = this.sheet; if (this.used?.s !== s || this.used.v !== this.wb.version) {
      const u = s.usedRange(), at = u ? { r: u.r2, c: u.c2 } : { r: 4, c: 3 }; for (const g of [...s.meta.tables.map((t) => t.ref), ...s.meta.merges]) { at.r = Math.max(at.r, g.r2); at.c = Math.max(at.c, g.c2); } for (const p of s.meta.sparklines) { at.r = Math.max(at.r, p.r); at.c = Math.max(at.c, p.c); }
      this.used = { s, v: this.wb.version, at };
    }
    const m = this.more.get(s), { at } = this.used!; return m ? { r: Math.max(at.r, m.r), c: Math.max(at.c, m.c) } : at;
  }
  /** Last row and column to show: the content, and the cell the user went to beside it. */
  cellsEnd(): Pos {
    const e = { ...this.content() }, add = (r: number, c: number) => { if (r < MAX_ROWS - 1) e.r = Math.max(e.r, r); if (c < MAX_COLS - 1) e.c = Math.max(e.c, c); };
    for (const g of this.sel.ranges) add(g.r2, g.c2); add(this.sel.active.r, this.sel.active.c); if (this.edit?.sheet === this.sheet) add(this.edit.r, this.edit.c); return e;
  }
  /** One empty row or column more, with the cursor in it. */
  addLine(axis: 'row' | 'col') {
    if (this.edit && !this.commit()) return; const e = this.content(), n = axis === 'row' ? { r: e.r + 1, c: e.c } : { r: e.r, c: e.c + 1 }; this.more.set(this.sheet, n); this.selectCell(axis === 'row' ? n.r : 0, axis === 'row' ? 0 : n.c); this.focus();
  }
  // ---- selection ---------------------------------------------------------------------------------------------
  get range(): Range { return this.sel.ranges[this.sel.ranges.length - 1]; }
  /** Selection clipped to populated cells for whole rows/columns. */
  get data(): Range { return E.clipToUsed(this.sheet, this.range); }
  get single(): boolean { const g = this.range, m = this.sheet.mergeAt(this.sel.active.r, this.sel.active.c); return this.sel.ranges.length === 1 && ((g.r1 === g.r2 && g.c1 === g.c2) || (!!m && sameRange(m, g))); }
  isSelected(r: number, c: number) { return this.sel.ranges.some((g) => inRange(g, r, c)); }
  /** Shift+F8: the last range was added by keys and still moves with them. */ adding = false;
  /** Go to a cell by keyboard; after Shift+F8 it joins the selection. */
  private goCell(n: Pos) {
    if (this.extend !== 'add') { this.selectCell(n.r, n.c); return; } const had = this.adding ? this.sel.ranges.slice(0, -1) : this.sel.ranges; this.selectCell(n.r, n.c); this.sel = { ...this.sel, ranges: [...had, ...this.sel.ranges] }; this.adding = true; this.notify();
  }
  private setSel(sel: Selection, scroll: Pos | null | 'keep' = 'keep') {
    this.sel = sel; this.lane = null; this.drawing = null; this.lastPaste = null; this.lastFill = null;
    if (scroll && scroll !== 'keep') this.reveal(scroll);
    if (this.painter && !this.view?.dragging) this.applyPainter();
    this.notify();
  }
  reveal(p: Pos) { this.view?.scrollIntoView(p.r, p.c); }
  selectCell(r: number, c: number, scroll = true) {
    if (this.cells) { const e = this.content(); r = Math.min(r, e.r + 1); c = Math.min(c, e.c + 1); }
    r = Math.max(0, Math.min(MAX_ROWS - 1, r)); c = Math.max(0, Math.min(MAX_COLS - 1, c));
    const m = this.sheet.mergeAt(r, c);
    const g = m ?? cellRange(r, c), a = m ? { r: m.r1, c: m.c1 } : { r, c };
    this.tabStart = null;
    this.setSel({ ranges: [g], active: a, anchor: a }, scroll ? a : null);
  }
  selectRange(g: Range, active?: Pos, add = false, scroll = false) {
    const x = E.isFullCols(g) || E.isFullRows(g) ? g : E.expandToMerges(this.sheet, g), a = active ?? { r: x.r1, c: x.c1 };
    this.tabStart = null;
    this.setSel({ ranges: add ? [...this.sel.ranges, x] : [x], active: a, anchor: a }, scroll ? a : null);
  }
  selectRanges(ranges: Range[]) { if (ranges.length) this.setSel({ ranges, active: { r: ranges[0].r1, c: ranges[0].c1 }, anchor: { r: ranges[0].r1, c: ranges[0].c1 } }, { r: ranges[0].r1, c: ranges[0].c1 }); }
  /** Extend the last range from its anchor to a cell (Shift+click, Shift+arrows, drag). */
  extendTo(r: number, c: number, scroll = true) {
    if (this.cells) { const e = this.content(); r = Math.min(r, e.r + 1); c = Math.min(c, e.c + 1); }
    this.adding = false;
    const { anchor, ranges, active } = this.sel, last = this.range;
    let g: Range;
    if (E.isFullCols(last) && r < 0) g = normRange(0, anchor.c, MAX_ROWS - 1, c);
    else if (E.isFullRows(last) && c < 0) g = normRange(anchor.r, 0, r, MAX_COLS - 1);
    else g = E.expandToMerges(this.sheet, normRange(anchor.r, anchor.c, Math.max(0, r), Math.max(0, c)));
    this.setSel({ ranges: [...ranges.slice(0, -1), g], active, anchor }, scroll ? { r: Math.max(0, r), c: Math.max(0, c) } : null);
  }
  /** The corner of the last range opposite its anchor. */
  get focusCell(): Pos {
    const g = this.range, a = this.sel.anchor, m = this.sheet.mergeAt(a.r, a.c);
    return { r: g.r1 < (m?.r1 ?? a.r) ? g.r1 : g.r2, c: g.c1 < (m?.c1 ?? a.c) ? g.c1 : g.c2 };
  }
  selectAll() {
    const { r, c } = this.sel.active, reg = this.sheet.currentRegion(r, c), t = this.sheet.tableAt(r, c), g = t ? dataRange(t) : reg;
    const all: Range = { r1: 0, c1: 0, r2: MAX_ROWS - 1, c2: MAX_COLS - 1 };
    const has = this.sheet.value(r, c) !== null || g.r1 !== g.r2 || g.c1 !== g.c2;
    const next = has && !contains(this.range, g) ? g : t && sameRange(this.range, g) ? t.ref : all;
    const active = this.sel.active;
    this.setSel({ ranges: [next], active: inRange(next, active.r, active.c) ? active : { r: next.r1, c: next.c1 }, anchor: { r: next.r1, c: next.c1 } });
  }
  private step(p: Pos, dr: number, dc: number): Pos {
    const s = this.sheet, m = s.mergeAt(p.r, p.c);
    let { r, c } = p;
    if (dr) r = s.rowGeom.step(m ? (dr > 0 ? m.r2 : m.r1) : r, dr > 0 ? 1 : -1, Math.abs(dr));
    if (dc) c = s.colGeom.step(m ? (dc > 0 ? m.c2 : m.c1) : c, dc > 0 ? 1 : -1, Math.abs(dc));
    return { r, c };
  }
  move(dr: number, dc: number, extend = false) {
    if (extend || this.extend === 'extend') {
      const f = this.focusCell, g = this.range;
      if (E.isFullCols(g) && dc) { const c = this.sheet.colGeom.step(f.c, dc > 0 ? 1 : -1, Math.abs(dc)); this.extendTo(-1, c); return; }
      if (E.isFullRows(g) && dr) { const r = this.sheet.rowGeom.step(f.r, dr > 0 ? 1 : -1, Math.abs(dr)); this.extendTo(r, -1); return; }
      const n = this.step(f, dr, dc);
      // shrinking past the anchor's merge keeps working because expandToMerges re-normalises
      this.extendTo(n.r, n.c); return;
    }
    const n = this.step(this.here, dr, dc);
    this.goCell(n); this.lane = n;
  }
  private get here(): Pos { const a = this.sel.active, l = this.lane, m = l && this.sheet.mergeAt(l.r, l.c); return l && m && m.r1 === a.r && m.c1 === a.c ? l : a; }
  /** Ctrl+arrow target: edge of the data region, skipping hidden rows/columns. */
  edge(p: Pos, dr: number, dc: number): Pos {
    const s = this.sheet, full = (r: number, c: number) => { const v = s.value(r, c); return v !== null || !!s.cell(r, c)?.f; };
    const geom = dr ? s.rowGeom : s.colGeom, d = (dr || dc) > 0 ? 1 : -1, last = this.cells ? (dr ? this.content().r : this.content().c) : dr ? MAX_ROWS - 1 : MAX_COLS - 1;
    let i = dr ? p.r : p.c;
    const at = (k: number) => (dr ? full(k, p.c) : full(p.r, k)), used = dr ? s.rowCount - 1 : s.colCount - 1;
    const next = (k: number) => geom.step(k, d);
    const endOf = () => (d > 0 ? geom.step(last + 1, -1) : geom.step(-1, 1));
    let n = next(i);
    if (n === i) return p;
    if (at(i) && at(n)) { while (n !== i && at(n)) { i = n; n = next(i); } }
    else {
      if (d > 0 && n > used) i = endOf();
      else { i = n; while (!at(i)) { n = next(i); if (n === i) break; if (d > 0 && n > used) { i = endOf(); break; } i = n; } }
    }
    return dr ? { r: i, c: p.c } : { r: p.r, c: i };
  }
  moveEdge(dr: number, dc: number, extend = false) {
    if (extend || this.extend === 'extend') { const f = this.focusCell, from = dr ? { r: f.r, c: this.sel.active.c } : { r: this.sel.active.r, c: f.c }, n = this.edge(from, dr, dc); this.extendTo(dr ? n.r : f.r, dc ? n.c : f.c); }
    else { const n = this.edge(this.sel.active, dr, dc); this.goCell(n); }
  }
  /** Enter/Tab: walk inside a multi-cell selection, otherwise move and remember the Tab start column. */
  advance(dr: number, dc: number) {
    const g = this.range, multi = !this.single;
    if (multi) {
      const areas = this.sel.ranges, s = this.sheet;
      let ai = areas.findIndex((x) => inRange(x, this.sel.active.r, this.sel.active.c));
      let { r, c } = this.sel.active;
      const total = areas.reduce((n, x) => n + (x.r2 - x.r1 + 1) * (x.c2 - x.c1 + 1), 0);
      for (let guard = 0; guard < Math.min(total, 100000) + 1; guard++) {
        const a = areas[ai < 0 ? (ai = 0) : ai];
        if (dr) { r += dr; if (r > a.r2) { r = a.r1; c++; if (c > a.c2) { ai = (ai + 1) % areas.length; r = areas[ai].r1; c = areas[ai].c1; } } else if (r < a.r1) { r = a.r2; c--; if (c < a.c1) { ai = (ai + areas.length - 1) % areas.length; r = areas[ai].r2; c = areas[ai].c2; } } }
        else { c += dc; if (c > a.c2) { c = a.c1; r++; if (r > a.r2) { ai = (ai + 1) % areas.length; r = areas[ai].r1; c = areas[ai].c1; } } else if (c < a.c1) { c = a.c2; r--; if (r < a.r1) { ai = (ai + areas.length - 1) % areas.length; r = areas[ai].r2; c = areas[ai].c2; } } }
        const m = s.mergeAt(r, c);
        if (!s.isRowHidden(r) && !s.colInfo.get(c)?.hidden && (!m || (m.r1 === r && m.c1 === c))) break;
      }
      this.sel = { ...this.sel, active: { r, c } }; this.reveal({ r, c }); this.notify(); void g; return;
    }
    const start = this.tabStart ?? this.sel.active.c;
    if (dc) {
      const p = this.sheet.meta.protection ? this.nextUnlocked(dc) : null;
      // Tab from the last cell of a table adds a record
      const t = this.sheet.tableAt(this.sel.active.r, this.sel.active.c), a = this.sel.active;
      if (dc > 0 && t && !this.readOnly && !this.sheet.meta.protection && a.c === t.ref.c2) {
        const d = dataRange(t);
        if (a.r >= t.ref.r1 && a.r < d.r2) { this.selectCell(a.r + 1, t.ref.c1); return; }
        if (a.r === d.r2) { this.exec('addRecord', { table: t.id }); return; }
      }
      if (this.cells && !p && dc > 0 && a.c >= this.content().c) { this.selectCell(a.r + 1, this.sheet.colGeom.step(-1, 1)); return; } // on to the next line, as in any table of a page
      const n = p ?? this.step(this.sel.active, 0, dc);
      this.selectCell(n.r, n.c); this.tabStart = start; return;
    }
    const n = this.step(this.here, dr, 0), to = this.tabStart !== null && dr > 0 ? start : n.c;
    this.selectCell(n.r, to); this.lane = { r: n.r, c: to };
  }
  private nextUnlocked(d: number): Pos | null {
    const s = this.sheet, u = s.usedRange(true); if (!u) return null;
    let { r, c } = this.sel.active; const w = u.c2 - u.c1 + 1, n = w * (u.r2 - u.r1 + 1);
    for (let i = 0; i < n; i++) { c += d; if (c > u.c2) { c = u.c1; r = r >= u.r2 ? u.r1 : r + 1; } else if (c < u.c1) { c = u.c2; r = r <= u.r1 ? u.r2 : r - 1; } if (s.style(r, c).locked === false) return { r, c }; }
    return null;
  }
  goTo(text: string): boolean {
    const t = text.trim();
    let sh = this.sheet, a = t;
    const m = /^(?:'((?:[^']|'')+)'|([^!']+))!(.+)$/.exec(t);
    if (m) { const s = this.wb.sheet((m[1] ?? m[2]).replace(/''/g, "'")); if (!s) return false; sh = s; a = m[3]; }
    a = a.replace(/(^|[,:])r(\d{1,7})c(\d{1,5})(?=$|[,:])/gi, (x, p, r, k) => (+r && +k && +r <= MAX_ROWS && +k <= MAX_COLS ? `${p}${rangeName(cellRange(+r - 1, +k - 1))}` : x));
    const parts = a.split(',').map((x) => parseRange(x)), all = parts.every(Boolean);
    if (all) { if (sh !== this.sheet) this.activate(sh); this.selectRanges(parts as Range[]); return true; }
    const v = this.wb.evaluate(t, this.sheet, this.sel.active.r, this.sel.active.c);
    if (v && typeof v === 'object' && 'sheet' in v && 'r1' in v) { if (v.sheet !== this.sheet) this.activate(v.sheet); this.selectRanges([{ r1: v.r1, c1: v.c1, r2: v.r2, c2: v.c2 }]); return true; }
    return false;
  }

  // ---- editing -----------------------------------------------------------------------------------------------
  canEdit(r = this.sel.active.r, c = this.sel.active.c): boolean {
    if (!this.guard([cellRange(r, c)])) return false;
    const f = fieldAt(this.sheet, r, c);
    if (f && isReadOnlyField(f.type)) { this.toast(`"${f.name}" is a computed column.`); return false; }
    return true;
  }
  startEdit(opts: { text?: string; mode?: 'enter' | 'edit'; where?: 'cell' | 'bar'; caret?: number } = {}): boolean {
    if (this.edit) return true;
    const { r, c } = this.sel.active, s = this.sheet;
    if (!this.canEdit(r, c)) return false;
    const spill = s.cell(r, c)?.p, own = spill && spill.cell.f?.cse ? spill : null; // every cell of a Ctrl+Shift+Enter array shows its formula
    if (spill && !own && opts.text === undefined) return false;
    const old = editText(s, own ? own.r : r, own ? own.c : c).replace(/^\{(=.*)\}$/s, '$1'), cur = old[0] === "'" && this.wasText.some((x) => x.s === s && x.r === r && x.c === c) ? old.slice(1) : old, text = opts.text ?? cur;
    const caret = opts.caret ?? text.length;
    this.edit = { sheet: s, r, c, text, caret, selEnd: caret, mode: opts.mode ?? 'edit', where: opts.where ?? 'cell', original: cur };
    this.menu = null; this.reveal({ r, c }); this.notify();
    if (opts.where !== 'bar') this.input?.focus({ preventScroll: true });
    return true;
  }
  /** Entries made while the cell was formatted as text; editing them again reads them as numbers and dates, as in Excel. */
  private wasText: { s: Sheet; r: number; c: number }[] = [];
  /** Sheets selected together with the active one. Typing, clearing and formatting apply to all of them. */
  group = new Set<number>();
  /** The other sheets selected together with the active one. */
  get grouped(): Sheet[] { return this.group.size ? this.wb.sheets.filter((s) => s !== this.sheet && this.group.has(s.id) && !s.meta.hidden) : []; }
  private within = false;
  private refused = false;
  /** Run a command on every grouped sheet, as one undo step: all sheets change or none. Stops after the first when a dialog opens; its answer applies to the group again. */
  together(fn: () => void) {
    const home = this.sheet, sel = this.sel, l = this.grouped, dialog = this.dialog; if (!l.length || this.within) { fn(); return; }
    const clip = this.clip; let done = sel, kept = clip; const pass = () => { this.within = true; try { for (const s of [home, ...l]) { this.sheet = s; this.sel = sel; this.clip = clip; this.refused = false; fn(); if (this.refused) throw new Refused(); if (s === home) { done = this.sel; kept = this.clip; } if (this.dialog !== dialog) return; } } finally { this.within = false; this.sheet = home; this.sel = done; this.clip = kept; } };
    try { this.wb.transact('Edit Grouped Sheets', pass); } catch (e) { if (!(e instanceof Refused)) throw e; } this.notify();
  }
  /** Run an edit on the active sheet and on the sheets grouped with it, as one undo step. */
  onGroup(label: string, fn: (s: Sheet) => void, home = this.sheet) {
    const l = this.within || !this.group.has(home.id) ? [] : this.wb.sheets.filter((s) => s !== home && this.group.has(s.id) && !s.meta.hidden); if (!l.length) { fn(home); return; }
    for (const s of l) if (E.isLocked(s, this.sel.ranges)) throw new E.EditError(`"${s.name}" is protected. Ungroup the sheets or unprotect it first.`);
    this.wb.transact(label, () => { fn(home); for (const s of l) fn(s); });
  }
  /** Say so when sheets are grouped and an action works on one sheet only. */
  oneSheet(): boolean { if (!this.grouped.length || this.within) return true; this.toast(UNGROUP, 'error'); return false;
  }
  updateEdit(text: string, caret: number, selEnd = caret, auto?: string) {
    if (!this.edit) return;
    this.edit = { ...this.edit, text, caret, selEnd, point: undefined, auto }; this.notify();
  }
  cancelEdit() { if (!this.edit) return; const s = this.edit.sheet; this.edit = null; if (s !== this.sheet) this.activateQuiet(s); this.notify(); this.focus(); }
  private activateQuiet(s: Sheet) { this.saveScroll(); this.sheet = s; this.loadScroll(); this.leaveGroup(); }
  /** Going to a sheet outside the group ends it, as in Excel. */
  private leaveGroup() { if (this.group.size && !this.group.has(this.sheet.id)) this.group = new Set(); }
  /** Commit the edit. Returns false (and stays editing) when the entry is rejected. */
  private imageHosts = new Set<string>();
  /** An IMAGE formula can send cell contents to its address, so other sites wait for the user. */
  imageState(url: string): 'show' | 'ask' | 'text' {
    const o = this.options.cellImages, h = imageHost(url); if (!h) return 'show';
    return o === undefined ? (this.imageHosts.has(h) ? 'show' : 'ask') : (typeof o === 'function' ? o(url) : o) ? 'show' : 'text';
  }
  showImages(url: string) { const h = imageHost(url); if (h) this.imageHosts.add(h); this.view?.invalidate(); this.notify(); }
  commit(how: 'normal' | 'fill' | 'array' = 'normal', force = false): boolean {
    let e = this.edit;
    if (!e) return true;
    if (this.readOnly) { this.cancelEdit(); return true; } // locked while typing
    if (e.auto && e.text.toLowerCase() === e.auto.toLowerCase()) e = { ...e, text: e.auto }; // a completed entry is spelled like the one it repeats
    const { sheet: s, r, c, text } = e;
    if (e.text === e.original && how === 'normal' && !this.group.size && !rereads(s, r, c, text)) { this.edit = null; if (s !== this.sheet) this.activateQuiet(s); this.notify(); return true; }
    if (!force && e.text !== '') {
      const v = this.validateEntry(s, r, c, e.text);
      if (v) { this.openDialog('validationError', { rule: v }); return false; }
    }
    const ranges = this.sel.ranges;
    const ok = (() => {
      try {
        if (text.length > 1 && text[0] === '=') { let f: Formula | null = null; try { f = this.wb.compile(text.slice(1), r, c); } catch { /* reported below, or closed */ } if (f) walkAst(f.ast, (n) => { const q = n.t === 'call' ? getFunction(n.name.toUpperCase()) : undefined; if (q && n.t === 'call' && n.args.length < q.min) throw new FormulaSyntaxError(`${q.name} needs ${q.min === 1 ? 'an argument' : `at least ${q.min} arguments`}.`, Math.max(0, text.toUpperCase().indexOf(q.name + '(') - 1)); }); }
        const each = (fn: (t: Sheet) => void) => this.onGroup('Typing', fn, s), cap = how === 'normal' ? pivotCaption(s, r, c, e.text) : null;
        if (cap) this.wb.transact('Rename Field', () => savePivot(this.wb, s, cap));
        else if (how === 'array') each((t) => E.fillInput(t, [ranges[ranges.length - 1]], { r, c }, e!.text, { cse: true }));
        else if (how === 'fill') each((t) => E.fillInput(t, ranges, { r, c }, e!.text));
        else { const put = (t: Sheet) => this.wb.transact('Typing', () => { const x = t.cell(r, c), fresh = e!.text !== '' && (!x || (x.v === null && !x.f)) && this.options.extendLists !== false; if (fresh) E.continueFormat(t, r, c, e!.text); E.setInput(t, r, c, e!.text); if (fresh) E.continueList(t, r, c); }); each(put); }
        return true;
      } catch (err) {
        if (err instanceof FormulaSyntaxError) { this.openDialog('formulaError', { message: err.message, pos: err.pos + 1 }); return false; }
        if (err instanceof E.EditError) { this.toast(err.message, 'error'); return true; }
        throw err;
      }
    })();
    if (!ok) return false;
    this.edit = null;
    if (s !== this.sheet) this.activateQuiet(s);
    this.lastCommand = () => E.fillInput(this.sheet, this.sel.ranges, { r, c }, text);
    this.view?.autoRowHeight(s, r, r); this.view?.widenFor(s, r, c);
    const v = s.value(r, c), im = cellImage(s.cell(r, c)); if (im) this.showImages(im.url);
    if (isError(v) && v.code === '#CIRC!' && s.cell(r, c)?.f) this.toast('There is a circular reference: a formula refers to its own cell directly or indirectly.', 'error');
    this.notify(); this.focus();
    return true;
  }
  private validateEntry(s: Sheet, r: number, c: number, text: string): Validation | null {
    if (!s.meta.dv.length) return null;
    const isF = text.length > 1 && text[0] === '=';
    let v: any;
    if (isF) { const x = s.wb.evaluate(text, s, r, c); v = x && typeof x === 'object' && 'at' in x ? (x as any).at(0, 0) : Array.isArray(x) ? x[0][0] : x; } else v = parseInput(text, s.wb.locale).v;
    const rule = checkValidation(s, r, c, v);
    return rule && rule.showError !== false ? rule : null;
  }
  /** True when clicking a cell should insert its reference into the formula being edited. */
  canPoint(click = false): boolean { return !!this.edit?.point || !!this.refSpot(click); }
  /** The part of a formula a clicked reference goes to: the caret after an operator, a selected reference, or (by mouse) the reference just typed. */
  private refSpot(click: boolean): { from: number; to: number } | null {
    const e = this.edit; if (!e || e.text[0] !== '=') return null;
    let from = Math.min(e.caret, e.selEnd); const to = Math.max(e.caret, e.selEnd), sel = e.text.slice(from, to);
    if (sel && !A_REF.test(sel)) return null;
    if (!sel && click && e.mode === 'enter') { const m = REF_END.exec(e.text.slice(0, to)); if (m) from = to - m[0].length; }
    const pre = e.text.slice(0, from); return REF_BEFORE.test(pre) && !inString(pre) ? { from, to } : null;
  }
  /** Insert or update the pointed-at reference. */
  pointAt(anchor: Pos, focus: Pos, append = false) {
    const e = this.edit; if (!e) return;
    const s = this.sheet;
    const g = E.expandToMerges(s, normRange(Math.max(0, anchor.r), Math.max(0, anchor.c), focus.r < 0 ? 0 : focus.r, focus.c < 0 ? 0 : focus.c));
    const full: Range = anchor.r < 0 || focus.r < 0 ? { ...g, r1: 0, r2: MAX_ROWS - 1 } : anchor.c < 0 || focus.c < 0 ? { ...g, c1: 0, c2: MAX_COLS - 1 } : g;
    const at = e.point ?? this.refSpot(true) ?? { from: e.caret, to: e.caret };
    let { from, to } = at, text = e.text;
    if (append && e.point) { text = text.slice(0, to) + ',' + text.slice(to); from = to = to + 1; }
    const ref = (s === e.sheet ? '' : quoteSheet(s.name) + '!') + this.refName(s, full, e);
    text = text.slice(0, from) + ref + text.slice(to);
    const caret = from + ref.length;
    this.edit = { ...e, text, caret, selEnd: caret, point: { from, to: caret, sheet: s, anchor, focus } };
    this.notify();
  }
  /** Prefer structured references when pointing at whole table columns. */
  private refName(s: Sheet, g: Range, e: EditState): string {
    const m = s.mergeAt(g.r1, g.c1);
    if (m && sameRange(m, g)) return rangeName(cellRange(g.r1, g.c1));
    for (const t of s.meta.tables) {
      const d = dataRange(t);
      if (g.r1 === d.r1 && g.r2 === d.r2 && g.c1 >= d.c1 && g.c2 <= d.c2 && d.r2 > d.r1) {
        const nm = (c: number) => t.columns[c - d.c1].name.replace(/[[\]#'@]/g, "'$&");
        if (g.c1 === d.c1 && g.c2 === d.c2) return t.name;
        return g.c1 === g.c2 ? `${t.name}[${nm(g.c1)}]` : `${t.name}[[${nm(g.c1)}]:[${nm(g.c2)}]]`;
      }
      if (s === e.sheet && g.r1 === e.r && g.r1 === g.r2 && g.c1 === g.c2 && inRange(d, g.r1, g.c1) && inRange(t.ref, e.r, e.c)) { const nm = t.columns[g.c1 - d.c1].name; return /^\w+$/.test(nm) ? `[@${nm}]` : `[@[${nm.replace(/[[\]#'@]/g, "'$&")}]]`; }
    }
    return rangeName(g);
  }
  pointMove(dr: number, dc: number, extend: boolean, edge = false) {
    const e = this.edit; if (!e) return;
    const from = e.point ? (extend ? e.point.focus : e.point.anchor) : { r: e.r, c: e.c };
    const n = edge ? this.edge(from, dr, dc) : this.step(from, dr, dc);
    this.pointAt(extend && e.point ? e.point.anchor : n, n); this.reveal(n);
  }
  /** F4: cycle the reference at the caret through $A$1, A$1, $A1, A1. */
  cycleRef() {
    const e = this.edit; if (!e || e.text[0] !== '=') return;
    const re = /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})|(\$?)([A-Za-z]{1,3})(?=:\$?[A-Za-z]{1,3}\b)|(?<=:)(\$?)([A-Za-z]{1,3})\b|(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![\w.])/g;
    const hits: { from: number; to: number; m: RegExpExecArray }[] = [];
    let m: RegExpExecArray | null;
    while ((m = re.exec(e.text))) { const p = e.text[m.index - 1]; if ((p && (/[\w.$]/.test(p) || (m[10] && p === ':'))) || e.text[m.index + m[0].length] === '!' || (e.text.slice(0, m.index).split("'").length % 2 === 0) || (e.text.slice(0, m.index).split('"').length % 2 === 0)) continue; const to = m.index + m[0].length; hits.push({ from: m.index, to: m[2] && e.text[to] === '#' ? to + 1 : to, m }); }
    const pt = e.point, lo = pt ? pt.from : Math.min(e.caret, e.selEnd), hi = pt ? pt.to : Math.max(e.caret, e.selEnd); // a range just pointed at changes as a whole
    let sel = hits.filter((h) => h.to >= lo && h.from <= hi);
    if (sel.length === 1) { // include the other end of an adjoining range
      // with whole columns both ends move together; otherwise only the end at the caret does, as in Excel
      const h = sel[0], j = h.m[2] ? undefined : hits.find((x) => (x.from === h.to + 1 && e.text[h.to] === ':') || (h.from === x.to + 1 && e.text[x.to] === ':'));
      if (j) sel = hits.filter((x) => x === h || x === j);
    }
    if (!sel.length) return;
    const next = (h: (typeof hits)[number]) => {
      if (h.m[2]) { const st = (h.m[1] ? 2 : 0) + (h.m[3] ? 1 : 0), to = ({ 0: ['$', '$'], 3: ['', '$'], 1: ['$', ''], 2: ['', ''] } as Record<number, string[]>)[st]; return to[0] + h.m[2].toUpperCase() + to[1] + h.m[4] + (e.text[h.to - 1] === '#' ? '#' : ''); }
      if (h.m[10]) { const d = h.m[9] ? '' : '$'; return `${d}${h.m[10]}:${d}${h.m[12]}`; }
      const d = h.m[5] ?? h.m[7], n = (h.m[6] ?? h.m[8]).toUpperCase(); return (d ? '' : '$') + n;
    };
    let text = e.text, shift = 0;
    for (const h of sel) { const t = next(h); text = text.slice(0, h.from + shift) + t + text.slice(h.to + shift); shift += t.length - (h.to - h.from); }
    const caret = sel[sel.length - 1].to + shift;
    this.edit = { ...e, text, caret, selEnd: caret, point: undefined }; this.notify();
  }
  insertFunction(name: string) {
    if (!this.edit && !this.startEdit({ text: `=${name}(`, mode: 'edit' })) return;
    const e = this.edit!;
    if (e.text !== `=${name}(`) { const pre = e.text[0] === '=' ? e.text : '=' + e.text, at = e.text[0] === '=' ? e.caret : e.caret + 1; const text = pre.slice(0, at) + name + '(' + pre.slice(at); this.edit = { ...e, text, caret: at + name.length + 1, selEnd: at + name.length + 1 }; }
    this.notify(); this.focus();
  }

  // ---- clipboard ---------------------------------------------------------------------------------------------
  copy(cut = false): Clip | null {
    if (cut && !this.guard()) return null;
    let c: Clip | null = null;
    this.run(() => { c = copyClip(this.sheet, this.sel.ranges, cut); });
    if (c) { this.clip = c; this.clipLive = true; this.spent = ''; this.notify(); }
    return c;
  }
  /** Keep a clip made elsewhere, so it can be pasted with everything that was copied. */
  keepClip(c: Clip) { this.clip = c; this.clipLive = false; this.spent = ''; this.notify(); }
  writeClipboard(c: Clip, dt?: DataTransfer | null) {
    const text = clipToText(c), html = clipToHtml(c); written = { text, html };
    if (dt) { dt.setData('text/plain', text); dt.setData('text/html', html); return; }
    try {
      void navigator.clipboard?.write([new ClipboardItem({ 'text/plain': new Blob([text], { type: 'text/plain' }), 'text/html': new Blob([html], { type: 'text/html' }) })]).catch(() => navigator.clipboard.writeText(text).catch(() => {}));
    } catch { void navigator.clipboard?.writeText(text).catch(() => {}); }
  }
  private pasting = false;
  /** Paste from the internal clip. */
  paste(opts: PasteOptions = {}, clip = this.clip, target?: Range) {
    if (!clip) { this.toast('Copy something first.'); return; }
    if (this.grouped.length && !this.within) { if (clip.cut) this.toast(UNGROUP, 'error'); else this.together(() => this.paste(opts, clip, target)); return; }
    const many = !target && !clip.cut && this.sel.ranges.length > 1 ? this.sel : null, to = target ?? this.range;
    try { if (!this.guard((many?.ranges ?? [to]).map((g) => pasteArea(this.sheet, g, clip, opts)))) return; } catch { /* reported by the paste itself */ }
    this.pasting = true;
    try { this.run(() => {
      if (many) { this.wb.transact('Paste', () => { for (const g of many.ranges) pasteClip(this.sheet, g, clip, opts); }); return; }
      const res = pasteClip(this.sheet, to, clip, opts);
      const cut = clip.cut;
      if (cut) { this.clip = null; this.spent = clip.id; }
      this.selectRange(res.range, { r: res.range.r1, c: res.range.c1 });
      this.view?.autoRowHeight(this.sheet, res.range.r1, res.range.r2);
      if (!cut) this.lastPaste = { range: res.range, target: to, sheet: this.sheet, clip };
    }); } finally { this.pasting = false; }
  }
  /** Paste from a clipboard event or the async clipboard API. */
  pasteData(d: { text: string; html: string; files: File[] }, valuesOnly = false) {
    // browsers give only the shown text to Ctrl+Shift+V; when it is what was copied here, its values are known exactly
    if (valuesOnly && !d.html && !d.files.length && written && written.text.replace(/\r/g, '') === d.text.replace(/\r/g, '')) d = { ...d, html: written.html };
    if (d.html) {
      const c = clipFromHtml(d.html, this.wb, this.sheet);
      if (c) {
        if (c.id === this.spent) return;
        if (this.clip && c.id === this.clip.id) { this.paste(valuesOnly ? { mode: 'values' } : {}); return; }
        if ('cells' in c) { this.paste(valuesOnly ? { mode: 'values' } : {}, c); return; }
      }
    }
    if (d.files.length && !d.text.trim()) { // a picture lands on the sheet as in Excel, or in the cell when the field holds attachments
      const a = this.sel.active, inCell = fieldAt(this.sheet, a.r, a.c)?.type === 'attachment'; if (inCell || !d.files.every((f) => /^image\//.test(f.type))) void this.attachFiles(d.files); else if (this.allowed('objects')) for (const file of d.files) this.exec('placeImage', { file, r: a.r, c: a.c });
      return;
    }
    this.clip = null;
    const target = this.range;
    if (d.html && !valuesOnly && /<(table|td)\b/i.test(d.html)) { const g = this.view?.parseHtmlTable(d.html); if (g) { const c = { ...copyClip(this.sheet, [cellRange(0, 0)]), id: uid(), ...g } as Clip; this.pasteHtmlClip(c, target); return; } }
    if (!d.text) return;
    const rows = parseTsv(d.text), W = Math.max(...rows.map((r) => r.length));
    if (!this.guard([{ r1: target.r1, c1: target.c1, r2: Math.max(target.r1 + rows.length - 1, Math.min(target.r2, target.r1 + 1e5)), c2: Math.max(target.c1 + W - 1, Math.min(target.c2, target.c1 + 1e3)) }])) return;
    this.together(() => this.run(() => { const res = pasteText(this.sheet, target, rows); this.selectRange(res.range, { r: res.range.r1, c: res.range.c1 }); this.view?.autoRowHeight(this.sheet, res.range.r1, res.range.r2); this.lastPaste = { range: res.range, target, sheet: this.sheet, clip: null }; }));
  }
  private pasteHtmlClip(c: Clip, target: Range) {
    if (!this.guard([{ r1: target.r1, c1: target.c1, r2: target.r1 + c.rows.length - 1, c2: target.c1 + c.cols.length - 1 }])) return;
    this.together(() => this.run(() => { const res = pasteClip(this.sheet, cellRange(target.r1, target.c1), c, {}); this.selectRange(res.range, { r: res.range.r1, c: res.range.c1 }); this.view?.autoRowHeight(this.sheet, res.range.r1, res.range.r2); }));
  }
  async readClipboard(valuesOnly = false) {
    try {
      const items = await navigator.clipboard.read(); const d = { text: '', html: '', files: [] as File[] };
      for (const it of items) for (const ty of it.types) { const b = await it.getType(ty); if (ty === 'text/plain') d.text = await b.text(); else if (ty === 'text/html') d.html = await b.text(); else if (ty.startsWith('image/')) d.files.push(new File([b], `image.${ty.split('/')[1]}`, { type: ty })); }
      this.pasteData(d, valuesOnly);
    } catch { if (this.clip) this.paste(valuesOnly ? { mode: 'values' } : {}); else this.toast('Your browser blocked clipboard access. Press Ctrl+V to paste.'); }
  }
  startPainter(sticky = false) { if (this.painter) { this.painter = null; this.notify(); return; } this.run(() => { this.painter = { clip: copyClip(this.sheet, [this.range]), sticky }; }); }
  applyPainter() {
    const p = this.painter; if (!p) return;
    if (!p.sticky) this.painter = null;
    const g = this.range;
    this.together(() => { if (this.guard([g])) this.run(() => { pasteClip(this.sheet, g, p.clip, { mode: 'formats' }); }); });
  }

  // ---- files -------------------------------------------------------------------------------------------------
  async toAttachment(f: File): Promise<Attachment> {
    const max = this.options.maxFileSize ?? (this.options.uploadFile ? Infinity : 25 * 1024 * 1024);
    if (f.size > max) throw new E.EditError(`${f.name} is larger than ${Math.round(max / 1048576)} MB.`);
    const up = this.options.uploadFile ? await this.options.uploadFile(f) : await dataUrl(f);
    const a: Attachment = { id: uid(), name: f.name, type: f.type || guessType(f.name), size: f.size, ...(typeof up === 'string' ? { url: up } : up) };
    if (a.type.startsWith('image/')) { const d = await imageSize(a.url).catch(() => null); if (d) { a.width = d.w; a.height = d.h; } }
    return a;
  }
  /** Read or upload files. Those that fail are reported and null in the result; the others are kept. */
  async upload(files: File[]): Promise<(Attachment | null)[]> {
    const bad: string[] = [], l = await Promise.all(files.map((f) => this.toAttachment(f).catch((e) => { bad.push(e instanceof E.EditError ? e.message : `${f.name} could not be uploaded${e instanceof Error && e.message ? ': ' + e.message : ''}.`); return null; })));
    for (const m of bad) { this.options.onError?.(m); this.toast(m, 'error'); } return l;
  }
  /** Attach files to a cell (default: the active one). One file per row when `spread`. */
  async attachFiles(files: File[], at: Pos = this.sel.active, sheet = this.sheet, spread = false): Promise<void> {
    if (!files.length || !this.guard([cellRange(at.r, at.c)], sheet)) return;
    const to = (spread ? files : [0]).map((_, i) => this.wb.place(sheet, at.r + i, at.c)); // other people may insert or delete rows meanwhile
    try {
      const pending = this.options.uploadFile ? 'Uploading ' + (files.length > 1 ? `${files.length} files…` : `${files[0].name}…`) : null;
      if (pending) this.toast(pending);
      const list = await this.upload(files); if (!list.some(Boolean)) return; if (!to[0].gone && this.readOnly) return;
      const put = (p: Place, l: Attachment[]) => { if (l.length && !p.gone) this.putFiles(sheet, p.r, p.c, [...(sheet.cell(p.r, p.c)?.x?.files ?? []), ...l]); }, all = list.filter((a) => a !== null);
      if (to.every((p) => p.gone)) { this.toast('The cell was deleted, so the files were not attached.', 'error'); return; }
      this.run(() => this.wb.transact('Attach Files', () => { if (spread) list.forEach((a, i) => put(to[i], a ? [a] : [])); else put(to[0], all); }));
    } finally { for (const p of to) p.release(); }
  }
  /** Replace a cell's attachments; its value becomes the file names, so formulas, filters and search see them. */
  putFiles(sheet: Sheet, r: number, c: number, files: Attachment[]) {
    this.wb.transact('Attachments', () => {
      const o = sheet.cell(r, c), x = { ...o?.x, files: files.length ? files : undefined };
      if (!files.length) delete x.files;
      const cell: Cell = { v: files.length ? files.map((f) => f.name).join(', ') : null, s: sheet.styleId(r, c), x: Object.keys(x).length ? x : undefined };
      this.wb.putCell(sheet, r, c, cell);
    });
  }
  pickFiles(accept?: string, multiple = true): Promise<File[]> {
    return new Promise((res) => {
      const i = document.createElement('input'); i.type = 'file'; i.multiple = multiple; if (accept) i.accept = accept;
      i.style.display = 'none'; document.body.appendChild(i);
      const done = (f: File[]) => { i.remove(); res(f); };
      i.addEventListener('change', () => done([...(i.files ?? [])])); i.addEventListener('cancel', () => done([])); i.click();
    });
  }

  // ---- fill, formatting --------------------------------------------------------------------------------------
  fillTo(dst: Range, mode: FillMode = 'auto') {
    const src = this.range;
    this.together(() => { if (this.guard([dst])) this.run(() => { autoFill(this.sheet, src, dst, mode); this.selectRange(dst, { r: src.r1, c: src.c1 }); this.lastFill = { src, dst, sheet: this.sheet }; }); });
  }
  format(patch: StylePatch, label?: string) {
    if (!this.allowed('formatCells')) return;
    const s = this.sheet; if ('nf' in patch && patch.nf !== '@') { const was: Range[] = []; for (const g of this.sel.ranges) s.each(E.clipToUsed(s, g), (x, r, c) => { if (was.length < 20000 && typeof x.v === 'string' && !x.f && s.wb.styles.get(x.s).nf === '@') was.push(cellRange(r, c)); }); if (was.length) this.wasText.push(...was.map((g) => ({ s, r: g.r1, c: g.c1 }))); }
    this.run(() => { this.onGroup(label ?? 'Format Cells', (t) => E.setStyle(t, this.sel.ranges, patch, label)); if ('nf' in patch) for (const g of this.sel.ranges) this.view?.widenRange(s, E.clipToUsed(s, g)); if ('size' in patch || 'wrap' in patch || 'font' in patch || 'rotate' in patch) { const d = this.data; if (d.r2 - d.r1 < 5000) this.view?.autoRowHeight(this.sheet, d.r1, d.r2); } }, true);
  }
  get activeStyle() { return this.sheet.style(this.sel.active.r, this.sel.active.c); }
  get activeFormat() { return cellFormat(this.sheet, this.sel.active.r, this.sel.active.c); }
  get activeText() { return editText(this.sheet, this.sel.active.r, this.sel.active.c); }
  get nameBox(): string {
    if (this.drawing) return this.sheet.meta.drawings.find((d) => d.id === this.drawing)?.name ?? 'Object';
    const g = this.range, n = this.wb.meta.names.find((x) => { try { const m = /^(?:'((?:[^']|'')+)'|([^!']+))!(.+)$/.exec(x.ref); const q = m && parseRange(m[3]); return q && (m[1] ?? m[2]).replace(/''/g, "'") === this.sheet.name && sameRange(q, g); } catch { return false; } });
    if (n) return n.name;
    const t = this.sheet.meta.tables.find((x) => sameRange(dataRange(x), g) && !this.single);
    if (t) return t.name;
    if (this.view?.dragging && !this.single) return `${g.r2 - g.r1 + 1}R x ${g.c2 - g.c1 + 1}C`;
    return colName(this.sel.active.c) + (this.sel.active.r + 1);
  }
  updateDrawing(id: string, fn: (d: Drawing) => Drawing, label = 'Edit Object') { this.run(() => this.wb.transact(label, () => this.wb.setMeta(this.sheet, 'drawings', this.sheet.meta.drawings.map((d) => (d.id === id ? fn(d) : d))))); }
  removeDrawing(id: string) {
    const x = this.sheet.meta.drawings.find((d) => d.id === id), sp = x?.kind === 'slicer' ? x.slicer : null;
    if (this.allowed('objects')) this.run(() => this.wb.transact('Delete Object', () => this.wb.setMeta(this.sheet, 'drawings', this.sheet.meta.drawings.filter((d) => d.id !== id)))); this.drawing = null; this.notify();
    const same = (f: string) => f.toLowerCase() === sp!.field.toLowerCase(), free = sp?.pivots?.filter((p) => !this.wb.sheets.some((s) => s.meta.drawings.some((d) => d.kind === 'slicer' && same(d.slicer.field) && d.slicer.pivots?.includes(p)))) ?? [];
    if (free.length && this.wb.sheets.some((s) => s.meta.pivots.some((p) => free.includes(p.id) && p.slices?.some((q) => same(q.field))))) this.toast(`The PivotTable is still filtered by ${sp!.title || sp!.field}.`, 'info', { label: 'Clear filter', run: () => this.run(() => setSlicer(this.wb, { ...sp!, pivots: free }, null)) });
  }
  addDrawing(d: Drawing) { this.run(() => this.wb.transact('Insert Object', () => this.wb.setMeta(this.sheet, 'drawings', [...this.sheet.meta.drawings, d]))); this.drawing = d.id; this.notify(); }

  /** Named command dispatcher; the table is filled in by commands.ts. */
  exec(name: string, arg?: any): void {
    const f = COMMANDS[name];
    if (!f) throw new Error(`Unknown command ${name}`);
    if (this.edit && !KEEP_EDIT.has(name) && !this.commit()) return;
    if (this.group.size && !this.within && this.grouped.length) {
      const cells = name === 'insertCells' || name === 'deleteCells', g = this.range, lines = E.isFullRows(g) || E.isFullCols(g); // tables would react differently from plain cells
      if (SINGLE_SHEET.has(name) || (name === 'insertCells' && this.ants?.cut) || (cells && !lines && [this.sheet, ...this.grouped].some((s) => s.meta.tables.some((t) => intersects(t.ref, g))))) { this.toast(UNGROUP, 'error'); return; }
      if (GROUPED.has(name) && !(name === 'autoSum' && this.single)) { this.together(() => f(this, arg)); return; }
    }
    f(this, arg);
  }
  text(r: number, c: number) { return displayText(this.sheet, r, c); }
  overlaps(g: Range) { return this.sel.ranges.some((x) => intersects(x, g)); }
}
class Refused extends Error {}
const UNGROUP = 'This works on one sheet at a time. Ungroup the sheets first: right-click a sheet tab.';
/** Commands that change every sheet of a group. Typing, clearing, pasting, filling and formats do so by themselves. */
const GROUPED = new Set('decorate insertRows insertCols insertCells deleteRows deleteCols deleteCells setSize autofit hide unhide group ungroup outline borders setPage printArea pageBreak gridlines showFormulas freeze fill autoSum quickTotal insertCheckbox toggleCheck deleteBlankRows'.split(' '));
/** Commands that Excel, too, offers for a single sheet only. */
const SINGLE_SHEET = new Set('sort sortDialog sortDialogFor toggleFilter filterByCell insertTable createTable insertChart addChart recommendedCharts insertPivot insertSlicer addSlicers insertSparkline insertImage placeImage insertShape insertLink conditional manageRules validation removeDuplicates textToColumns flashFill quickAnalysis goalSeek whatIf subtotal protect deleteSheet duplicateSheet hideSheet comment dropCells insertMoved addField addRecord setCell attach'.split(' '));
export const KEEP_EDIT = new Set<string>(['zoom', 'toggleFormulaBar']);
export const COMMANDS: Record<string, (c: Controller, arg?: any) => void> = Object.create(null);

const inString = (t: string) => (t.match(/"/g)?.length ?? 0) % 2 === 1;
export const dataUrl = (f: Blob) => new Promise<string>((ok, bad) => { const r = new FileReader(); r.onload = () => ok(r.result as string); r.onerror = () => bad(r.error); r.readAsDataURL(f); });
export const imageSize = (url: string) => new Promise<{ w: number; h: number }>((ok, bad) => { const i = new Image(); i.onload = () => ok({ w: i.naturalWidth, h: i.naturalHeight }); i.onerror = bad; i.src = url; });
const guessType = (n: string) => ({ pdf: 'application/pdf', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', svg: 'image/svg+xml', webp: 'image/webp', csv: 'text/csv', txt: 'text/plain', md: 'text/markdown', mp4: 'video/mp4', mp3: 'audio/mpeg', zip: 'application/zip', xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' } as Record<string, string>)[n.split('.').pop()?.toLowerCase() ?? ''] ?? 'application/octet-stream';
