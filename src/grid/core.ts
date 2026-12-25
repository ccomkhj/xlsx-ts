import { parseCsv, toCsv } from '../core/io/csv.js';
import { getLocale } from '../core/locale.js';
import { serialToParts } from '../core/dates.js';
import { parseInput } from '../core/parseInput.js';
import { Col, flatten, flexWidths, isOwn, wordsOf, type FlatDef } from './columns.js';
import { makeApi } from './api.js';
import { aggregate, BLANKS, compareValues, groupKey, RowNode } from './rows.js';
import { GROUP_COLUMN_ID, SELECTION_COLUMN_ID, type CellRange, type ColDef, type ColumnEventType, type EditSource, type GridApi, type GridOptions, type ICellEditorParams, type ProcessCellForExportParams, type SelectionEventSourceType } from './types.js';

/** Options that are often written inline. */
const SETTINGS = new Set<keyof GridOptions>(['columnDefs', 'defaultColDef', 'autoGroupColumnDef', 'selectionColumnDef', 'rowSelection', 'cellSelection', 'autoSizeStrategy', 'excelStyles', 'defaultExcelExportParams', 'defaultCsvExportParams', 'rowStyle', 'rowClass']);
/** Functions that are asked when something happens. A new one changes nothing on screen; filters are applied again by `api.onFilterChanged()`. */
const ASKED = new Set<keyof GridOptions>(['getRowId', 'isExternalFilterPresent', 'doesExternalFilterPass', 'postSortRows', 'processCellForClipboard', 'processCellFromClipboard']);
/** Options that say which rows there are, not how a cell looks. */
const ROWS_ONLY = new Set<keyof GridOptions>(['rowData', 'pinnedBottomRowData', 'pinnedTopRowData', 'quickFilterText', 'includeHiddenColumnsInQuickFilter']);
const plain = (x: any) => typeof x === 'object' && x !== null && !x.$$typeof && (Array.isArray(x) || Object.getPrototypeOf(x) === Object.prototype);
/** Whether two settings say the same. `exact` also compares functions; without it any function equals another. */
function alike(a: any, b: any, exact: boolean, depth = 0): boolean {
  if (Object.is(a, b) || (!exact && typeof a === 'function' && typeof b === 'function')) return true; if (depth > 6 || !plain(a) || !plain(b) || Array.isArray(a) !== Array.isArray(b)) return false;
  const k = Object.keys(a); return k.length === Object.keys(b).length && k.every((x) => x in b && alike(a[x], b[x], exact, depth + 1));
}
/** Pivot keys as part of an id, so that a-b and c differ from a and b-c. */
const tag = (k: string[]) => k.map((x) => x.replace(/[\\-]/g, '\\$&')).join('-');
const kindOf = (v: any): EditorKind | null => (typeof v === 'number' ? 'number' : typeof v === 'boolean' ? 'checkbox' : v instanceof Date ? 'date' : v === null || v === undefined || v === '' ? null : 'text');
/** What the part on screen does for the core. The core works without one. */
export interface GridView { width(): number; showRow(index: number, at?: 'top' | 'bottom' | 'middle' | null): void; showColumn(c: Col, at?: 'auto' | 'start' | 'middle' | 'end'): void; autoSize(cols: Col[]): void; focus(): void; pageRows(): number }
export interface Editing { node: RowNode; col: Col; /** Value when the edit began. */ start: any; value: any; dirty: boolean; eventKey: string | null; /** Why the value can't be taken; it is dropped at the end. */ invalid: string | null; kind: string | null }
export interface Focus { node: RowNode; col: Col }
interface Corner { r: number; col: string }
/** A block of cells: where it was started, and the opposite corner. */
export interface Block { from: Corner; to: Corner }
/** A copied cell: its text, and the value behind it. */
interface Copied { text: string; value: any; col: Col }
interface Written { node: string; col: string; was: any; now: any }
export type EditorKind = 'text' | 'number' | 'select' | 'date' | 'largeText' | 'checkbox';
const EDITORS: Record<string, EditorKind> = { text: 'text', number: 'number', select: 'select', date: 'date', largeText: 'largeText', checkbox: 'checkbox', agTextCellEditor: 'text', agNumberCellEditor: 'number', agSelectCellEditor: 'select', agRichSelectCellEditor: 'select', agDateCellEditor: 'date', agDateStringCellEditor: 'date', agLargeTextCellEditor: 'largeText', agCheckboxCellEditor: 'checkbox' };

const pathGet = (o: any, path: string) => { if (o === null || o === undefined) return undefined; if (!path.includes('.') || path in Object(o)) return o[path]; let x = o; for (const k of path.split('.')) { if (x === null || x === undefined) return undefined; x = x[k]; } return x; };
const copyOf = <T extends object>(o: T): T => (Array.isArray(o) ? ([...o] as T) : Object.assign(Object.create(Object.getPrototypeOf(o)), o));
const pathSet = (o: any, path: string, v: any) => { if (!path.includes('.') || path in o) { o[path] = v; return; } const l = path.split('.'); let x = o; l.slice(0, -1).forEach((k) => { x[k] = x[k] && typeof x[k] === 'object' ? copyOf(x[k]) : {}; x = x[k]; }); x[l[l.length - 1]] = v; };
const sameValue = (a: any, b: any) => a === b || (a ?? null) === (b ?? null) || (a instanceof Date && b instanceof Date && a.getTime() === b.getTime()) || (Number.isNaN(a) && Number.isNaN(b));

/** Everything the grid knows and does, without a page: columns, records, selection, editing and the clipboard. */
export class GridCore {
  readonly api: GridApi; dead = false; view: GridView | null = null;
  /** Counts what is drawn: `tick` any change, `epoch` one that touches every cell. */ tick = 0; epoch = 0; /** Counts changes that can reach cells of other rows; those are drawn again if their value is another one. */ soft = 0;
  // columns
  primary: Col[] = []; private made = new Map<string, Col>(); private pivoted: Col[] = []; private initial: { ids: string[]; state: Map<string, Col['state']> } | null = null;
  left: Col[] = []; center: Col[] = []; right: Col[] = []; shown: Col[] = []; private place = new Map<string, number>(); room = 0;
  // rows
  private nodes = new Map<string, RowNode>(); private byRow = new WeakMap<object, RowNode>(); leaves: RowNode[] = []; private groups = new Map<string, RowNode>(); root: RowNode; displayed: RowNode[] = []; top: RowNode[] = []; bottom: RowNode[] = []; private nextId = 0; private tree: RowNode[] = [];
  private picked = new Set<string>(); focus: Focus | null = null; blocks: Block[] = []; editing: Editing | null = null; fillTo: { r: number; c: number } | null = null;
  private listeners = new Set<() => void>(); private holding = 0; private pending = false; private warned = new Set<string>(); private undos: Written[][] = []; private redos: Written[][] = []; private step: Written[] | null = null; ready = false;

  /** Handlers of the app are called from the moment it is ready for them, not while the grid is being made. */ started = false;
  constructor(public options: GridOptions, started = true) {
    this.api = makeApi(this); this.root = new RowNode(this, 'root'); this.root.group = true; this.root.level = -1;
    this.buildColumns(); this.takeRows(options.rowData ?? []); this.pin(); this.rebuild(); this.started = started;
  }
  /** Changes when a row must be drawn again. */
  versionOf(n: RowNode): number { if (n.soft !== this.soft) { n.soft = this.soft; for (const [c, v] of n.drawn) if (this.at(c) >= 0 && !sameValue(this.value(n, c), v)) { n.version++; break; } } return n.version; }
  common() { return { api: this.api, context: this.options.context }; }
  warn(text: string) { if (this.warned.has(text)) return; this.warned.add(text); console.warn(`DataGrid: ${text}`); }
  subscribe = (f: () => void) => { this.listeners.add(f); return () => { this.listeners.delete(f); }; };
  emit() { if (this.dead) return; if (this.holding) { this.pending = true; return; } this.tick++; for (const f of [...this.listeners]) f(); }
  /** Several changes that are drawn once. */
  hold<T>(run: () => T): T { this.holding++; try { return run(); } finally { if (!--this.holding && this.pending) { this.pending = false; this.emit(); } } }
  fire(name: keyof GridOptions, extra: object = {}) { const f = this.options[name] as ((e: any) => void) | undefined; if (f && this.started && !this.dead) f({ ...this.common(), type: String(name).replace(/^on(.)/, (_, c: string) => c.toLowerCase()), ...extra }); }
  /** The first events, once the grid is on the page. */
  start() { this.started = true; this.fire('onGridReady'); this.fire('onModelUpdated'); if (this.options.rowData) this.fire('onRowDataUpdated'); }
  destroy() { this.dead = true; this.listeners.clear(); this.view = null; this.editing = null; }

  // ---- options -----------------------------------------------------------------------------------------------------
  /** Take over options that changed; the others stay. Settings written inline, new but alike on every render, cost nothing. */
  setOptions(next: GridOptions) {
    if (this.dead) return; const was = this.options, diff = new Set<keyof GridOptions>(), now: any = { ...was };
    for (const k of Object.keys(next) as (keyof GridOptions)[]) if (was[k] !== next[k] && !(SETTINGS.has(k) && alike(was[k], next[k], true))) { diff.add(k); now[k] = next[k]; }
    this.options = now; const drawn = [...diff].filter((k) => !/^on[A-Z]/.test(k) && !ASKED.has(k)); if (!drawn.length) return; const has = (...l: (keyof GridOptions)[]) => l.some((k) => diff.has(k)), before = new Map(this.primary.map((c) => [c, c.def]));
    this.hold(() => {
      const mode = has('pivotMode') && !!was.pivotMode !== !!this.options.pivotMode, cols = has('columnDefs', 'defaultColDef', 'autoGroupColumnDef', 'selectionColumnDef', 'rowSelection', 'groupDisplayType'); if (cols) { this.buildColumns(); this.searched = ''; this.kinds.clear(); }
      // new functions in otherwise equal definitions change how cells look, and the order of rows only where they decide it
      const deep = cols && ([...SETTINGS].some((k) => diff.has(k) && !alike(was[k], now[k], false)) || !!this.options.quickFilterText || this.primary.some((c) => { const a = before.get(c), b = c.def, t = c.state; return !a || ((t.sort || t.rowGroup || t.pivot || t.aggFunc) && (a.valueGetter !== b.valueGetter || a.comparator !== b.comparator || a.keyCreator !== b.keyCreator || a.aggFunc !== b.aggFunc)); }));
      const rows = has('rowData'); if (rows) this.takeRows(this.options.rowData ?? []); if (has('pinnedBottomRowData', 'pinnedTopRowData')) this.pin();
      if (has('groupDefaultExpanded')) for (const g of this.groups.values()) g.expanded = this.startsOpen(g.level);
      if (rows || deep || mode || has('quickFilterText', 'includeHiddenColumnsInQuickFilter', 'grandTotalRow', 'pivotRowTotals', 'pivotDefaultExpanded', 'removePivotHeaderRowWhenSingleValueColumn', 'groupDefaultExpanded')) this.rebuild();
      if (drawn.every((k) => ROWS_ONLY.has(k))) this.soft++; else this.epoch++; this.emit(); if (mode) this.fire('onColumnPivotModeChanged'); if (rows) { this.settleSelection('rowDataChanged'); this.fire('onRowDataUpdated'); } else if (has('rowSelection')) this.settleSelection('selectableChanged');
    });
  }

  // ---- columns -----------------------------------------------------------------------------------------------------
  private flat: FlatDef[] = [];
  private buildColumns() {
    const o = this.options, old = new Map(this.primary.map((c) => [c.id, c])), flat = (this.flat = flatten(o.columnDefs ?? [], o.defaultColDef)), next = flat.map(({ id, def, groups }) => { const c = old.get(id) ?? new Col(this, id, def); if (old.has(id)) c.redefine(def); c.groups = groups; return c; });
    // columns that stay keep the order people gave them; new ones come after the column they follow in the definitions
    const now = new Set(next), kept = this.primary.filter((c) => now.has(c)); next.forEach((c, i) => { if (old.has(c.id)) return; const before = next.slice(0, i).reverse().find((x) => kept.includes(x)); kept.splice(before ? kept.indexOf(before) + 1 : 0, 0, c); });
    this.primary = kept; const sel = this.own(SELECTION_COLUMN_ID, 'select', { headerName: '', sortable: false, resizable: false, suppressMovable: true, width: 48, ...o.selectionColumnDef }); if (!o.rowSelection || o.rowSelection.checkboxes === false) sel.state.hide = true; else if (sel.state.hide && !sel.def.hide) sel.state.hide = false;
    this.initial ??= { ids: this.primary.map((c) => c.id), state: new Map(this.primary.map((c) => [c.id, { ...c.state }])) }; for (const c of next) if (!this.initial.state.has(c.id)) { this.initial.ids.push(c.id); this.initial.state.set(c.id, { ...c.state }); }
    this.arrange();
  }
  private own(id: string, kind: Col['kind'], def: ColDef): Col { let c = this.made.get(id); if (c) c.redefine(def); else this.made.set(id, (c = new Col(this, id, def, kind))); return c; }
  /** Grouped columns, outermost first. */
  get groupCols() { return this.primary.filter((c) => c.state.rowGroup).sort((a, b) => (a.state.rowGroupIndex ?? 1e9) - (b.state.rowGroupIndex ?? 1e9)); }
  get pivotCols() { return this.pivoting ? this.primary.filter((c) => c.state.pivot).sort((a, b) => (a.state.pivotIndex ?? 1e9) - (b.state.pivotIndex ?? 1e9)) : []; }
  get valueCols() { return this.primary.filter((c) => c.state.aggFunc); }
  get pivoting() { return !!this.options.pivotMode; }
  /** The columns the groups are shown in. */
  private autoCols(): Col[] {
    const l = this.groupCols; if (!l.length) return []; const base: ColDef = { headerName: 'Group', ...this.options.defaultColDef, sortable: true, suppressMovable: true, ...this.options.autoGroupColumnDef };
    if (this.options.groupDisplayType !== 'multipleColumns') { const c = this.own(GROUP_COLUMN_ID, 'group', base); c.showing = null; return [c]; }
    return l.map((g) => { const c = this.own(`${GROUP_COLUMN_ID}-${g.id}`, 'group', { ...base, headerName: this.options.autoGroupColumnDef?.headerName ?? this.nameOf(g, 'header') }); c.showing = g; return c; });
  }
  /** Work out which columns are on screen, and where. */
  arrange() {
    const sel = this.made.get(SELECTION_COLUMN_ID)!, body = this.pivoting ? this.pivoted : this.primary.filter((c) => !c.state.hide), all = [sel, ...this.autoCols(), ...body].filter((c) => !c.state.hide);
    const sides = () => [this.left, this.center, this.right].map((l) => l.map((c) => c.id).join('\u0001')).join('\u0002'), was = sides();
    this.left = all.filter((c) => c.state.pinned === 'left'); this.right = all.filter((c) => c.state.pinned === 'right'); this.center = all.filter((c) => !c.state.pinned); this.shown = [...this.left, ...this.center, ...this.right]; this.place = new Map(this.shown.map((c, i) => [c.id, i])); this.heads++; if (this.measureWidths() || sides() !== was) this.epoch++;
    if (this.focus && !this.place.has(this.focus.col.id)) this.focus = null; this.blocks = this.blocks.filter((b) => this.place.has(b.from.col) && this.place.has(b.to.col)); if (this.editing && !this.place.has(this.editing.col.id)) this.editing = null;
  }
  /** Give flexible columns their share of the width. Returns whether a width changed. */
  measureWidths(room = this.room): boolean { this.room = room; const was = this.shown.map((c) => c.actual); flexWidths(this.shown, room - (this.left.length ? 1 : 0) - (this.right.length ? 1 : 0) /* the lines beside them */); return this.shown.some((c, i) => c.actual !== was[i]); }
  col(key: string | { getColId(): string } | null | undefined): Col | undefined { const id = typeof key === 'string' ? key : key?.getColId(); if (id === undefined) return undefined; return this.primary.find((c) => c.id === id) ?? this.shown.find((c) => c.id === id) ?? this.made.get(id); }
  at(c: Col | string): number { return this.place.get(typeof c === 'string' ? c : c.id) ?? -1; }
  nameOf(c: Col, location: 'header' | 'csv' | 'toolPanel' | null): string {
    if (c.kind === 'pivot') return c.def.headerName ?? ''; const d = c.def, g = d.headerValueGetter, name = typeof g === 'function' ? g({ ...this.common(), column: c, colDef: d, location }) : g ?? d.headerName ?? (d.field ? wordsOf(d.field) : c.id && !/^\d+$/.test(c.id) && c.kind === 'data' ? wordsOf(c.id) : '');
    const f = c.state.aggFunc; return f && c.kind === 'data' && !this.options.suppressAggFuncInHeader && (this.pivoting || this.groupCols.length) ? `${typeof f === 'string' ? f : 'func'}(${name})` : name;
  }
  state() { const own = [...this.made.values()].filter((c) => c.kind !== 'pivot' && !c.state.hide && (c.kind !== 'group' || this.place.has(c.id))); return [...own, ...this.primary].map((c) => c.snapshot()); }
  applyState(p: Parameters<GridApi['applyColumnState']>[0], source: ColumnEventType = 'api'): boolean {
    let found = true; const known = new Set<Col>(), sum = { sort: [] as Col[], hide: [] as Col[], pinned: [] as Col[], width: [] as Col[], group: [] as Col[], pivot: [] as Col[], value: [] as Col[] }, note = (c: Col, r: ReturnType<Col['apply']>) => { for (const k of Object.keys(sum) as (keyof typeof sum)[]) if (r[k]) sum[k].push(c); };
    this.hold(() => {
      if (p.state?.some((s) => s.colId.startsWith(GROUP_COLUMN_ID))) this.autoCols();
      for (const s of p.state ?? []) { const c = this.col(s.colId); if (!c) { found = false; continue; } known.add(c); const r = c.apply({ ...p.defaultState, ...s }); note(c, r); }
      if (p.defaultState) for (const c of [...this.primary, ...this.pivoted, ...[...this.made.values()].filter((x) => x.kind === 'group')]) if (!known.has(c)) note(c, c.apply(c.kind === 'data' ? p.defaultState : { sort: p.defaultState.sort }));
      const was = this.primary; if (p.applyOrder && p.state) { const l = p.state.map((s) => this.primary.find((c) => c.id === s.colId)).filter((c): c is Col => !!c); this.primary = [...new Set([...l, ...this.primary])]; } const moved = this.primary.some((c, i) => c !== was[i]);
      if (sum.group.length || sum.pivot.length || sum.value.length || sum.sort.length) this.rebuild(); else this.arrange(); this.emit();
      const tell = (n: keyof GridOptions, l: Col[]) => { if (l.length) this.fire(n, { source, columns: l, column: l.length === 1 ? l[0] : null }); };
      if (moved) this.fire('onColumnMoved', { source, columns: this.primary, column: null }); tell('onColumnVisible', sum.hide); tell('onColumnPinned', sum.pinned); if (sum.width.length) this.fire('onColumnResized', { source, columns: sum.width, column: sum.width.length === 1 ? sum.width[0] : null, finished: true });
      tell('onSortChanged', sum.sort); tell('onColumnRowGroupChanged', sum.group); tell('onColumnPivotChanged', sum.pivot); tell('onColumnValueChanged', sum.value);
    }); return found;
  }
  resetState() { const s = this.initial; if (!s) return; this.applyState({ state: s.ids.filter((id) => this.col(id)).map((id) => ({ colId: id, ...s.state.get(id)! })), applyOrder: true }); }
  /** A click on a header: up, down, off. */
  sortBy(c: Col, add: boolean) {
    if (!c.sortable) return; const next = c.state.sort === 'asc' ? 'desc' : c.state.sort === 'desc' ? null : 'asc', all = [...this.primary, ...this.made.values(), ...this.pivoted]; if (!add) for (const x of all) if (x !== c) { x.state.sort = null; x.state.sortIndex = null; }
    const last = Math.max(-1, ...all.filter((x) => x.state.sort && x !== c).map((x) => x.state.sortIndex ?? 0)); c.state.sort = next; c.state.sortIndex = next ? (add ? c.state.sortIndex ?? last + 1 : 0) : null; this.hold(() => { this.rebuild(); this.heads++; this.emit(); this.fire('onSortChanged', { source: 'uiColumnSorted', columns: [c], column: c }); });
  }
  /** Put columns in front of another one, or last. */
  move(cols: Col[], before: Col | null, source: ColumnEventType) {
    const l = cols.filter((c) => c.kind === 'data'); if (!l.length || (before && l.includes(before))) return; const rest = this.primary.filter((c) => !l.includes(c)), at = before ? rest.indexOf(before) : rest.length, next = [...rest.slice(0, at), ...l, ...rest.slice(at)]; if (at < 0 || next.every((c, i) => c === this.primary[i])) return;
    this.primary = next; this.hold(() => { this.arrange(); this.emit(); this.fire('onColumnMoved', { source, columns: l, column: l.length === 1 ? l[0] : null }); });
  }
  resize(widths: [Col, number][], source: ColumnEventType, finished = true) { const l = widths.filter(([c, w]) => c.clamp(w) !== c.actual || c.state.flex); this.hold(() => { for (const [c, w] of l) { c.state.width = c.clamp(w); c.state.flex = null; } if (l.length) { this.arrange(); this.emit(); } if (l.length || finished) this.fire('onColumnResized', { source, finished, columns: l.map(([c]) => c), column: l.length === 1 ? l[0][0] : null }); }); }

  // ---- records -----------------------------------------------------------------------------------------------------
  private takeRows(rows: readonly any[]) {
    const id = this.options.getRowId, next = new Map<string, RowNode>(), l: RowNode[] = [];
    rows.forEach((row, i) => {
      const obj = row !== null && typeof row === 'object'; let k = id ? String(id({ ...this.common(), data: row, level: 0 })) : obj ? this.byRow.get(row)?.id : undefined; if (k === undefined || (!id && next.has(k))) k = String(this.nextId++);
      if (next.has(k)) { this.warn(`Two records have the id "${k}". Each needs one of its own, or selecting and editing one also reaches the other.`); let n = 2; while (next.has(`${k} (${n})`)) n++; k = `${k} (${n})`; }
      let n = this.nodes.get(k); if (!n) n = new RowNode(this, k); if (n.src !== row) { n.src = n.data = row; n.version++; n.search = null; } n.order = i; if (obj && !id) this.byRow.set(row, n); next.set(k, n); l.push(n);
    });
    this.nodes = next; this.leaves = l; this.kinds.clear(); const pickable = this.options.rowSelection?.isRowSelectable; for (const n of l) n.selectable = pickable ? pickable(n) !== false : true;
    if (this.focus && !this.focus.node.group && !this.focus.node.rowPinned && next.get(this.focus.node.id) !== this.focus.node) this.focus = null; const e = this.editing; if (e && !e.node.rowPinned && next.get(e.node.id) !== e.node) this.editing = null;
  }
  private pin() { const make = (at: 'top' | 'bottom', old: RowNode[], rows?: any[] | null) => (rows ?? []).map((data, i) => { const n = old[i] ?? new RowNode(this, `${at[0]}-${i}`); n.rowPinned = at; n.rowIndex = i; n.selectable = false; if (n.src !== data) { n.src = n.data = data; n.version++; } return n; }); this.top = make('top', this.top, this.options.pinnedTopRowData); this.bottom = make('bottom', this.bottom, this.options.pinnedBottomRowData); }
  private startsOpen(level: number) { const d = this.options.groupDefaultExpanded ?? 0; return d === -1 || level < d; }

  /** Whether a word is in one of the columns. It stops at the first that has it. */
  private finds(n: RowNode, cols: Col[], word: string): boolean {
    const l = (n.search ??= []); for (let i = 0; i < cols.length; i++) { let t = l[i]; if (t === undefined) { const c = cols[i], value = this.value(n, c), f = c.def.getQuickFilterText, x = f ? f({ ...this.common(), value, data: n.data, node: n, column: c, colDef: c.def }) : value; t = l[i] = x === null || x === undefined ? '' : String(x).toLowerCase(); } if (t.includes(word)) return true; } return false;
  }
  private searched = '';
  private passes(): (n: RowNode) => boolean {
    const o = this.options, words = (o.quickFilterText ?? '').toLowerCase().split(/\s+/).filter(Boolean), outside = o.doesExternalFilterPass && (o.isExternalFilterPresent?.() ?? true) ? o.doesExternalFilterPass : null, cols = words.length ? this.primary.filter((c) => o.includeHiddenColumnsInQuickFilter || !c.state.hide || c.state.rowGroup) : [], sig = cols.map((c) => c.id).join('|');
    if (words.length && sig !== this.searched) { /* without words nothing is read, and what was gathered stays for the next search */ this.searched = sig; for (const n of this.leaves) n.search = null; } return (n) => (!outside || outside(n)) && (!words.length || words.every((w) => this.finds(n, cols, w)));
  }
  private filtered = new Map<RowNode, RowNode[]>(); kept: RowNode[] = [];
  /** The records below a group that pass the filter. */ under(n: RowNode): RowNode[] { return n.group ? this.filtered.get(n) ?? [] : [n]; }

  /** Filter, group, total, sort and lay out the rows again. */
  rebuild() {
    const levels = this.groupCols, pass = this.passes(), was = this.displayed.map((n) => n.id).join('\n'), root = this.root; for (const n of this.displayed) n.rowIndex = null;
    root.allLeafChildren = this.leaves; this.kept = this.leaves.filter(pass); this.filtered = new Map([[root, this.kept]]); const seen = new Map<string, RowNode>(); let top: RowNode[] = this.kept;
    if (levels.length) {
      const all = new Map<RowNode, RowNode[]>(), kids = new Map<RowNode, RowNode[]>([[root, []]]), ok = new Set(this.kept);
      for (const leaf of this.leaves) {
        let at = root; levels.forEach((c, level) => {
          const key = groupKey(this, leaf, c), id = `${at === root ? 'row-group' : at.id}-${c.id}-${key}`; let g = seen.get(id);
          if (!g) { g = this.groups.get(id) ?? new RowNode(this, id); if (!this.groups.has(id)) g.expanded = this.startsOpen(level); g.group = true; g.key = key; g.field = c.def.field ?? null; g.rowGroupColumn = c; g.level = level; g.parent = at; g.version++; seen.set(id, g); all.set(g, []); kids.set(g, []); kids.get(at)!.push(g); }
          all.get(g)!.push(leaf); at = g;
        }); leaf.parent = at; leaf.level = levels.length; kids.get(at)!.push(leaf);
      }
      for (const [g, l] of all) { g.allLeafChildren = l; this.filtered.set(g, l.filter((n) => ok.has(n))); } const live = (l: RowNode[]) => l.filter((n) => (n.group ? this.filtered.get(n)!.length > 0 : ok.has(n))); for (const [g, l] of kids) g.childrenAfterSort = live(l); top = root.childrenAfterSort!;
    } else { for (const n of this.leaves) { n.parent = root; n.level = 0; } root.childrenAfterSort = top; }
    this.groups = seen; this.pivot(); this.total(); this.sort(root, levels); this.arrange(); this.layRows(was);
  }
  /** Sum up groups and the grand total. */
  private total() {
    const gs = [...this.groups.values()], cols = this.valueCols, all = this.options.grandTotalRow || this.pivoting ? [this.root, ...gs] : gs; if (!cols.length) { for (const g of all) g.aggData = null; return; }
    for (const g of all) {
      const l = this.under(g), d: Record<string, any> = {}; for (const c of cols) d[c.id] = aggregate(this, c.state.aggFunc!, c, l, g);
      if (this.pivoted.some((p) => p.kind === 'pivot')) {
        const parts = new Map<string, RowNode[]>(); for (const n of l) { let k = ''; for (const x of this.pivotPath.get(n)!) { k += `${x}\u0001`; const at = parts.get(k); if (at) at.push(n); else parts.set(k, [n]); } }
        for (const p of this.pivoted) if (p.kind === 'pivot') { const v = p.valueCol!, k = p.pivotKeys; d[p.id] = k.length ? aggregate(this, v.state.aggFunc!, v, parts.get(k.map((x) => `${x}\u0001`).join('')) ?? [], g) : d[v.id]; }
      } g.aggData = d; g.version++;
    }
  }
  private pivotPath = new Map<RowNode, string[]>();
  /** Pivot groups a person opened or closed, by their keys. */ private pivotOpen = new Map<string, boolean>();
  private isPivotOpen(keys: string[]) { const to = this.options.pivotDefaultExpanded ?? 0; return this.pivotOpen.get(keys.join('\u0001')) ?? (to === -1 || keys.length <= to); }
  /** Show the columns inside a pivot group, or only their totals. */
  togglePivot(keys: string[]) { this.pivotOpen.set(keys.join('\u0001'), !this.isPivotOpen(keys)); this.hold(() => { this.rebuild(); this.epoch++; this.emit(); }); }
  /** Make a column for each combination of values in the pivot columns. */
  private pivot() {
    if (!this.pivoting) { this.pivoted = []; return; } const over = this.pivotCols, values = this.valueCols; if (!over.length) { this.pivoted = values; return; }
    const o = this.options, solo = !!o.removePivotHeaderRowWhenSingleValueColumn && values.length === 1, first = new Map<string, RowNode>(), paths = new Map<string, string[]>(); this.pivotPath = new Map();
    for (const n of this.kept) { const p = over.map((c) => groupKey(this, n, c)); this.pivotPath.set(n, p); paths.set(p.join('\u0001'), p); p.forEach((k, i) => { const f = `${i}\u0001${k}`; if (!first.has(f)) first.set(f, n); }); }
    const by = (i: number, a: string, b: string) => { const c = over[i]; if (c.def.pivotComparator) return c.def.pivotComparator(a, b); const x = first.get(`${i}\u0001${a}`)!, y = first.get(`${i}\u0001${b}`)!; return a === b ? 0 : c.def.comparator ? c.def.comparator(this.value(x, c), this.value(y, c), x, y, false) : compareValues(this.value(x, c), this.value(y, c)); };
    const keys = [...paths.values()].sort((a, b) => { for (let i = 0; i < a.length; i++) { const d = by(i, a[i], b[i]); if (d) return d; } return 0; }), make = (k: string[], v: Col, total: boolean) => {
      const id = total ? `PivotRowTotal_pivot_${over.map((c) => c.id).join('-')}__${v.id}` : `pivot_${over.map((c) => c.id).join('-')}_${tag(k)}_${v.id}`, words = total ? ['Total'] : k, name = v.def.headerName ?? this.nameOf(v, 'header').replace(/^\w+\((.*)\)$/, '$1');
      const bare = solo && (total || k.length === over.length), c = this.own(id, 'pivot', { ...v.def, colId: id, hide: false, headerName: bare ? words[words.length - 1] : name, editable: false, pinned: null, rowGroup: undefined, pivot: undefined, aggFunc: undefined, valueGetter: undefined, sort: undefined }); c.pivotKeys = total ? [] : k; c.valueCol = v; c.groups = (bare ? words.slice(0, -1) : words).map((w, i) => ({ id: `${total ? 'total' : 'pivot'}-${tag(words.slice(0, i + 1))}`, def: { headerName: w, children: [] }, ...(!total && i < over.length - 1 ? { keys: k.slice(0, i + 1), open: this.isPivotOpen(k.slice(0, i + 1)) } : null) })); return c;
    };
    // a closed group stands for everything in it
    const cut = new Map<string, string[]>(); for (const k of keys) { let n = 1; while (n < k.length && this.isPivotOpen(k.slice(0, n))) n++; const p = k.slice(0, n); cut.set(p.join('\u0001'), p); }
    const l = [...cut.values()].flatMap((k) => values.map((v) => make(k, v, false))), totals = o.pivotRowTotals ? values.map((v) => make([], v, true)) : []; this.pivoted = o.pivotRowTotals === 'before' ? [...totals, ...l] : [...l, ...totals];
  }
  private sort(root: RowNode, levels: Col[]) {
    const rules = [...this.primary, ...this.made.values()].filter((c) => c.state.sort).sort((a, b) => (a.state.sortIndex ?? 0) - (b.state.sortIndex ?? 0)), post = this.options.postSortRows;
    const walk = (p: RowNode) => {
      let l = p.childrenAfterSort!; const grouped = l[0]?.group, level = grouped ? levels[p.level + 1] : undefined, run = rules.flatMap((c) => {
        const desc = c.state.sort === 'desc', sign = desc ? -1 : 1, use = (col: Col, get: (n: RowNode) => any) => { const f = col.def.comparator, m = new Map(l.map((n) => [n, get(n)])); return [(a: RowNode, b: RowNode) => sign * (f ? f(m.get(a), m.get(b), a, b, desc) : compareValues(m.get(a), m.get(b)))]; };
        if (!grouped) return c.kind === 'data' ? use(c, (n) => this.value(n, c)) : []; if (c === level || (c.kind === 'group' && (!c.showing || c.showing === level))) return use(c === level ? c : c.def.comparator ? c : level!, (n) => (n.key === BLANKS ? null : this.value(n.allLeafChildren![0], level!)));
        return c.kind === 'group' ? [] : use(c, (n) => n.aggData?.[c.id]);
      });
      if (run.length) l = [...l].sort((a, b) => { for (const f of run) { const d = f(a, b); if (d) return d; } return 0; }); else if (l === this.kept) l = [...l];
      if (post) { const nodes = [...l]; post({ ...this.common(), nodes }); l = nodes as RowNode[]; } p.childrenAfterSort = l; for (const g of l) if (g.group) walk(g);
    }; walk(root);
  }
  /** Put open groups, records and totals into one list. */
  private layRows(was?: string) {
    const out: RowNode[] = [], o = this.options, flat = this.pivoting, walk = (l: RowNode[]) => { for (const n of l) { if (flat && !n.group) return; out.push(n); if (n.group && n.expanded && n.childrenAfterSort) walk(n.childrenAfterSort); } }; for (const n of this.leaves) n.rowIndex = null; for (const g of this.groups.values()) g.rowIndex = null;
    if (flat && !this.groupCols.length) { if (this.kept.length) out.push(this.root); } else walk(this.root.childrenAfterSort ?? []); this.root.footer = false; const sum = o.grandTotalRow; if (sum && this.kept.length && !out.includes(this.root)) { this.root.footer = true; if (sum === 'top') out.unshift(this.root); else if (sum === 'bottom') out.push(this.root); }
    out.forEach((n, i) => { n.rowIndex = i; }); this.displayed = out; if (was !== undefined && was !== out.map((n) => n.id).join('\n')) this.blocks = [];
    const f = this.focus; if (f && !f.node.rowPinned && f.node.rowIndex === null) this.focus = null; if (f && this.focus && !this.blocks.length) this.blocks = this.single(f.node, f.col); this.fire('onModelUpdated');
  }
  /** The grand total when it stays in view below the rows. */
  get pinnedTotal(): RowNode | null { return this.options.grandTotalRow === 'pinnedBottom' && this.kept.length ? this.root : null; }
  expand(n: RowNode, on: boolean) { if (!n.group || n.expanded === on) return; n.expanded = on; n.version++; this.hold(() => { this.layRows(); this.blocks = []; this.emit(); this.fire('onRowGroupOpened', { node: n, expanded: on }); }); }
  expandAll(on: boolean) { for (const g of this.groups.values()) { g.expanded = on; g.version++; } this.blocks = []; this.layRows(); this.emit(); }
  node(id: string) { return this.nodes.get(id) ?? this.groups.get(id) ?? this.bottom.find((n) => n.id === id) ?? this.top.find((n) => n.id === id); }
  allNodes(): RowNode[] { return [...this.groups.values(), ...this.leaves]; }
  /** All rows in their order, also those inside closed groups. */
  sortedNodes(): RowNode[] { const out: RowNode[] = [], walk = (l: RowNode[]) => { for (const n of l) { out.push(n); if (n.group && n.childrenAfterSort) walk(n.childrenAfterSort); } }; walk(this.root.childrenAfterSort ?? []); return out; }

  // ---- values ------------------------------------------------------------------------------------------------------
  value(n: RowNode, c: Col): any {
    if (c.kind === 'select') return undefined; if (c.kind === 'group') { if (n.footer) return 'Total'; if (!n.group || !n.rowGroupColumn || (c.showing && c.showing !== n.rowGroupColumn)) return undefined; return n.key === BLANKS ? BLANKS : this.value(n.allLeafChildren![0], n.rowGroupColumn); }
    if (n.group || n.footer) { if (c.def.valueGetter && !(n.aggData && c.id in n.aggData)) return undefined; return n.aggData?.[c.id]; } const d = c.def;
    if (d.valueGetter) return d.valueGetter({ ...this.common(), data: n.data, node: n, column: c, colDef: d, getValue: (id) => { const x = this.col(id); return x && x !== c ? this.value(n, x) : undefined; } }); return d.field ? pathGet(n.data, d.field) : undefined;
  }
  /** What a value looks like in a column, or undefined when the column has no format of its own. A group reads like the cells it was made from. */
  format(n: RowNode | null, c: Col, value: any): string | undefined { const f = c.def.valueFormatter; if (!f && c.kind === 'group' && n?.group && !n.footer && n.rowGroupColumn && value !== undefined && value !== BLANKS) return this.format(n.allLeafChildren![0], n.rowGroupColumn, value); return f ? f({ ...this.common(), value, data: n?.data, node: n, column: c, colDef: c.def }) : undefined; }
  text(n: RowNode | null, c: Col, value: any): string { const t = this.format(n, c, value); if (t !== undefined && t !== null) return String(t); if (value === null || value === undefined) return ''; if (value instanceof Date) return Number.isNaN(value.getTime()) ? '' : value.toLocaleDateString(this.options.locale); return Array.isArray(value) ? value.join(', ') : String(value); }
  editable(n: { group?: boolean; footer?: boolean; data?: any }, c: Col): boolean {
    const node = n as RowNode, e = c.def.editable; if (c.kind !== 'data' || !e || node.group || node.footer || this.pivoting || node.data === undefined || node.data === null) return false; return typeof e === 'function' ? !!e({ ...this.common(), data: node.data, node, column: c, colDef: c.def }) : true;
  }
  /** Change a cell. The app's own record stays as it is: the row gets a changed copy, until the app hands in a new one. */
  write(n: RowNode, c: Col, now: any, source: EditSource): boolean {
    const d = c.def; if (n.group || n.footer || n.data === undefined || n.data === null) return false; const old = this.value(n, c), raw = d.field ? pathGet(n.data, d.field) : old, data = copyOf(n.data);
    if (d.valueSetter) { if (!d.valueSetter({ ...this.common(), newValue: now, oldValue: old, data, node: n, column: c, colDef: d })) return false; }
    else if (d.field) { if ((d.equals ?? sameValue)(raw, now)) return false; pathSet(data, d.field, now); } else { this.warn(`Column "${c.id}" can't be edited: it has neither a field nor a valueSetter.`); return false; }
    n.data = data; n.version++; n.search = null; this.kinds.delete(c); this.step?.push({ node: n.id, col: c.id, was: d.valueSetter ? old : raw, now }); this.hold(() => { this.stale = true; if (!this.batching) this.afterWrites(); this.emit(); this.fire('onCellValueChanged', { event: null, rowIndex: n.rowIndex, rowPinned: n.rowPinned, column: c, colDef: d, data: n.data, node: n, oldValue: old, newValue: now, value: now, source }); }); return true;
  }
  private stale = false; private batching = 0; private afterWrites() { if (!this.stale) return; this.stale = false; this.soft++; if (this.groups.size || this.options.grandTotalRow) this.total(); }
  /** Changes made in one go, taken back in one go. */
  private together<T>(run: () => T, record = true): T {
    const outer = this.step, mine: Written[] | null = record && !outer ? [] : outer; this.step = record ? mine : null; this.batching++;
    try { return this.hold(run); } finally { this.batching--; if (!this.batching) this.hold(() => { this.afterWrites(); this.emit(); }); this.step = outer; if (record && !outer && mine!.length && this.options.undoRedoCellEditing) { this.undos.push(mine!); if (this.undos.length > (this.options.undoRedoCellEditingLimit ?? 100)) this.undos.shift(); this.redos = []; } }
  }
  undo(back = true) { const from = back ? this.undos : this.redos, l = from.pop(); if (!l) return; this.together(() => { for (const w of back ? [...l].reverse() : l) { const n = this.node(w.node), c = this.col(w.col); if (n && c) this.write(n, c, back ? w.was : w.now, back ? 'undo' : 'redo'); } }, false); (back ? this.redos : this.undos).push(l); }
  /** Pass a value from outside through the column's parser. */
  private parse(n: RowNode, c: Col, v: any): any { const p = c.def.valueParser; return p ? p({ ...this.common(), newValue: v, oldValue: this.value(n, c), data: n.data, node: n, column: c, colDef: c.def }) : v; }

  // ---- selecting records -------------------------------------------------------------------------------------------
  private get below() { const g = this.options.rowSelection?.groupSelects; return g === 'descendants' || g === 'filteredDescendants'; }
  private membersOf(n: RowNode): RowNode[] { if (!n.group) return [n]; if (!this.below) return [n]; return (this.options.rowSelection?.groupSelects === 'filteredDescendants' ? this.under(n) : n.allLeafChildren ?? []).filter((x) => x.selectable); }
  selectedState(n: RowNode): boolean | undefined { if (!n.group || !this.below) return this.picked.has(n.id); const l = this.membersOf(n), k = l.filter((x) => this.picked.has(x.id)).length; return k === 0 ? false : k === l.length ? true : undefined; }
  select(nodes: RowNode[], on: boolean, source: SelectionEventSourceType, clearOthers = false) {
    const o = this.options.rowSelection; if (!o || this.dead) return; let changed = false; const l = nodes.flatMap((n) => this.membersOf(n)), take = o.mode === 'singleRow' && on ? l.slice(-1) : l; if ((clearOthers || o.mode === 'singleRow') && on) { const keep = new Set(take.map((n) => n.id)); for (const id of [...this.picked]) if (!keep.has(id)) { this.picked.delete(id); changed = true; } }
    for (const n of take) { if (on && (!n.selectable || n.rowPinned || n.footer)) continue; if (on === this.picked.has(n.id)) continue; if (on) this.picked.add(n.id); else this.picked.delete(n.id); changed = true; } if (changed) this.heads++; if (changed) this.hold(() => { this.emit(); this.fire('onSelectionChanged', { source }); });
  }
  private range(mode: 'all' | 'filtered' | 'currentPage' = 'all') { return mode === 'all' ? this.leaves : this.kept; }
  selectAll(on: boolean, mode: 'all' | 'filtered' | 'currentPage' | undefined, source: SelectionEventSourceType) { this.select(on ? this.range(mode) : mode === 'filtered' || mode === 'currentPage' ? [...this.range(mode), ...this.groups.values()] : this.selectedNodes(), on, source); }
  /** The box in the header: true, false, or undefined for some. */
  /** Counts changes the header shows: sorting, groups, and how many rows are chosen. */ heads = 0; private chosen: { at: number; is: boolean | undefined } | null = null;
  get allSelected(): boolean | undefined { if (this.chosen?.at !== this.heads) this.chosen = { at: this.heads, is: this.countChosen() }; return this.chosen.is; }
  private countChosen(): boolean | undefined { const l = this.range(this.options.rowSelection?.selectAll).filter((n) => n.selectable); let k = 0; for (const n of l) if (this.picked.has(n.id)) k++; return k === 0 ? false : k === l.length ? true : undefined; }
  selectedNodes(): RowNode[] { return [...(this.below ? [] : [...this.groups.values()]), ...this.leaves].filter((n) => this.picked.has(n.id)); }
  /** Records that left, or can't be selected any more, are no longer selected. */
  private settleSelection(source: SelectionEventSourceType) {
    const pickable = this.options.rowSelection?.isRowSelectable; for (const n of this.leaves) n.selectable = pickable ? pickable(n) !== false : true; let gone = false, barred = false; for (const id of [...this.picked]) { const n = this.nodes.get(id) ?? this.groups.get(id); if (n?.selectable) continue; this.picked.delete(id); if (n) barred = true; else gone = true; } if (gone || barred) { this.heads++; this.emit(); this.fire('onSelectionChanged', { source: gone ? source : 'selectableChanged' }); }
  }

  // ---- the cell in use, and blocks of cells ------------------------------------------------------------------------
  get blocksOn() { return !!this.options.cellSelection && !this.options.suppressCellFocus; }
  private single(n: RowNode, c: Col): Block[] { if (!this.blocksOn || n.rowIndex === null || n.rowPinned || n === this.pinnedTotal || c.kind === 'select') return []; const p = { r: n.rowIndex, col: c.id }; return [{ from: p, to: p }]; }
  setFocus(n: RowNode | null, c: Col | null, extend: 'no' | 'extend' | 'add' = 'no') {
    if (this.options.suppressCellFocus) return; if (!n || !c) { if (this.focus) { this.focus = null; this.blocks = []; this.emit(); } return; } const b = this.blocks[this.blocks.length - 1];
    if (extend === 'extend' && b && n.rowIndex !== null && !n.rowPinned) { this.blocks = [...this.blocks.slice(0, -1), { from: b.from, to: { r: n.rowIndex, col: c.id } }]; this.emit(); this.fire('onCellSelectionChanged'); return; }
    const same = this.focus?.node === n && this.focus.col === c; this.focus = { node: n, col: c }; this.blocks = extend === 'add' ? [...this.blocks, ...this.single(n, c)] : this.single(n, c); this.emit(); if (!same) this.fire('onCellFocused', { rowIndex: n.rowIndex, column: c, rowPinned: n.rowPinned }); if (this.blocksOn) this.fire('onCellSelectionChanged');
  }
  /** A block as positions, smallest first. */
  box(b: Block) { const c1 = this.at(b.from.col), c2 = this.at(b.to.col); return { r1: Math.min(b.from.r, b.to.r), r2: Math.max(b.from.r, b.to.r), c1: Math.min(c1, c2), c2: Math.max(c1, c2) }; }
  ranges(): CellRange[] { return this.blocks.map((b) => { const g = this.box(b); return { startRow: { rowIndex: b.from.r, rowPinned: null }, endRow: { rowIndex: b.to.r, rowPinned: null }, columns: this.shown.slice(g.c1, g.c2 + 1) }; }); }
  /** Rows that can be stepped through, with what is pinned above and below. */
  get steps(): RowNode[] { const t = this.pinnedTotal; return [...this.top, ...this.displayed, ...this.bottom, ...(t ? [t] : [])]; }
  go(dr: number, dc: number, extend = false) {
    const f = this.focus; if (!f) return; const rows = this.steps, cols = this.shown.filter((c) => c.kind !== 'select' || this.options.rowSelection), b = extend ? this.blocks[this.blocks.length - 1] : undefined, from = b ? { n: this.displayed[b.to.r], c: this.col(b.to.col)! } : { n: f.node, c: f.col }; if (!from.n) return;
    const body = extend ? this.displayed : rows, r = Math.max(0, Math.min(body.length - 1, body.indexOf(from.n) + dr)), c = Math.max(0, Math.min(cols.length - 1, cols.indexOf(from.c) + dc)); if (!body[r] || !cols[c]) return; this.setFocus(body[r], cols[c], extend ? 'extend' : 'no'); this.reveal(body[r], cols[c]);
  }
  reveal(n: RowNode, c: Col) { if (!n.rowPinned && n.rowIndex !== null) this.view?.showRow(n.rowIndex); this.view?.showColumn(c); }
  /** The next or previous cell in reading order; with `edit`, the next one that takes typing. */
  tab(back: boolean, edit: boolean): boolean {
    const f = this.focus; if (!f) return false; const cols = this.shown.filter((c) => c.kind !== 'select'), rows = this.displayed, n = cols.length, start = (rows.indexOf(f.node) * n) + cols.indexOf(f.col), d = back ? -1 : 1; if (f.node.rowPinned || !rows.includes(f.node)) return false;
    for (let i = start + d; i >= 0 && i < rows.length * n; i += d) { const r = rows[Math.floor(i / n)], c = cols[i % n]; if (edit && !this.editable(r, c)) continue; this.setFocus(r, c); this.reveal(r, c); if (edit) this.startEdit(r, c, null); return true; } return false;
  }
  selectAllCells() { if (!this.blocksOn) { if (this.options.rowSelection?.mode === 'multiRow') this.selectAll(true, 'filtered', 'keyboardSelectAll'); return; } const cols = this.shown.filter((c) => c.kind !== 'select'); if (!cols.length || !this.displayed.length) return; this.blocks = [{ from: { r: 0, col: cols[0].id }, to: { r: this.displayed.length - 1, col: cols[cols.length - 1].id } }]; this.emit(); this.fire('onCellSelectionChanged'); }

  // ---- editing -----------------------------------------------------------------------------------------------------
  editorKind(n: RowNode, c: Col): EditorKind | null { const e = c.def.cellEditor; if (e && typeof e !== 'string') return null; if (e) { const k = EDITORS[e]; if (!k) this.warn(`There is no editor named "${e}". The names are text, number, select, date, largeText and checkbox.`); return k ?? 'text'; } const t = c.def.type; if (t === 'numericColumn' || (Array.isArray(t) && t.includes('numericColumn'))) return 'number'; const own = kindOf(this.value(n, c)); if (own) return own; if (!this.kinds.has(c)) { let k: EditorKind | null = null; for (const x of this.leaves) if ((k = kindOf(this.value(x, c)))) break; this.kinds.set(c, k); } return this.kinds.get(c) ?? 'text'; }
  /** What the first filled cell of a column holds, for cells that are empty. */ private kinds = new Map<Col, EditorKind | null>();
  startEdit(n: RowNode, c: Col, eventKey: string | null): boolean {
    if (this.editing) this.stopEdit(); if (this.dead || !this.editable(n, c)) return false; const kind = this.editorKind(n, c), start = this.value(n, c); this.setFocus(n, c); if (kind === 'checkbox') { this.together(() => this.write(n, c, !start, 'edit')); return false; }
    this.editing = { node: n, col: c, start, value: start, dirty: false, eventKey, invalid: null, kind }; this.reveal(n, c); this.hold(() => { this.emit(); this.fire('onCellEditingStarted', this.cellEvent(n, c)); }); return true;
  }
  cellEvent(n: RowNode, c: Col, event: Event | null = null) { return { value: this.value(n, c), data: n.data, node: n, column: c, colDef: c.def, rowIndex: n.rowIndex, rowPinned: n.rowPinned, event }; }
  editorParams(e: Editing): ICellEditorParams & Record<string, any> {
    const { node: n, col: c } = e, base = { ...this.common(), value: e.start, data: n.data, node: n, column: c, colDef: c.def, rowIndex: n.rowIndex ?? 0, eventKey: e.eventKey, stopEditing: (cancel?: boolean) => this.stopEdit(cancel), formatValue: (v: any) => this.text(n, c, v), parseValue: (v: string) => this.parse(n, c, v) }, own = c.def.cellEditorParams; return { ...base, ...(typeof own === 'function' ? own(base) : own) };
  }
  type(value: any, invalid: string | null = null) { const e = this.editing; if (!e) return; e.value = value; e.dirty = true; e.invalid = invalid; }
  /** `away`: the person went elsewhere, so the focus is not taken back. */
  stopEdit(cancel = false, away = false): boolean {
    const e = this.editing; if (!e) return false; this.editing = null; let changed = false, now = e.value; const { node: n, col: c } = e;
    if (!cancel && e.dirty && !e.invalid && this.editable(n, c)) {
      if (e.kind === 'text' || e.kind === 'largeText') { if (c.def.valueParser) now = this.parse(n, c, now); else if (now === '') now = null; else if (typeof e.start === 'number') now = this.number(String(now)) ?? e.start; } else if (e.kind !== 'number' && c.def.valueParser) now = this.parse(n, c, now); else if (e.kind === 'number' && c.def.valueParser) now = this.parse(n, c, now === null ? '' : String(now));
      if (!sameValue(now, e.start) && !(now === null && e.start === '')) changed = this.together(() => this.write(n, c, now, 'edit'));
    }
    this.hold(() => { this.emit(); this.fire('onCellEditingStopped', { ...this.cellEvent(n, c), oldValue: e.start, newValue: cancel ? undefined : now, valueChanged: changed }); }); if (!away) this.view?.focus(); return changed;
  }
  /**
   * A number as people write it. A currency around it is dropped and a percent sign counts. With both marks the last one is the decimal mark, whatever the locale.
   * With one of them the locale decides: 1.234 is 1234 in German. A mark that can't separate thousands there, as in 12,7 or 0,125, is a decimal mark.
   */
  number(text: string): number | null {
    const t = text.replace(/[\s\u00a0\u202f'’]/g, '').replace(/^\u2212/, '-').replace(/^([+-]?)(?:\p{Sc}|[A-Z]{3})(?=[-+\d.,])/u, '$1').replace(/(?:\p{Sc}|[A-Z]{3})$/u, ''); if (/\d%$/.test(t)) { const n = this.number(t.slice(0, -1)); return n === null ? null : +(n / 100).toPrecision(14); }
    const m = /^([+-]?)([\d.,]*\d[\d.,]*)$/.exec(t); if (!m) return null; const x = m[2], dots = x.split('.').length - 1, commas = x.split(',').length - 1; let mark = '';
    if (dots && commas) mark = x.lastIndexOf('.') > x.lastIndexOf(',') ? '.' : ','; else if (dots + commas === 1) { const one = dots ? '.' : ','; mark = one === this.locale.group && /^[1-9]\d{0,2}[.,]\d{3}$/.test(x) ? '' : one; }
    const at = mark ? x.lastIndexOf(mark) : -1, whole = at < 0 ? x : x.slice(0, at), rest = at < 0 ? '' : x.slice(at + 1); if (/[.,]/.test(rest) || (/[.,]/.test(whole) && (!/^\d{1,3}([.,]\d{3})+$/.test(whole) || (mark && whole.includes(mark))))) return null;
    const n = Number(`${whole.replace(/[.,]/g, '') || 0}.${rest || 0}`); return m[1] === '-' ? -n || 0 : n;
  }
  private get locale() { return getLocale(this.options.locale ?? (typeof navigator === 'undefined' ? 'en-US' : navigator.language || 'en-US')); }
  get decimal() { return this.locale.decimal; }

  // ---- clipboard, filling and clearing -----------------------------------------------------------------------------
  private exchange(n: RowNode, c: Col, value: any, type: ProcessCellForExportParams['type']): ProcessCellForExportParams { return { ...this.common(), value, node: n, column: c, type, formatValue: (v) => this.text(n, c, v), parseValue: (v) => this.parse(n, c, v) }; }
  /** What was copied last, with its values. A cell can show less than it holds, so pasting it here again must not go through its text. */
  private copied: { text: string; cells: Copied[][] } | null = null;
  /** The chosen cells as rows of text. */
  copyText(headers = !!this.options.copyHeadersToClipboard): string {
    const f = this.focus, p = this.options.processCellForClipboard, cell = (n: RowNode, c: Col): Copied => { const value = this.value(n, c), t = p ? p(this.exchange(n, c, value, 'clipboard')) : this.text(n, c, value); return { text: t === null || t === undefined ? '' : String(t), value, col: c }; };
    const line = (rows: RowNode[], cols: Col[]): Copied[][] => [...(headers ? [cols.map((c) => ({ text: this.nameOf(c, 'csv'), value: undefined, col: c }))] : []), ...rows.map((n) => cols.map((c) => cell(n, c)))], data = (l: Col[]) => l.filter((c) => c.kind !== 'select'); let out: Copied[][];
    if (this.blocks.length) { const l = this.blocks.map((b) => this.box(b)).sort((a, b) => a.r1 - b.r1 || a.c1 - b.c1), beside = l.length > 1 && l.every((g) => g.r1 === l[0].r1 && g.r2 === l[0].r2); out = beside ? line(this.displayed.slice(l[0].r1, l[0].r2 + 1), data(l.flatMap((g) => this.shown.slice(g.c1, g.c2 + 1)))) : l.flatMap((g) => line(this.displayed.slice(g.r1, g.r2 + 1), data(this.shown.slice(g.c1, g.c2 + 1)))); }
    else if (this.picked.size && !f) out = line(this.selectedNodes(), data(this.shown)); else if (f) out = line([f.node], data([f.col])); else return '';
    const text = toCsv(out.map((l) => l.map((x) => x.text)), { delimiter: '\t' }).replace(/^""$/, ''); this.copied = headers || p ? null : { text, cells: out }; return text;
  }
  /** The first cell of what is chosen, and its size. */
  private target() { const b = this.blocks[0]; if (b) return this.box(b); const f = this.focus; if (!f || f.node.rowPinned || f.node.rowIndex === null) return null; const c = this.at(f.col); return { r1: f.node.rowIndex, r2: f.node.rowIndex, c1: c, c2: c }; }
  paste(text: string) {
    const g = this.target(); if (!g || this.options.suppressClipboardPaste) return; const bare = (t: string) => t.replace(/\r\n?/g, '\n').replace(/\n$/, ''), body = bare(text), mine = this.copied && !this.options.processCellFromClipboard && bare(this.copied.text) === body ? this.copied.cells : null; if (!body && !mine) return;
    // a quote that never ends is an inch sign or the like, not the start of a quoted cell
    const src = mine ? mine.map((l) => l.map((x) => x.text)) : (body.split('"').length - 1) % 2 ? body.split('\n').map((l) => l.split('\t')) : parseCsv(body, { delimiter: '\t' }); if (!src.length) return; const h = src.length, w = Math.max(...src.map((l) => l.length)), H = g.r2 - g.r1 + 1, W = g.c2 - g.c1 + 1, one = h === 1 && w === 1;
    // one value goes to every chosen cell; a block repeats when the chosen cells hold it a whole number of times
    const boxes = one ? this.blocks.length ? this.blocks.map((b) => this.box(b)) : [g] : [H % h === 0 && W % w === 0 ? g : { r1: g.r1, c1: g.c1, r2: g.r1 + h - 1, c2: g.c1 + w - 1 }]; this.fire('onPasteStart', { source: 'clipboard' });
    this.together(() => { for (const x of boxes) for (let r = x.r1; r <= Math.min(x.r2, this.displayed.length - 1); r++) for (let c = x.c1; c <= Math.min(x.c2, this.shown.length - 1); c++) { const i = (r - x.r1) % h, k = (c - x.c1) % w, v = src[i][k]; if (v !== undefined) this.bring(this.displayed[r], this.shown[c], v, 'paste', mine?.[i][k]); } });
    if (!one && boxes[0] !== g) { const x = boxes[0], end = this.shown[Math.min(x.c2, this.shown.length - 1)]; if (this.blocksOn) this.blocks = [{ from: { r: x.r1, col: this.shown[x.c1].id }, to: { r: Math.min(x.r2, this.displayed.length - 1), col: end.id } }]; this.emit(); } this.fire('onPasteEnd', { source: 'clipboard' });
  }
  /** Put pasted text or a filled value into a cell that takes it. */
  private bring(n: RowNode, c: Col, v: any, source: 'paste' | 'rangeService', from?: Copied) {
    if (!this.editable(n, c) || (source === 'paste' && c.def.suppressPaste) || (source === 'rangeService' && c.def.suppressFillHandle)) return; if (source === 'rangeService' || (from && this.takes(n, c, from))) { this.write(n, c, from ? from.value : v, source); return; } const p = this.options.processCellFromClipboard, d = c.def; if (p) v = p(this.exchange(n, c, v, 'clipboard'));
    if (d.valueParser) { if (d.useValueParserForImport !== false) v = this.parse(n, c, v); } else if (typeof v === 'string') { const k = this.editorKind(n, c); if (k === 'select') { const l = this.choices(n, c), t = v.trim().toLowerCase(), hit = l?.find((x) => String(x ?? '').toLowerCase() === t) ?? l?.find((x) => this.text(n, c, x).toLowerCase() === t); if (l?.length) { if (hit === undefined) return; v = hit; } } else if (k === 'number') { if (v.trim() === '') v = null; else { const x = this.number(v); if (x === null) return; v = x; } } else if (k === 'checkbox') { if (!/^(true|false|1|0)$/i.test(v.trim())) return; v = /^(true|1)$/i.test(v.trim()); } else if (k === 'date') { if (v.trim() === '') v = null; else { const t = this.dateText(v); if (!t) return; v = this.leaves.some((x) => this.value(x, c) instanceof Date) ? new Date(`${t}T00:00:00`) : t; } } else if (v === '') v = null; }
    this.write(n, c, v, source);
  }
/** The day in a text as yyyy-mm-dd, also when it is written the way of the locale. */
  private dateText(v: string): string | null { const t = v.trim(); if (/^\d{4}-\d\d-\d\d$/.test(t)) return Number.isNaN(Date.parse(t)) ? null : t; const p = parseInput(t, this.locale); if (typeof p.v !== 'number' || !p.nf || !/[dmy]/i.test(p.nf)) return null; const { y, m, d } = serialToParts(p.v); return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`; }
  /** The values a cell can be picked from. */
  private choices(n: RowNode, c: Col): any[] | undefined { return this.editorParams({ node: n, col: c, start: this.value(n, c), value: null, dirty: false, eventKey: null, invalid: null, kind: 'select' }).values; }
  /** Whether a cell can hold a copied value as it is. */
  private takes(n: RowNode, c: Col, from: Copied): boolean { if (from.col === c) return true; if (c.def.valueParser) return false; const v = from.value, k = this.editorKind(n, c); return k === 'number' ? typeof v === 'number' : k === 'checkbox' ? typeof v === 'boolean' : k === 'select' ? !!this.choices(n, c)?.includes(v) : k === 'date' ? kindOf(v) === 'date' && this.leaves.some((x) => this.value(x, c) instanceof Date) : false; }
  clear() {
    const f = this.focus, l = this.blocks.length ? this.blocks.map((b) => this.box(b)) : null; this.together(() => { const wipe = (n: RowNode, c: Col) => { if (this.editable(n, c)) this.write(n, c, c.def.valueParser ? this.parse(n, c, '') : this.editorKind(n, c) === 'checkbox' ? false : null, 'rangeService'); }; if (l) for (const g of l) for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) wipe(this.displayed[r], this.shown[c]); else if (f) wipe(f.node, f.col); });
  }
  get fillOn() { const s = this.options.cellSelection; return this.blocksOn && typeof s === 'object' && s.handle?.mode === 'fill'; }
  /** Continue the last block to a cell: one value is repeated, evenly spaced numbers go on. `alt` swaps the two for a single number. */
  fill(to: { r: number; c: number }, alt = false) {
    const b = this.blocks[this.blocks.length - 1]; this.fillTo = null; if (!b) { this.emit(); return; } const g = this.box(b), dr = to.r > g.r2 ? to.r - g.r2 : to.r < g.r1 ? to.r - g.r1 : 0, dc = to.c > g.c2 ? to.c - g.c2 : to.c < g.c1 ? to.c - g.c1 : 0; if (!dr && !dc) { this.emit(); return; } if (this.displayed.slice(g.r1, g.r2 + 1).some((x) => x.group)) { this.emit(); return; } /* totals are not values to repeat */ const down = Math.abs(dr) >= Math.abs(dc), n = down ? Math.abs(dr) : Math.abs(dc), back = down ? dr < 0 : dc < 0;
    this.together(() => {
      const size = down ? g.r2 - g.r1 + 1 : g.c2 - g.c1 + 1; for (let k = down ? g.c1 : g.r1; k <= (down ? g.c2 : g.r2); k++) {
        const at = (i: number): [RowNode, Col] => (down ? [this.displayed[g.r1 + i], this.shown[k]] : [this.displayed[k], this.shown[g.c1 + i]]), src = Array.from({ length: size }, (_, i) => this.value(...at(i))), num = src.every((v) => typeof v === 'number'), step = num && size > 1 ? src[1] - src[0] : 1, even = num && src.every((v, i) => i === 0 || Math.abs(v - src[i - 1] - step) < 1e-9 * Math.max(1, Math.abs(v)));
        const series = even && (size > 1) !== alt; for (let i = 1; i <= n; i++) { const p = back ? -i : size - 1 + i, [node, col] = at(p); if (!node || !col) continue; const v = series ? +(src[0] + step * p).toPrecision(14) : src[((p % size) + size) % size]; this.bring(node, col, v, 'rangeService'); }
      }
    });
    const lo = Math.min(g.r1, down ? to.r : g.r1), hi = Math.max(g.r2, down ? to.r : g.r2), l = Math.min(g.c1, down ? g.c1 : to.c), r = Math.max(g.c2, down ? g.c2 : to.c); if (this.blocks.length) this.blocks = [{ from: { r: lo, col: this.shown[l].id }, to: { r: hi, col: this.shown[r].id } }]; this.emit(); this.fire('onCellSelectionChanged');
  }

  refresh(p: { rowNodes?: any[]; suppressFlash?: boolean } = {}) { if (p.rowNodes) for (const n of p.rowNodes) (n as RowNode).version++; else this.epoch++; if (p.suppressFlash) this.quiet = this.tick + 1; this.emit(); }
  /** Changes drawn in this step don't flash. */ quiet = -1;
  isOwn(c: Col) { return isOwn(c.id); }
}
