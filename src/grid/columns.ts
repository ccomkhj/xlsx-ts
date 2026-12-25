import { GROUP_COLUMN_ID, SELECTION_COLUMN_ID, type AggFunc, type ColDef, type ColGroupDef, type Column, type ColumnState, type IRowNode, type Pinned, type SortDirection } from './types.js';
import type { GridCore } from './core.js';

export type ColKind = 'data' | 'select' | 'group' | 'pivot';
export interface HeaderGroup { id: string; def: ColGroupDef; /** A pivot group that opens: its keys, and whether it is open. */ keys?: string[]; open?: boolean }
/** Settings of a column that people and code can change after it was made. */
export interface ColState { hide: boolean; width: number; flex: number | null; pinned: Pinned; sort: SortDirection; sortIndex: number | null; aggFunc: AggFunc | null; rowGroup: boolean; rowGroupIndex: number | null; pivot: boolean; pivotIndex: number | null }

const DEFAULT_WIDTH = 200, MIN_WIDTH = 20;
const pinOf = (p: Pinned | boolean | undefined): Pinned => (p === true ? 'left' : p || null);

/** A leaf column. */
export class Col implements Column {
  state: ColState;
  /** Width on screen: `state.width`, or its share of the room for a column with `flex`. */ actual: number;
  /** Header groups above the column, outermost first. */ groups: HeaderGroup[] = [];
  /** For a generated pivot column: the keys it stands for, and the column it sums. */ pivotKeys: string[] = []; valueCol: Col | null = null;
  /** For a group column of one level: the column it shows. */ showing: Col | null = null;
  constructor(readonly core: GridCore, readonly id: string, public def: ColDef, readonly kind: ColKind = 'data') {
    this.state = {
      hide: !!def.hide, width: this.clamp(def.width ?? (kind === 'select' ? 48 : DEFAULT_WIDTH)), flex: def.flex ?? null, pinned: pinOf(def.pinned), sort: def.sort ?? null, sortIndex: def.sortIndex ?? null,
      aggFunc: def.aggFunc ?? null, rowGroup: !!def.rowGroup || (def.rowGroupIndex ?? null) !== null, rowGroupIndex: def.rowGroupIndex ?? null, pivot: !!def.pivot || (def.pivotIndex ?? null) !== null, pivotIndex: def.pivotIndex ?? null,
    };
    this.actual = this.state.width;
  }
  get min() { return Math.max(MIN_WIDTH, this.def.minWidth ?? 0); }
  clamp(w: number) { return Math.max(this.min, Math.min(this.def.maxWidth ?? Infinity, Math.round(w))); }
  /** A new definition for the same column. What it says differently from the last one applies; what people changed otherwise stays. */
  redefine(def: ColDef) {
    const was = this.def, s = this.state, changed = <K extends keyof ColDef>(k: K) => def[k] !== undefined && def[k] !== was[k]; this.def = def;
    if (changed('hide')) s.hide = !!def.hide; if (changed('width')) s.width = def.width!; if (changed('flex')) s.flex = def.flex!; if (changed('pinned')) s.pinned = pinOf(def.pinned);
    if (changed('sort')) s.sort = def.sort!; if (changed('sortIndex')) s.sortIndex = def.sortIndex!; if (changed('aggFunc')) s.aggFunc = def.aggFunc!;
    if (changed('rowGroup')) s.rowGroup = !!def.rowGroup; if (changed('rowGroupIndex')) { s.rowGroupIndex = def.rowGroupIndex!; s.rowGroup = def.rowGroupIndex !== null; }
    if (changed('pivot')) s.pivot = !!def.pivot; if (changed('pivotIndex')) { s.pivotIndex = def.pivotIndex!; s.pivot = def.pivotIndex !== null; }
    s.width = this.clamp(s.width);
  }
  /** Take over a part of a column state. Returns what changed. */
  apply(p: Partial<ColumnState>): { sort?: boolean; hide?: boolean; pinned?: boolean; width?: boolean; group?: boolean; pivot?: boolean; value?: boolean } {
    const s = this.state, was = { ...s };
    if (p.hide !== undefined) s.hide = !!p.hide; if (p.flex !== undefined) s.flex = p.flex; if (typeof p.width === 'number') { s.width = this.clamp(p.width); if (p.flex === undefined) s.flex = null; }
    if (p.pinned !== undefined) s.pinned = pinOf(p.pinned); if (p.sort !== undefined) s.sort = p.sort; if (p.sortIndex !== undefined) s.sortIndex = p.sortIndex; if (!s.sort) s.sortIndex = null;
    if (p.aggFunc !== undefined) s.aggFunc = p.aggFunc;
    if (p.rowGroup !== undefined) s.rowGroup = !!p.rowGroup; if (p.rowGroupIndex !== undefined) { s.rowGroupIndex = p.rowGroupIndex; if (p.rowGroup === undefined || p.rowGroup === null) s.rowGroup = p.rowGroupIndex !== null; } if (!s.rowGroup) s.rowGroupIndex = null;
    if (p.pivot !== undefined) s.pivot = !!p.pivot; if (p.pivotIndex !== undefined) { s.pivotIndex = p.pivotIndex; if (p.pivot === undefined || p.pivot === null) s.pivot = p.pivotIndex !== null; } if (!s.pivot) s.pivotIndex = null;
    return { sort: s.sort !== was.sort || s.sortIndex !== was.sortIndex, hide: s.hide !== was.hide, pinned: s.pinned !== was.pinned, width: s.width !== was.width || s.flex !== was.flex, group: s.rowGroup !== was.rowGroup || s.rowGroupIndex !== was.rowGroupIndex, pivot: s.pivot !== was.pivot || s.pivotIndex !== was.pivotIndex, value: s.aggFunc !== was.aggFunc };
  }
  snapshot(): ColumnState { const s = this.state; return { colId: this.id, hide: s.hide, width: s.width, flex: s.flex, pinned: s.pinned, sort: s.sort, sortIndex: s.sortIndex, aggFunc: s.aggFunc, rowGroup: s.rowGroup, rowGroupIndex: s.rowGroupIndex, pivot: s.pivot, pivotIndex: s.pivotIndex }; }
  get sortable() { return this.kind !== 'select' && this.def.sortable !== false; }
  get resizable() { return this.kind !== 'select' && this.def.resizable !== false; }
  get rightAligned() { const t = this.def.type; return t === 'rightAligned' || t === 'numericColumn' || (Array.isArray(t) && (t.includes('rightAligned') || t.includes('numericColumn'))); }

  getColId() { return this.id; } getId() { return this.id; } getColDef() { return this.def; } getActualWidth() { return this.actual; } isVisible() { return !this.state.hide; } getPinned() { return this.state.pinned; } isPinned() { return !!this.state.pinned; }
  getSort() { return this.state.sort; } getSortIndex() { return this.state.sortIndex; } getAggFunc() { return this.state.aggFunc; } isRowGroupActive() { return this.state.rowGroup; } isPivotActive() { return this.state.pivot; }
  isCellEditable(node: IRowNode) { return this.core.editable(node, this); }
}

const isGroup = (d: ColDef | ColGroupDef): d is ColGroupDef => Array.isArray((d as ColGroupDef).children);
export interface FlatDef { id: string; def: ColDef; groups: HeaderGroup[] }
/** The leaves of nested definitions, each with an id of its own. */
export function flatten(defs: readonly (ColDef | ColGroupDef)[], base: ColDef | undefined): FlatDef[] {
  const out: FlatDef[] = [], taken = new Set<string>(); let n = 0;
  const walk = (l: readonly (ColDef | ColGroupDef)[], groups: HeaderGroup[]) => l.forEach((d) => {
    if (isGroup(d)) { walk(d.children, [...groups, { id: d.groupId ?? `group-${n++}`, def: d }]); return; }
    const want = d.colId ?? d.field ?? String(out.length); let id = want; for (let i = 1; taken.has(id); i++) id = `${want}_${i}`; taken.add(id);
    out.push({ id, def: { ...base, ...d }, groups });
  });
  walk(defs, []); return out;
}
/** `unitPrice` → `Unit Price`. */
export const wordsOf = (field: string) => field.replace(/^.*\./, '').replace(/([a-z\d])([A-Z])/g, '$1 $2').replace(/[_-]+/g, ' ').replace(/^./, (x) => x.toUpperCase());
/** Columns the grid made itself. */
export const isOwn = (id: string) => id === SELECTION_COLUMN_ID || id.startsWith(GROUP_COLUMN_ID);

/** Share the room among the columns with `flex`, within their smallest and largest widths. */
export function flexWidths(cols: Col[], room: number) {
  for (const c of cols) c.actual = c.clamp(c.state.width);
  let open = cols.filter((c) => c.state.flex); if (!open.length) return; if (!(room > 0)) { for (const c of open) c.actual = Math.max(c.min, c.def.width ?? c.min); return; }
  let left = room - cols.reduce((n, c) => n + (c.state.flex ? 0 : c.actual), 0);
  for (;;) { // a column at its limit keeps that width; the others share again
    const total = open.reduce((n, c) => n + c.state.flex!, 0), stuck = open.filter((c) => { const w = (left * c.state.flex!) / total; return c.clamp(w) !== Math.round(w); });
    if (!stuck.length || stuck.length === open.length) { let x = 0, at = 0; for (const c of open) { x += (left * c.state.flex!) / total; c.actual = c.clamp(Math.round(x) - at); at = Math.round(x); } return; }
    for (const c of stuck) { c.actual = c.clamp((left * c.state.flex!) / total); left -= c.actual; } open = open.filter((c) => !stuck.includes(c));
  }
}
