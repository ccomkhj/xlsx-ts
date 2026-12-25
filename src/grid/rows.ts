import type { GridCore } from './core.js';
import type { Col } from './columns.js';
import type { AggFunc, IRowNode, SelectionEventSourceType } from './types.js';

/** A record, a group of records, or a total. */
export class RowNode implements IRowNode {
  data: any = undefined; group = false; footer = false; key: string | null = null; field: string | null = null; rowGroupColumn: Col | null = null; level = 0; expanded = false;
  parent: RowNode | null = null; childrenAfterSort: RowNode[] | null = null; allLeafChildren: RowNode[] | null = null; aggData: Record<string, any> | null = null; rowIndex: number | null = null; rowPinned: 'bottom' | 'top' | null = null; selectable = true;
  /** @internal The app's own object, before any edit. */ src: any = undefined; /** @internal Position in the app's list. */ order = 0; /** @internal Counts changes, so that only changed rows are drawn again. */ version = 0; /** @internal Text of each searched column, read when it is first needed. */ search: string[] | null = null;
  /** @internal Values as they were last drawn, and the `soft` count they were last compared at. */ drawn = new Map<Col, any>(); /** @internal */ soft = 0;
  constructor(readonly core: GridCore, public id: string) {}
  get allChildrenCount() { return this.allLeafChildren?.length ?? null; }
  isSelected() { return this.core.selectedState(this); }
  setSelected(on: boolean, clearOthers = false, source: SelectionEventSourceType = 'api') { this.core.select([this], on, source, clearOthers); }
  setExpanded(on: boolean) { this.core.expand(this, on); }
  setDataValue(colId: string, value: any) { const c = this.core.col(colId); return !!c && this.core.write(this, c, value, 'api'); }
}

const numbers = (v: any[]) => v.flatMap((x) => (typeof x === 'number' && !Number.isNaN(x) ? [x] : typeof x === 'bigint' ? [Number(x)] : []));
const AGG: Record<string, (v: any[]) => any> = {
  // numbers only; nothing to add up gives an empty cell instead of 0
  sum: (v) => { const n = numbers(v); return n.length ? n.reduce((a, b) => a + b, 0) : null; },
  avg: (v) => { const n = numbers(v); return n.length ? n.reduce((a, b) => a + b, 0) / n.length : null; },
  min: (v) => { const n = numbers(v); return n.length ? n.reduce((a, b) => Math.min(a, b)) : null; },
  max: (v) => { const n = numbers(v); return n.length ? n.reduce((a, b) => Math.max(a, b)) : null; },
  count: (v) => v.length, first: (v) => v[0] ?? null, last: (v) => v[v.length - 1] ?? null,
};
export function aggregate(core: GridCore, f: AggFunc, col: Col, leaves: readonly RowNode[], rowNode: RowNode): any {
  const values = leaves.map((n) => core.value(n, col)); if (typeof f === 'function') return f({ ...core.common(), values, column: col, colDef: col.def, rowNode });
  const run = AGG[f]; if (!run) { core.warn(`There is no aggregation named "${f}". The names are ${Object.keys(AGG).join(', ')}.`); return null; } return run(values);
}

const collator = new Intl.Collator(undefined, { sensitivity: 'variant' });
/** Empty first, then numbers and dates, then text. */
export function compareValues(a: any, b: any): number {
  const ea = a === null || a === undefined, eb = b === null || b === undefined; if (ea || eb) return ea && eb ? 0 : ea ? -1 : 1;
  if (a instanceof Date) a = a.getTime(); if (b instanceof Date) b = b.getTime(); if (typeof a === 'boolean') a = Number(a); if (typeof b === 'boolean') b = Number(b);
  const na = typeof a === 'number' || typeof a === 'bigint', nb = typeof b === 'number' || typeof b === 'bigint'; if (na && nb) return a < b ? -1 : a > b ? 1 : 0; if (na !== nb) return na ? -1 : 1;
  return collator.compare(String(a), String(b));
}
export const BLANKS = '(Blanks)';
/** Text a record is grouped under. */
export function groupKey(core: GridCore, n: RowNode, c: Col): string {
  const value = core.value(n, c), k = c.def.keyCreator ? c.def.keyCreator({ ...core.common(), value, data: n.data, node: n, column: c, colDef: c.def }) : value;
  return k === null || k === undefined || k === '' || (k instanceof Date && Number.isNaN(k.getTime())) ? BLANKS : k instanceof Date ? k.toISOString() : String(k);
}
