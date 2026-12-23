import { displayText } from './display.js';
import type { Pivot, SlicerSpec, Table } from './model.js';
import { pivotFields, pivotItemsInUse, savePivot } from './pivot.js';
import type { Sheet } from './sheet.js';
import { columnTest, setColumnFilter, sortCompare, type FilterTarget } from './sortfilter.js';
import { dataRange } from './tables.js';
import type { Scalar } from './formula/values.js';
import type { Workbook } from './workbook.js';

export interface SlicerItem { label: string; on: boolean; /** Has records under the other filters. */ used: boolean }
export interface SlicerState { name: string; items: SlicerItem[]; filtered: boolean }

const tableOf = (wb: Workbook, id: string): { s: Sheet; t: Table } | null => { for (const s of wb.sheets) for (const t of s.meta.tables) if (t.id === id) return { s, t }; return null; };
const pivotsOf = (wb: Workbook, ids: string[]): { s: Sheet; p: Pivot }[] => wb.sheets.flatMap((s) => s.meta.pivots.filter((p) => ids.includes(p.id)).map((p) => ({ s, p })));
const target = (t: Table): FilterTarget => ({ filter: { ...(t.filter ?? { cols: {} }), ref: t.ref }, table: t, body: dataRange(t) });

/** What a slicer shows now, or null when its table, PivotTable or field is gone. */
export function slicerState(wb: Workbook, sp: SlicerSpec): SlicerState | null {
  if (sp.table) {
    const q = tableOf(wb, sp.table), i = q ? q.t.columns.findIndex((c) => c.id === sp.field) : -1; if (!q || i < 0) return null;
    const { s, t } = q, f = target(t), col = t.ref.c1 + i, last = Math.min(f.body.r2, s.rowCount - 1), own = f.filter.cols[i], test = own && columnTest(s, own, col, f.body.r1, last);
    const others = Object.entries(f.filter.cols).filter(([k]) => +k !== i).map(([k, x]) => columnTest(s, x, t.ref.c1 + +k, f.body.r1, last)), m = new Map<string, SlicerItem & { v: Scalar }>();
    for (let r = f.body.r1; r <= f.body.r2; r++) {
      if (r > last) { if (!m.has('')) m.set('', { label: '', on: !own, used: true, v: null }); break; }
      const label = displayText(s, r, col), k = label.toLowerCase(); let e = m.get(k); if (!e) { if (m.size >= 10000) continue; m.set(k, (e = { label, on: false, used: false, v: s.value(r, col) })); }
      e.on ||= !test || test(r); e.used ||= others.every((x) => x(r));
    }
    return { name: t.columns[i].name, filtered: !!own, items: [...m.values()].sort((a, b) => sortCompare(a.v, b.v)).map(({ v, ...x }) => x) };
  }
  const [q] = pivotsOf(wb, sp.pivots ?? []); if (!q) return null;
  try {
    const f = pivotFields(wb, q.p.source, q.s).find((x) => x.name.toLowerCase() === sp.field.toLowerCase()); if (!f) return null;
    const cut = q.p.slices?.find((x) => x.field.toLowerCase() === sp.field.toLowerCase())?.values, on = cut && new Set(cut.map((x) => x.toLowerCase())), used = pivotItemsInUse(wb, q.p, q.s, f.name);
    return { name: f.name, filtered: !!cut, items: f.items.map((x) => ({ label: x.label, on: !on || on.has(x.label.toLowerCase()), used: used.has(x.label.toLowerCase()) })) };
  } catch { return null; }
}
/** Show only the given items; null shows all. */
export function setSlicer(wb: Workbook, sp: SlicerSpec, labels: string[] | null) {
  wb.transact('Slicer', () => {
    if (sp.table) {
      const q = tableOf(wb, sp.table), i = q ? q.t.columns.findIndex((c) => c.id === sp.field) : -1;
      if (q && i >= 0) setColumnFilter(q.s, target(q.t), i, labels && { values: labels });
      return;
    }
    for (const { s, p } of pivotsOf(wb, sp.pivots ?? [])) {
      const rest = (p.slices ?? []).filter((x) => x.field.toLowerCase() !== sp.field.toLowerCase()), slices = labels ? [...rest, { field: sp.field, values: labels }] : rest;
      savePivot(wb, s, { ...p, slices: slices.length ? slices : undefined });
    }
  });
}
