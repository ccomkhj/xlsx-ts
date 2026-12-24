import { applyTint } from './io/theme.js';
import { contains, inRange, intersects, MAX_COLS, MAX_ROWS, rangeName, shiftRange, type Range } from './address.js';
import { displayText } from './display.js';
import { anchorRule, EditError, deleteAxis, moveRange, setFormula, setValue, shiftCells } from './edit.js';
import { refRange, walkAst, type Formula } from './formula/formula.js';
import type { Scalar } from './formula/values.js';
import { coerceField, isReadOnlyField, isTextField, linkKey, linkName, linksOf, nowSerial, relationFormula, setLinks, splitMulti, splitLinks, targetIndex } from './fields.js';
import type { AutoFilter, DefinedName, FieldOptions, FieldType, Table, TableColumn, TableView, ViewFilterGroup } from './model.js';
import { renamePivotField } from './pivot.js';
import type { Sheet } from './sheet.js';
import { uid, type Op, type Workbook } from './workbook.js';

export const dataRange = (t: Table): Range => ({ r1: t.ref.r1 + (t.header ? 1 : 0), r2: t.ref.r2 - (t.totals ? 1 : 0), c1: t.ref.c1, c2: t.ref.c2 });
export const getTable = (s: Sheet, id: string) => s.meta.tables.find((t) => t.id === id);
export function updateTable(s: Sheet, id: string, patch: Partial<Table>) {
  s.wb.transact('Table', () => s.wb.setMeta(s, 'tables', s.meta.tables.map((t) => (t.id === id ? { ...t, ...patch } : t))));
}
export function updateColumn(s: Sheet, id: string, colId: string, patch: Partial<TableColumn>) {
  const t = getTable(s, id);
  if (t) updateTable(s, id, { columns: t.columns.map((c) => (c.id === colId ? { ...c, ...patch } : c)) });
}
export function uniqueTableName(s: Sheet, base = 'Table'): string {
  for (let i = 1; ; i++) { const n = base + i; if (!s.wb.tableByName(n) && !s.wb.meta.names.some((x) => x.name.toLowerCase() === n.toLowerCase())) return n; }
}
export const validName = (n: string) => /^[A-Za-z_\\\u0080-\uffff][\w.\\\u0080-\uffff]{0,254}$/.test(n) && !/^[A-Za-z]{1,3}\d+$/.test(n) && !/^[rc]$/i.test(n) && !/^r\d*c\d*$/i.test(n);
const uniqueCol = (name: string, used: Set<string>) => { let n = name, i = 2; while (used.has(n.toLowerCase())) n = name + i++; used.add(n.toLowerCase()); return n; };

export interface CreateTableOptions { header?: boolean; name?: string; style?: string; fields?: Record<string, { type: FieldType; options?: FieldOptions }> }
/** Turn a range into a table (Ctrl+T). Without `header`, a header row is inserted above the data. */
export function createTable(s: Sheet, ref: Range, o: CreateTableOptions = {}): Table {
  if (s.meta.tables.some((t) => intersects(t.ref, ref))) throw new EditError("A table can't overlap another table.");
  if (o.name && (!validName(o.name) || s.wb.tableByName(o.name))) throw new EditError(`"${o.name}" is not a valid, unused table name.`);
  let out!: Table;
  s.each(ref, (x) => { const k = (x.p ?? x.node)?.cell.f?.cse; if (k && k.rows * k.cols > 1) throw new EditError("Array formulas for several cells can't be used in a table."); });
  s.wb.transact('Create Table', () => {
    if (s.meta.merges.some((m) => intersects(m, ref))) s.wb.setMeta(s, 'merges', s.meta.merges.filter((m) => !intersects(m, ref)));
    if (o.header === false) { shiftCells(s, { ...ref, r2: ref.r1 }, 'down'); ref = { ...ref, r2: ref.r2 + 1 }; }
    if (ref.r2 === ref.r1) { ref = { ...ref, r2: ref.r1 + 1 }; if (s.meta.tables.some((t) => intersects(t.ref, ref))) throw new EditError("A table can't overlap another table."); }
    const used = new Set<string>(), columns: TableColumn[] = [];
    for (let c = ref.c1; c <= ref.c2; c++) {
      const txt = displayText(s, ref.r1, c).trim();
      const name = uniqueCol(txt || `Column${c - ref.c1 + 1}`, used);
      if (s.value(ref.r1, c) !== name) setValue(s, ref.r1, c, name);
      const f = o.fields?.[name];
      columns.push({ id: uid(), name, ...(f ?? {}) });
    }
    out = { id: uid(), name: o.name ?? uniqueTableName(s), ref, header: true, totals: false, columns, style: o.style ?? 'TableStyleMedium2', banded: true, filter: { ref, cols: {} } };
    if (s.meta.filter && intersects(s.meta.filter.ref, ref)) s.wb.setMeta(s, 'filter', null);
    s.wb.setMeta(s, 'tables', [...s.meta.tables, out]);
  });
  return out;
}
export function removeTable(s: Sheet, id: string) {
  const t = getTable(s, id);
  if (!t) return;
  s.wb.transact('Convert to Range', () => {
    // structured references become plain ones
    const nm = t.name.toLowerCase(), own = (sh: Sheet, r: number, c: number, cell: boolean) => cell && sh === s && inRange(t.ref, r, c);
    mapAll(s.wb, (f, sh, r, c, cell) => f.mapOps((x) => {
      if (x.t !== 'sref' || !(x.table.toLowerCase() === nm || (x.table === '' && own(sh, r, c, cell)))) return x;
      const g = s.wb.resolveStructured(x, sh, r, c);
      if (!('sheet' in g)) return x;
      const one = g.r1 === g.r2 && g.c1 === g.c2, row = x.items[0] === 'ThisRow';
      return { t: 'ref', kind: one ? 'cell' : 'area', sheet: cell && g.sheet === sh ? null : g.sheet.id, ar1: !row, ar2: !row, ac1: true, ac2: true, r1: row ? g.r1 - r : g.r1, r2: row ? g.r2 - r : g.r2, c1: g.c1, c2: g.c2 };
    }), id);
    pivotNames(s.wb, nm, `'${s.name.replace(/'/g, "''")}'!${rangeName({ ...t.ref, r2: dataRange(t).r2 })}`);
    s.wb.setMeta(s, 'tables', s.meta.tables.filter((x) => x.id !== id));
  });
}
export function renameTable(s: Sheet, id: string, name: string) {
  const t = getTable(s, id);
  if (!t || t.name === name) return;
  if (!validName(name)) throw new EditError('Table names must start with a letter or underscore and contain no spaces.');
  const other = s.wb.tableByName(name);
  if (other && other.id !== id) throw new EditError('That name is already in use.');
  s.wb.transact('Rename Table', () => {
    renameSrefs(s, t, (x) => (x.table.toLowerCase() === t.name.toLowerCase() ? { ...x, table: name } : x));
    for (const sh of s.wb.sheets) if (sh.meta.tables.some((q) => q.columns.some((c) => c.options?.table === t.name))) s.wb.setMeta(sh, 'tables', sh.meta.tables.map((q) => ({ ...q, columns: q.columns.map((c) => (c.options?.table === t.name ? { ...c, options: { ...c.options, table: name } } : c)) })));
    pivotNames(s.wb, t.name.toLowerCase(), name); updateTable(s, id, { name });
  });
}
/** The reference of a name as it reads from cell `to`, when its relative parts were written for `from`. Names are stored for A1. */
export const placeName = (wb: Workbook, ref: string, from: { r: number; c: number }, to: { r: number; c: number }) => anchorRule(wb, { formula: ref }, { r1: from.r, c1: from.c }, { r1: to.r, c1: to.c }).formula;
/** Replace a defined name by another definition; formulas, rules and charts that use it follow a new name. */
export function updateName(wb: Workbook, old: DefinedName, now: DefinedName) {
  if (now.name !== old.name && !validName(now.name)) throw new EditError(`"${now.name}" can't be used as a name. Names start with a letter, contain no spaces and can't look like a cell reference.`);
  const lo = old.name.toLowerCase(), esc = old.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), call = new RegExp(`"(?:[^"]|"")*"|(?<![\\w.\\\\])${esc}(?=\\s*\\()`, 'gi');
  /** The name as seen from a sheet: one of its own comes before one of the workbook. */
  const mine = (sheet: number) => (wb.meta.names.find((n) => n.name.toLowerCase() === lo && n.scope === sheet) ?? wb.meta.names.find((n) => n.name.toLowerCase() === lo && n.scope === undefined)) === old;
  wb.transact('Edit Name', () => {
    if (now.name !== old.name) mapAll(wb, (f, sh, r, c) => {
      let g = f.mapOps((o) => (o.t === 'name' && o.name.toLowerCase() === lo && mine(o.sheet ?? sh.id) ? { ...o, name: now.name } : o)), used = false; walkAst(f.ast, (n) => { if (n.t === 'call' && n.name.toLowerCase() === lo) used = true; });
      if (used && mine(sh.id)) g = wb.compile(g.text({ r, c, sheetName: wb.sheetNameOf }).replace(call, (m) => (m[0] === '"' ? m : now.name)), r, c).withCse(f.cse); return g;
    });
    const at = wb.meta.names.findIndex((n) => n.name.toLowerCase() === lo && n.scope === old.scope), ref = wb.meta.names[at]?.ref; if (at >= 0) wb.setWb('names', wb.meta.names.map((n, i) => (i === at ? { ...now, ref: now.ref === old.ref ? ref! : now.ref } : n)));
  });
}
/** Bring formulas up to date that still use a name, table or column by the name it had before. Does nothing while something has the old name. */
export function renameRefs(wb: Workbook, r: { k: 'name' | 'table' | 'field'; from: string; to: string; table?: string }) {
  const lo = r.from.toLowerCase(), has = (n: string) => wb.meta.names.some((x) => x.name.toLowerCase() === n.toLowerCase()); if (lo === r.to.toLowerCase()) return;
  if (r.k === 'name') { if (!has(r.from) && has(r.to)) mapAll(wb, (f) => f.mapOps((o) => (o.t === 'name' && o.name.toLowerCase() === lo ? { ...o, name: r.to } : o))); return; }
  if (r.k === 'table') { if (!wb.tableByName(r.from) && wb.tableByName(r.to)) mapAll(wb, (f) => f.mapOps((o) => (o.t === 'sref' && o.table.toLowerCase() === lo ? { ...o, table: r.to } : o))); return; }
  const t = wb.tableByName(r.table ?? ''), col = (n: string) => t!.columns.some((c) => c.name.toLowerCase() === n.toLowerCase()); if (!t || col(r.from) || !col(r.to)) return; const s = wb.sheets.find((x) => x.meta.tables.some((q) => q.id === t.id))!;
  renameSrefs(s, t, (x) => { const a = x.c1?.toLowerCase() === lo, b = x.c2?.toLowerCase() === lo; return a || b ? { ...x, c1: a ? r.to : x.c1, c2: b ? r.to : x.c2 } : x; });
}
type MapFormula = (f: Formula, sh: Sheet, r: number, c: number, /** Has a place on the sheet: a cell, a rule or a calculated column. */ cell: boolean) => Formula;
/** Rewrite every formula of a workbook, also those kept as text in names, calculated columns, rules, charts, sparklines and pivots. `cells` false leaves the cells to the caller. */
function mapAll(wb: Workbook, map: MapFormula, skip?: string, cells = true) {
  if (cells) wb.rewriteFormulas((sh, r, c, f) => map(f, sh, r, c, true));
  mapTexts(wb, map, wb.sheets, skip);
}
/** The part of `mapAll` outside the cells, for some sheets; names only when all sheets are given. */
export function mapTexts(wb: Workbook, map: MapFormula, sheets: Sheet[], skip?: string) {
  const tx = (t: string, sh: Sheet, r = 0, c = 0, cell = false): string => { const eq = t[0] === '=' ? '=' : ''; try { const f = wb.compile(t.slice(eq.length), r, c), g = map(f, sh, r, c, cell); return g === f ? t : eq + g.text({ r, c, sheetName: wb.sheetNameOf }); } catch { return t; } };
  const put = <T>(l: T[], fn: (x: T) => T, set: (n: T[]) => void) => { const n = l.map(fn); if (n.some((x, i) => x !== l[i])) set(n); };
  const keys = <T extends object>(o: T, ks: string[], fn: (t: string, k: string) => string): T => { let n: any = o; for (const k of ks) { const v = (o as any)[k]; if (typeof v !== 'string') continue; const w = fn(v, k); if (w !== v) n = { ...n, [k]: w }; } return n; };
  if (sheets === wb.sheets) put(wb.meta.names, (n) => keys(n, ['ref'], (t) => tx(t, wb.sheets[0])), (n) => wb.setWb('names', n));
  for (const sh of sheets) {
    const m = sh.meta;
    put(m.tables, (t) => { if (t.id === skip) return t; const d = dataRange(t); let ch = false; const columns = t.columns.map((q, i) => { const n = keys(q, ['formula'], (x) => tx(x, sh, d.r1, d.c1 + i, true)); if (n !== q) ch = true; return n; }); return ch ? { ...t, columns } : t; }, (n) => wb.setMeta(sh, 'tables', n));
    for (const k of ['cf', 'dv'] as const) put(m[k] as any[], (q) => keys(q, ['f1', 'f2', 'formula'], (x) => tx(x, sh, q.ranges[0].r1, q.ranges[0].c1, true)), (n) => wb.setMeta(sh, k, n as any));
    put(m.sparklines, (q) => keys(q, ['data'], (x) => tx(x, sh)), (n) => wb.setMeta(sh, 'sparklines', n));
    put(m.pivots, (q) => keys(q, ['source'], (x) => tx(x, sh)), (n) => wb.setMeta(sh, 'pivots', n));
    put(m.drawings, (d) => { if (d.kind !== 'chart') return d; const ch = keys(d.chart, ['source'], (x) => tx(x, sh)), series = ch.series.map((q) => keys(q, ['name', 'values', 'categories', 'sizes'], (x, k) => (k === 'name' && !/^=|[!:$[]/.test(x) ? x : tx(x, sh)))); return ch !== d.chart || series.some((q, i) => q !== ch.series[i]) ? { ...d, chart: { ...ch, series } } : d; }, (n) => wb.setMeta(sh, 'drawings', n));
  }
}
/** Pivots that name a table as their source. */
const pivotNames = (wb: Workbook, old: string, now: string) => { for (const sh of wb.sheets) if (sh.meta.pivots.some((p) => p.source.trim().toLowerCase() === old)) wb.setMeta(sh, 'pivots', sh.meta.pivots.map((p) => (p.source.trim().toLowerCase() === old ? { ...p, source: now } : p))); };
function renameSrefs(s: Sheet, t: Table, fn: (x: Extract<Formula['ops'][number], { t: 'sref' }>) => Extract<Formula['ops'][number], { t: 'sref' }>) {
  const nm = t.name.toLowerCase();
  mapAll(s.wb, (f, sh, r, c, cell) => f.mapOps((x) => (x.t === 'sref' && (x.table.toLowerCase() === nm || (x.table === '' && cell && sh === s && inRange(t.ref, r, c))) ? fn(x) : x)));
}
/** After a table grew at its end: ranges that held all of a column's records hold the new ones too, in formulas, names, charts, pivots and rules. */
export function followGrowth(s: Sheet, was: Table) {
  const t = getTable(s, was.id); if (!t) return; const o = dataRange(was), d = dataRange(t), n = d.r2 - o.r2; if (n <= 0 || d.r1 !== o.r1) return; const wb = s.wb;
  const all = (g: Range) => g.r2 === o.r2 && (g.r1 === o.r1 || g.r1 === was.ref.r1) && g.r1 < g.r2 && g.c1 >= o.c1 && g.c2 <= o.c2;
  const grow: MapFormula = (f, sh, r, c) => f.mapRefs((q) => {
    if (q.dead || q.kind !== 'area' || q.sheet2 !== undefined || (q.sheet ?? sh.id) !== s.id) return q; const g = refRange(q, r, c); if (!g || !all(g)) return q;
    if (sh === s && r > o.r2 && r <= d.r2 && c >= g.c1 && c <= g.c2) return q; // it would count itself
    if (sh === s && inRange(t.ref, r, c) && !(q.ar1 && q.ar2)) return q; // a running total in the last record
    return q.r1 + (q.ar1 ? 0 : r) > q.r2 + (q.ar2 ? 0 : r) ? { ...q, r1: q.r1 + n } : { ...q, r2: q.r2 + n };
  });
  const cells = new Map<Sheet, Map<number, [number, number]>>(); for (let c = o.c1; c <= o.c2; c++) s.deps.query(o.r2, c, (e) => { if (all(e)) for (const q of e.nodes) { let m = cells.get(q.sheet); if (!m) cells.set(q.sheet, (m = new Map())); m.set(q.r * MAX_COLS + q.c, [q.r, q.c]); } });
  for (const [sh, m] of cells) for (const [r, c] of m.values()) { const x = sh.cell(r, c); if (!x?.f) continue; const f = grow(x.f, sh, r, c, true); if (f !== x.f) wb.putCell(sh, r, c, { v: null, f, s: x.s, x: x.x }); }
  mapAll(wb, grow, undefined, false);
  for (const k of ['cf', 'dv'] as const) { const l = s.meta[k] as { ranges: Range[] }[], out = l.map((q) => { const ranges = q.ranges.map((g) => (g.r2 === o.r2 && g.r1 <= o.r1 && g.c1 >= o.c1 && g.c2 <= o.c2 && !q.ranges.some((x) => intersects(x, { ...g, r1: o.r2 + 1, r2: d.r2 })) ? { ...g, r2: d.r2 } : g)); return ranges.some((g, i) => g !== q.ranges[i]) ? { ...q, ranges } : q; }); if (out.some((q, i) => q !== l[i])) wb.setMeta(s, k, out as any); }
}
/** Run a change that writes over cells where they stand. Links to records whose names it changes keep pointing at the same records. */
export function followKeys(s: Sheet, g: Range, fn: () => void) {
  const wb = s.wb, hit = s.meta.tables.filter((t) => t.ref.c1 >= g.c1 && t.ref.c1 <= g.c2 && intersects(dataRange(t), g)).map((t) => t.name.toLowerCase());
  const at = (n: string) => wb.tableByName(n)!, links: { sh: Sheet; col: TableColumn; t: string; r: number; c: number; v: Scalar; was: { row: number; name: string; text: string }[] }[] = [];
  if (hit.length) { const ix = new Map<string, ReturnType<typeof targetIndex>>(); for (const sh of wb.sheets) for (const q of sh.meta.tables) q.columns.forEach((col, i) => {
    const n = col.options?.table?.toLowerCase() ?? ''; if (col.type !== 'link' || !hit.includes(n)) return; const d = dataRange(q), c = d.c1 + i, t = at(n); if (!ix.has(n)) ix.set(n, targetIndex(t));
    for (let r = d.r1; r <= d.r2; r++) { const v = sh.value(r, c); if (v !== null && v !== '') links.push({ sh, col, t: n, r, c, v, was: linksOf(sh, col, r, c, ix.get(n)).map((p) => ({ ...p, text: p.row < 0 ? '' : displayText(t.sheet, p.row, t.ref.c1) })) }); }
  }); }
  fn(); if (!links.length) return;
  const ix = new Map(hit.map((n) => [n, targetIndex(at(n))]));
  for (const l of links) {
    if (l.sh.value(l.r, l.c) !== l.v) continue; const t = at(l.t), now = linksOf(l.sh, l.col, l.r, l.c, ix.get(l.t)), to = l.was.map((p) => (p.row < 0 ? '' : displayText(t.sheet, p.row, t.ref.c1)));
    if (l.was.every((p, i) => p.row < 0 || !to[i] || (to[i] === p.text && now[i]?.row === p.row))) continue; // an emptied name is no new name
    setLinks(l.sh, l.col, l.r, l.c, l.was.map((p, i) => (p.row >= 0 && to[i] ? linkKey(p.row, to[i]) : p.name)));
  }
}
/** Rename a column, its header cell, and every structured reference to it. */
export function renameColumn(s: Sheet, id: string, colId: string, name: string) {
  const t = getTable(s, id), i = t ? t.columns.findIndex((c) => c.id === colId) : -1;
  if (!t || i < 0) return;
  const old = t.columns[i].name;
  name = uniqueCol(name.trim() || old, new Set(t.columns.filter((_, k) => k !== i).map((c) => c.name.toLowerCase())));
  s.wb.transact('Rename Column', () => {
    if (name !== old) {
      const lo = old.toLowerCase();
      renameSrefs(s, t, (x) => { const a = x.c1?.toLowerCase() === lo, b = x.c2?.toLowerCase() === lo; return a || b ? { ...x, c1: a ? name : x.c1, c2: b ? name : x.c2 } : x; });
      const ren = (n: string | undefined) => (n === old ? name : n);
      const renamed = (g: ViewFilterGroup): ViewFilterGroup => ({ ...g, items: g.items.map((q) => ('items' in q ? renamed(q) : { ...q, column: ren(q.column)! })) }), keyed = <T>(o: Record<string, T> | undefined) => o && Object.fromEntries(Object.entries(o).map(([k, x]) => [ren(k)!, x]));
      const cur = getTable(s, id)!;
      updateTable(s, id, {
        columns: cur.columns.map((c, k) => (k === i ? { ...c, name } : c.options?.linkColumn === old ? { ...c, options: { ...c.options, linkColumn: name } } : c)),
        views: cur.views?.map((v) => ({ ...v, stackBy: ren(v.stackBy), dateColumn: ren(v.dateColumn), endColumn: ren(v.endColumn), cover: ren(v.cover), colorBy: ren(v.colorBy), filter: v.filter && renamed(v.filter), summaries: keyed(v.summaries), widths: keyed(v.widths), form: v.form && { ...v.form, ...(v.form.fields ? { fields: v.form.fields.map((q) => ren(q)!) } : {}), ...(v.form.required ? { required: v.form.required.map((q) => ren(q)!) } : {}) }, sorts: v.sorts?.map((q) => ({ ...q, column: ren(q.column)! })), groupBy: v.groupBy?.map((q) => ({ ...q, column: ren(q.column)! })), hidden: v.hidden?.map((q) => ren(q)!), order: v.order?.map((q) => ren(q)!) })),
      });
      for (const sh of s.wb.sheets) if (sh.meta.tables.some((q) => q.columns.some((c) => c.options?.targetColumn === old && targetOf(q, c) === t.name))) s.wb.setMeta(sh, 'tables', sh.meta.tables.map((q) => ({ ...q, columns: q.columns.map((c) => (c.options?.targetColumn === old && targetOf(q, c) === t.name ? { ...c, options: { ...c.options, targetColumn: name } } : c)) })));
    }
    if (name !== old) renamePivotField(s.wb, { ...t, sheet: s }, old, name);
    if (t.header && s.value(t.ref.r1, t.ref.c1 + i) !== name) setValue(s, t.ref.r1, t.ref.c1 + i, name);
  });
}
const targetOf = (t: Table, c: TableColumn) => t.columns.find((x) => x.name === c.options?.linkColumn)?.options?.table;

/** A block written right below or beside a table joins it. Call before writing; run the result afterwards. */
export function joinTables(s: Sheet, g: Range): () => void {
  const empty = (q: Range) => { let ok = true; s.each(q, (x) => { if (x.v !== null || x.f) ok = false; }); return ok; }, free = (t: Table, q: Range) => empty(q) && !s.meta.tables.some((o) => o !== t && intersects(o.ref, q)) && !s.meta.merges.some((m) => intersects(m, q));
  const jobs: (() => void)[] = [], f = s.meta.filter;
  if (f && g.r1 === f.ref.r2 + 1 && g.c1 >= f.ref.c1 && g.c2 <= f.ref.c2 && empty({ ...f.ref, r1: g.r1, r2: g.r2 })) jobs.push(() => growFilter(s, g));
  for (const { id } of s.meta.tables) {
    const t = getTable(s, id)!, ref = t.ref, below = { ...ref, r1: g.r1, r2: g.r2 }, side = { ...ref, c1: g.c1, c2: g.c2 };
    if (!t.totals && g.r1 === ref.r2 + 1 && g.c1 >= ref.c1 && g.c2 <= ref.c2 && free(t, below)) jobs.push(() => {
      let last = -1; s.each(g, (x, r) => { if ((x.v !== null || x.f) && r > last) last = r; }); const now = getTable(s, id); if (last < 0 || !now) return;
      const to = { ...now.ref, r2: Math.max(now.ref.r2, last) }; updateTable(s, id, { ref: to, filter: now.filter && { ...now.filter, ref: to } });
      const n = getTable(s, id)!; for (let r = g.r1; r <= last; r++) extendRow(s, n, r, ref.r2); followGrowth(s, now);
    }); else if (t.header && g.c1 === ref.c2 + 1 && g.r1 >= ref.r1 && g.r2 <= ref.r2 && free(t, side)) jobs.push(() => {
      const now = getTable(s, id); if (!now || empty(g) || now.ref.c2 >= g.c2) return; const from = now.ref.c2 + 1, cols = [...now.columns], heads: string[] = []; // typing headers may have added some already
      for (let c = from; c <= g.c2; c++) { const h = displayText(s, ref.r1, c).trim() || `Column${cols.length + 1}`, name = uniqueCol(h, new Set(cols.map((x) => x.name.toLowerCase()))); cols.push({ id: uid(), name }); heads.push(name); }
      const to = { ...now.ref, c2: g.c2 }; updateTable(s, id, { ref: to, columns: cols, filter: now.filter && { ...now.filter, ref: to } }); heads.forEach((h, i) => { if (s.value(ref.r1, from + i) !== h) setValue(s, ref.r1, from + i, h); });
    });
  }
  return () => { for (const j of jobs) j(); };
}
/** Rows added right under a filtered range belong to it. */
export function growFilter(s: Sheet, g: Range) {
  const f = s.meta.filter; if (!f || g.r1 !== f.ref.r2 + 1 || g.c2 < f.ref.c1 || g.c1 > f.ref.c2) return;
  let ok = false; s.each(g, (x) => { if (x.v !== null && !x.f) ok = true; }); if (ok) s.wb.setMeta(s, 'filter', { ...f, ref: { ...f.ref, r2: g.r2 } });
}
/** At the end of a change: a table always has its column names in its header, whatever happened to the cells. */
export function settleHeaders(wb: Workbook, ops: readonly Op[]) {
  const on = new Set<number>(); for (const op of ops) if (op.t === 'cells' || op.t === 'splice') on.add(op.sheet);
  for (const id of on) { const s = wb.sheetById(id); for (const t of s?.meta.tables ?? []) if (t.header) t.columns.forEach((q, i) => { const c = t.ref.c1 + i, x = s!.cell(t.ref.r1, c); if (!x || x.f || x.v !== q.name) afterTableEdit(s!, { r1: t.ref.r1, c1: c, r2: t.ref.r1, c2: c }); }); }
}
/** Keep tables consistent after cells changed: header names, auto-expansion, calculated columns, system fields. */
export function afterTableEdit(s: Sheet, g: Range, typed = false, inserted = false) {
  if (typed) growFilter(s, g); if (!s.meta.tables.length) return;
  for (const t0 of [...s.meta.tables]) {
    let t = getTable(s, t0.id);
    if (!t) continue;
    if (t.header && g.r1 <= t.ref.r1 && g.r2 >= t.ref.r1 && g.c1 <= t.ref.c2 && g.c2 >= t.ref.c1) {
      for (let c = Math.max(g.c1, t.ref.c1); c <= Math.min(g.c2, t.ref.c2); c++) {
        const col = getTable(s, t.id)!.columns[c - t.ref.c1], txt = displayText(s, t.ref.r1, c).trim();
        if (txt !== col.name || s.cell(t.ref.r1, c)?.f || s.value(t.ref.r1, c) !== col.name) {
          if (txt === '') setValue(s, t.ref.r1, c, col.name); else renameColumn(s, t.id, col.id, txt);
        }
      }
      t = getTable(s, t0.id)!;
    }
    const single = g.r1 === g.r2 && g.c1 === g.c2;
    if (typed && single && s.cell(g.r1, g.c1) && (s.value(g.r1, g.c1) !== null || s.cell(g.r1, g.c1)!.f)) {
      if (!t.totals && g.r1 === t.ref.r2 + 1 && g.c1 >= t.ref.c1 && g.c1 <= t.ref.c2 && g.r1 < MAX_ROWS && rowEmpty(s, t, g.r1, g.c1) && !s.meta.tables.some((q) => q !== t && inRange(q.ref, g.r1, g.c1))) {
        const old = t; let used = false; s.deps.query(g.r1, g.c1, (e) => { if (e.r1 >= g.r1) used = true; });
        if (s.wb.shared && !used && roomy(s, t, 'row', g.r1)) { const x = s.cell(g.r1, g.c1)!; s.wb.putCell(s, g.r1, g.c1, undefined); growRow(s, t.id, g.r1, 1); s.wb.putCell(s, g.r1, g.c1, { v: x.p ? null : x.v, f: x.f, s: x.s, x: x.x }); }
        else updateTable(s, t.id, { ref: { ...t.ref, r2: g.r1 }, filter: t.filter && { ...t.filter, ref: { ...t.ref, r2: g.r1 } } });
        t = getTable(s, t.id)!;
        extendRow(s, t, g.r1, old.ref.r2); followGrowth(s, old);
      } else if (g.c1 === t.ref.c2 + 1 && t.header && g.r1 >= t.ref.r1 && g.r1 <= t.ref.r2 && g.c1 < MAX_COLS && colEmpty(s, t, g.c1, g.r1) && !s.meta.tables.some((q) => q !== t && inRange(q.ref, g.r1, g.c1))) {
        const hdr = g.r1 === t.ref.r1 ? displayText(s, g.r1, g.c1).trim() || `Column${t.columns.length + 1}` : `Column${t.columns.length + 1}`;
        const name = uniqueCol(hdr, new Set(t.columns.map((c) => c.name.toLowerCase())));
        const ref = { ...t.ref, c2: g.c1 };
        updateTable(s, t.id, { ref, columns: [...t.columns, { id: uid(), name }], filter: t.filter && { ...t.filter, ref } });
        if (s.value(t.ref.r1, g.c1) !== name) setValue(s, t.ref.r1, g.c1, name);
        t = getTable(s, t.id)!;
      }
    }
    const d = dataRange(t);
    if (!intersects(d, g)) continue;
    const r1 = Math.max(g.r1, d.r1), r2 = Math.min(g.r2, d.r2);
    if (typed && single) {
      const x = s.cell(g.r1, g.c1);
      const col = t.columns[g.c1 - d.c1];
      if (x?.f && !x.f.cse && d.r2 > d.r1 && (!col.type || col.type === 'formula')) { // a typed field stays editable
        let fill = true;
        const old = col.formula;
        for (let r = d.r1; r <= d.r2 && fill; r++) if (r !== g.r1) { const y = s.cell(r, g.c1); if (y && (y.v !== null || y.f) && !(y.f && old && y.f.text({ r, c: g.c1, sheetName: s.wb.sheetNameOf }) === colFormulaText(s, t, col, r))) fill = false; }
        if (fill) {
          for (let r = d.r1; r <= d.r2; r++) if (r !== g.r1) setFormula(s, r, g.c1, x.f, s.style(g.r1, g.c1).nf);
          updateColumn(s, t.id, col.id, { formula: x.f.text({ r: d.r1, c: g.c1, sheetName: s.wb.sheetNameOf }) });
        }
      }
    }
    if (inserted) for (let r = r1; r <= r2; r++) extendRow(s, t, r);
    stampRows(s, t, r1, r2);
  }
}
function colFormulaText(s: Sheet, t: Table, col: TableColumn, r: number): string | null {
  if (!col.formula) return null;
  const d = dataRange(t), c = d.c1 + t.columns.indexOf(col);
  try { return s.wb.compile(col.formula, d.r1, c).text({ r, c, sheetName: s.wb.sheetNameOf }); } catch { return null; }
}
const rowEmpty = (s: Sheet, t: Table, r: number, except: number) => { for (let c = t.ref.c1; c <= t.ref.c2; c++) if ((c !== except && s.value(r, c) !== null) || s.mergeAt(r, c)) return false; return true; };
const colEmpty = (s: Sheet, t: Table, c: number, except: number) => { for (let r = t.ref.r1; r <= t.ref.r2; r++) if ((r !== except && s.value(r, c) !== null) || s.mergeAt(r, c)) return false; return true; };
/** Value a new record gets in a field. */
export function defaultOf(s: Sheet, col: TableColumn): Scalar {
  const d = col.options?.defaultValue; if (d === undefined || d === '') return null;
  try { return col.type ? coerceField(s, col, String(d)) ?? null : d; } catch { return null; }
}
/** Fill calculated columns, defaults and formats of a newly added row. */
export function extendRow(s: Sheet, t: Table, r: number, from = r - 1, given?: Set<number>) {
  const d = dataRange(t), src = from >= d.r1 && from <= d.r2 && from !== r ? from : r === d.r1 && d.r2 > r ? r + 1 : -1;
  t.columns.forEach((col, i) => {
    const c = d.c1 + i, x = s.cell(r, c);
    if (src >= 0 && !x?.s) { const st = s.styleId(src, c); if (st) s.wb.putCell(s, r, c, { v: x?.v ?? null, f: x?.f, s: st, x: x?.x }); }
    const y = s.cell(r, c);
    if ((y && (y.v !== null || y.f)) || given?.has(i)) return;
    if (col.formula) { try { setFormula(s, r, c, s.wb.compile(col.formula, d.r1, c)); } catch { /* keep blank */ } }
    else if (col.type === 'checkbox') setValue(s, r, c, false);
    else { const v = defaultOf(s, col); if (v !== null) setValue(s, r, c, v); }
  });
  stampRows(s, t, r, r);
}
/** Maintain autonumber, created and modified columns for changed rows. */
function stampRows(s: Sheet, t: Table, r1: number, r2: number, only?: string) {
  if (!t.columns.some((c) => c.type && /^(autoNumber|created|modified)/.test(c.type))) return;
  const d = dataRange(t), now = nowSerial();
  t.columns.forEach((col, i) => {
    const c = d.c1 + i; if (only && col.id !== only) return;
    if (col.type === 'autoNumber') {
      let max = 0;
      for (let r = d.r1; r <= d.r2; r++) { const v = s.value(r, c); if (typeof v === 'number' && v > max) max = v; }
      for (let r = r1; r <= r2; r++) if (s.value(r, c) === null) setValue(s, r, c, ++max);
    } else if (col.type === 'createdTime' || col.type === 'createdBy') { for (let r = r1; r <= r2; r++) if (s.value(r, c) === null) setValue(s, r, c, col.type === 'createdTime' ? now : s.wb.user); }
    else if (col.type === 'modifiedTime' || col.type === 'modifiedBy') { for (let r = r1; r <= r2; r++) setValue(s, r, c, col.type === 'modifiedTime' ? now : s.wb.user); }
  });
}
/** Links show the target's primary value, so renaming a record rewrites the links that point at it, and only those. */
export function renameRecordKey(s: Sheet, t: Table, old: string, now: string, row: number) {
  if (!old || !now || old === now) return; const g = dataRange(t), lo = old.toLowerCase(), ln = now.toLowerCase(); let first = -1, twin = -1;
  for (let r = g.r1; r <= g.r2; r++) { const n = r === row ? null : displayText(s, r, g.c1).toLowerCase(); if (first < 0 && n === lo) first = r; if (twin < 0 && n === ln) twin = r; }
  const id = s.cell(row, g.c1)?.x?.rid, mine = first < 0 || row < first; // a link by name alone means the first record of that name
  for (const sh of s.wb.sheets) for (const q of sh.meta.tables) q.columns.forEach((col, i) => {
    if (col.type !== 'link' || col.options?.table !== t.name) return;
    const d = dataRange(q);
    for (let r = d.r1; r <= d.r2; r++) { const v = sh.value(r, d.c1 + i), parts = splitLinks(sh, col, v, old), l = sh.cell(r, d.c1 + i)?.x?.links, ids: (string | null)[] = l?.length === parts.length ? l : parts.map(() => null); let hit = false;
      const names = parts.map((p, k) => { if (p === old && (ids[k] ? ids[k] === id : mine)) { hit = true; return now; } return p; }); if (!hit && !(twin >= 0 && parts.some((p, k) => !ids[k] && p.toLowerCase() === ln))) continue;
      setLinks(sh, col, r, d.c1 + i, names.map((n, k) => (n !== parts[k] ? linkKey(row, n) : ids[k] ? idKey(s, g, ids[k]!, n) : twin >= 0 && n.toLowerCase() === ln ? linkKey(twin, displayText(s, twin, g.c1)) : n))); }
  });
}

const idKey = (s: Sheet, g: Range, id: string, name: string) => { for (let r = g.r1; r <= g.r2; r++) if (s.cell(r, g.c1)?.x?.rid === id) return linkKey(r, displayText(s, r, g.c1)); return name; };
const TOTAL_FN: Record<string, number> = { average: 101, countNums: 102, count: 103, max: 104, min: 105, stdDev: 107, sum: 109, var: 110 };
export function setTotalsRow(s: Sheet, id: string, on: boolean) {
  const t = getTable(s, id);
  if (!t || t.totals === on) return;
  s.wb.transact('Total Row', () => {
    if (on) {
      const r = t.ref.r2 + 1;
      let clear = true; for (let c = t.ref.c1; c <= t.ref.c2; c++) if (s.value(r, c) !== null) clear = false;
      if (!clear) shiftCells(s, { r1: r, r2: r, c1: t.ref.c1, c2: t.ref.c2 }, 'down');
      updateTable(s, id, { totals: true, ref: { ...t.ref, r2: r }, filter: t.filter && { ...t.filter, ref: { ...t.ref, r2: r } } });
      t.columns.forEach((c, i) => { if (!c.total && i === 0) setTotal(s, id, c.id, 'none', 'Total'); else if (c.total) setTotal(s, id, c.id, c.total, c.totalLabel); });
      if (!t.columns.some((c) => c.total && c.total !== 'none')) { const last = t.columns.length - 1; if (last > 0) { const d = dataRange(t); let num = false; for (let q = d.r1; q <= d.r2; q++) if (typeof s.value(q, d.c1 + last) === 'number') num = true; setTotal(s, id, t.columns[last].id, num ? 'sum' : 'count'); } }
    } else {
      const g = { r1: t.ref.r2, r2: t.ref.r2, c1: t.ref.c1, c2: t.ref.c2 };
      for (let c = g.c1; c <= g.c2; c++) setValue(s, g.r1, c, null);
      const ref = { ...t.ref, r2: t.ref.r2 - 1 }; updateTable(s, id, { totals: false, ref, filter: t.filter && { ...t.filter, ref } });
    }
  });
}
export function setTotal(s: Sheet, id: string, colId: string, fn: NonNullable<TableColumn['total']>, label?: string) {
  s.wb.transact('Total', () => {
    updateColumn(s, id, colId, { total: fn, totalLabel: label });
    const t = getTable(s, id)!, i = t.columns.findIndex((c) => c.id === colId);
    if (!t.totals) return;
    const r = t.ref.r2, c = t.ref.c1 + i;
    if (fn === 'none') setValue(s, r, c, label ?? null);
    else if (fn !== 'custom') setFormula(s, r, c, `SUBTOTAL(${TOTAL_FN[fn]},${t.name}[${t.columns[i].name.replace(/[[\]#'@]/g, "'$&")}])`, s.style(dataRange(t).r1, c).nf);
  });
}
export function resizeTable(s: Sheet, id: string, ref: Range) {
  const t = getTable(s, id);
  if (!t) return;
  if (ref.r1 !== t.ref.r1) throw new EditError('The header row must stay in the same row.');
  if (ref.r2 < ref.r1 + 1) throw new EditError('A table needs at least one data row.');
  if (s.meta.tables.some((q) => q.id !== id && intersects(q.ref, ref))) throw new EditError("A table can't overlap another table.");
  s.wb.transact('Resize Table', () => {
    const used = new Set<string>(), columns: TableColumn[] = [];
    for (let c = ref.c1; c <= ref.c2; c++) {
      const o = c >= t.ref.c1 && c <= t.ref.c2 ? t.columns[c - t.ref.c1] : undefined;
      if (o) used.add(o.name.toLowerCase());
    }
    for (let c = ref.c1; c <= ref.c2; c++) {
      const o = c >= t.ref.c1 && c <= t.ref.c2 ? t.columns[c - t.ref.c1] : undefined;
      if (o) { columns.push(o); continue; }
      const name = uniqueCol(displayText(s, ref.r1, c).trim() || `Column${c - ref.c1 + 1}`, used);
      setValue(s, ref.r1, c, name);
      columns.push({ id: uid(), name });
    }
    updateTable(s, id, { ref, columns, filter: t.filter && { ...t.filter, ref } });
    const n = getTable(s, id)!;
    for (let r = t.ref.r2 + 1; r <= dataRange(n).r2; r++) extendRow(s, n, r); followGrowth(s, t);
  });
}

// ---- records and fields (Airtable-style operations) ---------------------------------------------------------------
const outsideEmpty = (s: Sheet, t: Table, axis: 'row' | 'col', i: number) => {
  if (axis === 'row') { const row = s.rows[i]; return !row || !row.some((x, c) => x && (x.v !== null || x.f) && (c < t.ref.c1 || c > t.ref.c2)); }
  return !s.rows.some((row, r) => { const x = row?.[i]; return x && (x.v !== null || x.f) && (r < t.ref.r1 || r > t.ref.r2); });
};
/** Whether a whole line can be inserted or deleted at `i` without moving anything beside the table. */
const roomy = (s: Sheet, t: Table, axis: 'row' | 'col', i: number) => {
  if (axis === 'row') { for (let r = i; r < s.rows.length; r++) if (!outsideEmpty(s, t, 'row', r)) return false; return !s.meta.merges.some((m) => m.r2 >= i && (m.c2 < t.ref.c1 || m.c1 > t.ref.c2)); }
  for (let c = i; c < s.colCount; c++) if (!outsideEmpty(s, t, 'col', c)) return false; return !s.meta.merges.some((m) => m.c2 >= i && (m.r2 < t.ref.r1 || m.r1 > t.ref.r2));
};
/** Append (or insert at `row`) a record; returns its sheet row. */
export function addRecord(s: Sheet, id: string, values: Record<string, Scalar> = {}, row?: number): number {
  let at = 0;
  s.wb.transact('Add Record', () => {
    let t = getTable(s, id)!; const was = t;
    const d = dataRange(t);
    // reuse the single blank starter row
    const blank = d.r1 === d.r2 && row === undefined && t.columns.every((c, i) => c.formula || s.value(d.r1, d.c1 + i) === null || s.value(d.r1, d.c1 + i) === false);
    const first = blank ? d.r1 : row ?? d.r2 + 1;
    if (s.wb.shared && first >= d.r1 && first <= d.r2 + 1 && roomy(s, t, 'row', first)) { // a line of its own, so that records added by others at the same moment stay apart
      at = first; growRow(s, id, blank ? at + 1 : at, 1); if (blank) s.wb.spliceAxis(s, 'row', at, -1);
    } else if (blank) at = d.r1;
    else {
      at = row ?? d.r2 + 1;
      const strip: Range = { r1: at, r2: at, c1: t.ref.c1, c2: t.ref.c2 };
      if (at > d.r1 && at <= t.ref.r2) shiftCells(s, strip, 'down');
      else {
        if (at === d.r1) shiftCells(s, strip, 'down');
        else if (!rowEmpty(s, t, at, -1) || s.meta.tables.some((q) => q.id !== id && intersects(q.ref, strip))) shiftCells(s, strip, 'down');
        t = getTable(s, id)!;
        const want = dataRange(t).r2 < d.r2 + 1;
        if (want) { const ref = { ...t.ref, r2: t.ref.r2 + 1, r1: Math.min(t.ref.r1, d.r1 - (t.header ? 1 : 0)) }; updateTable(s, id, { ref, filter: t.filter && { ...t.filter, ref } }); }
      }
    }
    t = getTable(s, id)!; const given = new Set<number>();
    for (const [k, v] of Object.entries(values)) { const i = t.columns.findIndex((c) => c.name === k || c.id === k); if (i >= 0 && !isReadOnlyField(t.columns[i].type)) { setValue(s, at, t.ref.c1 + i, v); given.add(i); } }
    extendRow(s, t, at, at - 1, given); if (at === d.r2 + 1) followGrowth(s, was);
  });
  return at;
}
function growRow(s: Sheet, id: string, at: number, n: number) {
  const was = getTable(s, id)!.ref; s.wb.spliceAxis(s, 'row', at, n); const t = getTable(s, id)!;
  if (t.ref.r2 - t.ref.r1 === was.r2 - was.r1) { const ref = { ...t.ref, r1: was.r1, r2: was.r2 + n }; updateTable(s, id, { ref, filter: t.filter && { ...t.filter, ref } }); }
}
/** Records on rows that are about to be deleted. */
export function unlinkRows(s: Sheet, spans: [number, number][]) { for (const t of [...s.meta.tables]) { const d = dataRange(t), l: number[] = []; for (const [a, b] of spans) for (let r = Math.max(a, d.r1); r <= Math.min(b, d.r2); r++) l.push(r); if (l.length && l.length < t.ref.r2 - t.ref.r1 + 1) unlinkRecords(s, t, l); } }
/** Take records that are about to go out of the fields that link to them. */
function unlinkRecords(s: Sheet, t: Table, rows: number[]) {
  if (!s.wb.sheets.some((sh) => sh.meta.tables.some((q) => q.columns.some((c) => c.type === 'link' && c.options?.table === t.name)))) return;
  const d = dataRange(t), going = new Set(rows), gone = new Set<string>(); for (const r of going) if (r >= d.r1 && r <= d.r2) { const n = displayText(s, r, d.c1); if (n) gone.add(n); }
  if (gone.size) for (const sh of s.wb.sheets) for (const q of sh.meta.tables) q.columns.forEach((col, i) => {
    if (col.type !== 'link' || col.options?.table !== t.name) return; const e = dataRange(q);
    for (let r = e.r1; r <= e.r2; r++) { const p = linksOf(sh, col, r, e.c1 + i), keep = p.filter((q) => !(q.row >= 0 ? going.has(q.row) : gone.has(q.name))); if (keep.length < p.length) setLinks(sh, col, r, e.c1 + i, keep.map((q) => (q.row >= 0 ? linkKey(q.row, q.name) : q.name))); }
  });
}
export function deleteRecords(s: Sheet, id: string, rows: number[]) {
  const t0 = getTable(s, id);
  if (!t0) return;
  s.wb.transact('Delete Records', () => {
    unlinkRecords(s, t0, rows);
    for (const r of [...new Set(rows)].sort((a, b) => b - a)) {
      const t = getTable(s, id)!, d = dataRange(t);
      if (r < d.r1 || r > d.r2) continue;
      if (d.r1 === d.r2) { for (let c = d.c1; c <= d.c2; c++) s.wb.putCell(s, r, c, undefined); continue; }
      if (outsideEmpty(s, t, 'row', r)) deleteAxis(s, 'row', [[r, r]]); else shiftCells(s, { r1: r, r2: r, c1: t.ref.c1, c2: t.ref.c2 }, 'up');
    }
  });
}
/** Add a typed column at the end, or before column index `at`. */
export function addColumn(s: Sheet, id: string, col: { name?: string; type?: FieldType; options?: FieldOptions; formula?: string }, at?: number): string {
  const cid = uid();
  s.wb.transact('Add Column', () => {
    let t = getTable(s, id)!;
    const i = at === undefined ? t.columns.length : at, c = t.ref.c1 + i;
    const name = uniqueCol(col.name?.trim() || `Column${t.columns.length + 1}`, new Set(t.columns.map((x) => x.name.toLowerCase())));
    if (i < t.columns.length) {
      s.wb.spliceAxis(s, 'col', c, 1);
      t = getTable(s, id)!;
      if (i === 0) { const ref = { ...t.ref, c1: t.ref.c1 - 1 }; updateTable(s, id, { ref, columns: [{ id: uid(), name: '' }, ...t.columns], filter: t.filter && { ...t.filter, ref } }); }
      t = getTable(s, id)!;
      updateTable(s, id, { columns: t.columns.map((x, k) => (k === i ? { id: cid, name } : x)) });
    } else {
      let free = !s.meta.tables.some((q) => q.id !== id && q.ref.c1 <= c && q.ref.c2 >= c && intersects(q.ref, { ...t.ref, c1: c, c2: c }));
      for (let r = t.ref.r1; r <= t.ref.r2 && free; r++) if (s.value(r, c) !== null) free = false;
      if (!free || (s.wb.shared && roomy(s, t, 'col', c))) { s.wb.spliceAxis(s, 'col', c, 1); t = getTable(s, id)!; }
      const ref = { ...t.ref, c2: c };
      updateTable(s, id, { ref, columns: [...t.columns, { id: cid, name }], filter: t.filter && { ...t.filter, ref } });
    }
    t = getTable(s, id)!;
    setValue(s, t.ref.r1, c, name);
    if (!s.colInfo.get(c)?.size) s.wb.putDim(s, 'col', c, { size: col.type === 'longText' || col.type === 'multiSelect' || col.type === 'attachment' ? 180 : /^(datetime|createdTime|modifiedTime)$/.test(col.type ?? '') ? 150 : 120 });
    if (col.type || col.formula) setColumnType(s, id, cid, col.type, col.options, col.formula);
  });
  return cid;
}
export function deleteColumn(s: Sheet, id: string, colId: string) {
  s.wb.transact('Delete Column', () => {
    const t = getTable(s, id)!, i = t.columns.findIndex((c) => c.id === colId), c = t.ref.c1 + i;
    if (i < 0) return;
    if (t.columns.length === 1) throw new EditError('A table needs at least one column.');
    if (outsideEmpty(s, t, 'col', c)) { deleteAxis(s, 'col', [[c, c]]); return; }
    for (let r = t.ref.r1; r <= t.ref.r2; r++) s.wb.putCell(s, r, c, undefined);
    const d = dataRange(t), shift = (q: Range) => (contains(t.ref, q) ? shiftRange(q, 'col', c, -1) : undefined), columns = t.columns.map((x, k) => (x.formula ? { ...x, formula: s.wb.columnFormula(x.formula, s.id, { r1: d.r1, r2: d.r2, c: d.c1 + k }, (sid, q) => { const n = sid === s.id ? shift(q) : undefined; return n === undefined ? q : n; }, { r1: d.r1, c: d.c1 + k - (k > i ? 1 : 0) }) } : x)).filter((x) => x.id !== colId), ref = { ...t.ref, c2: t.ref.c2 - 1 }, cols: AutoFilter['cols'] = {}; for (const k of Object.keys(t.filter?.cols ?? {})) if (+k !== i) cols[+k > i ? +k - 1 : +k] = t.filter!.cols[+k];
    updateTable(s, id, { ref, columns, filter: t.filter && { ...t.filter, ref, cols } });
    if (c < t.ref.c2) moveRange(s, { ...t.ref, c1: c + 1 }, s, t.ref.r1, c, shift);
    if (columns.some((x) => x.formula)) updateTable(s, id, { columns });
  });
}
/** Change a column's field type, converting existing values where possible. */
export function setColumnType(s: Sheet, id: string, colId: string, type: FieldType | undefined, options: FieldOptions = {}, formula?: string) {
  s.wb.transact('Field Type', () => {
    const t = getTable(s, id)!, i = t.columns.findIndex((c) => c.id === colId), d = dataRange(t), c = d.c1 + i, was = t.columns[i];
    if (i < 0) return;
    const rel = type === 'lookup' || type === 'rollup' || type === 'count' ? relationFormula(t, type, options) : null;
    const fx = formula ?? rel ?? (type === 'formula' ? was.formula : undefined);
    const names = new Set((options.options ?? []).map((o) => o.name.toLowerCase()));
    if ((type === 'singleSelect' || type === 'multiSelect') && !options.options?.length) {
      const seen: string[] = [];
      for (let r = d.r1; r <= d.r2; r++) for (const p of type === 'multiSelect' ? splitMulti(s.value(r, c)) : [displayText(s, r, c)]) if (p && !names.has(p.toLowerCase())) { names.add(p.toLowerCase()); seen.push(p); }
      if (seen.length <= 200) options = { ...options, options: seen.map((n, k) => ({ id: uid(), name: n, color: PAL[k % PAL.length] })) };
    }
    // what the old type showed, and option renames and removals (options keep their id)
    const shown: string[] = []; for (let r = d.r1; r <= d.r2; r++) shown.push(displayText(s, r, c));
    const renamed = new Map<string, string | null>(); if (/Select$/.test(was.type ?? '') && /Select$/.test(type ?? '')) for (const o of was.options?.options ?? []) { const n = options.options?.find((x) => x.id === o.id); if (!n ? !names.has(o.name.toLowerCase()) : n.name !== o.name) renamed.set(o.name, n ? n.name : null); }
    const ren = (n: string) => (renamed.has(n) ? renamed.get(n)! : n), renAll = (l: string[]) => l.map(ren).filter((x) => x !== null);
    if (renamed.size) {
      if (options.defaultValue !== undefined) options = { ...options, defaultValue: renAll(splitMulti(options.defaultValue)).join(', ') || undefined };
      if (t.views?.length) { const fix = (q: any): any => (q.items ? { ...q, items: q.items.map(fix) } : q.column !== colId && q.column !== was.name ? q : { ...q, cond: { ...q.cond, values: q.cond.values && renAll(q.cond.values), value: typeof q.cond.value === 'string' ? ren(q.cond.value) ?? '' : q.cond.value } }); updateTable(s, id, { views: t.views.map((v) => (v.filter ? { ...v, filter: fix(v.filter) } : v)) }); }
    }
    updateColumn(s, id, colId, { type, options, formula: fx });
    const col = getTable(s, id)!.columns[i];
    for (let r = d.r1; r <= d.r2; r++) {
      if (fx) { try { setFormula(s, r, c, s.wb.compile(fx, d.r1, c)); } catch { setValue(s, r, c, null); } continue; }
      const x = s.cell(r, c), v = x?.v ?? null;
      if (x?.f && type !== 'formula') setValue(s, r, c, v);
      const txt = shown[r - d.r1];
      if (renamed.size && typeof v === 'string') { const n = renAll(was.type === 'multiSelect' ? splitMulti(v) : [v]).join(', '); if (n !== v) setValue(s, r, c, n || null); continue; }
      if (/Select$/.test(type ?? '') && !renamed.size && txt) { const by = new Map((col.options?.options ?? []).map((o) => [o.name.toLowerCase(), o.name])), n = (type === 'multiSelect' ? splitMulti(v) : [txt]).map((q) => by.get(q.toLowerCase()) ?? q).join(', '); if (n && n !== v) setValue(s, r, c, n); continue; } // written as the option is
      if (typeof v === 'boolean' && /^(number|currency|percent|rating|progress|duration)$/.test(type ?? '')) { setValue(s, r, c, +v); continue; }
      if (typeof v === 'number' && type === 'rating') { const n = Math.max(0, Math.min(options.max ?? 5, Math.round(v))) || null; if (n !== v) setValue(s, r, c, n); continue; }
      if (typeof v === 'number' && type === 'date' && v % 1) { setValue(s, r, c, Math.floor(v)); continue; }
      if (type === 'checkbox') setValue(s, r, c, v === true || (typeof v === 'number' && v !== 0) || /^(true|yes|y|x|1|checked|✓|✔)$/i.test(txt));
      else if (/^(autoNumber|createdTime|modifiedTime|createdBy|modifiedBy)$/.test(type ?? '')) setValue(s, r, c, null);
      else if (isTextField(type) && typeof v !== 'string' && v !== null) setValue(s, r, c, v === false ? null : txt);
      else if (typeof v === 'string' && v.trim() && /^(number|currency|percent|rating|progress|date|datetime|duration)$/.test(type ?? '')) { try { const n = coerceField(s, col, v); if (typeof n === 'number') setValue(s, r, c, n); } catch { /* keep the text */ } }
    }
    if (type !== was.type) stampRows(s, getTable(s, id)!, d.r1, d.r2, colId);
  });
}
const PAL = ['#cfe2ff', '#d1f0d9', '#ffe5b4', '#ffd6d6', '#e6d9fb', '#c9f0ef', '#ffd9ec', '#ece6d6', '#dfe3e8', '#fff3b0'];
export function setViews(s: Sheet, id: string, views: TableView[]) { updateTable(s, id, { views }); }

// ---- styling -----------------------------------------------------------------------------------------------------
export interface TableColors { headerBg?: string; headerFg?: string; band1?: string; band2?: string; fg?: string; border?: string; inner?: string; totalBorder?: string; totalBg?: string; headerLine?: string }
export const THEME = ['#ffffff', '#000000', '#e7e6e6', '#44546a', '#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47', '#0563c1', '#954f72'];
export function tint(hex: string, t: number): string {
  const n = parseInt(hex.slice(1), 16), f = (x: number) => Math.round(t >= 0 ? x + (255 - x) * t : x * (1 + t));
  return '#' + [n >> 16, (n >> 8) & 255, n & 255].map((x) => f(x).toString(16).padStart(2, '0')).join('');
}
/**
 * Colours of a workbook in the order of its file: lt1, dk1, lt2, dk2, accent1-6, hlink, folHlink. When shown with a theme,
 * `paper` and `ink` stand in for white and black, and lighter shades go towards the paper, so that coloured cells suit dark themes too.
 */
export type Palette = string[] & { paper?: string; ink?: string; dark?: boolean; line?: string; band?: string; /** Tables in the style nobody chose. */ head?: { bg: string; ink: string } };
const mixed = (a: string, b: string, k: number) => { const x = parseInt(a.slice(1, 7), 16), y = parseInt(b.slice(1, 7), 16); return '#' + [16, 8, 0].map((s) => { const p = (x >> s) & 255; return Math.round(p + (((y >> s) & 255) - p) * k).toString(16).padStart(2, '0'); }).join(''); };
/** Shade `t` of colour `n`: above 0 lighter, below 0 stronger. */
export function shadeOf(p: Palette, n: number, t = 0): string {
  const b = p[n] ?? THEME[n] ?? '#000000'; if (!p.paper) return applyTint(b, t); const { paper, ink = '#000000' } = p;
  if (n === 0) return t < 0 ? mixed(paper, ink, -t) : paper; if (n === 1) return mixed(ink, paper, t > 0 ? t : 0); if (p.dark && n === 2) return mixed(paper, p[4], 0.2); if (p.dark && n === 3) return mixed(p[4], ink, 0.55);
  return t > 0 ? mixed(b, paper, t) : t < 0 ? (p.dark ? mixed(b, ink, Math.min(0.85, 0.35 - t)) : tint(b, t)) : b;
}
export function tableColors(style: string | undefined, theme: Palette = THEME): TableColors {
  if (theme.head && (!style || style === 'TableStyleMedium2')) return { headerBg: theme.head.bg, headerFg: theme.head.ink, headerLine: theme.head.bg === theme.paper ? theme[4] : undefined, totalBorder: theme[4], ...(style ? { border: theme.line, band1: theme.band ?? shadeOf(theme, 4, 0.92) } : null) };
  const m = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(style ?? '');
  if (!m) return {};
  const n = +m[2] - 1, k = n % 7, W = theme.paper ?? '#ffffff', B = theme.ink ?? '#000000', on = k === 0 ? W : '#ffffff', acc = k === 0 ? B : theme[3 + k], fam = Math.floor(n / 7);
  const grey = theme.paper ? mixed(W, B, 0.15) : '#d9d9d9', soft = k === 0 ? grey : shadeOf(theme, 3 + k, 0.8), mid = k === 0 ? (theme.paper ? mixed(W, B, 0.35) : '#a6a6a6') : shadeOf(theme, 3 + k, 0.6), deep = k ? shadeOf(theme, 3 + k, -0.25) : B;
  if (m[1] === 'Light') {
    if (fam === 0) return { headerFg: deep, fg: k ? deep : undefined, band1: soft, border: acc, headerLine: acc, totalBorder: acc };
    if (fam === 1) return { headerBg: acc, headerFg: on, border: acc, inner: undefined, band1: undefined, totalBorder: acc, headerLine: acc };
    return { headerFg: k ? undefined : B, border: k ? mid : B, inner: k ? mid : B, band1: soft, headerLine: acc, totalBorder: acc };
  }
  if (m[1] === 'Medium') {
    if (fam === 0) return { headerBg: acc, headerFg: on, band1: soft, border: mid, inner: mid, totalBorder: acc };
    if (fam === 1) return { headerBg: acc, headerFg: on, band1: mid, band2: soft, border: W, inner: W, totalBg: acc, totalBorder: W };
    if (fam === 2) return { headerBg: acc, headerFg: on, band1: grey, border: B, headerLine: B, totalBorder: B };
    return { headerBg: soft, headerFg: B, band1: mid, band2: soft, border: acc, inner: acc, totalBorder: acc };
  }
  const dk = k === 0 ? '#404040' : tint(acc, -0.25);
  return { headerBg: '#000000', headerFg: '#ffffff', band1: k === 0 ? '#737373' : acc, band2: dk, fg: '#ffffff', totalBg: k === 0 ? '#262626' : tint(acc, -0.5), totalBorder: '#ffffff' };
}
