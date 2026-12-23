import { colName, type Range } from './address.js';
import { dateToSerial, serialToParts } from './dates.js';
import { displayText } from './display.js';
import { CellError } from './errors.js';
import { compare, Glob, numEq, wildcard } from './formula/coerce.js';
import type { Scalar } from './formula/values.js';
import { splitLinks, splitMulti } from './fields.js';
import type { AutoFilter, Cell, ColumnFilter, FilterCondition, SortKey, Table, ViewFilter, ViewFilterGroup } from './model.js';
import { textToNumber } from './parseInput.js';
import type { Sheet } from './sheet.js';
import type { Op, Workbook } from './workbook.js';
import { dataRange, getTable, updateTable } from './tables.js';
import { arrayAt, EditError, refuseParts } from './edit.js';

export const LISTS: string[][] = [
  ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'], ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
  ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
  ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'],
];
const typeRank = (v: Scalar) => (v === null || v === '' ? 4 : typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : typeof v === 'boolean' ? 2 : 3);
export function sortCompare(a: Scalar, b: Scalar, desc = false, caseSensitive = false): number {
  const x = typeRank(a), y = typeRank(b);
  if (x === 4 || y === 4) return x - y; // blanks always last
  if (x !== y) return desc ? y - x : x - y;
  const c = x === 3 ? 0 : compare(a, b, caseSensitive);
  return desc ? -c : c;
}
export interface SortOptions { header?: boolean; caseSensitive?: boolean; byColumns?: boolean }
/** Sort the rows (or columns) of a range. Hidden rows stay put, as in Excel. Key `col` is absolute. */
export function sortRange(s: Sheet, g0: Range, keys: SortKey[], o: SortOptions = {}) {
  const g = o.header ? { ...g0, r1: g0.r1 + 1 } : { ...g0 };
  if (s.meta.merges.some((m) => m.r1 <= g.r2 && m.r2 >= g.r1 && m.c1 <= g.c2 && m.c2 >= g.c1)) throw new EditError('To do this, all the merged cells need to be the same size.');
  refuseParts(s, [g]); s.each({ ...g, r2: Math.min(g.r2, Math.max(s.rowCount - 1, g.r1)) }, (x, r, c) => { if (!x.p && !x.f) return; const a = arrayAt(s, r, c) ?? s.spillAt(r, c); if (a && (o.byColumns ? a.c1 !== a.c2 : a.r1 !== a.r2)) throw new EditError(arrayAt(s, r, c) ? "You can't change part of an array." : `The formula in ${colName(a.c1)}${a.r1 + 1} fills several cells here, which can't be sorted. Sort what it reads instead, or paste its results as values first.`); }); const wb = s.wb, lines: number[] = [];
  if (o.byColumns) for (let c = g.c1; c <= g.c2; c++) lines.push(c);
  else for (let r = g.r1; r <= Math.min(g.r2, Math.max(s.rowCount - 1, g.r1)); r++) if (!s.isRowHidden(r)) lines.push(r);
  const at = (i: number, k: number) => (o.byColumns ? [k, i] : [i, k]) as [number, number];
  const lists = keys.map((k) => k.list && new Map(k.list.map((x, i) => [x.toLowerCase(), i])));
  const order = lines.map((line, i) => ({ line, i, k: keys.map((k) => { const [r, c] = at(line, k.col); return k.by === 'bg' ? s.style(r, c).bg ?? null : k.by === 'font' ? s.style(r, c).color ?? null : s.value(r, c); }) }));
  order.sort((a, b) => {
    for (let q = 0; q < keys.length; q++) {
      const k = keys[q], x = a.k[q], y = b.k[q];
      let c: number;
      if (k.by === 'bg' || k.by === 'font') { const m = (v: Scalar) => (v === (k.color ?? null) ? 0 : 1); c = (m(x) - m(y)) * (k.desc ? -1 : 1); }
      else if (lists[q]) { const m = (v: Scalar) => lists[q]!.get(String(v ?? '').toLowerCase()) ?? 1e9; c = m(x) - m(y); if (c === 0 && m(x) === 1e9) c = sortCompare(x, y); else if (k.desc) c = -c; }
      else c = sortCompare(x, y, k.desc, o.caseSensitive);
      if (c) return c;
    }
    return a.i - b.i;
  });
  if (order.every((x, i) => x.line === lines[i])) return;
  wb.transact('Sort', () => {
    const snap = new Map<number, (Cell | undefined)[]>();
    const lo = o.byColumns ? g.r1 : g.c1, hi = o.byColumns ? Math.min(g.r2, s.rowCount - 1) : Math.min(g.c2, Math.max(s.colCount - 1, g.c1));
    for (const l of lines) { const row: (Cell | undefined)[] = []; for (let k = lo; k <= hi; k++) { const [r, c] = at(l, k); const x = s.cell(r, c); row.push(x?.p ? { v: null, s: x.s, x: x.x } : x); } snap.set(l, row); }
    const went = new Map(order.map((x, i) => [x.line, lines[i]])); wb.moved(s, (r, c) => { const l = o.byColumns ? c : r, k = o.byColumns ? r : c, n = k >= lo && k <= hi ? went.get(l) ?? l : l; return o.byColumns ? [r, n] : [n, c]; });
    order.forEach(({ line: from }, i) => {
      const to = lines[i];
      if (from === to) return;
      const src = snap.get(from)!;
      for (let k = lo; k <= hi; k++) {
        const x = src[k - lo], [r, c] = at(to, k), old = s.cell(r, c);
        if (!x && !old) continue;
        // formulas keep their relative shape: references to their own row travel with them
        wb.putCell(s, r, c, x ? { v: x.v, f: x.f, s: x.s, x: x.x } : undefined);
      }
    });
  });
}

// ---- filters -----------------------------------------------------------------------------------------------------
const day = () => Math.floor(dateToSerial(new Date()));
const asNum = (v: unknown): number | null => (typeof v === 'number' ? v : typeof v === 'string' && v.trim() ? textToNumber(v) : typeof v === 'boolean' ? +v : null);
/** Test one condition against a value and its display text. */
export function testCondition(c: FilterCondition, v: Scalar, text: string, parts = splitMulti(v)): boolean {
  const empty = v === null || v === '' || (v === false && c.op !== 'eq' && c.op !== 'ne');
  if (c.op === 'empty') return empty;
  if (c.op === 'notEmpty') return !empty;
  const q = c.value === null || c.value === undefined ? '' : String(c.value);
  switch (c.op) {
    case 'isAnyOf': case 'isNoneOf': case 'hasAllOf': {
      const have = new Set([text.toLowerCase(), ...parts.map((x) => x.toLowerCase())]), want = (c.values ?? (q ? splitMulti(q) : [])).map((x) => x.toLowerCase());
      if (!want.length) return true;
      return c.op === 'isAnyOf' ? want.some((x) => have.has(x)) : c.op === 'isNoneOf' ? !want.some((x) => have.has(x)) : want.every((x) => have.has(x));
    }
    case 'contains': case 'notContains': case 'begins': case 'ends': {
      const w = wildcard(q), t = text.toLowerCase(), l = q.toLowerCase();
      const hit = c.op === 'begins' ? (w ? new Glob(q + '*').test(text) : t.startsWith(l)) : c.op === 'ends' ? (w ? new Glob('*' + q).test(text) : t.endsWith(l)) : w ? new Glob('*' + q + '*').test(text) : t.includes(l);
      return c.op === 'notContains' ? !hit : hit;
    }
    case 'eq': case 'ne': {
      if (c.value === null || c.value === undefined || c.value === '') return c.op === 'eq' ? empty : !empty;
      let hit: boolean;
      if (typeof c.value === 'boolean') hit = (v === true) === c.value;
      else {
        const n = asNum(c.value), re = wildcard(q);
        hit = typeof v === 'number' && n !== null ? numEq(v, n) : re ? re.test(text) : text.toLowerCase() === q.toLowerCase();
      }
      return c.op === 'eq' ? hit : !hit;
    }
    case 'today': case 'thisWeek': case 'thisMonth': case 'thisYear': case 'withinLast': case 'withinNext': case 'on': case 'before': case 'after': {
      if (typeof v !== 'number') return false;
      const d = Math.floor(v), t = day(), p = serialToParts(d), n = serialToParts(t);
      if (c.op === 'today') return d === t;
      if (c.op === 'thisWeek') return d >= t - n.dow && d <= t - n.dow + 6;
      if (c.op === 'thisMonth') return p.y === n.y && p.m === n.m;
      if (c.op === 'thisYear') return p.y === n.y;
      const x = asNum(c.value);
      if (x === null) return true;
      return c.op === 'withinLast' ? d <= t && d > t - x : c.op === 'withinNext' ? d >= t && d < t + x : c.op === 'on' ? d === Math.floor(x) : c.op === 'before' ? d < Math.floor(x) : d > Math.floor(x);
    }
    default: {
      const n = asNum(c.value);
      if (n === null) { if (typeof v !== 'string' || !q) return !q; const k = compare(v, q); return c.op === 'gt' ? k > 0 : c.op === 'gte' ? k >= 0 : c.op === 'lt' ? k < 0 : c.op === 'lte' ? k <= 0 : k >= 0 && compare(v, String(c.value2 ?? '')) <= 0; }
      if (typeof v !== 'number') return false;
      return c.op === 'gt' ? v > n : c.op === 'gte' ? v >= n : c.op === 'lt' ? v < n : c.op === 'lte' ? v <= n : v >= n && v <= (asNum(c.value2) ?? Infinity);
    }
  }
}
export const isFilterActive = (f: AutoFilter | null | undefined) => !!f && Object.keys(f.cols).length > 0;
/** At the end of a change: show the rows of filters that are gone, and filter again where a filter moved or lost one of its columns. */
export function settleFilters(wb: Workbook, ops: readonly Op[]) {
  const first = new Map<number, { filter?: AutoFilter | null; tables?: Table[]; auto?: boolean; cut?: boolean }>();
  for (const op of ops) {
    if (op.t === 'splice') { const e = first.get(op.sheet) ?? {}; e.cut = true; first.set(op.sheet, e); }
    if (op.t !== 'meta' || (op.k !== 'filter' && op.k !== 'tables')) continue;
    const e = first.get(op.sheet) ?? {}; if (!(op.k in e)) (e as any)[op.k] = op.a; if (op.auto) e.auto = true; first.set(op.sheet, e);
  }
  const list = (f: AutoFilter | null | undefined) => (f ? Object.values(f.cols).map((x) => JSON.stringify(x)) : []);
  for (const [id, was] of first) {
    const s = wb.sheetById(id); if (!s || !('filter' in was || 'tables' in was)) continue;
    const now: { f: AutoFilter; body: Range; old?: AutoFilter | null; had: boolean }[] = [];
    if (isFilterActive(s.meta.filter)) { const f = s.meta.filter!; now.push({ f, body: { ...f.ref, r1: f.ref.r1 + 1 }, old: 'filter' in was ? was.filter : f, had: true }); }
    for (const t of s.meta.tables) if (isFilterActive(t.filter)) { const o = was.tables ? was.tables.find((x) => x.id === t.id) : t; now.push({ f: { ...t.filter!, ref: t.ref }, body: dataRange(t), old: o?.filter && { ...o.filter, ref: o.ref }, had: !!o }); }
    for (const [r, d] of [...s.rowInfo]) if (d.filtered && !now.some((x) => r >= x.body.r1 && r <= x.body.r2)) wb.putDim(s, 'row', r, { filtered: undefined });
    for (const { f, body, old, had } of now) { const left = list(f); if (!had || (!was.cut && old && old.ref.r1 !== f.ref.r1) || (was.auto && list(old).some((x) => !left.includes(x)))) applyFilter(s, f, body); }
  }
}
/** Recompute which rows of a filter range are hidden. */
export function applyFilter(s: Sheet, f: AutoFilter, body: Range) {
  s.wb.transact('Filter', () => {
    const last = Math.min(body.r2, Math.max(s.rowCount - 1, body.r1));
    const tests = Object.entries(f.cols).map(([k, cf]) => columnTest(s, cf, f.ref.c1 + +k, body.r1, last));
    for (let r = body.r1; r <= last; r++) {
      const hide = tests.some((t) => !t(r));
      if (!!s.rowInfo.get(r)?.filtered !== hide) s.wb.putDim(s, 'row', r, { filtered: hide || undefined });
    }
    if (body.r2 > last) for (const [r, d] of [...s.rowInfo]) if (r > last && r <= body.r2 && d.filtered) s.wb.putDim(s, 'row', r, { filtered: undefined });
  });
}
export function columnTest(s: Sheet, f: ColumnFilter, c: number, r1: number, r2: number): (r: number) => boolean {
  const tests: ((r: number) => boolean)[] = [];
  if (f.values) { const set = new Set(f.values.map((x) => x.toLowerCase())); tests.push((r) => set.has(displayText(s, r, c).toLowerCase())); }
  if (f.conditions?.length) { const cs = f.conditions, or = f.join === 'or'; tests.push((r) => { const v = s.value(r, c), t = displayText(s, r, c); return or ? cs.some((x) => testCondition(x, v, t)) : cs.every((x) => testCondition(x, v, t)); }); }
  const nums: number[] = [];
  if (f.top || f.average) for (let r = r1; r <= r2; r++) { const v = s.value(r, c); if (typeof v === 'number') nums.push(v); }
  if (f.top) {
    nums.sort((a, b) => (f.top!.bottom ? a - b : b - a));
    const n = f.top.percent ? Math.max(1, Math.floor((nums.length * f.top.n) / 100)) : f.top.n, lim = nums[Math.min(n, nums.length) - 1];
    tests.push((r) => { const v = s.value(r, c); return typeof v === 'number' && (f.top!.bottom ? v <= lim : v >= lim); });
  }
  if (f.average) { const avg = nums.reduce((a, b) => a + b, 0) / (nums.length || 1); tests.push((r) => { const v = s.value(r, c); return typeof v === 'number' && (f.average === 'above' ? v > avg : v < avg); }); }
  if (f.color) tests.push((r) => (s.style(r, c)[f.color!.kind === 'bg' ? 'bg' : 'color'] ?? null) === f.color!.color);
  return (r) => tests.every((t) => t(r));
}
/** Toggle the sheet-level AutoFilter on a range (Ctrl+Shift+L). */
export function toggleSheetFilter(s: Sheet, sel: Range) {
  s.wb.transact('AutoFilter', () => {
    const t = s.tableAt(sel.r1, sel.c1);
    if (t) {
      if (t.filter) { clearFiltered(s, dataRange(t)); updateTable(s, t.id, { filter: null }); } else updateTable(s, t.id, { filter: { ref: t.ref, cols: {} } });
      return;
    }
    if (s.meta.filter) { clearFiltered(s, s.meta.filter.ref); s.wb.setMeta(s, 'filter', null); return; }
    const one = sel.r1 === sel.r2 && sel.c1 === sel.c2, g = one ? s.currentRegion(sel.r1, sel.c1) : sel;
    if (one && s.value(g.r1, g.c1) === null && g.r1 === g.r2) throw new EditError("There's no data here to filter. Select a cell inside your data and try again.");
    s.wb.setMeta(s, 'filter', { ref: { ...g, r2: Math.min(g.r2, Math.max(s.rowCount - 1, g.r1)) }, cols: {} });
  });
}
function clearFiltered(s: Sheet, g: Range) { for (const [r, d] of [...s.rowInfo]) if (d.filtered && r >= g.r1 && r <= g.r2) s.wb.putDim(s, 'row', r, { filtered: undefined }); }
export interface FilterTarget { filter: AutoFilter; table?: Table; body: Range }
/** Filter (sheet or table) whose header row contains the cell. */
export function filterAt(s: Sheet, r: number, c: number): FilterTarget | null {
  for (const t of s.meta.tables) if (t.filter && t.header && r === t.ref.r1 && c >= t.ref.c1 && c <= t.ref.c2) return { filter: { ...t.filter, ref: t.ref }, table: t, body: dataRange(t) };
  const f = s.meta.filter;
  return f && r === f.ref.r1 && c >= f.ref.c1 && c <= f.ref.c2 ? { filter: f, body: { ...f.ref, r1: f.ref.r1 + 1 } } : null;
}
export function setColumnFilter(s: Sheet, t: FilterTarget, offset: number, cf: ColumnFilter | null) {
  s.wb.transact('Filter', () => {
    const cols = { ...t.filter.cols };
    if (cf && Object.keys(cf).length) cols[offset] = cf; else delete cols[offset];
    const f = { ...t.filter, cols };
    if (t.table) updateTable(s, t.table.id, { filter: f }); else s.wb.setMeta(s, 'filter', f);
    applyFilter(s, f, t.body);
  });
}
export function clearAllFilters(s: Sheet) {
  s.wb.transact('Clear Filter', () => {
    if (s.meta.filter) { s.wb.setMeta(s, 'filter', { ...s.meta.filter, cols: {}, sort: undefined }); clearFiltered(s, s.meta.filter!.ref); }
    for (const t of s.meta.tables) if (t.filter && isFilterActive(t.filter)) { updateTable(s, t.id, { filter: { ...t.filter, cols: {} } }); clearFiltered(s, t.ref); }
  });
}
export function reapplyFilters(s: Sheet) {
  s.wb.transact('Reapply', () => {
    if (s.meta.filter) applyFilter(s, s.meta.filter, { ...s.meta.filter.ref, r1: s.meta.filter.ref.r1 + 1 });
    for (const t of s.meta.tables) if (t.filter) applyFilter(s, { ...t.filter, ref: t.ref }, dataRange(t));
  });
}
export function sortFiltered(s: Sheet, t: FilterTarget, col: number, desc: boolean, extra: Partial<SortKey> = {}) {
  s.wb.transact('Sort', () => {
    const key: SortKey = { col, desc, ...extra };
    sortRange(s, t.body, [key]);
    const f = { ...(t.table ? getTable(s, t.table.id)!.filter! : s.meta.filter!), sort: [key] };
    if (t.table) updateTable(s, t.table.id, { filter: f }); else s.wb.setMeta(s, 'filter', f);
  });
}
/** Distinct display values of a filter column with counts, in sort order. Respects the other columns' filters. */
export function distinctValues(s: Sheet, t: FilterTarget, col: number, limit = 10000): { text: string; v: Scalar; n: number }[] {
  const others = Object.entries(t.filter.cols).filter(([k]) => t.filter.ref.c1 + +k !== col), last = Math.min(t.body.r2, s.rowCount - 1);
  const tests = others.map(([k, f]) => columnTest(s, f, t.filter.ref.c1 + +k, t.body.r1, last));
  const m = new Map<string, { text: string; v: Scalar; n: number }>();
  for (let r = t.body.r1; r <= last; r++) {
    if (tests.length && tests.some((q) => !q(r))) continue;
    const text = displayText(s, r, col), k = text.toLowerCase(), e = m.get(k);
    if (e) e.n++; else if (m.size < limit) m.set(k, { text, v: s.value(r, col), n: 1 });
  }
  if (t.body.r2 > last && !m.has('')) m.set('', { text: '', v: null, n: 1 });
  return [...m.values()].sort((a, b) => sortCompare(a.v, b.v));
}

// ---- record views ------------------------------------------------------------------------------------------------
/** Views refer to columns by id; names are accepted too. */
export const fieldIndex = (t: Table, key: string | undefined) => { if (!key) return -1; const i = t.columns.findIndex((c) => c.id === key); return i >= 0 ? i : t.columns.findIndex((c) => c.name === key); };
const isGroup = (x: ViewFilter | ViewFilterGroup): x is ViewFilterGroup => 'items' in x;
/** Conditions still waiting for a value don't filter anything. */
const isComplete = (x: ViewFilter | ViewFilterGroup): boolean => { if (isGroup(x)) return x.items.some(isComplete); const k = x.cond; return /^(empty|notEmpty|today|this)/.test(k.op) || !!k.values?.length || (k.value !== undefined && k.value !== null && k.value !== ''); };
export function matchesFilter(s: Sheet, t: Table, r: number, f: ViewFilterGroup | undefined): boolean {
  if (!f?.items.length) return true;
  const known = (x: ViewFilter | ViewFilterGroup): boolean => (isGroup(x) ? x.items.some((y) => isComplete(y) && known(y)) : fieldIndex(t, x.column) >= 0); // conditions on deleted fields don't count
  const items = f.items.filter((x) => isComplete(x) && known(x)); if (!items.length) return true;
  const one = (x: ViewFilter | ViewFilterGroup): boolean => {
    if (isGroup(x)) return matchesFilter(s, t, r, x);
    const i = fieldIndex(t, x.column);
    const v = s.value(r, t.ref.c1 + i); return testCondition(x.cond, v, displayText(s, r, t.ref.c1 + i), t.columns[i].type === 'link' ? splitLinks(s, t.columns[i], v) : undefined);
  };
  return f.join === 'or' ? items.some(one) : items.every(one);
}
/** Sheet rows of a table's records after a view's filter and sorts. */
export function viewRows(s: Sheet, t: Table, v: { filter?: ViewFilterGroup; sorts?: { column: string; desc?: boolean }[] }, search = ''): number[] {
  const d = dataRange(t), rows: number[] = [], q = search.trim().toLowerCase();
  for (let r = d.r1; r <= d.r2; r++) {
    if (!matchesFilter(s, t, r, v.filter)) continue;
    if (q) { let hit = false; for (let c = d.c1; c <= d.c2 && !hit; c++) hit = displayText(s, r, c).toLowerCase().includes(q); if (!hit) continue; }
    rows.push(r);
  }
  const keys = (v.sorts ?? []).map((k) => ({ i: fieldIndex(t, k.column), desc: k.desc })).filter((k) => k.i >= 0);
  if (keys.length) {
    const orders = keys.map((k) => { const o = t.columns[k.i].options?.options; return o ? new Map(o.map((x, i) => [x.name, i])) : null; });
    rows.sort((a, b) => {
      for (let i = 0; i < keys.length; i++) {
        const c = t.ref.c1 + keys[i].i, conv = (r: number) => { const x = s.value(r, c); return orders[i] && typeof x === 'string' ? orders[i]!.get(x) ?? x : x; };
        const k = sortCompare(conv(a), conv(b), keys[i].desc);
        if (k) return k;
      }
      return a - b;
    });
  }
  return rows;
}
