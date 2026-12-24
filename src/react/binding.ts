import type { Range } from '../core/address.js';
import { dateToSerial, serialToDate } from '../core/dates.js';
import { splitMulti } from '../core/fields.js';
import { rebaseHistory, type Splice } from '../core/change.js';
import type { Attachment, Cell, FieldOptions, FieldType, Table } from '../core/model.js';
import type { Scalar } from '../core/formula/values.js';
import type { Sheet } from '../core/sheet.js';
import { EditError } from '../core/edit.js';
import { createTable, dataRange, updateTable } from '../core/tables.js';
import type { HistoryEntry, Op, Workbook } from '../core/workbook.js';
import type { Controller } from './controller.js';

export interface Column<Row extends object = any> {
  /** Property of the record. */ field: Extract<keyof Row, string> | (string & {}); header?: string; type?: FieldType; options?: FieldOptions; width?: number;
  /** Number format such as `#,##0.00`. */ format?: string; /** Calculated column, e.g. `[@Price]*[@Qty]`. Its result is written to `field`. */ formula?: string;
  /** Validate a value; return a message to reject the edit. */ validate?: (value: unknown, row: Row) => string | null | undefined;
  readOnly?: boolean;
}
export interface RowsChange<Row extends object = any> { label: string; added: Row[]; updated: Row[]; removed: Row[] }
interface Props { rows?: readonly any[]; columns?: readonly Column[]; onRowsChange?: (rows: any[], change: RowsChange) => void | false | Promise<void>; getRowId?: (row: any) => string | number }
export interface RowBinding { sync(): void; /** Columns a copy of a record leaves empty: its id and what can't be edited. */ unique(): string[]; home(c: Controller): void; dispose(): void }

const ZONE = /Z|[+-]\d\d:?\d\d$/;
const toCell = (v: unknown, t?: FieldType): Scalar => {
  if (v === null || v === undefined) return t === 'checkbox' ? false : null; if (typeof v === 'bigint') return Number.isSafeInteger(Number(v)) ? Number(v) : String(v); if (v instanceof Date) return dateToSerial(v); if (Array.isArray(v)) return v.length ? v.map((x) => (x && typeof x === 'object' ? (x as any).name ?? JSON.stringify(x) : String(x))).join(', ') : null;
  if (t === 'date' && typeof v === 'string') { const m = /^(\d{4})-(\d\d)-(\d\d)/.exec(v); if (m) return dateToSerial(new Date(+m[1], +m[2] - 1, +m[3])); } // the day as written, whatever the time zone
  if (t === 'datetime' && typeof v === 'string') { const m = /^(\d{4})-(\d\d)-(\d\d)(?:[T ](\d\d):(\d\d)(?::(\d\d))?)?/.exec(v); if (m) return dateToSerial(ZONE.test(v.slice(16)) ? new Date(v) : new Date(+m[1], +m[2] - 1, +m[3], +(m[4] ?? 0), +(m[5] ?? 0), +(m[6] ?? 0))); }
  return typeof v === 'object' ? JSON.stringify(v) : (v as Scalar);
};
const p2 = (n: number) => String(n).padStart(2, '0');
/** Back to the shape the record had: dates stay Date or ISO text, lists stay arrays. */
const fromCell = (v: Scalar, files: Attachment[] | undefined, old: unknown, t?: FieldType): unknown => {
  if (t === 'attachment') return files ?? []; if (t === 'multiSelect' || Array.isArray(old)) return splitMulti(v); if (v !== null && typeof v === 'object') return String((v as any).code ?? v); if (t === 'checkbox') return v === true;
  if (typeof old === 'bigint' && (typeof v === 'number' ? Number.isSafeInteger(v) : typeof v === 'string' && /^-?\d+$/.test(v))) return BigInt(v as number | string);
  if (typeof v === 'number' && (t === 'date' || t === 'datetime' || old instanceof Date)) { const d = serialToDate(v); if (old instanceof Date) return d; const day = `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}`; if (t === 'datetime' && typeof old === 'string' && ZONE.test(old.slice(16))) return d.toISOString(); return t === 'date' ? day + (typeof old === 'string' ? old.slice(10) : '') : `${day}T${p2(d.getHours())}:${p2(d.getMinutes())}:${p2(d.getSeconds())}`; }
  return v;
};

/** Keep a table and an array of records in step. The table is the editing surface; the array is the source on the way in. */
export function bindRows(wb: Workbook, props: () => Props): RowBinding {
  const sheet: Sheet = wb.sheets[0]; let id = sheet.meta.tables.find((t) => t.ref.r1 === 0 && t.ref.c1 === 0)?.id ?? '', order: any[] = [], emitted: readonly any[] | null = null, busy = false, cols: readonly Column[] = [], sig = '', top = 1; const gone: { sig: string; rec: any }[][] = [];
  const table = (): (Table & { sheet: Sheet }) | null => { for (const s of wb.sheets) { const t = s.meta.tables.find((x) => x.id === id); if (t) return { ...t, sheet: s }; } return null; };
  const readRow = (t: Table & { sheet: Sheet }, r: number, base: any): any => { const o: any = { ...base }; cols.forEach((c) => { const i = t.columns.findIndex((x) => x.id === key.get(c.field)); if (i < 0) return; const cell = t.sheet.cell(r, t.ref.c1 + i), v = cell?.v ?? null, old = base?.[c.field]; if (base && c.type !== 'attachment' && toCell(old, c.type) === v) return; if (base && c.type === 'attachment' && (cell?.x?.files ?? []) === (old ?? [])) return; const n = fromCell(v, cell?.x?.files, old, c.type); if (base && n === null && old === undefined) return; o[c.field] = n; }); return o; };
  const key = new Map<string, string>(); let track: any[] = []; // record behind each data row
  const cellOf = (c: Column, row: any): { v: Scalar; files?: Attachment[] } => { const files = c.type === 'attachment' ? ((row[c.field] as Attachment[] | undefined) ?? []) : undefined; return { v: files ? (files.length ? files.map((f) => f.name).join(', ') : null) : toCell(row[c.field], c.type), files: files?.length ? files : undefined }; };
  /** Take over new values for the same records, cell by cell, so that history and formatting stay. False when records were added, removed or moved. */
  const update = (rows: readonly any[]): boolean => {
    const t = table(), gid = props().getRowId; if (!t || rows.length !== order.length || (gid && rows.some((r, i) => r !== order[i] && String(gid(r)) !== String(gid(order[i])) && !numbered(rows, r, order[i])))) return false; const pos = new Map(track.map((r, i) => [r, i])), d = dataRange(t), at = cols.map((c) => t.columns.findIndex((x) => x.id === key.get(c.field))); if (at.some((k) => k < 0) || order.some((r) => !pos.has(r))) return false;
    const put = (l: number[]) => wb.capture(() => l.forEach((i) => { const row = rows[i]; if (row === order[i]) return; const r = d.r1 + pos.get(order[i])!; cols.forEach((c, k) => { if (c.formula) return; const n = cellOf(c, row), x = t.sheet.cell(r, d.c1 + at[k]); if ((x?.v ?? null) === n.v && (n.files === x?.x?.files || JSON.stringify(n.files) === JSON.stringify(x?.x?.files)) && !x?.f) return; const e = { ...x?.x, files: n.files }; if (!n.files) delete e.files; wb.putCell(t.sheet, r, d.c1 + at[k], { v: n.v, s: x?.s ?? 0, x: Object.keys(e).length ? e : undefined }); }); }));
    // the id a new record got from the host belongs to the step that added it: both are undone together
    const ops: Op[] = [], rest: number[] = []; rows.forEach((r, i) => {
      if (r === order[i]) return; const h = gid && String(gid(r)) !== String(gid(order[i])) ? born.get(order[i]) : undefined, k = h ? wb.undoStack.indexOf(h) : -1; if (!h || k < 0 || wb.undoStack.slice(k).some((x) => x.undoWith || x.ops.some((o) => o.t !== 'cells' && o.t !== 'meta' && o.t !== 'dims' && (x !== h || o.t !== 'splice')))) { rest.push(i); return; }
      const l = put([i]); h.ops.push(...l); ops.push(...l);
    }); if (rest.length) ops.push(...put(rest)); rows.forEach((r, i) => heir(order[i], r));
    const p = order.map((r) => pos.get(r)!); rows.forEach((r, i) => { track[p[i]] = r; }); order = [...rows]; if (ops.length) wb.announce(ops, 'Update', 'remote'); return true;
  };
  /** The host gave a new record its id: same place, an id nobody had, and otherwise the same record. */
  const numbered = (rows: readonly any[], r: any, old: any) => { const gid = props().getRowId!, a = gid(old), b = String(gid(r)); return !order.some((x) => String(gid(x)) === b) && !rows.some((x) => String(gid(x)) === String(a)) && (a === null || a === undefined || (a as unknown) === '' || cols.every((c) => c.formula || String(old[c.field]) === String(a) || toCell(old[c.field], c.type) === toCell(r[c.field], c.type))); };
  const born = new WeakMap<object, HistoryEntry>(), heir = (old: any, now: any) => { const h = old && typeof old === 'object' ? born.get(old) : undefined; if (h && now !== old) born.set(now, h); };
  /** The same records in another order, such as a list the host keeps sorted: they change places as in a sort, and earlier steps follow them. */
  const reorder = (rows: readonly any[]): boolean => {
    const t = table(), gid = props().getRowId, s = t?.sheet; if (!t || !s || rows.length !== order.length || rows.length < 2 || track.length !== order.length || track.some((r) => r === undefined)) return false;
    const d = dataRange(t), ix = new Map<unknown, number>(track.map((r, i) => [gid ? String(gid(r)) : r, i])), from = rows.map((r) => ix.get(gid ? String(gid(r)) : r) ?? -1); if (d.r2 - d.r1 + 1 !== rows.length || new Set(from).size !== rows.length || from.includes(-1) || from.every((v, i) => v === i) || s.meta.merges.some((m) => m.r1 <= d.r2 && m.r2 >= d.r1)) return false;
    const to: number[] = []; from.forEach((v, i) => { to[v] = i; });
    const ops = wb.capture(() => { const was = from.map((v) => Array.from({ length: d.c2 - d.c1 + 1 }, (_, k) => s.cell(d.r1 + v, d.c1 + k))); was.forEach((l, i) => { if (from[i] !== i) l.forEach((x, k) => { const o = s.cell(d.r1 + i, d.c1 + k); if (x || o) wb.putCell(s, d.r1 + i, d.c1 + k, x && { v: x.f ? null : x.v, f: x.f, s: x.s, x: x.x }); }); }); });
    for (const l of [wb.undoStack, wb.redoStack]) for (let i = l.length - 1; i >= 0; i--) {
      const h = l[i]; if (h.undoWith || h.redoWith || h.ops.some((o) => o.t === 'meta' ? o.sheet === s.id && (/^(cf|dv|merges|filter|sparklines|pivots)$/.test(o.k) || (o.k === 'tables' && JSON.stringify(o.a?.map((x: Table) => x.ref)) !== JSON.stringify(o.b?.map((x: Table) => x.ref)))) : o.t !== 'cells' && !(o.t === 'dims' && o.axis === 'col'))) { l.splice(0, i + 1); break; } // rows came or went here: older steps no longer fit
      h.ops = h.ops.map((o) => (o.t !== 'cells' || o.sheet !== s.id ? o : { ...o, sorted: undefined, ch: o.ch.map((x) => (x[0] >= d.r1 && x[0] <= d.r2 && x[1] >= d.c1 && x[1] <= d.c2 ? [d.r1 + to[x[0] - d.r1], x[1], x[2], x[3]] : x)) }));
    }
    track = from.map((v) => track[v]); order = [...track]; wb.announce(ops, 'Update', 'remote'); return update(rows);
  };
  const lineOf = (c: Column, row: any, r: number, col: number, was?: Cell) => { const nf = c.format, s = was?.s ?? (nf ? wb.styles.intern({ nf }) : 0); if (c.formula) return { v: null, s, f: wb.compile(c.formula.replace(/^=/, ''), r, col), x: was?.x }; const { v, files } = cellOf(c, row), x = { ...was?.x, files }; if (!files) delete x.files; return v === null && !s && !Object.keys(x).length ? undefined : { v, s, x: Object.keys(x).length ? x : undefined }; };
  /** Records were added, removed or moved: insert and delete rows, so that formats, comments, open editors and undo stay with their records. False when rebuilding is simpler. */
  const splice = (rows: readonly any[]): boolean => {
    const t = table(), gid = props().getRowId, s = t?.sheet; if (!t || !s || !rows.length || !order.length || t.columns.length !== cols.length) return false; const d = dataRange(t), at = cols.map((c) => t.columns.findIndex((x) => x.id === key.get(c.field))); if (at.some((k) => k < 0)) return false;
    for (let r = d.r1; r < s.rows.length; r++) if (s.rows[r]?.some((x, c) => x && (x.v !== null || x.f) && (c < d.c1 || c > d.c2))) return false; // something stands beside the records: it must not move
    const ids = gid ? new Map(track.flatMap((r, i) => (r === undefined ? [] : [[String(gid(r)), i] as const]))) : new Map(), same = new Map(track.map((r, i) => [r, i])), from = rows.map((r) => (gid ? ids.get(String(gid(r))) : same.get(r)) ?? -1); if (new Set(from.filter((i) => i >= 0)).size !== from.filter((i) => i >= 0).length) return false;
    // the longest run of records that keep their order stays; the others are taken out and put back
    const tails: number[] = [], prev = new Array<number>(rows.length).fill(-1); from.forEach((v, i) => { if (v < 0) return; let lo = 0, hi = tails.length; while (lo < hi) { const m = (lo + hi) >> 1; if (from[tails[m]] < v) lo = m + 1; else hi = m; } prev[i] = lo ? tails[lo - 1] : -1; tails[lo] = i; });
    const stay = new Set<number>(); for (let i = tails.length ? tails[tails.length - 1] : -1; i >= 0; i = prev[i]) stay.add(i); if (!stay.size) return false;
    const keep = new Set([...stay].map((i) => from[i])), known = new Set(from), out: number[] = []; track.forEach((r, i) => { if (!keep.has(i) && (r !== undefined || known.has(i))) out.push(i); }); // rows being filled in by the user stay
    const drop = new Set(out); let runs = 0; out.forEach((v, i) => { if (out[i - 1] !== v - 1) runs++; });
    const adds: { before: number; list: number[] }[] = []; { let list: number[] = []; const old = [...stay].sort((a, b) => a - b); let q = 0; for (let i = 0; i <= rows.length; i++) if (i === rows.length || stay.has(i)) { if (list.length) adds.push({ before: i === rows.length ? -1 : from[old[q]], list }); list = []; q++; } else list.push(i); }
    if (runs + adds.length > 60) return false; const cells = new Map(from.flatMap((v, i) => (v >= 0 && !stay.has(i) ? [[i, at.map((k) => s.cell(d.r1 + v, d.c1 + k))]] : []))), next: any[] = track.slice(), mark = next.map((_, i) => i), l: Splice[] = [];
    const put = (a: number, n: number) => { l.push([s.id, 'row', a, n]); wb.spliceAxis(s, 'row', a, n); };
    const ops = wb.capture(() => {
      for (const { before, list } of adds) { let i = before < 0 ? mark.length : mark.indexOf(before); if (before < 0) while (i > 0 && next[i - 1] === undefined && mark[i - 1] >= 0) i--; const r = d.r1 + i, end = r > getRef().r2; put(r, list.length); if (end) { const ref = { ...getRef(), r2: getRef().r2 + list.length }; updateTable(s, id, { ref, filter: tableNow().filter && { ...tableNow().filter!, ref } }); }
        list.forEach((n, q) => cols.forEach((c, k) => { const y = lineOf(c, rows[n], r + q, d.c1 + at[k], cells.get(n)?.[k]); if (y) wb.putCell(s, r + q, d.c1 + at[k], y); })); next.splice(i, 0, ...list.map((n) => rows[n])); mark.splice(i, 0, ...list.map(() => -1)); }
      for (let e = mark.length - 1; e >= 0; e--) { if (!drop.has(mark[e])) continue; let a = e; while (a > 0 && drop.has(mark[a - 1])) a--; const n = e - a + 1; put(d.r1 + a, -n); next.splice(a, n); mark.splice(a, n); e = a; }
    });
    rebaseHistory(wb, l); tidy(); track = next; order = track.filter((r) => r !== undefined); top = dataRange(table()!).r1; wb.announce(ops, 'Update', 'remote');
    return order.length === rows.length && update(rows);
  };
  /** What calculated columns showed for records that came without them. It is no change by the user. */
  const first = new WeakMap<object, Record<string, unknown>>(), prime = () => { const l = cols.filter((c) => c.formula), t = l.length ? table() : null; if (!t) return; const d = dataRange(t), at = l.map((c) => t.columns.findIndex((x) => x.id === key.get(c.field))); track.forEach((r, i) => { if (!r || typeof r !== 'object' || first.has(r)) return; let o: Record<string, unknown> | undefined; l.forEach((c, k) => { if (r[c.field] === undefined && at[k] >= 0) { const x = t.sheet.cell(d.r1 + i, d.c1 + at[k]); (o ??= {})[c.field] = fromCell(x?.v ?? null, x?.x?.files, undefined, c.type); } }); if (o) first.set(r, o); }); };
  /** Undoing a new record takes its row away again, also when other records came below it since and the table no longer ends there. */
  const tidy = () => { for (const h of wb.undoStack) {
    const run = h.undoWith; if (!run || h.ops.some((o) => o.t === 'splice') || !h.ops.some((o) => o.t === 'meta' && o.k === 'tables' && o.b?.find((x: Table) => x.id === id)?.ref.r2 > (o.a?.find((x: Table) => x.id === id)?.ref.r2 ?? Infinity))) continue;
    h.undoWith = () => { run(); const t = table(); if (!t) return; const s = t.sheet; for (let i = track.length - 1; i >= 0; i--) { const d = dataRange(t), r = d.r1 + i; if (track[i] === undefined || born.get(track[i]) !== h || getRef().r2 - getRef().r1 < 2 || s.rows[r]?.some((x, c) => x && (c < d.c1 || c > d.c2 ? x.v !== null || x.f : x.v !== null && x.v !== false && !x.f))) continue; wb.spliceAxis(s, 'row', r, -1); } };
  } };
  const tableNow = () => table()!, getRef = () => tableNow().ref;
  const write = (rows: readonly any[]) => {
    const was = new Map<unknown, (Cell | undefined)[]>(), gid = props().getRowId, idOf = (r: any) => (gid ? String(gid(r)) : r); { const t = table(); if (t) { const d = dataRange(t); track.forEach((r, i) => { if (r !== undefined) was.set(idOf(r), cols.map((c) => { const k = t.columns.findIndex((x) => x.id === key.get(c.field)); return k < 0 ? undefined : t.sheet.cell(d.r1 + i, d.c1 + k); })); }); } }
    const old = table(), more = old ? Math.max(1, rows.length) - (old.ref.r2 - old.ref.r1) : 0; if (old && more > 0 && old.sheet.usedRange() && old.sheet.usedRange()!.r2 > old.ref.r2) wb.capture(() => wb.spliceAxis(old.sheet, 'row', old.ref.r2 + 1, more)); // push down what is below the table
    wb.load(() => {
      if (old) { const g = old.ref; wb.setMeta(old.sheet, 'tables', old.sheet.meta.tables.filter((t) => t.id !== id)); for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) if (old.sheet.cell(r, c)) wb.putCell(old.sheet, r, c, undefined); }
      const head = names(cols), n = Math.max(1, rows.length), ref: Range = { r1: 0, c1: 0, r2: n, c2: cols.length - 1 }; head.forEach((h, c) => wb.putCell(sheet, 0, c, { v: h, s: 0 }));
      rows.forEach((row, i) => { const l = was.get(idOf(row)); cols.forEach((c, k) => { if (c.formula) return; const y = lineOf(c, row, i + 1, k, l?.[k]); if (y) wb.putCell(sheet, i + 1, k, y); }); });
      cols.forEach((c, k) => { if (c.width) wb.putDim(sheet, 'col', k, { size: c.width }); });
      const t = createTable(sheet, ref, { header: true, fields: Object.fromEntries(cols.map((c, k) => [head[k], c.type ? { type: c.type, options: c.options } : null]).filter((x) => x[1])) as any }); { // the table and its fields keep their identity, so open views and view settings stay valid
        const nid = old?.id ?? t.id; wb.setMeta(sheet, 'tables', sheet.meta.tables.map((x) => (x.id === t.id ? { ...x, id: nid, columns: x.columns.map((q, k) => ({ ...q, id: (old && key.get(cols[k].field)) || q.id })) } : x))); id = nid;
      } const now = sheet.meta.tables.find((x) => x.id === id)!; now.columns.forEach((x, k) => key.set(cols[k].field, x.id));
      cols.forEach((c, k) => { if (!c.formula) return; for (let r = 1; r <= n; r++) { const w = rows[r - 1] === undefined ? undefined : was.get(idOf(rows[r - 1]))?.[k]; wb.putCell(sheet, r, k, { v: null, s: w?.s ?? (c.format ? wb.styles.intern({ nf: c.format }) : 0), x: w?.x, f: wb.compile(c.formula.replace(/^=/, ''), r, k) }); } });
      if (cols.some((c) => c.formula)) updateTable(sheet, id, { columns: now.columns.map((x, k) => (cols[k].formula ? { ...x, formula: cols[k].formula!.replace(/^=/, '') } : x)) });
      if (old) { const v = sheet.meta.tables.find((x) => x.id === id)!; updateTable(sheet, id, { views: old.views, style: old.style, name: old.name }); } if (!sheet.meta.freeze.r) wb.setMeta(sheet, 'freeze', { r: 1, c: 0 });
    }); wb.undoStack.length = 0; wb.redoStack.length = 0; order = [...rows]; track = [...rows]; top = 1; gone.length = 0; wb.recalc();
  };
  const refused: (() => void)[] = []; // several edits at once are taken back from the last to the first
  const names = (l: readonly Column[]) => { const seen = new Set<string>(); return l.map((c) => { let n = c.header ?? c.field; for (let i = 2; seen.has(n.toLowerCase()); i++) n = `${c.header ?? c.field} ${i}`; seen.add(n.toLowerCase()); return n; }); };
  const off = wb.on('change', (e) => {
    if (busy || e.source === 'load') return; const p = props(), t = table(); if (!t) return; const d = dataRange(t), was = track.slice(), changed = new Set<number>(); let rows = new Set<number>(), moved = false;
    // follow inserted and deleted rows, also those above the table
    for (const op of e.ops) {
      if (op.t === 'splice' && op.sheet === t.sheet.id && op.axis === 'row') {
        const at = op.at, k = Math.abs(op.n); moved = true; rows = new Set([...rows].flatMap((r) => (op.n > 0 ? [r >= at ? r + k : r] : r < at ? [r] : r >= at + k ? [r - k] : [])));
        if (op.n > 0) { if (at < top) top += k; else if (at - top <= track.length) track.splice(at - top, 0, ...Array<undefined>(Math.min(k, 1e5)).fill(undefined)); } else { const above = Math.max(0, Math.min(k, top - at)); track.splice(Math.max(0, at - top), k - above); top -= above; }
      } else if (op.t === 'cells' && op.sheet === t.sheet.id) for (const [r] of op.ch) rows.add(r); else if (op.t === 'meta' && op.k === 'tables') moved = true;
    }
    for (const r of rows) changed.add(r - d.r1); top = d.r1; const n = d.r2 - d.r1 + 1, before = order, had = new Set(before), back = e.source === 'undo' || e.source === 'redo', gid = p.getRowId;
    const at = cols.map((c) => t.columns.findIndex((x) => x.id === key.get(c.field))), blank = (r: number) => t.columns.every((_, i) => { const x = t.sheet.cell(r, t.ref.c1 + i); return !x || x.v === null || x.v === false || x.f; });
    // sorting and dragging move whole records: when the changed rows hold the same records as before in another order, each record keeps its identity
    const sigOf = (get: (c: Column, k: number) => unknown) => JSON.stringify(cols.map((c, k) => (c.formula ? 0 : get(c, k)))), sigRec = (r: any) => sigOf((c) => toCell(r[c.field], c.type)), sigRow = (i: number) => sigOf((_, k) => (at[k] < 0 ? null : t.sheet.value(d.r1 + i, t.ref.c1 + at[k])));
    const base: any[] = track.slice(0, n); while (base.length < n) base.push(undefined);
    if (changed.size > 1) {
      const pool = new Map<string, any[]>(), l = [...changed].filter((i) => i >= 0 && i < n).sort((a, b) => a - b); track.forEach((r, i) => { if (r !== undefined && (changed.has(i) || i >= n)) { const k = sigRec(r), q = pool.get(k); if (q) q.push(r); else pool.set(k, [r]); } });
      const hit = l.map((i) => { const q = pool.get(sigRow(i)); if (!q?.length) return undefined; const own = q.indexOf(track[i]); return q.splice(Math.max(0, own), 1)[0]; }); if (hit.filter((x, k) => x === undefined && !blank(d.r1 + l[k])).length <= Math.max(0, n - track.filter((x) => x !== undefined).length)) l.forEach((i, k) => { base[i] = hit[k]; });
    }
    // rows that undo brings back get their old record, with the fields that have no column
    if (back) for (let i = 0; i < n; i++) if (base[i] === undefined && !blank(d.r1 + i)) { const k = sigRow(i); for (let q = gone.length - 1; q >= 0 && base[i] === undefined; q--) { const m = gone[q].findIndex((x) => x.sig === k); if (m >= 0) base[i] = gone[q].splice(m, 1)[0].rec; } }
    const ids = gid ? new Map(before.map((r) => [String(gid(r)), r])) : null, next: any[] = [], added: any[] = [], updated: any[] = [], kept = new Set<any>(), taken = new Set(base.filter((x) => x !== undefined)); track = [];
    for (let i = 0; i < n; i++) {
      let b = base[i]; if (b !== undefined && !moved && !changed.has(i) && !cols.some((c) => c.formula)) { next.push(b); kept.add(b); track.push(b); continue; }
      if (b !== undefined && n === 1 && blank(d.r1 + i) && /^Delete (Rows|Records?)$/.test(e.label)) { track.push(undefined); continue; } // the last record: its empty row stays
      if (b === undefined) { if (blank(d.r1 + i)) { track.push(undefined); continue; } const now = readRow(t, d.r1 + i, undefined), k = gid?.(now), o = k === undefined || k === null ? undefined : ids?.get(String(k)); if (o && !taken.has(o)) { b = o; taken.add(o); } else { added.push(now); if (e.source === 'user') { const h = wb.undoStack[wb.undoStack.length - 1]; if (h) born.set(now, h); } next.push(now); track.push(now); continue; } }
      const fin = readRow(t, d.r1 + i, b), own = first.get(b), same = Object.keys(fin).every((k) => fin[k] === b[k] || (own !== undefined && k in own && own[k] === fin[k]) || (Array.isArray(fin[k]) && JSON.stringify(fin[k]) === JSON.stringify(b[k]))), row = same ? b : fin; heir(b, row); kept.add(b); if (!had.has(b)) added.push(row); else if (!same) updated.push(row); track.push(row); next.push(row);
    }
    const removed = before.filter((r) => !kept.has(r)); if (!added.length && !updated.length && !removed.length && next.length === before.length && next.every((r, i) => r === before[i])) return;
    if (removed.length) { gone.push(removed.map((rec) => ({ sig: sigRec(rec), rec }))); if (gone.length > 200) gone.shift(); }
    order = next; emitted = next; const entry = wb.undoStack[wb.undoStack.length - 1];
    if ((p.onRowsChange?.(next, { label: e.label, added, updated, removed }) as unknown) === false) { refused.push(() => { // put the records back
      if (order !== next) return; busy = true; try { if (e.source === 'user' && wb.undoStack[wb.undoStack.length - 1] === entry) { wb.undo(); wb.redoStack.pop(); top = dataRange(table()!).r1; order = before; track = was; } else if (!update(before) && !reorder(before) && !splice(before)) write(before); emitted = props().rows ?? before; } finally { busy = false; }
    }); if (refused.length === 1) queueMicrotask(() => { for (const f of refused.splice(0).reverse()) f(); }); }
  });
  /** Read-only columns and `validate`: values may move with their record, but not change. */
  const check = (ops: readonly any[]) => {
    if (!cols.some((c) => c.readOnly || c.validate)) return; const t = table(); if (!t) return; const d = dataRange(t), touched = new Map<number, { r: number; was: Scalar; now: Scalar }[]>();
    if (ops.some((o) => o.t === 'splice' && o.sheet === t.sheet.id)) return; // whole rows moved, nothing typed
    for (const o of ops) if (o.t === 'cells' && o.sheet === t.sheet.id) for (const [r, c, a, b] of o.ch) { if (r < d.r1 || r > d.r2 || c < d.c1 || c > d.c2) continue; const l = touched.get(c) ?? []; touched.set(c, l); const e = l.find((x) => x.r === r); if (e) e.now = b?.v ?? null; else l.push({ r, was: a?.v ?? null, now: b?.v ?? null }); }
    const blank = (r: number) => t.columns.every((_, i) => { const v = t.sheet.cell(r, d.c1 + i); return !v || v.f || v.v === null || v.v === false; });
    cols.forEach((c) => {
      if (!c.readOnly && !c.validate) return; const k = d.c1 + t.columns.findIndex((x) => x.id === key.get(c.field)), l = touched.get(k)?.filter((x) => x.was !== x.now); if (!l?.length) return; const pool = l.map((x) => x.was), left = [...pool];
      for (const x of l) {
        const i = left.indexOf(x.now), moved = i >= 0 && x.now !== null; if (moved) left.splice(i, 1);
        if (c.readOnly && !moved && !(x.now === null && (blank(x.r) || l.some((y) => y.now === x.was)))) throw new EditError(`"${c.header ?? c.field}" can't be edited.`);
        if (c.validate && !moved && !(x.now === null && blank(x.r))) { const base = track[x.r - d.r1], files = t.sheet.cell(x.r, k)?.x?.files, m = c.validate(fromCell(x.now, files, base?.[c.field], c.type), readRow(t, x.r, base)); if (m) throw new EditError(m); }
      }
    });
  };
  wb.checks.add(check);
  const api: RowBinding = {
    sync() {
      const p = props(); if (!p.rows && !p.columns) return; const rows = p.rows ?? [], c = p.columns ?? guess(rows), k = JSON.stringify(c.map((x) => ({ ...x, validate: undefined })));
      const same = k === sig; cols = c; sig = k; if (same && rows === emitted) return;
      emitted = rows; if (same && (rows === order || (rows.length === order.length && rows.every((r, i) => r === order[i])))) return; busy = true; try { if (!same || !(update(rows) || reorder(rows) || splice(rows))) write(rows); wb.recalc(); prime(); } finally { busy = false; }
    }, unique() { const gid = props().getRowId, r = track.find((x) => x !== undefined), id = gid && r !== undefined ? String(gid(r)) : null; const own = id === null ? [] : cols.filter((c) => String(r[c.field]) === id && track.every((x) => x === undefined || String(gid!(x)) === String(x[c.field]))), one = own.find((c) => /id$/i.test(c.field)) ?? own[0]; return cols.filter((c) => c.readOnly || c === one).map((c) => key.get(c.field)!); }, home(c) { c.uniqueColumns = () => api.unique(); c.sheet = sheet; c.ui = { ...c.ui, tab: 'Home' }; }, dispose() { off(); wb.checks.delete(check); },
  }; api.sync(); return api;
}
/** Columns from the keys of the first records. */
function guess(rows: readonly any[]): Column[] {
  const keys = new Set<string>(); for (const r of rows.slice(0, 50)) for (const k of Object.keys(r)) keys.add(k);
  return [...keys].map((field) => { const v = rows.map((r) => r[field]).find((x) => x !== null && x !== undefined), type: FieldType | undefined = typeof v === 'boolean' ? 'checkbox' : v instanceof Date || (typeof v === 'string' && /^\d{4}-\d\d-\d\d$/.test(v)) ? 'date' : Array.isArray(v) && typeof v[0] === 'string' ? 'multiSelect' : undefined; return { field, header: field.replace(/([a-z\d])([A-Z])/g, '$1 $2').replace(/[_-]+/g, ' ').replace(/^./, (x) => x.toUpperCase()), type }; });
}
