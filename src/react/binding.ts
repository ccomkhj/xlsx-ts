import type { Range } from '../core/address.js';
import { dateToSerial, serialToDate } from '../core/dates.js';
import { splitMulti } from '../core/fields.js';
import type { Attachment, FieldOptions, FieldType, Table } from '../core/model.js';
import type { Scalar } from '../core/formula/values.js';
import type { Sheet } from '../core/sheet.js';
import { EditError } from '../core/edit.js';
import { createTable, dataRange, updateTable } from '../core/tables.js';
import type { Workbook } from '../core/workbook.js';
import type { Controller } from './controller.js';

export interface Column<Row extends object = any> {
  /** Property of the record. */ field: Extract<keyof Row, string> | (string & {}); header?: string; type?: FieldType; options?: FieldOptions; width?: number;
  /** Number format such as `#,##0.00`. */ format?: string; /** Calculated column, e.g. `[@Price]*[@Qty]`. Its result is written to `field`. */ formula?: string;
  /** Validate a value; return a message to reject the edit. */ validate?: (value: unknown, row: Row) => string | null | undefined;
  readOnly?: boolean;
}
export interface RowsChange<Row extends object = any> { label: string; added: Row[]; updated: Row[]; removed: Row[] }
interface Props { rows?: readonly any[]; columns?: readonly Column[]; onRowsChange?: (rows: any[], change: RowsChange) => void | false; getRowId?: (row: any) => string | number }
export interface RowBinding { sync(): void; home(c: Controller): void; dispose(): void }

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
    const t = table(), gid = props().getRowId; if (!t || rows.length !== order.length || (gid && rows.some((r, i) => r !== order[i] && String(gid(r)) !== String(gid(order[i]))))) return false; const pos = new Map(track.map((r, i) => [r, i])), d = dataRange(t), at = cols.map((c) => t.columns.findIndex((x) => x.id === key.get(c.field))); if (at.some((k) => k < 0) || order.some((r) => !pos.has(r))) return false;
    const ops = wb.capture(() => rows.forEach((row, i) => { if (row === order[i]) return; const r = d.r1 + pos.get(order[i])!; cols.forEach((c, k) => { if (c.formula) return; const n = cellOf(c, row), x = t.sheet.cell(r, d.c1 + at[k]); if ((x?.v ?? null) === n.v && (n.files === x?.x?.files || JSON.stringify(n.files) === JSON.stringify(x?.x?.files)) && !x?.f) return; const e = { ...x?.x, files: n.files }; if (!n.files) delete e.files; wb.putCell(t.sheet, r, d.c1 + at[k], { v: n.v, s: x?.s ?? 0, x: Object.keys(e).length ? e : undefined }); }); }));
    const p = order.map((r) => pos.get(r)!); rows.forEach((r, i) => { track[p[i]] = r; }); order = [...rows]; if (ops.length) wb.announce(ops, 'Update', 'remote'); return true;
  };
  const write = (rows: readonly any[]) => {
    const old = table(), more = old ? Math.max(1, rows.length) - (old.ref.r2 - old.ref.r1) : 0; if (old && more > 0 && old.sheet.usedRange() && old.sheet.usedRange()!.r2 > old.ref.r2) wb.capture(() => wb.spliceAxis(old.sheet, 'row', old.ref.r2 + 1, more)); // push down what is below the table
    wb.load(() => {
      if (old) { const g = old.ref; wb.setMeta(old.sheet, 'tables', old.sheet.meta.tables.filter((t) => t.id !== id)); for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) if (old.sheet.cell(r, c)) wb.putCell(old.sheet, r, c, undefined); }
      const head = names(cols), n = Math.max(1, rows.length), ref: Range = { r1: 0, c1: 0, r2: n, c2: cols.length - 1 }; head.forEach((h, c) => wb.putCell(sheet, 0, c, { v: h, s: 0 }));
      rows.forEach((row, i) => cols.forEach((c, k) => { if (c.formula) return; const { v, files } = cellOf(c, row), nf = c.format; if (v !== null || nf || files) wb.putCell(sheet, i + 1, k, { v, s: nf ? wb.styles.intern({ nf }) : 0, x: files ? { files } : undefined }); }));
      cols.forEach((c, k) => { if (c.width) wb.putDim(sheet, 'col', k, { size: c.width }); });
      const t = createTable(sheet, ref, { header: true, fields: Object.fromEntries(cols.map((c, k) => [head[k], c.type ? { type: c.type, options: c.options } : null]).filter((x) => x[1])) as any }); { // the table and its fields keep their identity, so open views and view settings stay valid
        const nid = old?.id ?? t.id; wb.setMeta(sheet, 'tables', sheet.meta.tables.map((x) => (x.id === t.id ? { ...x, id: nid, columns: x.columns.map((q, k) => ({ ...q, id: (old && key.get(cols[k].field)) || q.id })) } : x))); id = nid;
      } const now = sheet.meta.tables.find((x) => x.id === id)!; now.columns.forEach((x, k) => key.set(cols[k].field, x.id));
      cols.forEach((c, k) => { if (!c.formula) return; for (let r = 1; r <= n; r++) wb.putCell(sheet, r, k, { v: null, s: c.format ? wb.styles.intern({ nf: c.format }) : 0, f: wb.compile(c.formula.replace(/^=/, ''), r, k) }); });
      if (cols.some((c) => c.formula)) updateTable(sheet, id, { columns: now.columns.map((x, k) => (cols[k].formula ? { ...x, formula: cols[k].formula!.replace(/^=/, '') } : x)) });
      if (old) { const v = sheet.meta.tables.find((x) => x.id === id)!; updateTable(sheet, id, { views: old.views, style: old.style, name: old.name }); } if (!sheet.meta.freeze.r) wb.setMeta(sheet, 'freeze', { r: 1, c: 0 });
    }); wb.undoStack.length = 0; wb.redoStack.length = 0; order = [...rows]; track = [...rows]; top = 1; gone.length = 0; wb.recalc();
  };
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
      if (b === undefined) { if (blank(d.r1 + i)) { track.push(undefined); continue; } const now = readRow(t, d.r1 + i, undefined), k = gid?.(now), o = k === undefined || k === null ? undefined : ids?.get(String(k)); if (o && !taken.has(o)) { b = o; taken.add(o); } else { added.push(now); next.push(now); track.push(now); continue; } }
      const fin = readRow(t, d.r1 + i, b), same = Object.keys(fin).every((k) => fin[k] === b[k] || (Array.isArray(fin[k]) && JSON.stringify(fin[k]) === JSON.stringify(b[k]))), row = same ? b : fin; kept.add(b); if (!had.has(b)) added.push(row); else if (!same) updated.push(row); track.push(row); next.push(row);
    }
    const removed = before.filter((r) => !kept.has(r)); if (!added.length && !updated.length && !removed.length && next.length === before.length && next.every((r, i) => r === before[i])) return;
    if (removed.length) { gone.push(removed.map((rec) => ({ sig: sigRec(rec), rec }))); if (gone.length > 200) gone.shift(); }
    order = next; emitted = next; const entry = wb.undoStack[wb.undoStack.length - 1];
    if ((p.onRowsChange?.(next, { label: e.label, added, updated, removed }) as unknown) === false) queueMicrotask(() => { // refused: put the records back
      if (order !== next) return; busy = true; try { if (e.source === 'user' && wb.undoStack[wb.undoStack.length - 1] === entry) { wb.undo(); wb.redoStack.pop(); top = dataRange(table()!).r1; order = before; track = was; } else if (!update(before)) write(before); emitted = props().rows ?? before; } finally { busy = false; }
    });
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
      emitted = rows; if (same && (rows === order || (rows.length === order.length && rows.every((r, i) => r === order[i])))) return; busy = true; try { if (!same || !update(rows)) write(rows); } finally { busy = false; }
    }, home(c) { c.sheet = sheet; c.ui = { ...c.ui, tab: 'Home' }; }, dispose() { off(); wb.checks.delete(check); },
  }; api.sync(); return api;
}
/** Columns from the keys of the first records. */
function guess(rows: readonly any[]): Column[] {
  const keys = new Set<string>(); for (const r of rows.slice(0, 50)) for (const k of Object.keys(r)) keys.add(k);
  return [...keys].map((field) => { const v = rows.map((r) => r[field]).find((x) => x !== null && x !== undefined), type: FieldType | undefined = typeof v === 'boolean' ? 'checkbox' : v instanceof Date || (typeof v === 'string' && /^\d{4}-\d\d-\d\d$/.test(v)) ? 'date' : Array.isArray(v) && typeof v[0] === 'string' ? 'multiSelect' : undefined; return { field, header: field.replace(/([a-z\d])([A-Z])/g, '$1 $2').replace(/[_-]+/g, ' ').replace(/^./, (x) => x.toUpperCase()), type }; });
}
