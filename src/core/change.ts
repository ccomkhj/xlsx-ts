import { MAX_COLS, MAX_ROWS, quoteSheet, shiftRange, type Axis, type Range } from './address.js';
import { CellError, errorFromCode, ERR, type ErrorCode } from './errors.js';
import { compile, type Formula } from './formula/formula.js';
import type { Cell, CellExtra, DimInfo, SheetMeta, Table, WorkbookMeta } from './model.js';
import { cleanExtra, cleanStyle, isChange, validSetting } from './shape.js';
import type { Sheet } from './sheet.js';
import type { Style } from './style.js';
import { applyFilter, isFilterActive } from './sortfilter.js';
import { dataRange, renameRefs } from './tables.js';
import { mendPivot } from './pivot.js';
import { invert, sortedTo, type HistoryEntry, type Op, type Sorted, type Workbook } from './workbook.js';

/** Insert (n > 0) or delete (n < 0) of rows or columns. */
export type Splice = [sheet: number, axis: Axis, at: number, n: number];
/** Anything that moves cells: later edits made without knowing of it are moved along. */
export type Shift = Splice | Sorted;
const isSort = (m: Shift): m is Sorted => !Array.isArray(m), cuts = (l: Shift[]) => l.filter((m): m is Splice => !isSort(m));
/** A name, table or table column that got another name. */
export interface Renamed { k: 'name' | 'table' | 'field'; from: string; to: string; /** Table of a column. */ table?: string }
type JV = string | number | boolean | null | { e: ErrorCode };
/** Changed parts of a cell; 0 removes the cell. */
type Part = 0 | { v?: JV; f?: string; cse?: { rows: number; cols: number }; /** Index into `styles`. */ s?: number; /** Changes to notes, comments, files... */ x?: Diff };
type Diff = { r: unknown } | /** A range before and after: only the sides that moved are taken over. `cut`: the rows and columns it gave up at its end. */ { g: [Range, Range]; cut?: (Range | null)[] } | { o: Record<string, Diff>; x?: string[] } | { l: [id: string, d: Diff][]; add?: any[]; del?: string[]; ord?: string[] };
type Step =
  | { t: 'splice'; s: Splice }
  | { t: 'sort'; s: Sorted }
  | { t: 'dims'; sheet: number; axis: Axis; ch: [number, DimInfo | null][] }
  | { t: 'meta'; sheet: number | null; k: string; d: Diff }
  | { t: 'add'; id: number; name: string; index: number }
  | { t: 'move'; id: number; to: number };
/** JSON form of an edit: what changed, without what was there before. It can be moved past other people's inserts and deletes. */
export interface Change { steps: Step[]; cells: [sheet: number, ch: [number, number, Part][]][]; del?: number[]; styles: Style[]; /** Lines inserted into a table: they belong to it even when its last line went at the same moment. */ into?: [sheet: number, table: string, axis: Axis, at: number, n: number][]; names?: Renamed[] }

/** `all`: references were rewritten in between, so the formula is sent even when it ends up as before. */
interface Touch { old?: Cell; now?: Cell; all?: boolean }
const same = (a: unknown, b: unknown) => a === b || JSON.stringify(a) === JSON.stringify(b);
const obj = (v: any): v is Record<string, any> => !!v && typeof v === 'object' && !Array.isArray(v);
/** Positions move as a unit. */
const atomic = (v: any) => obj(v) && ('r1' in v || 'dx' in v || ('r' in v && 'c' in v && !('id' in v)));
const listed = (v: any): v is { id: string }[] => Array.isArray(v) && v.every((x) => obj(x) && typeof x.id === 'string') && new Set(v.map((x) => x.id)).size === v.length;
const rect = (v: any): v is Range => obj(v) && Object.keys(v).length === 4 && ['r1', 'c1', 'r2', 'c2'].every((k) => typeof v[k] === 'number');
function diff(a: any, b: any): Diff | null {
  if (same(a, b)) return null; if (rect(a) && rect(b)) return { g: [a, b], ...(b.r2 < a.r2 || b.c2 < a.c2 ? { cut: [b.r2 < a.r2 ? { ...a, r1: Math.max(0, b.r2 + 1) } : null, b.c2 < a.c2 ? { ...a, c1: Math.max(0, b.c2 + 1) } : null] } : {}) };
  if (listed(a) && listed(b) && (a.length || b.length)) {
    const old = new Map(a.map((x) => [x.id, x])), now = new Set(b.map((x) => x.id)), l: [string, Diff][] = [], add: any[] = [];
    for (const x of b) { const o = old.get(x.id); if (!o) add.push(x); else { const d = diff(o, x); if (d) l.push([x.id, d]); } }
    const del = a.filter((x) => !now.has(x.id)).map((x) => x.id), before = [...a.filter((x) => now.has(x.id)).map((x) => x.id), ...add.map((x) => x.id)], after = b.map((x) => x.id);
    return { l, ...(add.length ? { add } : {}), ...(del.length ? { del } : {}), ...(same(before, after) ? {} : { ord: after }) };
  }
  if (obj(a) && obj(b) && !atomic(a) && !atomic(b)) {
    const o: Record<string, Diff> = {}, x: string[] = [];
    for (const k of new Set([...Object.keys(a), ...Object.keys(b)])) { if (b[k] === undefined) { if (a[k] !== undefined) x.push(k); continue; } const d = diff(a[k], b[k]); if (d) o[k] = d; }
    return { o, ...(x.length ? { x } : {}) };
  }
  return { r: b === undefined ? null : b };
}
/** A setting as an insert or delete leaves it: every range in it has moved. */
function along(v: any, by: Splice): any { const [, axis, at, n] = by; if (rect(v)) return shiftRange(v, axis, at, n) ?? v; if (Array.isArray(v)) return v.map((x) => along(x, by)); if (!obj(v)) return v; const o: any = {}; for (const k of Object.keys(v)) o[k] = along(v[k], by); return o; }
/** Lists that several people add to at once start out empty rather than missing. */
const open = (x: CellExtra | undefined): any => ({ ...x, files: x?.files ?? [], thread: { ...x?.thread, entries: x?.thread?.entries ?? [] } });
const shut = (x: any): CellExtra | undefined => { const o = { ...x }; if (!o.files?.length) delete o.files; if (!o.thread?.entries?.length) delete o.thread; for (const k of Object.keys(o)) if (o[k] === undefined || o[k] === null) delete o[k]; return Object.keys(o).length ? o : undefined; };
function patch(v: any, d: Diff): any {
  if ('g' in d) { const [a, b] = d.g; if (!rect(a) || !rect(b)) return null; if (!rect(v)) return b; const f = (k: keyof Range, up: boolean) => (a[k] === b[k] ? v[k] : b[k] > a[k] === up ? (up ? Math.max(v[k], b[k]) : Math.min(v[k], b[k])) : b[k]); 
    // lines that someone else added after the ones given up stay in the range
    const end = (k: 'r2' | 'c2', i: 0 | 1, s: 'r1' | 'c1') => { if (b[k] >= a[k] || !d.cut) return f(k, true); const q = d.cut[i]; return rect(q) && q[k] >= v[k] ? Math.min(v[k], q[s] - 1) : v[k]; };
    return { r1: f('r1', false), c1: f('c1', false), r2: end('r2', 0, 'r1'), c2: end('c2', 1, 'c1') }; }
  if ('r' in d) return d.r;
  if ('o' in d) { if (!obj(v)) return v; const n = { ...v }; for (const k of d.x ?? []) delete n[k]; for (const k of Object.keys(d.o)) { if (k === '__proto__') continue; n[k] = patch(n[k], d.o[k]); if (n[k] === undefined) delete n[k]; } return n; }
  if (!Array.isArray(v)) v = [];
  const m = new Map(d.l), gone = new Set(d.del); let out: any[] = v.filter((x: any) => !gone.has(x?.id)).map((x: any) => (m.has(x?.id) ? patch(x, m.get(x.id)!) : x));
  for (const x of d.add ?? []) if (!out.some((q) => q?.id === x.id)) out.push(x);
  if (d.ord) { const at = new Map(d.ord.map((id, i) => [id, i])), pos = out.map((x, i) => [at.get(x?.id) ?? i, i, x] as const); out = pos.sort((a, b) => a[0] - b[0] || a[1] - b[1]).map((x) => x[2]); }
  return out;
}

/** Sheets are written by id, so a rename elsewhere doesn't matter. */
const SHEET = /^\u00a7(\d+)$/, printAs = (id: number) => '\u00a7' + id, readAs = (n: string) => { const m = SHEET.exec(n); return m ? +m[1] : undefined; };
const print = (f: Formula, r: number, c: number) => f.text({ r, c, sheetName: printAs });
const read = (t: string, r: number, c: number) => compile(t, { r, c, sheetId: readAs });
void quoteSheet;

/** Encode operations as a change. With `undo`, the change that takes them back. `now`: they have just been made. */
export function encode(wb: Workbook, ops: readonly Op[], undo = false, now = true): Change {
  if (undo) ops = ops.slice().reverse().map(invert);
  const styles: Style[] = [], ix = new Map<number, number>(), sid = (s: number) => { let k = ix.get(s); if (k === undefined) { k = styles.length; ix.set(s, k); styles.push(wb.styles.get(s)); } return k; };
  const steps: Step[] = [], del: number[] = [], cells = new Map<number, Map<number, Touch>>(), of = (s: number) => { let m = cells.get(s); if (!m) cells.set(s, (m = new Map())); return m; };
  const dim = (d?: DimInfo): DimInfo | null => (d ? { ...d, ...(d.s ? { s: sid(d.s) } : {}) } : null), W = MAX_COLS;
  let late: Extract<Op, { t: 'meta' | 'wb' }>[] = []; // settings restored after the splice they belong to
  const setting = (op: Extract<Op, { t: 'meta' | 'wb' }>, by?: Splice) => { const d = diff(by && op.t === 'meta' && op.sheet === by[0] ? along(op.a, by) : op.a, op.b); if (d) steps.push({ t: 'meta', sheet: op.t === 'meta' ? op.sheet : null, k: op.k, d }); };
  for (const op of ops) switch (op.t) {
    case 'cells': { const m = of(op.sheet); if (op.sorted) { const p = op.sorted, to = sortedTo(p), row = p.axis === 'row', next = new Map<number, Touch>(); steps.push({ t: 'sort', s: p }); for (const [k, e] of m) { const r = Math.floor(k / W), c = k % W, o = row ? c : r; next.set(o < p.lo || o > p.hi ? k : row ? to(r) * W + c : r * W + to(c), e); } cells.set(op.sheet, next); break; } for (const [r, c, a, b] of op.ch) { const k = r * W + c, e = m.get(k); if (e) { e.now = b; if (op.auto) e.all = true; } else if (!op.auto) m.set(k, { old: a, now: b }); } break; }
    case 'dims': steps.push({ t: 'dims', sheet: op.sheet, axis: op.axis, ch: op.ch.map(([i, , b]) => [i, dim(b)]) }); break;
    case 'meta': case 'wb': if (op.auto) break; if (op.late) { const i = late.findIndex((o) => o.t === op.t && o.k === op.k && (o as { sheet?: number }).sheet === (op as { sheet?: number }).sheet); if (i < 0) late.push(op); else late[i] = { ...late[i], b: op.b }; } else setting(op); break;
    case 'splice': {
      const { axis, at, n } = op, m = of(op.sheet), next = new Map<number, Touch>(); const by: Splice = [op.sheet, axis, at, n]; steps.push({ t: 'splice', s: by }); for (const o of late) setting(o, by); late = [];
      for (const [k, e] of m) { const r = Math.floor(k / W), c = k % W, i = move(axis === 'row' ? r : c, at, n); if (i !== null) next.set(axis === 'row' ? i * W + c : r * W + i, e); }
      if (n > 0 && op.data) { op.data.cells.forEach((row, i) => row?.forEach((x, j) => { if (x) next.set(axis === 'row' ? (at + i) * W + j : i * W + at + j, { now: x }); })); if (op.data.info.length) steps.push({ t: 'dims', sheet: op.sheet, axis, ch: op.data.info.map(([i, d]) => [i, dim(d)]) }); }
      cells.set(op.sheet, next); break;
    }
    case 'addSheet': {
      const s = op.sheet; steps.push({ t: 'add', id: s.id, name: s.name, index: op.index }); if (!op.full) break;
      for (const k of Object.keys(s.meta) as (keyof SheetMeta)[]) if (k !== 'name' && s.meta[k] !== undefined) steps.push({ t: 'meta', sheet: s.id, k, d: { r: s.meta[k] } });
      for (const [axis, m] of [['row', s.rowInfo], ['col', s.colInfo]] as const) if (m.size) steps.push({ t: 'dims', sheet: s.id, axis, ch: [...m].map(([i, d]) => [i, dim(d)]) });
      const m = of(s.id); s.each({ r1: 0, c1: 0, r2: MAX_ROWS, c2: MAX_COLS }, (x, r, c) => { if (!x.p || x.s || x.x) m.set(r * W + c, { now: x.p ? { v: null, s: x.s, x: x.x } : x }); }); break;
    }
    case 'delSheet': del.push(op.sheet.id); break;
    case 'moveSheet': { const id = op.id ?? wb.sheets[op.to]?.id; if (id !== undefined) steps.push({ t: 'move', id, to: op.to }); break; }
  }
  for (const o of late) setting(o); const out: Change = { steps, cells: [], styles }; if (del.length) out.del = del; const names = renames(ops); if (names.length) out.names = names;
  for (const [sheet, m] of cells) {
    if (del.includes(sheet)) continue; const ch: [number, number, Part][] = [];
    for (const [k, { old, now, all }] of m) {
      const r = Math.floor(k / W), c = k % W; if (!now) { if (old) ch.push([r, c, 0]); continue; } const p: Exclude<Part, 0> = {};
      if (now.f) { if (all || now.f !== old?.f) { p.f = print(now.f, r, c); if (now.f.cse) p.cse = now.f.cse; } } else { const v = now.p ? null : now.v; /* what an array put there isn't an entry */ if (old?.f || !same(v, old?.v ?? null)) p.v = v instanceof CellError ? { e: v.code } : v; }
      if (now.s !== (old?.s ?? 0) || (!old && !now.s && now.v === null && !now.f && !now.x)) p.s = sid(now.s); /* a cell left plain in a formatted column */ if (now.x !== old?.x && !same(now.x, old?.x)) { const d = diff(open(old?.x), open(now.x)); if (d) p.x = d; }
      if (Object.keys(p).length) ch.push([r, c, p]);
    }
    if (ch.length) out.cells.push([sheet, ch]);
  }
  if (!undo && now) {
    const into: NonNullable<Change['into']> = [], ins: Splice[] = []; for (const st of steps) if (st.t === 'splice') { const [sh, ax, at, n] = st.s; for (let i = ins.length - 1; i >= 0; i--) if (ins[i][0] === sh && ins[i][1] === ax) { const k = move(ins[i][2], at, n); if (k === null) ins.splice(i, 1); else ins[i][2] = k; } if (n > 0) ins.push([sh, ax, at, n]); }
    for (const [sh, ax, at, n] of ins) for (const t of wb.sheetById(sh)?.meta.tables ?? []) if (ax === 'row' ? at > t.ref.r1 && at <= t.ref.r2 : at >= t.ref.c1 && at <= t.ref.c2) into.push([sh, t.id, ax, at, n]); if (into.length) out.into = into.sort((a, b) => a[3] - b[3]);
  }
  return out;
}

function renames(ops: readonly Op[]): Renamed[] {
  const out: Renamed[] = [];
  for (const op of ops) if (op.t === 'wb' && op.k === 'names') { const a: WorkbookMeta['names'] = op.a ?? [], b: WorkbookMeta['names'] = op.b ?? []; if (a.length === b.length) { const d = a.flatMap((x, i) => (x.name === b[i].name ? [] : [i])); if (d.length === 1 && b[d[0]].scope === undefined && a[d[0]].scope === undefined) out.push({ k: 'name', from: a[d[0]].name, to: b[d[0]].name }); } }
    else if (op.t === 'meta' && op.k === 'tables') for (const t of (op.b ?? []) as Table[]) { const o = ((op.a ?? []) as Table[]).find((x) => x.id === t.id); if (!o || (o.columns === t.columns && o.name === t.name)) continue; for (const c of t.columns) { const q = o.columns.find((x) => x.id === c.id); if (q && q.name !== c.name) out.push({ k: 'field', from: q.name, to: c.name, table: o.name }); } if (o.name !== t.name) out.push({ k: 'table', from: o.name, to: t.name }); }
  return out;
}

/** Refuse a change that isn't well formed. */
export function checkChange(ch: unknown): asserts ch is Change { if (!isChange(ch)) throw new Error('The edit is damaged.'); }
/** Make a change to a workbook, inside a transaction or `capture`. */
export function applyChange(wb: Workbook, ch: Change) {
  const sm = ch.styles.map((s) => wb.styles.intern(cleanStyle(s))), dim = (d: DimInfo | null) => (d && d.s !== undefined ? { ...d, s: sm[d.s] ?? 0 } : d);
  for (const st of ch.steps) switch (st.t) {
    case 'splice': { const [id, axis, at, n] = st.s, s = wb.sheetById(id); if (s) wb.spliceAxis(s, axis, at, n); break; }
    case 'sort': { const s = wb.sheetById(st.s.sheet); if (s) wb.permute(s, st.s); break; }
    case 'dims': { const s = wb.sheetById(st.sheet); if (s) for (const [i, d] of st.ch) { wb.putDim(s, st.axis, i, null); if (d) wb.putDim(s, st.axis, i, dim(d)); } break; }
    case 'add': if (!wb.sheetById(st.id)) wb.insertSheet(st.id, wb.uniqueSheetName(st.name === 'Sheet' ? 'Sheet1' : st.name), st.index); break;
    case 'move': { const i = wb.sheets.findIndex((s) => s.id === st.id); if (i >= 0) wb.moveSheet(i, Math.min(st.to, wb.sheets.length - 1)); break; }
    case 'meta': {
      const ok = (v: unknown) => { if (!validSetting(st.sheet === null, st.k, v)) throw new Error('The edit is damaged.'); };
      if (st.sheet === null) { const k = st.k as keyof WorkbookMeta, v = patch(wb.meta[k], st.d); ok(v); wb.setWb(k, v); break; }
      const s = wb.sheetById(st.sheet); if (!s) break; const k = st.k as keyof SheetMeta; let v = patch(s.meta[k], st.d); if (v === null && NULLISH.has(k)) v = undefined; ok(v);
      if (k === 'name') { const o = wb.sheet(v); if (o && o !== s) v = wb.uniqueSheetName(v); }
      if (k === 'tables') v = distinctTables(wb, s.id, s.meta.tables, v);
      wb.setMeta(s, k, v as never); break;
    }
  }
  for (const [id, l] of ch.cells) {
    const s = wb.sheetById(id); if (!s) continue;
    for (const [r, c, p] of l) {
      if (p === 0) { wb.putCell(s, r, c, undefined); continue; }
      const cur = s.cell(r, c), n: Cell = cur?.p ? { v: null, s: cur.s, x: cur.x } : { v: cur?.v ?? null, s: cur?.s ?? 0, ...(cur?.f ? { f: cur.f } : {}), x: cur?.x };
      if (p.f !== undefined) { try { let f = read(p.f, r, c).mapOps((o) => ('sheet' in o && o.t === 'ref' && ((o.sheet === -1 && SHEET.test(o.sheetName ?? '')) || (typeof o.sheet === 'number' && o.sheet >= 0 && !wb.sheetById(o.sheet))) ? { ...o, dead: true } : o)); if (p.cse) f = f.withCse(p.cse); n.f = f; n.v = null; } catch { delete n.f; n.v = ERR.NAME; } }
      else if (p.v !== undefined) { delete n.f; n.v = p.v !== null && typeof p.v === 'object' ? errorFromCode(p.v.e) ?? ERR.VALUE : p.v; }
      if (p.s !== undefined) n.s = sm[p.s] ?? 0; if (p.x !== undefined) { n.x = shut(patch(open(cur?.x), p.x)); if (n.x && !cleanExtra(n.x)) throw new Error('The edit is damaged.'); if (!n.f && p.v !== undefined && n.x?.files) n.v = n.x.files.map((f) => f.name).join(', '); } if (n.x === undefined) delete n.x;
      wb.putCell(s, r, c, n.v === null && !n.f && !n.s && !n.x && (p.s === undefined || !(s.rowInfo.get(r)?.s || s.colInfo.get(c)?.s)) ? undefined : n);
    }
  }
  for (const [id, table, ax, at, n] of ch.into ?? []) { const s = wb.sheetById(id), t = s?.meta.tables.find((x) => x.id === table); if (!s || !t || at !== (ax === 'row' ? t.ref.r2 : t.ref.c2) + 1) continue; const ref = ax === 'row' ? { ...t.ref, r2: t.ref.r2 + n } : { ...t.ref, c2: t.ref.c2 + n }; wb.setMeta(s, 'tables', s.meta.tables.map((x) => (x === t ? { ...t, ref, filter: t.filter && { ...t.filter, ref } } : x))); }
  distinctFields(wb, ch);
  for (const id of ch.del ?? []) { const s = wb.sheetById(id); if (s && wb.sheets.length > 1) { if (wb.sheets.every((x) => x === s || x.meta.hidden)) wb.setMeta(wb.sheets.find((x) => x !== s)!, 'hidden', undefined); wb.removeSheet(s); } }
}
/** Fields added at once get different names, and records added at once different numbers. Every copy comes to the same result. */
function distinctFields(wb: Workbook, ch: Change) {
  for (const id of new Set(ch.steps.flatMap((x) => (x.t === 'meta' && x.k === 'tables' && x.sheet !== null ? [x.sheet] : x.t === 'splice' && x.s[1] === 'col' ? [x.s[0]] : [])))) {
    const s = wb.sheetById(id); if (!s) continue; const now = s.meta.tables.map((t0) => { const t = fitted(s, t0); const seen = new Set<string>(); let hit = false; const columns = t.columns.map((c, i) => { let n = c.name; for (let k = 2; seen.has(n.toLowerCase()); k++) n = `${c.name} ${k}`; seen.add(n.toLowerCase()); if (n === c.name) return c; hit = true; if (t.header) wb.putCell(s, t.ref.r1, t.ref.c1 + i, { ...pure(s.cell(t.ref.r1, t.ref.c1 + i)), v: n }); return { ...c, name: n }; }); return hit ? { ...t, columns } : t; });
    if (now.some((t, i) => t !== s.meta.tables[i])) wb.setMeta(s, 'tables', now);
  }
  for (const [id, l] of ch.cells) {
    const s = wb.sheetById(id); if (!s) continue; for (const t of s.meta.tables) t.columns.forEach((c, i) => {
      if (c.type !== 'autoNumber') return; const k = t.ref.c1 + i, r1 = t.ref.r1 + (t.header ? 1 : 0), r2 = t.ref.r2 - (t.totals ? 1 : 0), mine = l.filter((x) => x[1] === k && x[0] >= r1 && x[0] <= r2 && x[2] !== 0 && typeof x[2].v === 'number').map((x) => x[0]).sort((a, b) => a - b); if (!mine.length) return;
      const own = new Set(mine), used = new Set<unknown>(); let max = 0; for (let r = r1; r <= r2; r++) { const v = s.value(r, k); if (typeof v === 'number' && v > max) max = v; if (!own.has(r)) used.add(v); }
      for (const r of mine) { const v = s.value(r, k); if (used.has(v)) wb.putCell(s, r, k, { ...pure(s.cell(r, k)), v: ++max }); else used.add(v); }
    });
  }
}
/** One field per column, also when a field was deleted and changed at the same moment. The header cells decide. */
function fitted(s: Sheet, t: Table): Table {
  const n = t.ref.c2 - t.ref.c1 + 1; if (t.columns.length === n) return t; const left = t.columns.slice(), out: (Table['columns'][number] | undefined)[] = Array.from({ length: n }, (_, i) => { const h = t.header ? s.value(t.ref.r1, t.ref.c1 + i) : null, k = left.findIndex((c) => c.name === h); return k < 0 ? undefined : left.splice(k, 1)[0]; });
  return { ...t, columns: out.map((c, i) => c ?? { id: `${t.id}-${i}`, name: String((t.header && s.value(t.ref.r1, t.ref.c1 + i)) || `Column${i + 1}`) }) };
}
const pure = (x: Cell | undefined): Cell => ({ v: x?.v ?? null, s: x?.s ?? 0, ...(x?.x ? { x: x.x } : {}) });
const NULLISH = new Set<string>(['tabColor', 'hidden', 'print', 'showFormulas', 'showZeros', 'defaultRowHeight', 'defaultColWidth']);
/** Two people may create tables at once: names stay unique and tables don't overlap. */
function distinctTables(wb: Workbook, sheet: number, was: Table[], now: Table[]): Table[] {
  const known = new Set(was.map((t) => t.id)), names = new Set(wb.sheets.flatMap((s) => (s.id === sheet ? was.filter((t) => now.some((x) => x.id === t.id)) : s.meta.tables)).map((t) => t.name.toLowerCase()));
  return now.filter((t) => known.has(t.id) || !now.some((o) => o !== t && known.has(o.id) && o.ref.r1 <= t.ref.r2 && o.ref.r2 >= t.ref.r1 && o.ref.c1 <= t.ref.c2 && o.ref.c2 >= t.ref.c1)).map((t) => { if (known.has(t.id)) return t; let n = t.name; for (let i = 2; names.has(n.toLowerCase()); i++) n = `${t.name}_${i}`; names.add(n.toLowerCase()); return n === t.name ? t : { ...t, name: n }; });
}

const move = (i: number, at: number, n: number): number | null => (n > 0 ? (i >= at ? i + n : i) : i < at ? i : i < at - n ? null : i + n);
/** Reorder two concurrent splices. `b` came first: returns `a` for after `b`, and `b` for after `a`. */
function cross(a: Splice, b: Splice): [Splice[], Splice[]] {
  if (a[0] !== b[0] || a[1] !== b[1]) return [[a], [b]]; const S = (at: number, n: number): Splice => [a[0], a[1], at, n], [, , i, n] = a, [, , j, m] = b;
  if (n > 0 && m > 0) return j <= i ? [[S(i + m, n)], [b]] : [[a], [S(j + n, m)]];
  if (n > 0) { const e = j - m; if (i <= j) return [[a], [S(j + n, m)]]; if (i >= e) return [[S(i + m, n)], [b]]; return [[S(j, n)], [S(i + n, -(e - i)), S(j, -(i - j))]]; }
  if (m > 0) { const e = i - n; if (j <= i) return [[S(i + m, n)], [b]]; if (j >= e) return [[a], [S(j + n, m)]]; return [[S(j + m, -(e - j)), S(i, -(j - i))], [S(i, m)]]; }
  const ie = i - n, je = j - m, both = Math.max(0, Math.min(ie, je) - Math.max(i, j)), keepA = -n - both, keepB = -m - both, before = (x: number, s: number, e: number) => x - Math.max(0, Math.min(x, e) - s);
  return [keepA ? [S(before(i, j, je), -keepA)] : [], keepB ? [S(before(j, i, ie), -keepB)] : []];
}
const sorting = (p: Sorted, order: number[]): Shift[] => (order.some((x, i) => i > 0 && x < order[i - 1]) ? [{ ...p, order }] : []);
/** A sort after an insert or delete. */
const sortPast = (p: Sorted, [sheet, axis, at, n]: Splice): Shift[] => { if (sheet !== p.sheet) return [p];
  if (axis === p.axis && n > 0) return sorting(p, p.order.map((x) => move(x, at, n)!));
  if (axis === p.axis) { // whatever way round, every line ends in the same place
    const to = sortedTo(p), after = splicePast([sheet, axis, at, n], p), end = (x: number) => { let k: number | null = to(x); for (const [, , i, m] of after) if (k !== null) k = move(k, i, m); return k; }, l: [number, number][] = []; let lo = Infinity, hi = -1; for (const x of p.order) { if (x < lo) lo = x; if (x > hi) hi = x; }
    for (let x = lo; x <= hi; x++) { const a = move(x, at, n), b = end(x); if (a !== null && b !== null) l.push([b, a]); } return sorting(p, l.sort((x, y) => x[0] - y[0]).map((x) => x[1]));
  }
  const g = shiftRange({ r1: p.lo, r2: p.hi, c1: 0, c2: 0 }, 'row', at, n); return g ? [{ ...p, lo: g.r1, hi: g.r2 }] : []; };
/** An insert or delete after a sort: deleted lines are the ones that held the same content. */
const splicePast = (a: Splice, p: Sorted): Splice[] => {
  const [sheet, axis, at, n] = a; if (sheet !== p.sheet || axis !== p.axis || n > 0) return [a]; const to = sortedTo(p), e = at - n, mine = p.order.filter((x) => x >= at && x < e); if (mine.every((x) => to(x) >= at && to(x) < e)) return [a];
  const l: number[] = []; for (let i = at; i < e; i++) l.push(to(i)); l.sort((x, y) => y - x); const out: Splice[] = []; for (const i of l) { const z = out[out.length - 1]; if (z && z[2] === i + 1) { z[2] = i; z[3]--; } else out.push([sheet, axis, i, -1]); } return out;
};
function crossing(a: Shift, b: Shift): [Shift[], Shift[]] {
  if (!isSort(a)) return isSort(b) ? [splicePast(a, b), sortPast(b, a)] : cross(a, b); if (!isSort(b)) return [sortPast(a, b), splicePast(b, a)];
  if (a.sheet !== b.sheet || a.axis !== b.axis || a.hi < b.lo || a.lo > b.hi) return [[a], [b]];
  // the later sort decides the order
  const ta = sortedTo(a), tb = sortedTo(b), a1: Sorted = { ...a, order: a.order.map(tb) }, end = sortedTo(a1), all = [...new Set([...a.order, ...b.order])].sort((x, y) => x - y), at = new Map(all.map((x, i) => [x, i])), order = all.slice(); for (const x of all) order[at.get(end(tb(x)))!] = ta(x);
  return [sorting(a, a1.order), sorting(b, order)];
}
/** `a` against a list that came first: `a` for after the list, and the list for after `a`. */
function past(a: Shift, list: Shift[]): [Shift[], Shift[]] {
  let as = [a]; const out: Shift[] = [];
  for (const b of list) { // carry b through every piece of a
    let bs = [b]; const next: Shift[] = [];
    for (const x of as) { let xs = [x]; const nb: Shift[] = []; for (const y of bs) { const [p, q] = xs.length === 1 ? crossing(xs[0], y) : many(xs, y); xs = p; nb.push(...q); } next.push(...xs); bs = nb; }
    as = next; out.push(...bs);
  }
  return [as, out];
}
function many(xs: Shift[], y: Shift): [Shift[], Shift[]] { let ys = [y]; const out: Shift[] = []; for (const x of xs) { const [p, q] = ys.length === 1 ? crossing(x, ys[0]) : past(x, ys); out.push(...p); ys = q; } return [out, ys]; }

const REFS = new Set(['source', 'values', 'categories', 'sizes', 'data', 'ref', 'f1', 'f2', 'formula']);
/** Move positions inside settings. Returns undefined when the place no longer exists. */
function shiftJson(v: any, sheet: number, l: Splice[]): any {
  if (Array.isArray(v)) return v.map((x) => shiftJson(x, sheet, l)).filter((x) => x !== undefined);
  if (!obj(v)) return v;
  if (typeof v.r1 === 'number' && typeof v.c2 === 'number') { let g: Range | null = v as Range; for (const [s, ax, at, n] of l) if (g && s === sheet) g = shiftRange(g, ax, at, n); return g ?? undefined; }
  const o: any = {}; for (const k of Object.keys(v)) { let x = v[k]; if (typeof x === 'string' && REFS.has(k)) x = shiftText(x, sheet, l); else x = shiftJson(x, sheet, l); if (x === undefined && v[k] !== undefined) { if (k === 'ref' || k === 'extent') return undefined; continue; } o[k] = x; }
  if (Array.isArray(v.ranges) && v.ranges.length && !o.ranges.length) return undefined;
  if (typeof v.r === 'number' && typeof v.c === 'number') { let r: number | null = v.r, c: number | null = v.c; for (const [s, ax, at, n] of l) if (s === sheet) { if (ax === 'row' && r !== null) r = move(r, at, n) ?? ('dx' in v ? at : null); else if (ax === 'col' && c !== null) c = move(c, at, n) ?? ('dx' in v ? at : null); } if (r === null || c === null) return undefined; o.r = r; o.c = c; }
  return o;
}
/** Reference texts in settings name sheets literally, so only same-sheet references can be moved here. */
const shiftText = (t: string, sheet: number, l: Splice[]) => { if (!/\d/.test(t) || t.includes('!')) return t; try { return moveFormula(compile(t, { r: 0, c: 0 }), sheet, 0, 0, 0, 0, l).text({ r: 0, c: 0, sheetName: () => undefined }); } catch { return t; } };
const shiftDiff = (d: Diff, sheet: number, l: Splice[]): Diff | null => {
  if ('r' in d) { const r = shiftJson(d.r, sheet, l); return r === undefined ? null : { r }; }
  if ('g' in d) { const a = shiftJson(d.g[0], sheet, l), b = shiftJson(d.g[1], sheet, l); return b === undefined ? null : a === undefined ? { r: b } : { g: [a, b], ...(d.cut ? { cut: d.cut.map((q) => (q ? shiftJson(q, sheet, l) ?? null : null)) } : {}) }; }
  if ('o' in d) { const o: Record<string, Diff> = {}; for (const k of Object.keys(d.o)) { const q = d.o[k], n = 'r' in q && typeof q.r === 'string' && REFS.has(k) ? { r: shiftText(q.r, sheet, l) } : shiftDiff(q, sheet, l); if (n) o[k] = n; } return { ...d, o }; }
  return { ...d, l: d.l.flatMap(([id, q]) => { const n = shiftDiff(q, sheet, l); return n ? [[id, n] as [string, Diff]] : []; }), ...(d.add ? { add: d.add.map((x) => shiftJson(x, sheet, l)).filter((x) => x !== undefined) } : {}) };
};
function moveFormula(f: Formula, host: number, or: number, oc: number, r: number, c: number, l: Splice[]): Formula {
  return f.mapRefs((o) => {
    if (o.dead || o.sheet === -1) return o; const R1 = o.ar1 ? o.r1 : o.r1 + or, R2 = o.ar2 ? o.r2 : o.r2 + or, C1 = o.ac1 ? o.c1 : o.c1 + oc, C2 = o.ac2 ? o.c2 : o.c2 + oc; if (Math.min(R1, R2, C1, C2) < 0 || Math.max(R1, R2) >= MAX_ROWS || Math.max(C1, C2) >= MAX_COLS) return o;
    let g: Range | null = { r1: Math.min(R1, R2), r2: Math.max(R1, R2), c1: Math.min(C1, C2), c2: Math.max(C1, C2) }; const sheet = o.sheet ?? host; for (const [s, ax, at, n] of l) if (g && s === sheet) g = shiftRange(g, ax, at, n); if (!g) return { ...o, dead: true };
    return { ...o, r1: o.ar1 ? g.r1 : g.r1 - r, r2: o.ar2 ? g.r2 : g.r2 - r, c1: o.ac1 ? g.c1 : g.c1 - c, c2: o.ac2 ? g.c2 : g.c2 - c };
  });
}

/** Move a change past inserts, deletes and sorts that happened first. Also returns those as they apply after the change. */
export function transform(ch: Change, first: Shift[]): [Change, Shift[]] {
  if (!first.length) return [ch, first]; let l = first; const steps: Step[] = [];
  for (const st of ch.steps) {
    if (st.t === 'splice' || st.t === 'sort') { const [a, b] = past(st.s, l); for (const s of a) steps.push(isSort(s) ? { t: 'sort', s } : { t: 'splice', s }); l = b; }
    else if (st.t === 'dims') { const d = st.ch.flatMap(([i, x]) => { let k: number | null = i; for (const [s, ax, at, n] of cuts(l)) if (k !== null && s === st.sheet && ax === st.axis) k = move(k, at, n); return k === null ? [] : [[k, x] as [number, DimInfo | null]]; }); if (d.length) steps.push({ ...st, ch: d }); }
    else if (st.t === 'meta' && st.sheet !== null) { const d = shiftDiff(st.d, st.sheet, cuts(l)); if (d) steps.push({ ...st, d }); }
    else steps.push(st);
  }
  if (l.some(isSort)) { // the content moved: whatever was typed goes with it
    let cells = ch.cells; const by = l.map((m) => (isSort(m) ? { m, to: sortedTo(m) } : { m, to: null }));
    cells = cells.map(([sheet, list]) => [sheet, list.flatMap(([r0, c0, p]) => {
      let r: number | null = r0, c: number | null = c0, f: Formula | null = null; if (p !== 0 && p.f !== undefined) try { f = read(p.f, r0, c0); } catch { /* sent as it is */ }
      for (const { m, to } of by) { const a: number = r, b: number = c; if (to) { const q = m as Sorted; if (q.sheet !== sheet) continue; if (q.axis === 'row') { if (c >= q.lo && c <= q.hi) r = to(r); } else if (r >= q.lo && r <= q.hi) c = to(c); } else { const q = m as Splice; if (q[0] === sheet) { if (q[1] === 'row') r = move(r, q[2], q[3]); else c = move(c, q[2], q[3]); } if (r === null || c === null) return []; if (f) f = moveFormula(f, sheet, a, b, r, c, [q]); } }
      return [[r, c, f && p !== 0 ? { ...p, f: print(f, r, c) } : p] as [number, number, Part]];
    })]);
    return [{ ...ch, steps, cells, ...(ch.into ? { into: moveInto(ch.into, cuts(l)) } : {}) }, l];
  }
  const cells = ch.cells.map(([sheet, list]): Change['cells'][number] => [sheet, list.flatMap(([r0, c0, p]) => {
    let r: number | null = r0, c: number | null = c0; for (const [s, ax, at, n] of cuts(l)) if (s === sheet) { if (ax === 'row' && r !== null) r = move(r, at, n); else if (ax === 'col' && c !== null) c = move(c, at, n); } if (r === null || c === null) return [];
    if (p === 0 || p.f === undefined) return [[r, c, p] as [number, number, Part]]; try { return [[r, c, { ...p, f: print(moveFormula(read(p.f, r0, c0), sheet, r0, c0, r, c, cuts(l)), r, c) }] as [number, number, Part]]; } catch { return [[r, c, p] as [number, number, Part]]; }
  })]);
  return [{ ...ch, steps, cells, ...(ch.into ? { into: moveInto(ch.into, cuts(l)) } : {}) }, l];
}
const moveInto = (into: NonNullable<Change['into']>, l: Splice[]) => into.flatMap(([sh, t, ax, at, n]): NonNullable<Change['into']> => { let k: number | null = at; for (const [s, x, a, m] of l) if (k !== null && s === sh && x === ax) k = move(k, a, m); return k === null ? [] : [[sh, t, ax, k, n]]; });
export const splicesOf = (ch: Change): Shift[] => ch.steps.flatMap((s): Shift[] => (s.t === 'splice' || s.t === 'sort' ? [s.s] : []));

/** What a change did that can't be put together cell by cell with someone else's. */
interface Whole { pivots: Map<string, number>; extents: Range[]; filters: Set<number> }
function whole(wb: Workbook, ch: Change): Whole {
  const pivots = new Map<string, number>(), extents: Range[] = [], filters = new Set<number>();
  for (const st of ch.steps) {
    if (st.t !== 'meta' || st.sheet === null) continue; const d = st.d, sheet = st.sheet;
    if (st.k === 'filter') filters.add(sheet); else if (st.k === 'tables') { if ('l' in d && d.l.some(([, q]) => 'o' in q && ('filter' in q.o || q.x?.includes('filter')))) filters.add(sheet); }
    else if (st.k === 'pivots') { const add = (p: any) => { if (obj(p) && typeof p.id === 'string') { pivots.set(p.id, sheet); if (rect(p.extent)) extents.push(p.extent); } }; if ('l' in d) { for (const [id, q] of d.l) { pivots.set(id, sheet); const e = 'o' in q ? q.o.extent : undefined; if (e && 'g' in e) extents.push(...e.g.filter(rect)); else if (e && 'r' in e && rect(e.r)) extents.push(e.r); } d.add?.forEach(add); } else if ('r' in d && Array.isArray(d.r)) d.r.forEach(add); }
  }
  for (const [id, l] of ch.cells) for (const p of wb.sheetById(id)?.meta.pivots ?? []) { const g = p.extent; if (g && !pivots.has(p.id) && l.some(([r, c]) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2)) pivots.set(p.id, id); }
  return { pivots, extents, filters };
}
/**
 * After two people's changes came together, or one was taken back among others: PivotTables are written again, filters hide what they should,
 * and formulas use the present names. Runs once, with the author of the later change; the result is an ordinary edit for everyone.
 */
export function mend(wb: Workbook, mine: Change, theirs?: Change[]) {
  const a = whole(wb, mine), b = theirs?.map((c) => whole(wb, c)), names = [...(mine.names ?? []), ...(theirs ?? []).flatMap((c) => c.names ?? [])];
  for (const r of names) renameRefs(wb, r);
  const extents = [a, ...(b ?? [])].flatMap((x) => x.extents); for (const [id, sheet] of a.pivots) { const s = wb.sheetById(sheet); if (s && (!b || b.some((x) => x.pivots.has(id)))) mendPivot(wb, s, id, extents); }
  for (const id of a.filters) { const s = wb.sheetById(id); if (!s || (b && !b.some((x) => x.filters.has(id)))) continue; const f = s.meta.filter; if (isFilterActive(f)) applyFilter(s, f!, { ...f!.ref, r1: f!.ref.r1 + 1 }); for (const t of s.meta.tables) if (isFilterActive(t.filter)) applyFilter(s, { ...t.filter!, ref: t.ref }, dataRange(t)); for (const [r, d] of [...s.rowInfo]) if (d.filtered && !(isFilterActive(f) && r > f!.ref.r1 && r <= f!.ref.r2) && !s.meta.tables.some((t) => isFilterActive(t.filter) && r > t.ref.r1 && r <= t.ref.r2)) wb.putDim(s, 'row', r, { filtered: undefined }); }
}

/** Contents of the lines of each sheet, to find them again in another copy. */
export type Lines = Map<number, { key: string; first: string }[]>;
export function linesOf(wb: Workbook): Lines {
  const out: Lines = new Map(); for (const s of wb.sheets) { const l: { key: string; first: string }[] = Array.from({ length: s.rowCount }, () => ({ key: '', first: '' })); s.each({ r1: 0, c1: 0, r2: MAX_ROWS, c2: MAX_COLS }, (x, r) => { if (x.p || (x.v === null && !x.f)) return; const t = x.f ? '=' : typeof x.v + String(x.v); l[r].key += '\u0001' + t; l[r].first ||= x.f ? '' : t; }); out.set(s.id, l); } return out;
}
/** Inserts, deletes and moves of rows that lead from one state to the other, as far as the contents tell. */
export function between(was: Lines, now: Lines): Shift[] {
  const out: Shift[] = [], cut = (sheet: number, at: number, n: 1 | -1) => { const z = out[out.length - 1]; if (z && !isSort(z) && z[0] === sheet && (n < 0 ? z[3] < 0 && z[2] === at + 1 : z[3] > 0 && z[2] + z[3] === at)) { if (n < 0) z[2]--; z[3] += n; } else out.push([sheet, 'row', at, n]); };
  for (const [sheet, a] of was) {
    const b = now.get(sheet); if (!b) continue; let i = 0, x = a.length, y = b.length; while (i < x && i < y && a[i].key === b[i].key) i++; while (x > i && y > i && a[x - 1].key === b[y - 1].key) { x--; y--; } if (i >= x && i >= y) continue;
    const to = new Map<number, number>(), from = new Set<number>(), pair = (r: number, q: number) => { to.set(r, q); from.add(q); };
    for (const k of ['key', 'first'] as const) { const free = new Map<string, number[]>(); for (let q = i; q < y; q++) if (!from.has(q) && b[q][k]) { const l = free.get(b[q][k]); if (l) l.push(q); else free.set(b[q][k], [q]); } const left = new Map<string, number>(); for (let r = i; r < x; r++) if (!to.has(r) && a[r][k]) left.set(a[r][k], (left.get(a[r][k]) ?? 0) + 1); for (let r = i; r < x; r++) if (!to.has(r) && a[r][k]) { const l = free.get(a[r][k]); if (l?.length && (k === 'key' || (l.length === 1 && left.get(a[r][k]) === 1))) pair(r, l.shift()!); } }
    const next = (r: number, d: 1 | -1) => { const n = r - d, q = n < i ? i - 1 : n >= x ? y : to.get(n); if (q === undefined) return; const k = q + d; if (k >= i && k < y && !from.has(k)) pair(r, k); }; // a line that changed is known by its neighbours
    for (let r = i; r < x; r++) if (!to.has(r)) next(r, 1); for (let r = x - 1; r >= i; r--) if (!to.has(r)) next(r, -1);
    const kept: number[] = []; for (let r = i; r < x; r++) if (to.has(r)) kept.push(r); for (let r = x - 1; r >= i; r--) if (!to.has(r)) cut(sheet, r, -1);
    const at = new Map<number, number>(); { let n = 0; for (let q = i; q < y; q++) if (from.has(q)) at.set(kept[n++], q); else cut(sheet, q, 1); } // where the kept lines stand once the new ones are in
    const back = new Map(kept.map((r) => [to.get(r)!, r])), order: number[] = []; for (let q = i; q < y; q++) if (from.has(q)) order.push(at.get(back.get(q)!)!); out.push(...sorting({ sheet, axis: 'row', lo: 0, hi: MAX_COLS - 1, order }, order));
  }
  return out;
}

const steps = new WeakMap<HistoryEntry, { ops: Op[]; len: number; c: Change }>();
/** Rewrite undo steps after lines were inserted or deleted from outside, so they only take back their own changes, at the place they are now. */
export function rebaseHistory(wb: Workbook, l: Shift[]) {
  const step = (h: HistoryEntry, undo: boolean, l: Shift[]): Shift[] => {
    const known = steps.get(h), c0 = (h.undoWith || h.redoWith) && known && known.ops === h.ops && known.len === h.ops.length ? known.c : encode(wb, h.ops, undo, false), [c, k] = transform(c0, l);
    steps.set(h, { ops: h.ops, len: h.ops.length, c }); const run = () => { applyChange(wb, c); mend(wb, c); }; if (undo) h.undoWith = run; else h.redoWith = run; return k;
  };
  let k = l; for (const h of wb.undoStack.slice().reverse()) k = step(h, true, k); k = l; for (const h of wb.redoStack.slice().reverse()) k = step(h, false, k);
  const some = (h: HistoryEntry) => { const c = steps.get(h)?.c; return !c || c.steps.length > 0 || c.cells.some(([, l]) => l.length > 0) || !!c.del?.length; }; for (const l of [wb.undoStack, wb.redoStack]) if (!l.every(some)) { const left = l.filter(some); l.length = 0; l.push(...left); } // steps with nothing left to take back
}
