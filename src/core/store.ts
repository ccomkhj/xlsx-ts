import { applyChange, between, encode, linesOf, mend, rebaseHistory, transform, type Change, type Shift } from './change.js';
import { CellError, errorFromCode, ERR } from './errors.js';
import type { Formula } from './formula/formula.js';
import type { Scalar } from './formula/values.js';
import { getLocale } from './locale.js';
import type { Cell, CellExtra, DimInfo, SheetMeta, WorkbookMeta } from './model.js';
import { cleanDim, cleanExtra, cleanSetting, cleanStyle } from './shape.js';
import { defaultMeta, type Sheet } from './sheet.js';
import type { Style } from './style.js';
import { Workbook, type ChangeEvent, type Op } from './workbook.js';

/** One cell as a store keeps it. Rows and columns count from 0. */
export interface CellRecord {
  sheet: number; row: number; col: number;
  /** For a formula: its last result. */ value: string | number | boolean | null | { error: string };
  /** Formula with `=`. */ formula?: string; /** Size of an array formula entered with Ctrl+Shift+Enter. */ array?: [rows: number, cols: number];
  style?: Style; /** Notes, comments, files, links. */ extra?: CellExtra; /** The value was put here by the formula of another cell. */ spilled?: boolean;
}
export type CellKey = [sheet: number, row: number, col: number];
/** Everything that isn't a cell, e.g. `sheet:1:name`, `sheet:1:col:3` or `book:names`, with a JSON value. */
export type PartRecord = [key: string, value: any];
export interface StoreState {
  /** Changes with every save; `''` when there is nothing stored yet. */ rev: string;
  /** Everything is included: what is missing was deleted. Otherwise only what changed since the revision asked for. */ full: boolean;
  cells: CellRecord[]; parts: PartRecord[];
  /** Rows or columns may have been inserted, deleted or sorted since. Leave it out when you don't know. */ moved?: boolean; /** Ids of recent saves. */ seen?: string[];
  /** Another program changed cells last, so results of formulas may be out of date; the sheet saves them again. */ stale?: boolean;
  readOnly?: boolean;
}
export interface StoreChange { /** Unique; a repeated id is the same save sent again. */ id: string; /** Revision the change was made on. */ base: string; moved: boolean; cells: CellRecord[]; removed: CellKey[]; parts: PartRecord[]; removedParts: string[] }
/** Where a workbook is kept, cell by cell. Write your own for any database: two functions are enough. */
export interface Store {
  /** `since`: the revision the caller has. Answer with what changed after it, or with everything. */
  load(since?: string): StoreState | Promise<StoreState>;
  /** Apply the change as a whole, or not at all and answer `conflict` when the stored revision isn't `base`. Leave `save` out for a read-only store. */
  save?(change: StoreChange): { rev: string } | { conflict: true } | Promise<{ rev: string } | { conflict: true }>;
  /** Call `changed` when someone else saved, e.g. from a database notification. */ subscribe?(changed: () => void): () => void;
  /** Milliseconds between looks for changes by others. */ poll?: number;
  /** Stores with the same key are the same place, so one made anew on every render isn't opened again. */ key?: string;
}

const at = (r: number, c: number) => r * 16384 + c;
/** Metadata is immutable, so its text is made once. */
const texts = new WeakMap<object, string>(), textOf = (v: any): string => { if (!v || typeof v !== 'object') return JSON.stringify(v) ?? 'null'; let t = texts.get(v); if (t === undefined) texts.set(v, (t = JSON.stringify(v))); return t; };
const alike = (a: unknown, b: unknown) => a === b || textOf(a ?? null) === textOf(b ?? null);
/** A cell as last stored; the rest are references into the workbook, to see quickly that it is unchanged. */
interface Entry { rec: CellRecord; linked?: boolean; v?: Scalar; f?: Formula; s?: number; x?: CellExtra; p?: boolean; seen?: number }
type Kept = Map<number, Map<number, Entry>>;

const plain = (v: Scalar): CellRecord['value'] => (v instanceof CellError ? { error: v.code } : v);
const scalar = (v: CellRecord['value']): Scalar => (v !== null && typeof v === 'object' ? errorFromCode(v.error as any) ?? ERR.VALUE : v === undefined ? null : v);
function recordOf(s: Sheet, r: number, c: number, x: Cell): CellRecord {
  const o: CellRecord = { sheet: s.id, row: r, col: c, value: plain(x.v) };
  if (x.f) { o.formula = '=' + x.f.text({ r, c, sheetName: s.wb.sheetNameOf }); if (x.f.cse) o.array = [x.f.cse.rows, x.f.cse.cols]; }
  const line = s.rowInfo.get(r)?.s ?? s.colInfo.get(c)?.s ?? 0; if (x.p) o.spilled = true; if (x.p ? x.s !== line : x.s || line) o.style = x.s ? s.wb.styles.get(x.s) : {}; /* {}: without the format of its row or column */ if (x.x) o.extra = x.x; return o;
}
const idle = (o: CellRecord) => o.value === null && !o.formula && !o.style && !o.extra;
/** Whether both mean the same input. The result of a formula is not input. */
const sameInput = (a: CellRecord, b: CellRecord) => a.formula === b.formula && !!a.spilled === !!b.spilled && (!!a.formula || !!a.spilled || alike(a.value, b.value)) && alike(a.style, b.style) && alike(a.extra, b.extra) && alike(a.array, b.array);

function partsOf(wb: Workbook): Map<string, any> {
  const m = new Map<string, any>(), blank: any = { names: [], users: [], calc: { mode: 'auto' } }; m.set('book:sheets', wb.sheets.map((s) => s.id));
  for (const [k, v] of Object.entries(wb.meta)) if (v !== undefined && k !== 'active' && !alike(v, blank[k])) m.set('book:' + k, v); if (wb.locale.id !== 'en-US') m.set('book:locale', [wb.locale.id, wb.locale.currency]);
  for (const s of wb.sheets) {
    const d = defaultMeta(s.name) as any; for (const [k, v] of Object.entries(s.meta)) if (v !== undefined && (k === 'name' || !alike(v, d[k]))) m.set(`sheet:${s.id}:${k}`, v);
    for (const axis of ['row', 'col'] as const) for (const [i, q] of axis === 'row' ? s.rowInfo : s.colInfo) { const { s: st, ...rest } = q; m.set(`sheet:${s.id}:${axis}:${i}`, st ? { ...rest, style: wb.styles.get(st) } : rest); }
  }
  return m;
}
const PART = /^(?:book:([a-zA-Z]+)|sheet:(\d+):(?:(row|col):(\d+)|([a-zA-Z]+)))$/;
function cellOf(wb: Workbook, o: CellRecord): Cell | undefined {
  const s = o.style ? wb.styles.intern(cleanStyle(o.style)) : 0, x = o.extra && cleanExtra(o.extra), cell: Cell = { v: o.spilled ? null : scalar(o.value), s }; if (x) cell.x = x;
  if (o.formula && !o.spilled) { try { const f = wb.compile(o.formula.replace(/^=/, ''), o.row, o.col); cell.f = o.array ? f.withCse({ rows: o.array[0], cols: o.array[1] }) : f; } catch { /* its last result stays */ } }
  return cell.v === null && !cell.f && !o.style && !cell.x ? undefined : cell;
}
const dimOf = (wb: Workbook, v: any): DimInfo | null => { if (!v || typeof v !== 'object') return null; const { style, ...d } = v, q = cleanDim(d); return q && { ...q, s: style ? wb.styles.intern(cleanStyle(style)) : undefined }; };
/** Cells that a formula spilled into have the format of their line, also when that changes. */
function spills(wb: Workbook, s: Sheet, axis: 'row' | 'col', i: number, old: number) { const f = (r: number, c: number) => { const x = s.cell(r, c), to = s.rowInfo.get(r)?.s ?? s.colInfo.get(c)?.s ?? 0; if (x?.p && (x.made === x.s || x.s === old) && !x.x && x.s !== to) wb.putCell(s, r, c, { v: null, s: to, made: to }); }; if (axis === 'row') for (let c = 0; c < s.colCount; c++) f(i, c); else for (let r = 0; r < s.rows.length; r++) if (s.rows[r]) f(r, i); }
/** Bring settings and cells to the given state. `gone`: parts and cells to remove. Runs inside `load` or `capture`. */
function patch(wb: Workbook, parts: Iterable<PartRecord>, cells: Iterable<CellRecord>, gone: { parts: string[]; cells: CellKey[] }, fresh: boolean) {
  const list = [...parts], order = list.find(([k]) => k === 'book:sheets')?.[1] as number[] | undefined, name = new Map(list.flatMap(([k, v]) => { const m = PART.exec(k); return m?.[5] === 'name' ? [[+m[2]!, String(v)] as const] : []; }));
  if (Array.isArray(order)) for (const [i, id] of order.entries()) if (Number.isSafeInteger(id) && !wb.sheetById(id)) { const n = name.get(id)?.trim() || wb.uniqueSheetName(); if (fresh) wb.loadSheet(n, id); else wb.insertSheet(id, n, i); }
  const put = (k: string, v: any) => {
    const m = PART.exec(k); if (!m) return;
    if (m[1]) { const b = m[1] as keyof WorkbookMeta | 'sheets' | 'locale'; if (b === 'sheets') return; if (b === 'locale') { if (fresh && Array.isArray(v)) wb.locale = getLocale(String(v[0]), v[1]); return; } const q = v === undefined ? undefined : cleanSetting(true, b, v); wb.setWb(b, (q ?? ({ names: [], users: [], calc: { mode: 'auto' } } as any)[b]) as never); return; }
    const s = wb.sheetById(+m[2]); if (!s) return;
    if (m[3]) { const i = +m[4], a = m[3] as 'row' | 'col', d = dimOf(wb, v); if (i >= (a === 'row' ? 1048576 : 16384)) return; const old = (a === 'row' ? s.rowInfo : s.colInfo).get(i)?.s ?? 0; wb.putDim(s, a, i, null); if (d) wb.putDim(s, a, i, d); if (!fresh && (d?.s ?? 0) !== old) spills(wb, s, a, i, old); return; }
    const f = m[5] as keyof SheetMeta, q = v === undefined ? undefined : cleanSetting(false, f, v); if (f === 'name' && !q) return; const to = q ?? (defaultMeta(s.name) as any)[f]; if (!alike(to, s.meta[f])) wb.setMeta(s, f, to as never);
  };
  for (const k of gone.parts) put(k, undefined); for (const [k, v] of list) put(k, v);
  if (Array.isArray(order) && !fresh) { for (const s of wb.sheets.slice()) if (!order.includes(s.id) && wb.sheets.length > 1) { try { wb.removeSheet(s); } catch { /* the last visible sheet stays */ } } order.forEach((id, i) => { const j = wb.sheets.findIndex((s) => s.id === id); if (j > i) wb.moveSheet(j, i); }); }
  for (const [id, r, c] of gone.cells) { const s = wb.sheetById(id), x = s?.cell(r, c); if (s && x && !x.p) wb.putCell(s, r, c, undefined); }
  for (const o of cells) {
    const s = wb.sheetById(o.sheet); if (!s) continue; if (!fresh) { const x = s.cell(o.row, o.col); if (x ? sameInput(recordOf(s, o.row, o.col, x), o) : idle(o) || (o.spilled && !o.style && !o.extra)) continue; if (o.spilled && x?.p && !o.style && !o.extra) continue; }
    const cell = cellOf(wb, o); if (cell || !fresh) wb.putCell(s, o.row, o.col, cell);
  }
}

/** A workbook as records, e.g. to fill a database of your own. */
export function toRecords(wb: Workbook): { cells: CellRecord[]; parts: PartRecord[] } {
  const cells: CellRecord[] = []; for (const s of wb.sheets) for (let r = 0; r < s.rows.length; r++) s.rows[r]?.forEach((x, c) => { if (!x) return; const o = recordOf(s, r, c, x); if (!idle(o)) cells.push(o); }); return { cells, parts: [...partsOf(wb)] };
}
/** The workbook that records describe. Formulas are calculated again. */
export function fromRecords(o: { cells: Iterable<CellRecord>; parts: Iterable<PartRecord> }, wb = new Workbook({ empty: true })): Workbook {
  wb.load(() => { wb.sheets = []; patch(wb, o.parts, o.cells, { parts: [], cells: [] }, true); if (!wb.sheets.length) wb.loadSheet('Sheet1'); }); wb.clearHistory(); return wb;
}

export type StoreStatus = 'saved' | 'saving' | /** The store can't be reached; it is tried again. */ 'offline' | /** The store refused; `error` says why. */ 'refused';
export interface OpenStoreOptions { /** Content for a store that is still empty. */ seed?: Workbook | (() => Workbook); /** Milliseconds from an edit to saving it. */ delay?: number; poll?: number; readOnly?: boolean }
interface Pending { change: Change; ops: Op[] }
const token = () => Array.from(crypto.getRandomValues(new Uint8Array(10)), (b) => (b % 36).toString(36)).join('');

/** A workbook whose cells live in a store. Every edit saves the cells it changed; what others saved comes in and is merged. */
export class StoreSession {
  readonly workbook: Workbook; status: StoreStatus = 'saved'; error: Error | null = null; readOnly = false;
  private rev = ''; private kept: Kept = new Map(); private parts = new Map<string, any>(); private local_ = new Map<string, any>(); private pending: Pending[] = []; private deep = false; private moved = false; private own = false; private closed = false; private gen = 0;
  private sent: { change: StoreChange; count: number; commit: () => void } | null = null; private work: Promise<unknown> = Promise.resolve(); private timer: any = null; private wait = 0; private subs = new Set<() => void>(); private offs: (() => void)[] = [];
  /** @internal Use `openStore`. */
  constructor(private store: Store, state: StoreState, private o: OpenStoreOptions) {
    const empty = !state.rev && !state.cells.length && !state.parts.length, seed = empty ? (typeof o.seed === 'function' ? o.seed() : o.seed) : undefined; this.workbook = seed ?? (empty ? new Workbook() : fromRecords(state)); this.rev = state.rev; this.keep(state);
    this.readOnly = !!(o.readOnly || state.readOnly || !store.save); const wb = this.workbook; wb.shared = true; wb.seedSheetIds(1e6 + Math.floor(Math.random() * 2 ** 44) * 256);
    this.offs.push(wb.on('change', (e) => this.local(e)));
    if (seed) this.again(0); if (state.stale) this.again(500);
    const poll = o.poll ?? store.poll ?? 0, look = () => { if (typeof document === 'undefined' || !document.hidden) this.pull().catch(() => {}); }; if (store.subscribe) this.offs.push(store.subscribe(look)); if (poll > 0) { const t: any = setInterval(look, poll); t.unref?.(); this.offs.push(() => clearInterval(t)); }
    if (typeof document !== 'undefined' && typeof window !== 'undefined') { const f = () => { if (document.hidden) void this.flush().catch(() => {}); else if (poll > 0) look(); }, g = () => void this.flush().catch(() => {}); document.addEventListener('visibilitychange', f); window.addEventListener('pagehide', g); window.addEventListener('online', g); this.offs.push(() => { document.removeEventListener('visibilitychange', f); window.removeEventListener('pagehide', g); window.removeEventListener('online', g); }); }
  }
  /** Whether there are edits that the store doesn't have yet. */ get unsaved() { return this.pending.length > 0 || !!this.sent; }
  subscribe = (f: () => void) => { this.subs.add(f); return () => { this.subs.delete(f); }; };
  private tell(s: StoreStatus, e: Error | null = null) { if (this.status === s && this.error === e) return; this.status = s; this.error = e; for (const f of [...this.subs]) f(); }
  private keep(st: StoreState) {
    if (st.full) { this.kept = new Map(); this.parts = new Map(); } for (const c of st.cells) { let m = this.kept.get(c.sheet); if (!m) this.kept.set(c.sheet, (m = new Map())); m.set(at(c.row, c.col), { rec: c }); } for (const [k, v] of st.parts) this.parts.set(k, v);
  }
  /** Sizes and the like that `f` sets for this view alone; they are not saved. */
  onlyHere(f: () => void) { const was = partsOf(this.workbook); f(); for (const [k, v] of partsOf(this.workbook)) if (!was.has(k)) this.local_.set(k, v); }
  private local(e: ChangeEvent) {
    if (this.own || this.closed || !e.ops.length || this.readOnly) return; if (e.ops.some((o) => o.t !== 'cells')) this.deep = true; if (e.ops.some((o) => o.t === 'splice' || (o.t === 'cells' && o.sorted))) this.moved = true;
    this.pending.push({ change: encode(this.workbook, e.ops), ops: e.ops.slice() }); if (this.status === 'saved') this.tell('saving'); this.later(this.o.delay ?? 300);
  }
  /** Save what differs although nobody edited: the start content, or results of formulas. */
  private again(ms: number) { if (this.readOnly) return; this.deep = true; this.pending.push({ change: { steps: [], cells: [], styles: [] }, ops: [] }); this.later(ms); }
  private later(ms: number) { if (this.timer || this.closed) return; this.timer = setTimeout(() => { this.timer = null; this.flush().catch(() => {}); }, ms); }
  /** One exchange with the store at a time. */
  private queue<T>(f: () => Promise<T>): Promise<T> { const p = this.work.then(f, f); this.work = p.catch(() => {}); return p; }
  /** What the store doesn't have, and how to note that it does. */
  private diff(): { cells: CellRecord[]; removed: CellKey[]; parts: PartRecord[]; removedParts: string[]; commit: () => void } {
    const cells: CellRecord[] = [], removed: CellKey[] = [], notes: [number, number, Entry | null][] = [], g = ++this.gen, deep = this.deep, live = new Set<number>();
    for (const s of this.workbook.sheets) {
      live.add(s.id); const m = this.kept.get(s.id);
      for (let r = 0; r < s.rows.length; r++) { const row = s.rows[r]; if (row) for (let c = 0; c < row.length; c++) {
        const x = row[c]; if (!x) continue; const k = at(r, c), e = m?.get(k); if (e && e.linked && !deep && e.f === x.f && e.s === x.s && e.x === x.x && e.p === !!x.p && Object.is(e.v, x.v)) { e.seen = g; continue; }
        const o = recordOf(s, r, c, x); if (idle(o)) continue; const link = { linked: true, v: x.v, f: x.f, s: x.s, x: x.x, p: !!x.p }; if (e && sameInput(e.rec, o) && alike(e.rec.value, o.value)) { Object.assign(e, link); e.seen = g; continue; }
        if (e) e.seen = g; cells.push(o); notes.push([s.id, k, { rec: o, ...link }]);
      } }
    }
    for (const [id, m] of this.kept) for (const [k, e] of m) if (!live.has(id) || e.seen !== g) { removed.push([id, Math.floor(k / 16384), k % 16384]); notes.push([id, k, null]); }
    const now = partsOf(this.workbook), parts: PartRecord[] = [], removedParts: string[] = []; for (const [k, v] of this.local_) if (!this.parts.has(k) && alike(now.get(k), v)) now.delete(k); for (const [k, v] of now) if (!this.parts.has(k) || !alike(this.parts.get(k), v)) parts.push([k, v]); for (const k of this.parts.keys()) if (!now.has(k)) removedParts.push(k);
    return { cells, removed, parts, removedParts, commit: () => { for (const [id, k, e] of notes) { let m = this.kept.get(id); if (!m) this.kept.set(id, (m = new Map())); if (e) m.set(k, e); else m.delete(k); } this.parts = now; } };
  }
  /** Save now, and wait until everything is stored. */
  flush(): Promise<void> { clearTimeout(this.timer); this.timer = null; return this.queue(() => this.push()); }
  private async push(): Promise<void> {
    if (this.readOnly) return;
    for (let tries = 0; this.pending.length || this.sent; ) {
      if (!this.sent) {
        const { commit, ...d } = this.diff(); if (!d.cells.length && !d.removed.length && !d.parts.length && !d.removedParts.length) { this.pending = []; this.deep = this.moved = false; break; }
        this.sent = { change: { id: token(), base: this.rev, moved: this.moved, ...d }, count: this.pending.length, commit }; this.deep = this.moved = false;
      }
      this.tell('saving'); const s = this.sent; let a: { rev: string } | { conflict: true };
      try { a = await this.store.save!(s.change); } catch (e) { this.failed(e); throw e; }
      if ('conflict' in a) { this.deep = true; this.moved ||= s.change.moved; if (++tries > 30) { const e = new Error('Others are saving all the time.'); this.sent = null; this.failed(e); throw e; } if (tries > 2) await new Promise((r) => setTimeout(r, Math.random() * 40 * tries)); try { this.merge(await this.store.load(this.rev || undefined)); } catch (e) { this.failed(e); throw e; } continue; }
      s.commit(); this.rev = a.rev; this.pending.splice(0, s.count); this.sent = null; tries = 0;
    }
    this.wait = 0; this.tell('saved');
  }
  private failed(x: unknown) { const e = x instanceof Error ? x : new Error(String(x)), fatal = !!(e as { refused?: boolean }).refused; this.tell(fatal ? 'refused' : 'offline', e); if (!fatal) this.later((this.wait = Math.min(this.wait * 2 || 1000, 30000))); }
  /** Take in what others saved. Resolves to whether there was anything. */
  pull(): Promise<boolean> { return this.queue(async () => { const st = await this.store.load(this.rev || undefined); if (this.closed || st.rev === this.rev) return false; this.merge(st); if (this.pending.length) this.later(0); return true; }); }
  private merge(st: StoreState) {
    if (st.rev === this.rev) return; const wb = this.workbook;
    if (this.sent) { if (st.seen?.includes(this.sent.change.id)) { this.sent.commit(); this.pending.splice(0, this.sent.count); } else this.deep = true; this.sent = null; }
    const gone: { parts: string[]; cells: CellKey[] } = { parts: [], cells: [] }, wait = this.pending, first = !this.rev, had = this.kept, parts = this.parts; this.keep(st); this.rev = st.rev; this.own = true;
    try {
      for (const p of wait.slice().reverse()) wb.rollback(p.ops);
      const moved = st.moved !== false, was = moved ? linesOf(wb) : null;
      if (st.full) { const have = new Set(st.cells.map((c) => c.sheet + ':' + at(c.row, c.col))), keys = new Set(st.parts.map((p) => p[0])); for (const s of wb.sheets) for (let r = 0; r < s.rows.length; r++) s.rows[r]?.forEach((x, c) => { if (x && !x.p && !have.has(s.id + ':' + at(r, c)) && (first || had.get(s.id)?.has(at(r, c)))) gone.cells.push([s.id, r, c]); }); for (const k of partsOf(wb).keys()) if (!keys.has(k) && (parts.has(k) || (first && !this.local_.has(k)))) gone.parts.push(k); }
      const ops = wb.capture(() => patch(wb, st.parts, st.cells, gone, false)); let l: Shift[] = was ? between(was, linesOf(wb)) : [];
      const theirs = wait.length ? [encode(wb, ops)] : []; for (const p of wait) { const [a, b] = transform(p.change, l); p.change = a; l = b; p.ops = wb.capture(() => applyChange(wb, a)); }
      const fix = wait.length ? wb.capture(() => { for (const p of wait) mend(wb, p.change, theirs); }) : []; if (fix.length) wait.push({ change: encode(wb, fix), ops: fix });
      rebaseHistory(wb, l);
      wb.announce([...ops, ...fix, ...l.map((s): Op => (Array.isArray(s) ? { t: 'splice', sheet: s[0], axis: s[1], at: s[2], n: s[3] } : { t: 'cells', sheet: s.sheet, ch: [], sorted: s }))], 'Changes by others', 'remote');
    } finally { this.own = false; } if (st.stale) this.again(200 + Math.random() * 1500); // one of those who have it open does it first
  }
  /** Save what is left and let go of the workbook. */
  async close(): Promise<void> { if (this.closed) return; try { await this.flush(); } finally { this.closed = true; clearTimeout(this.timer); for (const f of this.offs) f(); this.offs = []; this.subs.clear(); this.workbook.shared = false; } }
}
/** Open the workbook in a store, in the browser or on a server. */
export async function openStore(store: Store, options: OpenStoreOptions = {}): Promise<StoreSession> { return new StoreSession(store, await store.load(), options); }

// ---- stores without a database ------------------------------------------------------------------------------------
export interface Records { cells: Map<string, CellRecord>; parts: Map<string, any> }
const keyOf = (s: number, r: number, c: number) => `${s}:${r}:${c}`;
const change = (o: Records, d: StoreChange) => { for (const k of d.removed) o.cells.delete(keyOf(...k)); for (const c of d.cells) o.cells.set(keyOf(c.sheet, c.row, c.col), c); for (const k of d.removedParts) o.parts.delete(k); for (const [k, v] of d.parts) o.parts.set(k, v); };
/** Keeps the records in memory: for tests, demos and prototypes. */
export function memoryStore(from?: Workbook): Store & Records & { readonly rev: number } {
  const o: Records = { cells: new Map(), parts: new Map() }, seen: string[] = [], subs = new Set<() => void>(); let rev = 0; const log: { rev: number; cells: string[]; parts: string[]; cut: boolean; moved: boolean }[] = [];
  const all = (): StoreState => ({ rev: rev ? String(rev) : '', full: true, cells: [...o.cells.values()], parts: [...o.parts], seen });
  if (from) { const r = toRecords(from); for (const c of r.cells) o.cells.set(keyOf(c.sheet, c.row, c.col), c); for (const [k, v] of r.parts) o.parts.set(k, v); rev = 1; }
  return { ...o, get rev() { return rev; }, poll: 0,
    load(since) { const n = Number(since), l = log.filter((x) => x.rev > n); if (!since || n < rev - log.length || l.some((x) => x.cut)) return { ...all(), moved: !since || l.some((x) => x.moved) || n < rev - log.length }; return { rev: String(rev), full: false, moved: l.some((x) => x.moved), seen, cells: [...new Set(l.flatMap((x) => x.cells))].map((k) => o.cells.get(k)!), parts: [...new Set(l.flatMap((x) => x.parts))].map((k) => [k, o.parts.get(k)]) }; },
    save(d) { if (seen[0] === d.id) return { rev: String(rev) }; if (d.base !== (rev ? String(rev) : '')) return { conflict: true }; d = JSON.parse(JSON.stringify(d)); change(o, d); rev++; seen.unshift(d.id); seen.length = Math.min(seen.length, 30); log.push({ rev, cells: d.cells.map((c) => keyOf(c.sheet, c.row, c.col)), parts: d.parts.map((p) => p[0]), cut: d.removed.length + d.removedParts.length > 0, moved: d.moved }); if (log.length > 500) log.shift(); queueMicrotask(() => { for (const f of subs) f(); }); return { rev: String(rev) }; },
    subscribe(f) { subs.add(f); return () => { subs.delete(f); }; },
  };
}
/** @internal Apply a change to records held elsewhere. */
export const applyRecords = change;
/** @internal */ export const recordMap = (l: { cells: CellRecord[]; parts: PartRecord[] }): Records => ({ cells: new Map(l.cells.map((c) => [keyOf(c.sheet, c.row, c.col), c])), parts: new Map(l.parts) });

// ---- over HTTP ----------------------------------------------------------------------------------------------------
export interface HttpStoreOptions { headers?: Record<string, string> | (() => Record<string, string> | Promise<Record<string, string>>); fetch?: typeof fetch; /** Milliseconds between looks for changes by others; 4000 by default, 0 for never. */ poll?: number }
/** In the browser: a store behind a route made with `storeHandler`. */
export function httpStore(url: string, o: HttpStoreOptions = {}): Store {
  const call = async (u: string, init: RequestInit): Promise<any> => {
    const h = typeof o.headers === 'function' ? await o.headers() : o.headers, r = await (o.fetch ?? fetch)(u, { cache: 'no-store', credentials: 'same-origin', ...init, headers: { ...h, ...(init.headers as Record<string, string>) } });
    if (!r.ok) { let m = ''; try { m = (await r.json()).error; } catch { /* not ours */ } throw Object.assign(new Error(m || `The server answered ${r.status}.`), { refused: r.status >= 400 && r.status < 500 && r.status !== 408 && r.status !== 429, status: r.status }); } return r.json();
  };
  return { key: url, poll: o.poll ?? 4000, load: (since) => call(since ? url + (url.includes('?') ? '&' : '?') + 'since=' + encodeURIComponent(since) : url, {}), save: (d) => { const body = JSON.stringify(d); return call(url, { method: 'POST', body, headers: { 'content-type': 'application/json' }, keepalive: body.length < 60000 /* also arrives when the page is closed */ }); } };
}
const whole = (n: unknown, max: number) => Number.isInteger(n) && (n as number) >= 0 && (n as number) < max, place = (s: unknown, r: unknown, c: unknown) => Number.isSafeInteger(s) && (s as number) > 0 && whole(r, 1048576) && whole(c, 16384);
/** A change from outside, reduced to what is valid, or null. */
export function checkStoreChange(d: any): StoreChange | null {
  if (!d || typeof d !== 'object' || typeof d.id !== 'string' || !/^[\w-]{4,64}$/.test(d.id) || typeof d.base !== 'string' || d.base.length > 100 || ![d.cells, d.removed, d.parts, d.removedParts].every(Array.isArray)) return null; const cells: CellRecord[] = [], parts: PartRecord[] = [];
  for (const c of d.cells) {
    if (!c || typeof c !== 'object' || !place(c.sheet, c.row, c.col)) return null; const v = c.value ?? null, err = v !== null && typeof v === 'object'; if (err ? !errorFromCode(v.error) : !['string', 'number', 'boolean'].includes(typeof v) && v !== null) return null; if (typeof v === 'string' && v.length > 1e6) return null;
    if (c.formula !== undefined && (typeof c.formula !== 'string' || c.formula.length > 65536)) return null; const o: CellRecord = { sheet: c.sheet, row: c.row, col: c.col, value: err ? { error: v.error } : v }; if (c.formula) o.formula = c.formula; if (Array.isArray(c.array) && c.array.length === 2 && whole(c.array[0], 1048577) && whole(c.array[1], 16385) && c.array[0] && c.array[1]) o.array = [c.array[0], c.array[1]];
    if (c.style) o.style = cleanStyle(c.style); if (c.extra) { const x = cleanExtra(c.extra); if (x) o.extra = x; } if (c.spilled === true) o.spilled = true; cells.push(o);
  }
  for (const k of d.removed) if (!Array.isArray(k) || k.length !== 3 || !place(k[0], k[1], k[2])) return null; for (const k of d.removedParts) if (typeof k !== 'string' || !PART.test(k)) return null;
  for (const p of d.parts) { if (!Array.isArray(p) || typeof p[0] !== 'string') return null; const m = PART.exec(p[0]); if (!m) return null; const k = m[1] ?? m[5]; let v = p[1]; if (k === 'sheets' && m[1]) { if (!Array.isArray(v) || !v.length || !v.every((n) => place(n, 0, 0))) return null; } else if (k === 'locale' && m[1]) { if (!Array.isArray(v) || v.some((x) => typeof x !== 'string')) return null; } else if (k) { v = cleanSetting(!!m[1], k, v); if (v === undefined) continue; } else if (!v || typeof v !== 'object') return null; parts.push([p[0], v]); }
  return { id: d.id, base: d.base, moved: !!d.moved, cells, removed: d.removed, parts, removedParts: d.removedParts };
}
/** The route behind `httpStore`, for Next.js route handlers and anything else with `Request` and `Response`. `find` returns the store for a request, after checking who is asking; return null to refuse, or `{ ...store, save: undefined }` for someone who may only look. */
export function storeHandler<Context = unknown>(find: (req: Request, context: Context) => Store | null | undefined | Promise<Store | null | undefined>, o: { /** Largest accepted change; 20 MB by default. */ maxBytes?: number } = {}): { GET(req: Request, context: Context): Promise<Response>; POST(req: Request, context: Context): Promise<Response> } {
  const say = (v: unknown, status = 200) => new Response(JSON.stringify(v), { status, headers: { 'content-type': 'application/json', 'cache-control': 'no-store' } }), no = (status: number, error: string) => say({ error }, status), max = o.maxBytes ?? 20e6;
  return {
    async GET(req, ctx) { const s = await find(req, ctx); if (!s) return no(403, 'You have no access to this document.'); const st = await s.load(new URL(req.url).searchParams.get('since') ?? undefined); return say(s.save ? st : { ...st, readOnly: true }); },
    async POST(req, ctx) {
      const s = await find(req, ctx); if (!s?.save) return no(403, 'You can only view this document.'); if (!/^application\/json\b/i.test(req.headers.get('content-type') ?? '')) return no(415, 'Send JSON.'); if (Number(req.headers.get('content-length') ?? 0) > max) return no(413, 'This change is too large.');
      const t = await req.text(); if (t.length > max) return no(413, 'This change is too large.'); let d: StoreChange | null = null; try { d = checkStoreChange(JSON.parse(t)); } catch { /* not JSON */ } return d ? say(await s.save(d)) : no(400, 'This change could not be read.');
    },
  };
}
