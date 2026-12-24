import { cellRange, contains, inRange, intersects, MAX_COLS, MAX_ROWS, shiftRange, type Axis, type Range } from './address.js';
import { dateToSerial } from './dates.js';
import { CellError, ERR } from './errors.js';
import './formula/functions/index.js';
import type { Ref, SRef } from './formula/ast.js';
import { compile, refRange, type Formula } from './formula/formula.js';
import { EvalContext, TooLong } from './formula/evaluate.js';
import type { Scope } from './formula/values.js';
import { isMatrix, LambdaVal, RangeVal, UnionVal, type Matrix, type Scalar, type Value } from './formula/values.js';
import { CalcState, type CalcNode } from './graph.js';
import { EN, type Locale } from './locale.js';
import type { Cell, DefinedName, DimInfo, SheetMeta, SortKey, Table, WorkbookMeta } from './model.js';
import { useLocale } from './parseInput.js';
import { Sheet } from './sheet.js';
import { settleFilters } from './sortfilter.js';
import { followKeys, settleHeaders } from './tables.js';
import { StyleTable } from './style.js';

export type CellChange = [r: number, c: number, old: Cell | undefined, now: Cell | undefined];
export type DimChange = [i: number, old: DimInfo | undefined, now: DimInfo | undefined];
interface Splice { cells: (Cell | undefined)[][]; info: [number, DimInfo][] }
/** Primitive, invertible state change. A transaction is a list of these. */
export type Op =
  /** `auto` marks changes that follow from another operation in the list (references rewritten by an insert or delete). */
  | { t: 'cells'; sheet: number; ch: CellChange[]; auto?: boolean; /** The cells were put in another order. */ sorted?: Sorted }
  | { t: 'dims'; sheet: number; axis: Axis; ch: DimChange[] }
  | { t: 'meta'; sheet: number; k: keyof SheetMeta; a: any; b: any; auto?: boolean; /** Inverse of an automatic change: holds positions from before the insert or delete that is taken back next. */ late?: boolean }
  | { t: 'wb'; k: keyof WorkbookMeta; a: any; b: any; auto?: boolean; /** Inverse of an automatic change: holds positions from before the insert or delete that is taken back next. */ late?: boolean }
  /** n > 0 inserts, n < 0 deletes; `data` holds deleted content so the inverse can restore it. */
  | { t: 'splice'; sheet: number; axis: Axis; at: number; n: number; data?: Splice }
  | { t: 'addSheet'; index: number; sheet: Sheet; /** Restores a deleted sheet with its content. */ full?: boolean }
  | { t: 'delSheet'; index: number; sheet: Sheet }
  | { t: 'moveSheet'; from: number; to: number; id?: number };

/** Rows (or columns) `order` change places: `order[i]` goes to the i-th of these lines from the top. Only cells from column (row) `lo` to `hi` move. */
export interface Sorted { sheet: number; axis: Axis; lo: number; hi: number; order: number[] }
/** Where a line goes. */
export const sortedTo = (p: Sorted): ((i: number) => number) => { const slots = p.order.slice().sort((a, b) => a - b), m = new Map(p.order.map((x, i) => [x, slots[i]])); return (i) => m.get(i) ?? i; };
export type ChangeSource = 'user' | 'undo' | 'redo' | 'remote' | 'load';
export interface ChangeEvent { ops: Op[]; label: string; source: ChangeSource }
/** A cell followed through changes. `gone`: it was deleted. */
export interface Place { sheet: Sheet; r: number; c: number; gone: boolean; release: () => void }
interface Move { /** Operations before it. */ at: number; sheet: number; to: (r: number, c: number) => [number, number] | null }
export interface HistoryEntry { label: string; ops: Op[]; /** Opaque UI state (selection) captured around the change. */ before?: unknown; after?: unknown; /** Replace the recorded operations once other people's changes were merged in between. */ undoWith?: () => void; redoWith?: () => void }
type Events = { change: ChangeEvent; calc: { cells: number } };

/** A spreadsheet document: sheets, formulas, calculation, undo history. No DOM dependencies. */
/** A cell that is there only because an array spilled into it, without a format or note of its own. */
const idle = (s: Sheet, x: Cell, r: number, c: number) => !x.x && (x.made !== undefined ? x.s === x.made : !x.s && !s.rowInfo.get(r)?.s && !s.colInfo.get(c)?.s);
const named = new WeakMap<object, boolean>();
/** Formulas calculated inside one another before the inputs are done first instead. */
const DEEP = 200;
/** Leaves the formulas being calculated so that `at`, far down their inputs, is calculated first and the native stack stays short. */
class Deep { readonly held: CalcNode[] = []; readonly left: CalcNode[] = []; constructor(readonly at: CalcNode) {} }
/** Whether a formula uses defined names, also those it calls as functions. */
const usesNames = (f: Formula): boolean => { let v = named.get(f); if (v === undefined) named.set(f, (v = f.ops.some((o) => o.t === 'name') || calledNames(f).length > 0)); return v; };
export class Workbook {
  sheets: Sheet[] = [];
  styles = new StyleTable();
  meta: WorkbookMeta = { names: [], users: [], calc: { mode: 'auto' } };
  locale: Locale = EN;
  /** Name recorded for comments and created/modified-by fields. */
  user = 'User';
  /** Increments on every committed change or recalculation; handy as a cache key. */
  version = 0;
  undoStack: HistoryEntry[] = [];
  redoStack: HistoryEntry[] = [];
  historyLimit = 200;
  /** Called to capture/restore UI state with history entries. */
  captureState?: () => unknown;
  restoreState?: (s: unknown) => void;

  private nextSheetId = 1;
  private queue: CalcNode[] = [];
  private volatiles = new Set<CalcNode>();
  private epoch = 0;
  private markEpoch = 0;
  private evals = 0;
  private cycle: Set<CalcNode> | null = null;
  private cache = new Map<string, unknown>();
  private txn: { ops: Op[]; label: string; before: unknown; structural: boolean; moves?: Move[] } | null = null;
  /** @internal Other people may edit at the same time: tables then grow by inserting lines, which can be merged. */ shared = false;
  private places = new Set<Place>();
  private listeners: { [K in keyof Events]: Set<(e: Events[K]) => void> } = { change: new Set(), calc: new Set() };
  private nameIx: { src: DefinedName[]; map: Map<string, DefinedName[]>; compiled: Map<DefinedName, Formula | null> } | null = null;

  constructor(opts: { empty?: boolean; locale?: Locale } = {}) {
    if (opts.locale) this.locale = opts.locale;
    if (!opts.empty) this.sheets.push(new Sheet(this, this.nextSheetId++, 'Sheet1'));
  }

  // ---- events -------------------------------------------------------------------------------------------------
  on<K extends keyof Events>(ev: K, cb: (e: Events[K]) => void): () => void { this.listeners[ev].add(cb); return () => { this.listeners[ev].delete(cb); }; }
  private emit<K extends keyof Events>(ev: K, e: Events[K]) { for (const l of [...this.listeners[ev]]) l(e); }

  /** A cell that keeps its content when lines are inserted, deleted, sorted or shifted, e.g. while an upload is running. Call `release` when done. */
  place(sheet: Sheet, r: number, c: number): Place { const p: Place = { sheet, r, c, gone: false, release: () => { this.places.delete(p); } }; this.places.add(p); return p; }
  /** @internal Cells of a sheet were moved without inserting or deleting lines. */
  moved(sheet: Sheet, to: Move['to']) { if (this.txn && !this.loading && this.places.size) (this.txn.moves ??= []).push({ at: this.txn.ops.length, sheet: sheet.id, to }); }
  private follow(ops: readonly Op[], moves: Move[] = []) {
    if (!this.places.size) return; let k = 0;
    const go = (sheet: number, to: Move['to']) => { for (const p of this.places) if (p.sheet.id === sheet && !p.gone) { const n = to(p.r, p.c); if (n) { p.r = n[0]; p.c = n[1]; } else p.gone = true; } };
    ops.forEach((o, i) => { while (k < moves.length && moves[k].at <= i) { go(moves[k].sheet, moves[k].to); k++; } if (o.t === 'splice') { const at = (x: number) => (o.n > 0 ? (x >= o.at ? x + o.n : x) : x < o.at ? x : x < o.at - o.n ? -1 : x + o.n); go(o.sheet, (r, c) => { const n = at(o.axis === 'row' ? r : c); return n < 0 ? null : o.axis === 'row' ? [n, c] : [r, n]; }); } else if (o.t === 'cells' && o.sorted) { const p = o.sorted, to = sortedTo(p), row = p.axis === 'row'; go(o.sheet, (r, c) => { const k = row ? c : r; return k < p.lo || k > p.hi ? [r, c] : row ? [to(r), c] : [r, to(c)]; }); } else if (o.t === 'delSheet') go(o.sheet.id, () => null); });
    for (; k < moves.length; k++) go(moves[k].sheet, moves[k].to);
  }

  // ---- lookup -------------------------------------------------------------------------------------------------
  sheetById(id: number): Sheet | undefined { return this.sheets.find((s) => s.id === id); }
  sheet(name: string): Sheet | undefined { const u = name.toLowerCase(); return this.sheets.find((s) => s.name.toLowerCase() === u); }
  sheetsBetween(a: number, b: number): Sheet[] {
    let i = this.sheets.findIndex((s) => s.id === a), j = this.sheets.findIndex((s) => s.id === b);
    if (i < 0 || j < 0) return [];
    if (i > j) [i, j] = [j, i];
    return this.sheets.slice(i, j + 1);
  }
  private sheetIdOf = (name: string) => this.sheet(name)?.id;
  readonly sheetNameOf = (id: number) => this.sheetById(id)?.name;
  tableByName(name: string): (Table & { sheet: Sheet }) | null {
    const u = name.toLowerCase();
    for (const s of this.sheets) for (const t of s.meta.tables) if (t.name.toLowerCase() === u) return { ...t, sheet: s };
    return null;
  }
  /** Compiled formula of a defined name visible from a sheet. */
  resolveName(name: string, sheetId: number): Formula | null {
    if (this.nameIx?.src !== this.meta.names) {
      const map = new Map<string, DefinedName[]>();
      for (const n of this.meta.names) { const k = n.name.toUpperCase(); const l = map.get(k); if (l) l.push(n); else map.set(k, [n]); }
      this.nameIx = { src: this.meta.names, map, compiled: new Map() };
    }
    const l = this.nameIx!.map.get(name.toUpperCase());
    if (!l) return null;
    const n = l.find((x) => x.scope === sheetId) ?? l.find((x) => x.scope === undefined);
    if (!n) return null;
    let f = this.nameIx!.compiled.get(n);
    if (f === undefined) {
      // relative parts are written for A1: a cell to the left or above is written from the other side of the sheet
      const half = (o: Ref, a: 'r1' | 'c1', b: 'r2' | 'c2', max: number) => (!o[a === 'r1' ? 'ar1' : 'ac1'] && !o[b === 'r2' ? 'ar2' : 'ac2'] && Math.min(o[a], o[b]) > max / 2 ? { [a]: o[a] - max, [b]: o[b] - max } : null);
      try { f = this.compile(n.ref, 0, 0).mapRefs((o) => { const r = half(o, 'r1', 'r2', MAX_ROWS), c = half(o, 'c1', 'c2', MAX_COLS); return r || c ? { ...o, ...r, ...c } : o; }); } catch { f = null; }
      this.nameIx!.compiled.set(n, f);
    }
    return f;
  }
  resolveStructured(o: SRef, host: Sheet, r: number, c: number): (Range & { sheet: Sheet }) | CellError {
    const own = o.table === '' ? host.tableAt(r, c) : null;
    const t = o.table === '' ? own && { ...own, sheet: host } : this.tableByName(o.table);
    if (!t) return o.table === '' ? ERR.REF : ERR.NAME;
    const g = t.ref, d1 = g.r1 + (t.header ? 1 : 0), d2 = g.r2 - (t.totals ? 1 : 0);
    let c1 = g.c1, c2 = g.c2;
    const col = (n: string) => t.columns.findIndex((x) => x.name.toLowerCase() === n.toLowerCase());
    if (o.c1 !== undefined) {
      const i = col(o.c1), j = o.c2 !== undefined ? col(o.c2) : i;
      if (i < 0 || j < 0) return ERR.REF;
      c1 = g.c1 + Math.min(i, j); c2 = g.c1 + Math.max(i, j);
    }
    let r1 = Infinity, r2 = -1;
    const add = (a: number, b: number) => { r1 = Math.min(r1, a); r2 = Math.max(r2, b); };
    for (const it of o.items.length ? o.items : (['Data'] as const)) {
      if (it === 'All') add(g.r1, g.r2);
      else if (it === 'Data') add(d1, d2);
      else if (it === 'Headers') { if (!t.header) return ERR.REF; add(g.r1, g.r1); }
      else if (it === 'Totals') { if (!t.totals) return ERR.REF; add(g.r2, g.r2); }
      else { if (r < d1 || r > d2) return ERR.VALUE; add(r, r); }
    }
    return { sheet: t.sheet, r1, c1, r2, c2 };
  }

  // ---- formulas ----------------------------------------------------------------------------------------------
  /** Compile formula text (no leading `=`) hosted at a cell. Throws FormulaSyntaxError. */
  compile(text: string, r: number, c: number): Formula { return compile(text, { r, c, sheetId: this.sheetIdOf }); }
  /** Formula text including `=`, or null. */
  formulaText(sheet: Sheet, r: number, c: number): string | null {
    const f = sheet.cell(r, c)?.f;
    return f ? '=' + f.text({ r, c, sheetName: this.sheetNameOf }) : null;
  }
  /** Evaluate formula text at a cell without storing it. `host` is where relative references are anchored. */
  evaluate(text: string, sheet: Sheet, r = 0, c = 0, host: { r: number; c: number } = { r, c }): Value {
    let f: Formula;
    try { f = compile(text.replace(/^=/, ''), { ...host, sheetId: this.sheetIdOf }, this.sheets.map((s) => s.id + ':' + s.name).join('|')); } catch { return ERR.NAME; }
    return this.evalFormula(f, sheet, r, c);
  }
  /** @internal LAMBDA calls made by the formula being calculated. */ calls = 0;
  evalFormula(f: Formula, sheet: Sheet, r: number, c: number, scope?: Scope): Value {
    const was = useLocale(this.locale), n = this.calls; this.calls = 0;
    try { const cx = new EvalContext(this, sheet, r, c, f); cx.scope = scope ?? null; return cx.eval(f.ast); } catch (e) { if (e instanceof TooLong) return ERR.NUM; throw e; } finally { useLocale(was); this.calls = n; }
  }
  /** Per-recalculation memo for expensive indexes (lookup tables etc.). */
  cached<T>(key: string, build: () => T): T {
    let v = this.cache.get(key) as T | undefined;
    if (v === undefined) { v = build(); this.cache.set(key, v); }
    return v;
  }

  // ---- calculation -------------------------------------------------------------------------------------------
  private register(sheet: Sheet, r: number, c: number, cell: Cell) {
    const node: CalcNode = { sheet, r, c, cell, state: CalcState.Clean, deps: [], runs: 0 };
    cell.node = node;
    this.link(node);
  }
  private link(node: CalcNode) {
    const f = node.cell.f!, { sheet, r, c } = node;
    const add = (f: Formula, depth: number) => {
      for (const o of f.ops) {
        if (o.t === 'ref') {
          const g = refRange(o, r, c);
          if (!g || o.sheet === -1) continue;
          const sheets = o.sheet === null ? [sheet] : o.sheet2 !== undefined ? this.sheetsBetween(o.sheet, o.sheet2) : [this.sheetById(o.sheet)];
          for (const s of sheets) if (s) node.deps.push(s.deps.add(g, node));
        } else if (o.t === 'name') {
          const n = depth < 20 ? this.resolveName(o.name, o.sheet ?? sheet.id) : null;
          if (n) add(n, depth + 1);
          else { const t = this.tableByName(o.name); if (t) node.deps.push(t.sheet.deps.add(t.ref, node)); }
        } else if (o.t === 'sref') {
          const g = this.resolveStructured(o, sheet, r, c);
          if (!(g instanceof CellError)) node.deps.push(g.sheet.deps.add(g, node));
        }
      }
      if (f.symbolic) for (const nm of calledNames(f)) { const n = depth < 20 ? this.resolveName(nm, sheet.id) : null; if (n) add(n, depth + 1); }
    };
    add(f, 0);
    if (f.volatile) this.volatiles.add(node);
  }
  private unlink(node: CalcNode) {
    for (const e of node.deps) e.index.remove(e, node);
    node.deps = [];
    this.volatiles.delete(node);
  }
  private unregister(node: CalcNode) {
    this.unlink(node);
    this.clearSpill(node);
    node.sheet.blocked.delete(node);
    if (node.state === CalcState.Dirty) undirty(node);
    node.state = CalcState.Clean;
    node.cell.node = undefined;
  }
  private markNode(node: CalcNode) {
    if (node.state !== CalcState.Clean || node.cell.node !== node) return;
    if (node.cell.f!.external) return;
    dirty(node);
    this.queue.push(node);
    this.markDependents(node.sheet, node.r, node.c, node.spill);
  }
  /** Dirty everything that depends on a cell (or a block from it). */
  private markDependents(sheet: Sheet, r: number, c: number, size?: { rows: number; cols: number }) {
    const stack: { s: Sheet; r: number; c: number }[] = [];
    const push = (s: Sheet, r: number, c: number, sz?: { rows: number; cols: number }) => {
      if (!sz) stack.push({ s, r, c });
      else for (let i = 0; i < sz.rows; i++) for (let j = 0; j < sz.cols; j++) stack.push({ s, r: r + i, c: c + j });
    };
    push(sheet, r, c, size);
    while (stack.length) {
      const p = stack.pop()!;
      p.s.deps.query(p.r, p.c, (e) => {
        if (e.marked === this.markEpoch) return;
        e.marked = this.markEpoch;
        for (const n of e.nodes) if (n.state === CalcState.Clean && !n.cell.f!.external) {
          dirty(n); this.queue.push(n);
          push(n.sheet, n.r, n.c, n.spill);
        }
      });
    }
  }
  private touched(sheet: Sheet, r: number, c: number) {
    this.markDependents(sheet, r, c);
    if (sheet.blocked.size) for (const n of [...sheet.blocked]) if (n.blocked && inRange(n.blocked, r, c)) this.markNode(n);
  }
  /** Calculate everything dirty. `all` forces every formula. */
  recalc(all = false, volatile = all) {
    if (all) for (const s of this.sheets) s.each({ r1: 0, c1: 0, r2: MAX_ROWS, c2: MAX_COLS }, (x) => { if (x.node) this.markNode(x.node); });
    if (volatile || this.volatileDue) for (const n of this.volatiles) this.markNode(n);
    this.volatileDue = false; this.cache.clear();
    if (!this.queue.length) return;
    this.epoch++; this.cache.clear(); this.evals = 0; this.cycle = null;
    this.drain();
    const it = this.meta.calc;
    if (it.iterate && this.cycle) {
      const nodes = [...(this.cycle as Set<CalcNode>)];
      for (let i = 1; i < (it.maxIterations ?? 100); i++) {
        const prev = nodes.map((n) => n.cell.v);
        this.epoch++; this.markEpoch++; this.cache.clear();
        for (const n of nodes) { n.runs = 0; this.markNode(n); }
        this.drain();
        if (nodes.every((n, k) => typeof n.cell.v !== 'number' || Math.abs(n.cell.v - (typeof prev[k] === 'number' ? (prev[k] as number) : 0)) < (it.maxChange ?? 0.001))) break;
      }
    }
    this.markEpoch++;
    this.version++;
    this.emit('calc', { cells: this.evals });
  }
  private draining = false;
  private volatileDue = false;
  private drain() {
    this.draining = true;
    try { this.drainQueue(); } finally { this.draining = false; }
  }
  private drainQueue() {
    while (this.queue.length) {
      const q = this.queue; this.queue = [];
      for (const n of q) n.runs = 0;
      for (const n of q) if (n.state === CalcState.Dirty) this.ensure(n);
      this.markEpoch++;
    }
  }
  /** @internal Evaluate a dirty node, precedents first, without native recursion along static references. */
  ensure(root: CalcNode) {
    if (!this.draining && root.state === CalcState.Dirty) { // on-demand read outside a recalculation
      this.draining = true; this.epoch++; this.cache.clear();
      try { this.ensure(root); } finally { this.draining = false; this.markEpoch++; }
      return;
    }
    if (this.nested >= DEEP) throw new Deep(root);
    const stack: CalcNode[] = [root], base = this.nested === 0;
    while (stack.length) {
      const n = stack[stack.length - 1];
      if (n.state === CalcState.Clean || n.state === CalcState.Running) { stack.pop(); continue; }
      if (n.state === CalcState.Dirty) {
        undirty(n); n.state = CalcState.Waiting;
        const before = stack.length;
        for (const e of n.deps) this.pushDirty(e, stack);
        if (stack.length > before) continue;
      }
      stack.pop();
      n.state = CalcState.Running; this.nested++; let deep: Deep | null = null;
      try { this.run(n); n.state = CalcState.Clean; } catch (e) {
        if (!(e instanceof Deep)) throw e;
        n.runs--; e.held.push(n); if (!base) { e.left.push(...stack); throw e; } deep = e;
      } finally { this.nested--; }
      if (deep) { // the formulas on the way there keep the state Running meanwhile, so a real circle is still seen
        this.ensure(deep.at);
        for (const h of deep.held) if (h.state === CalcState.Running) h.state = CalcState.Waiting;
        for (const h of deep.left) stack.push(h); for (const h of deep.held) stack.push(h);
      }
    }
  }
  private pushDirty(e: CalcNode['deps'][number], stack: CalcNode[]) {
    if (e.clean === this.epoch) return;
    const sheet = e.index.owner;
    if (sheet.dirty === 0) return;
    let found = false;
    const last = Math.min(e.r2, sheet.rows.length - 1), dc = sheet.dirtyCols, lc = Math.min(e.c2, dc.length - 1);
    for (let c = e.c1; c <= lc; c++) {
      if (!dc[c]) continue; // no dirty formula anywhere in this column
      for (let r = e.r1; r <= last; r++) {
        const x = sheet.rows[r]?.[c]; if (!x) continue;
        const n = x.node ?? x.p;
        if (n && n.state !== CalcState.Clean) { found = true; if (n.state === CalcState.Dirty) stack.push(n); }
      }
    }
    if (!found) e.clean = this.epoch;
  }
  private nested = 0;
  /** @internal Calculate a formula that waits for the one being calculated: only a real circle leads back to it. */
  early(n: CalcNode): boolean {
    if (this.meta.calc.iterate) return false; if (this.nested >= DEEP) throw new Deep(n);
    this.nested++; n.state = CalcState.Running;
    try { this.run(n); n.state = CalcState.Clean; } catch (e) { if (e instanceof Deep) { n.runs--; e.held.push(n); } else n.state = CalcState.Clean; throw e; } finally { this.nested--; }
    return true;
  }
  /** @internal A read hit a cell that is itself being calculated. */
  circular(n: CalcNode): Scalar {
    if (this.meta.calc.iterate) { (this.cycle ??= new Set()).add(n); return typeof n.cell.v === 'number' ? n.cell.v : 0; }
    throw ERR.CIRC;
  }
  private run(n: CalcNode) {
    this.evals++;
    const f = n.cell.f!;
    if (n.ran !== this.epoch) { n.ran = this.epoch; n.runs = 0; } // each read inside a transaction counts anew
    if (++n.runs > 25) { this.clearSpill(n); n.cell.v = ERR.CIRC; return; }
    let v = this.evalFormula(f, n.sheet, n.r, n.c);
    if (v instanceof UnionVal) v = v.areas.length === 1 ? v.areas[0] : ERR.VALUE;
    if (v instanceof LambdaVal) v = ERR.CALC;
    if (v instanceof RangeVal) { try { v = v.rows === 1 && v.cols === 1 ? v.at(0, 0) : v.toMatrix(v.rows === MAX_ROWS || v.cols === MAX_COLS); } catch (e) { if (!(e instanceof CellError)) throw e; v = e; } }
    if (f.cse) v = fitCse(isMatrix(v) ? v : [[v as Scalar]], f.cse);
    if (isMatrix(v)) {
      if (v.length === 1 && v[0].length === 1) v = v[0][0];
      else if (!v.length || !v[0].length) v = ERR.CALC;
      else { this.spill(n, v); return; }
    }
    if (n.spill) this.clearSpill(n);
    if (n.blocked) { n.blocked = undefined; n.sheet.blocked.delete(n); }
    n.cell.v = clean(v as Scalar);
  }
  private spill(n: CalcNode, m: Matrix) {
    const { sheet, r, c } = n, R = m.length, C = m[0].length;
    const g: Range = { r1: r, c1: c, r2: r + R - 1, c2: c + C - 1 };
    let ok = g.r2 < MAX_ROWS && g.c2 < MAX_COLS && !sheet.meta.merges.some((x) => intersects(x, g));
    if (ok && !n.cell.f!.cse && sheet.meta.tables.some((t) => intersects(t.ref, g))) ok = false;
    const out = new Set<CalcNode>(); // a Ctrl+Shift+Enter array has a fixed place, so results that spilled there give way
    if (ok) sheet.each(g, (x, i, j) => { if (i === r && j === c) return; if (n.cell.f!.cse && !x.f && x.p && x.p !== n && !x.p.cell.f?.cse) out.add(x.p); else if (x.f || (x.p ? x.p !== n : x.v !== null)) ok = false; });
    if (ok) for (const q of out) { q.blocked = { r1: q.r, c1: q.c, r2: q.r + q.spill!.rows - 1, c2: q.c + q.spill!.cols - 1 }; this.clearSpill(q); q.cell.v = ERR.SPILL; sheet.blocked.add(q); this.spillChanged(sheet, [[q.r, q.c]]); }
    if (!ok) {
      this.clearSpill(n);
      n.cell.v = ERR.SPILL; n.blocked = g; sheet.blocked.add(n);
      return;
    }
    if (n.blocked) { n.blocked = undefined; sheet.blocked.delete(n); }
    const changed: [number, number][] = [];
    const old = n.spill;
    if (old && (old.rows > R || old.cols > C)) {
      for (let i = 0; i < old.rows; i++) for (let j = 0; j < old.cols; j++) if ((i >= R || j >= C) && this.unspill(n, r + i, c + j)) changed.push([r + i, c + j]);
    }
    n.spill = { rows: R, cols: C };
    n.cell.v = clean(m[0][0]);
    for (let i = 0; i < R; i++) {
      const row = (sheet.rows[r + i] ??= []);
      for (let j = 0; j < C; j++) {
        if (!i && !j) continue;
        const v = clean(m[i][j] ?? null);
        let x = row[c + j];
        if (!x) { const s = sheet.rowInfo.get(r + i)?.s ?? sheet.colInfo.get(c + j)?.s ?? 0; x = row[c + j] = { v: null, s, made: s }; }
        if (x.v !== v || x.p !== n) { x.v = v; x.p = n; changed.push([r + i, c + j]); }
      }
    }
    if (c + C > sheet.colCount) sheet.colCount = c + C;
    if (changed.length) this.spillChanged(sheet, changed);
  }
  private spillChanged(sheet: Sheet, changed: [number, number][]) {
    this.epoch++; this.markEpoch++; this.cache.clear();
    for (const [r, c] of changed) this.markDependents(sheet, r, c);
  }
  private unspill(n: CalcNode, r: number, c: number): boolean {
    const x = n.sheet.rows[r]?.[c];
    if (!x || x.p !== n) return false;
    x.p = undefined; x.v = null;
    if (idle(n.sheet, x, r, c)) delete n.sheet.rows[r][c];
    return true;
  }
  private clearSpill(n: CalcNode) {
    const s = n.spill;
    if (!s) return;
    n.spill = undefined;
    const changed: [number, number][] = [];
    for (let i = 0; i < s.rows; i++) for (let j = 0; j < s.cols; j++) if ((i || j) && this.unspill(n, n.r + i, n.c + j)) changed.push([n.r + i, n.c + j]);
    if (changed.length) {
      this.spillChanged(n.sheet, changed);
      if (n.sheet.blocked.size) for (const b of [...n.sheet.blocked]) if (b !== n && b.blocked && changed.some(([r, c]) => inRange(b.blocked!, r, c))) this.markNode(b);
    }
  }
  /** Re-index every formula, e.g. after rows moved or names changed. */
  private rebuild(dirtyAll: boolean) {
    this.volatiles.clear(); this.queue = []; this.volatileDue = true;
    for (const s of this.sheets) { s.deps.clear(); s.dirty = 0; s.dirtyCols = []; s.blocked.clear(); }
    const nodes: CalcNode[] = [];
    for (const s of this.sheets) for (let r = 0; r < s.rows.length; r++) {
      const row = s.rows[r]; if (!row) continue;
      for (let c = 0; c < row.length; c++) {
        const x = row[c]; if (!x) continue;
        if (x.p) { x.p = undefined; x.v = null; if (idle(s, x, r, c)) { delete row[c]; continue; } }
        if (x.f) { const had = x.node?.spill || x.node?.blocked; x.node = { sheet: s, r, c, cell: x, state: CalcState.Clean, deps: [], runs: 0 }; nodes.push(x.node); if (had && !dirtyAll) (x.node as any).again = true; }
        else x.node = undefined;
      }
    }
    for (const n of nodes) this.link(n);
    this.markEpoch++;
    for (const n of nodes) if (dirtyAll || (n as any).again) this.markNode(n);
  }

  // ---- transactions ------------------------------------------------------------------------------------------
  /** Group changes into one undo step; recalculates and emits `change` once at the end. Rolls back if `fn` throws. */
  /** Called with the operations of each user change before it is kept; throw an `EditError` to reject and roll back the change. */
  readonly checks = new Set<(ops: readonly Op[]) => void>();
  transact<T>(label: string, fn: () => T): T {
    if (this.txn) return fn();
    this.txn = { ops: [], label, before: this.captureState?.(), structural: false };
    let out: T;
    try { out = fn(); settleHeaders(this, this.txn.ops); settleFilters(this, this.txn.ops); if (this.txn.ops.length) for (const f of this.checks) f(this.txn.ops); } catch (e) {
      const ops = this.txn.ops, st = this.txn.structural; this.txn = null;
      for (let i = ops.length - 1; i >= 0; i--) this.applyOp(invert(ops[i]));
      if (st) this.rebuild(true);
      this.recalc();
      throw e;
    }
    const { ops, before, structural, moves } = this.txn;
    this.txn = null;
    if (!ops.length) return out; this.moves = moves;
    if (structural) this.rebuild(true);
    this.undoStack.push({ label, ops, before, after: undefined });
    if (this.undoStack.length > this.historyLimit) this.undoStack.shift();
    this.redoStack = [];
    this.finish(ops, label, 'user');
    this.undoStack[this.undoStack.length - 1].after = this.captureState?.();
    return out;
  }
  /** Run a follow-up change (e.g. row auto-fit) that undoes together with the previous one. */
  amend(fn: () => void) {
    if (this.txn) { fn(); return; }
    const last = this.undoStack[this.undoStack.length - 1];
    this.transact('Adjust', fn);
    const top = this.undoStack[this.undoStack.length - 1];
    if (last && top !== last) { this.undoStack.pop(); last.ops.push(...top.ops); last.after = top.after; }
  }
  private moves: Move[] | undefined;
  private finish(ops: Op[], label: string, source: ChangeSource) {
    const mv = this.moves; this.moves = undefined; this.follow(ops, mv);
    if (this.meta.calc.mode === 'auto') this.recalc();
    this.version++;
    this.emit('change', { ops, label, source });
  }
  get inTransaction() { return this.txn !== null; }
  get canUndo() { return this.undoStack.length > 0; }
  get canRedo() { return this.redoStack.length > 0; }
  undo(): boolean {
    const h = this.undoStack[this.undoStack.length - 1];
    if (!h) return false;
    const swap = h.undoWith, ops = swap ? this.capture(swap) : h.ops.slice().reverse().map(invert);
    if (swap) { h.ops = ops.slice().reverse().map(invert); h.undoWith = h.redoWith = undefined; } else this.replay(ops);
    this.undoStack.pop(); this.redoStack.push(h);
    this.finish(ops, h.label, 'undo');
    this.restoreState?.(h.before);
    return true;
  }
  redo(): boolean {
    const h = this.redoStack[this.redoStack.length - 1];
    if (!h) return false;
    if (h.redoWith) { h.ops = this.capture(h.redoWith); h.undoWith = h.redoWith = undefined; } else this.replay(h.ops);
    this.redoStack.pop(); this.undoStack.push(h);
    this.finish(h.ops, h.label, 'redo');
    this.restoreState?.(h.after);
    return true;
  }
  private replay(ops: Op[]) {
    let structural = false;
    for (const o of ops) if (this.applyOp(o)) structural = true;
    if (structural) this.rebuild(true);
  }
  /** @internal Run changes and return their operations without touching history or notifying. */
  capture(fn: () => void): Op[] {
    this.txn = { ops: [], label: '', before: undefined, structural: false };
    try { fn(); } catch (e) { const { ops, structural } = this.txn; this.txn = null; for (let i = ops.length - 1; i >= 0; i--) this.applyOp(invert(ops[i])); if (structural) this.rebuild(true); throw e; }
    const { ops, structural } = this.txn; this.txn = null; if (structural) this.rebuild(true); return ops;
  }
  /** @internal */ rollback(ops: Op[]) { this.replay(ops.slice().reverse().map(invert)); }
  /** @internal */ announce(ops: Op[], label: string, source: ChangeSource) { this.finish(ops, label, source); }
  /** @internal */ insertSheet(id: number, name: string, index: number): Sheet { const s = new Sheet(this, id, name); this.transact('Insert Sheet', () => this.push({ t: 'addSheet', index: Math.min(index, this.sheets.length), sheet: s })); return s; }
  /** Apply operations from elsewhere (a collaborator) without adding them to local history. */
  applyOps(ops: Op[], source: ChangeSource = 'remote') { this.replay(ops); this.finish(ops, 'Remote change', source); }
  clearHistory() { this.undoStack = []; this.redoStack = []; }
  /** Load content without history. `keepValues` trusts cached formula results. */
  load(fn: () => void, keepValues = false) {
    const saved = this.txn;
    this.txn = { ops: [], label: 'load', before: undefined, structural: true };
    this.loading = true;
    try { fn(); } finally { this.txn = saved; this.loading = false; }
    this.rebuild(!keepValues);
    this.recalc();
    if (this.later.size) { const l = [...this.later.values()]; this.later.clear(); this.load(() => { for (const f of l) f(); }, true); return; }
    this.version++;
    this.emit('change', { ops: [], label: 'Load', source: 'load' });
  }
  private loading = false;
  private later = new Map<unknown, () => void>();
  /** @internal Run `fn` once the workbook being loaded has been calculated; does nothing outside `load`. */
  afterLoad(fn: () => void, key: unknown = fn) { if (this.loading) this.later.set(key, fn); }

  private deriving = 0;
  private push(op: Op) {
    if (!this.txn) throw new Error('Mutations must run inside workbook.transact()');
    if (!this.loading) {
      if (this.deriving && (op.t === 'cells' || op.t === 'meta' || op.t === 'wb')) op.auto = true;
      const last = this.txn.ops[this.txn.ops.length - 1];
      if (op.t === 'cells' && last?.t === 'cells' && !op.sorted && !last.sorted && last.sheet === op.sheet && last.auto === op.auto) { for (const c of op.ch) last.ch.push(c); }
      else if (op.t === 'dims' && last?.t === 'dims' && last.sheet === op.sheet && last.axis === op.axis) { for (const c of op.ch) last.ch.push(c); }
      else this.txn.ops.push(op);
    }
    if (this.applyOp(op)) this.txn.structural = true;
  }
  /** Execute one primitive. Returns true when the graph must be rebuilt. */
  private applyOp(op: Op): boolean {
    switch (op.t) {
      case 'cells': {
        const s = this.sheetById(op.sheet); if (!s) return false;
        for (const [r, c, , now] of op.ch) this.store(s, r, c, now);
        return false;
      }
      case 'dims': {
        const s = this.sheetById(op.sheet); if (!s) return false;
        const m = op.axis === 'row' ? s.rowInfo : s.colInfo;
        for (const [i, , now] of op.ch) if (now) m.set(i, now); else m.delete(i);
        s.invalidateGeometry();
        if (op.axis === 'row' && op.ch.some(([, a, b]) => !!(a?.hidden || a?.filtered) !== !!(b?.hidden || b?.filtered))) this.markSubtotals(s, op.ch);
        return false;
      }
      case 'meta': {
        const s = this.sheetById(op.sheet); if (!s) return false;
        s.meta = { ...s.meta, [op.k]: op.b };
        if (op.k === 'defaultRowHeight' || op.k === 'defaultColWidth') s.invalidateGeometry();
        if (op.k === 'merges') { if (s.blocked.size) for (const n of [...s.blocked]) this.markNode(n); this.markSpills(s, op.b ?? [], op.a ?? []); }
        if (op.k === 'name') { this.nameIx = null; if (this.meta.names.length) this.relinkSymbolic(); } // names are read again: they may use the sheet's name
        if (op.k === 'tables') { this.relinkTables(s, op.a ?? [], op.b ?? []); this.markSpills(s, (op.b ?? []).map((t: Table) => t.ref), (op.a ?? []).map((t: Table) => t.ref)); if (s.blocked.size) for (const n of [...s.blocked]) this.markNode(n); }
        return false;
      }
      case 'wb':
        this.meta = { ...this.meta, [op.k]: op.b };
        if (op.k === 'names') this.relinkSymbolic();
        return false;
      case 'splice': { const s = this.sheetById(op.sheet); if (s) this.splice(s, op); return true; }
      case 'addSheet': this.nameIx = null; this.sheets.splice(op.index, 0, op.sheet); return true;
      case 'delSheet': this.nameIx = null; this.sheets.splice(this.sheets.findIndex((s) => s.id === op.sheet.id), 1); return true;
      case 'moveSheet': { const [s] = this.sheets.splice(op.from, 1); this.sheets.splice(op.to, 0, s); return true; }
    }
  }
  private store(s: Sheet, r: number, c: number, now: Cell | undefined) {
    const row = s.rows[r], old = row?.[c];
    if (this.loading) { if (now) { (s.rows[r] ??= [])[c] = now; if (c >= s.colCount) s.colCount = c + 1; } else if (row) delete row[c]; return; }
    if (old && now && old !== now && old.f === now.f && old.x?.links === now.x?.links && (old.f || (old.p ? now.v === null : old.v === now.v))) {
      // formatting/annotation change only: keep the calculation state
      const n = old.node;
      now.v = old.v; now.p = old.p; now.node = n;
      if (n) { n.cell = now; old.node = undefined; }
      if (old.p) { old.p = undefined; old.v = null; }
      row![c] = now;
      return;
    }
    const hollow = (x: Cell | undefined) => !x || (x.v === null && !x.f && !x.p);
    if (hollow(old) && hollow(now)) { // an empty cell gained or lost formatting
      if (now) { (s.rows[r] ??= [])[c] = now; if (c >= s.colCount) s.colCount = c + 1; } else if (row) delete row[c];
      return;
    }
    this.volatileDue = true;
    let owner: CalcNode | undefined;
    if (old?.node) this.unregister(old.node);
    if (old?.p) { owner = old.p; old.p = undefined; old.v = null; }
    if (now) {
      now.p = undefined;
      (s.rows[r] ??= [])[c] = now;
      if (c >= s.colCount) s.colCount = c + 1;
      if (now.f) { this.register(s, r, c, now); this.markNode(now.node!); }
    } else if (row) { delete row[c]; }
    if (owner) this.markNode(owner);
    this.touched(s, r, c);
  }
  /** SUBTOTAL/AGGREGATE ignore hidden rows, so visibility changes dirty formulas over them. */
  private markSubtotals(s: Sheet, ch: DimChange[]) {
    this.volatileDue = true;
    for (const [r] of ch) { const row = s.rows[r]; if (row) for (let c = 0; c < row.length; c++) if (row[c]) this.markDependents(s, r, c); }
  }
  /** Arrays that spill into places which became part of a merge or table must give way. */
  private markSpills(s: Sheet, now: Range[], was: Range[]) {
    if (this.txn?.structural || this.loading) return;
    for (const g of now) if (!was.some((x) => x === g || contains(x, g))) s.each(g, (x) => { const n = x.p ?? (x.node?.spill ? x.node : undefined); if (n) this.markNode(n); });
  }
  private relinkSymbolic() {
    this.volatileDue = true;
    if (this.txn?.structural || this.loading) return;
    for (const s of this.sheets) s.each({ r1: 0, c1: 0, r2: MAX_ROWS, c2: MAX_COLS }, (x) => { if (x.node && x.f!.symbolic) { this.unlink(x.node); this.link(x.node); this.markNode(x.node); } });
  }
  /** Formulas with structured references, after the tables of a sheet changed. A table that only became longer or shorter leaves alone the formulas that use their own row. */
  private relinkTables(s: Sheet, a: Table[], b: Table[]) {
    const sig = (t: Table) => `${t.name}|${t.header}|${t.totals}|${t.ref.r1}|${t.ref.c1}|${t.ref.c2}`, len = new Map<string, { a: Range; b: Range; d1: number; d2: number }>(); let far = a.length !== b.length;
    for (let i = 0; !far && i < a.length; i++) {
      const x = a[i], y = b[i]; if (x === y) continue; if (x.id !== y.id || sig(x) !== sig(y) || (x.columns !== y.columns && (x.columns.length !== y.columns.length || x.columns.some((q, k) => q.name !== y.columns[k].name)))) far = true;
      else if (x.ref.r2 !== y.ref.r2) len.set(y.name.toLowerCase(), { a: x.ref, b: y.ref, d1: y.ref.r1 + (y.header ? 1 : 0), d2: Math.min(x.ref.r2, y.ref.r2) - (y.totals ? 1 : 0) });
    }
    if (far) { this.relinkSymbolic(); return; } if (!len.size) return;
    this.volatileDue = true; if (this.txn?.structural || this.loading) return; const tabs = [...len.values()];
    for (const q of this.sheets) q.each({ r1: 0, c1: 0, r2: MAX_ROWS, c2: MAX_COLS }, (x, r, c) => {
      const f = x.f; if (!x.node || !f!.symbolic) return;
      const far = usesNames(f!) || f!.ops.some((o) => { if (o.t !== 'sref') return false; const t = o.table ? len.get(o.table.toLowerCase()) : q === s ? tabs.find((g) => inRange(g.a, r, c) || inRange(g.b, r, c)) : undefined; return !!t && !(o.items.length === 1 && o.items[0] === 'ThisRow' && r >= t.d1 && r <= t.d2); });
      if (far) { this.unlink(x.node); this.link(x.node); this.markNode(x.node); }
    });
  }
  private splice(s: Sheet, op: Extract<Op, { t: 'splice' }>) {
    const { axis, at, n } = op, info = axis === 'row' ? s.rowInfo : s.colInfo;
    const next = new Map<number, DimInfo>();
    if (n > 0) {
      if (axis === 'row') { if (at < s.rows.length || op.data?.cells.length) { while (s.rows.length < at) s.rows.length = at; s.rows = n < 5000 ? (s.rows.splice(at, 0, ...blank(n, op.data?.cells)), s.rows) : s.rows.slice(0, at).concat(blank(n, op.data?.cells), s.rows.slice(at)); trimRows(s); } }
      else for (let r = 0; r < Math.max(s.rows.length, op.data?.cells.length ?? 0); r++) {
        const ins = op.data?.cells[r]; let row = s.rows[r];
        if (!row) { if (!ins?.length) continue; row = s.rows[r] = []; }
        if (row.length <= at && !ins?.length) continue;
        if (row.length < at) row.length = at;
        row.splice(at, 0, ...blankCells(n, ins));
      }
      for (const [i, d] of info) next.set(i >= at ? i + n : i, d);
      for (const [i, d] of op.data?.info ?? []) next.set(i, d);
      if (axis === 'col') s.colCount = Math.min(MAX_COLS, s.colCount + n);
    } else {
      const k = -n, data: Splice = { cells: [], info: [] };
      if (axis === 'row') data.cells = s.rows.splice(at, k);
      else for (let r = 0; r < s.rows.length; r++) { const row = s.rows[r]; if (row && row.length > at) { const cut = row.splice(at, k); if (cut.some(Boolean)) data.cells[r] = cut; } }
      // spilled values are recomputed, never restored
      data.cells.forEach((row, j) => { if (row) for (let i = 0; i < row.length; i++) { const x = row[i]; if (x?.p) { if (!(axis === 'row' ? idle(s, x, at + j, i) : idle(s, x, j, at + i))) row[i] = { v: null, s: x.s, x: x.x }; else delete row[i]; } } });
      for (const [i, d] of info) if (i < at) next.set(i, d); else if (i < at + k) data.info.push([i, d]); else next.set(i - k, d);
      op.data = data;
      if (axis === 'col') { s.colCount = 0; for (const row of s.rows) if (row && row.length > s.colCount) s.colCount = row.length; }
    }
    if (axis === 'row') s.rowInfo = next; else s.colInfo = next;
    s.invalidateGeometry();
  }

  // ---- primitive mutators (inside transact) ------------------------------------------------------------------
  putCell(s: Sheet, r: number, c: number, now: Cell | undefined) {
    if (r < 0 || c < 0 || r >= MAX_ROWS || c >= MAX_COLS) return;
    if (this.loading) { this.store(s, r, c, now); return; }
    const old = s.cell(r, c);
    if (!old && !now) return;
    if (now?.f) { const f = now.f.mapRefs((o) => (o.dead || refRange(o, r, c) ? o : { ...o, dead: true })); if (f !== now.f) now = { ...now, f }; } // pushed off the sheet by a copy or sort: #REF! for good
    const keep = old?.p ? (!idle(s, old, r, c) ? { v: null, s: old.s, x: old.x } : undefined) : old;
    this.push({ t: 'cells', sheet: s.id, ch: [[r, c, keep, now]] });
  }
  /** Put the cells of some lines in another order. Formulas keep their relative shape: references to their own row travel with them. */
  permute(s: Sheet, p: Sorted) {
    const row = p.axis === 'row', to = p.order.slice().sort((a, b) => a - b), hi = Math.min(p.hi, (row ? s.colCount : s.rowCount) - 1), at = (i: number, k: number) => (row ? [i, k] : [k, i]) as [number, number], ch: CellChange[] = []; let plain = false;
    p.order.forEach((from, i) => { if (from !== to[i]) for (let k = p.lo; k <= hi; k++) {
      const old = s.cell(...at(to[i], k)), x = s.cell(...at(from, k)), [r, c] = at(to[i], k); if (!x && !old) continue; let now: Cell | undefined = x && (x.p ? { v: null, s: x.s, x: x.x } : { v: x.v, f: x.f, s: x.s, x: x.x });
      if (x?.p || old?.p) plain = true; if (now?.f) { const f = now.f.mapRefs((o) => (o.dead || refRange(o, r, c) ? o : { ...o, dead: true })); if (f !== now.f) { plain = true; now = { ...now, f }; } }
      ch.push([r, c, old?.p ? (!idle(s, old, r, c) ? { v: null, s: old.s, x: old.x } : undefined) : old, now]);
    } });
    if (plain) { this.moved(s, (r, c) => { const k = row ? c : r; return k < p.lo || k > p.hi ? [r, c] : row ? [sortedTo(p)(r), c] : [r, sortedTo(p)(c)]; }); this.push({ t: 'cells', sheet: s.id, ch }); } else this.push({ t: 'cells', sheet: s.id, ch, sorted: p }); // what can't be moved back exactly is sent cell by cell
  }
  putDim(s: Sheet, axis: Axis, i: number, patch: Partial<DimInfo> | null) {
    const m = axis === 'row' ? s.rowInfo : s.colInfo, old = m.get(i);
    let now: DimInfo | undefined;
    if (patch) {
      const d: any = { ...old, ...patch }; if (patch.size !== undefined && !patch.fit) delete d.fit;
      for (const k in d) if (d[k] === undefined || d[k] === false || (k === 's' && !d[k]) || (k === 'level' && !d[k])) delete d[k];
      now = Object.keys(d).length ? d : undefined;
    }
    if (old !== now) this.push({ t: 'dims', sheet: s.id, axis, ch: [[i, old, now]] });
  }
  /** Change one sheet setting. Outside a transaction it becomes its own undo step. */
  setMeta<K extends keyof SheetMeta>(s: Sheet, k: K, v: SheetMeta[K]) { if (s.meta[k] !== v) this.step(META_LABEL[k], { t: 'meta', sheet: s.id, k, a: s.meta[k], b: v }); }
  /** Change one workbook setting. Outside a transaction it becomes its own undo step. */
  setWb<K extends keyof WorkbookMeta>(k: K, v: WorkbookMeta[K]) { if (this.meta[k] !== v) this.step(META_LABEL[k], { t: 'wb', k, a: this.meta[k], b: v }); }
  private step(label = 'Change Setting', op: Op) { if (this.txn) this.push(op); else this.transact(label, () => this.push(op)); }

  /** Insert (n>0) or delete (n<0) rows/columns, rewriting every affected reference, range and object. */
  spliceAxis(s: Sheet, axis: Axis, at: number, n: number) {
    if (!n) return;
    this.push({ t: 'splice', sheet: s.id, axis, at, n });
    // hosts are already in their new position; recover the old one to resolve relative references
    const back = (i: number) => (n > 0 ? (i >= at + n ? i - n : i) : i >= at ? i - n : i);
    this.deriving++;
    try {
    this.rewriteFormulas((sheet, r, c, f) => {
      const or = sheet === s && axis === 'row' ? back(r) : r, oc = sheet === s && axis === 'col' ? back(c) : c;
      return this.moveRefs(f, sheet.id, or, oc, r, c, (sid, g) => (sid === s.id ? shiftRange(g, axis, at, n) : g));
    });
    this.rewriteMeta(s, (sid, g) => (sid === s.id ? shiftRange(g, axis, at, n) : g));
    } finally { this.deriving--; }
  }
  /** Apply `fn` to every stored formula; differing results are written back. */
  rewriteFormulas(fn: (sheet: Sheet, r: number, c: number, f: Formula) => Formula) {
    for (const sheet of this.sheets) {
      const ch: CellChange[] = [];
      sheet.each({ r1: 0, c1: 0, r2: MAX_ROWS, c2: MAX_COLS }, (x, r, c) => { if (x.f) { const f = fn(sheet, r, c, x.f); if (f !== x.f) ch.push([r, c, x, { v: x.v, f, s: x.s, x: x.x }]); } });
      if (ch.length) this.push({ t: 'cells', sheet: sheet.id, ch });
    }
  }
  /** Rebase a formula from host (or,oc) to (r,c), sending each referenced rectangle through `map` (null = deleted). */
  moveRefs(f: Formula, hostSheet: number, or: number, oc: number, r: number, c: number, map: (sheet: number, g: Range) => (Range & { sheet?: number }) | null, newHostSheet = hostSheet): Formula {
    return f.mapRefs((o) => {
      if (o.dead || o.sheet === -1) return o;
      const g = refRange(o, or, oc);
      if (!g) return o;
      const sid = o.sheet ?? hostSheet;
      const m = map(sid, g);
      if (!m) return { ...o, dead: true };
      const target = m.sheet ?? sid;
      const sheet = target === newHostSheet && o.sheet === null ? null : target;
      const nx: Ref = { ...o, sheet, r1: o.ar1 ? m.r1 : m.r1 - r, r2: o.ar2 ? m.r2 : m.r2 - r, c1: o.ac1 ? m.c1 : m.c1 - c, c2: o.ac2 ? m.c2 : m.c2 - c };
      return nx.r1 === o.r1 && nx.r2 === o.r2 && nx.c1 === o.c1 && nx.c2 === o.c2 && nx.sheet === o.sheet ? o : nx;
    });
  }
  /** Rewrite a formula text through the same mapping (for CF, validation, names, chart references). */
  mapText(text: string, sheetId: number, map: (sheet: number, g: Range) => (Range & { sheet?: number }) | null, or = 0, oc = 0, r = or, c = oc): string {
    try {
      const f = this.compile(text, or, oc), g = this.moveRefs(f, sheetId, or, oc, r, c, map);
      return g === f && or === r && oc === c ? text : g.text({ r, c, sheetName: this.sheetNameOf });
    } catch { return text; }
  }
  /** The formula of a calculated column after cells moved. It is written for the first data row; when that is gone or lost its cells, another row stands in for it. `row`: where a row goes. */
  columnFormula(text: string, sheetId: number, d: { r1: number; r2: number; c: number }, map: (sheet: number, g: Range) => (Range & { sheet?: number }) | null, to: { r1: number; c: number; sheetId?: number }, row: (r: number) => number | null = (r) => r): string {
    try {
      const f = this.compile(text, d.r1, d.c), lost = (g: Formula) => g.ops.filter((o) => o.t === 'ref' && o.sheet !== -1 && !refRange(o, to.r1, to.c)).length; let best: Formula | null = null;
      for (const r of new Set([d.r1, d.r1 + 1, (d.r1 + d.r2) >> 1, d.r2 - 1, d.r2])) { if (r < d.r1 || r > d.r2) continue; const n = row(r); if (n === null) continue; const g = this.moveRefs(f, sheetId, r, d.c, n, to.c, map, to.sheetId); if (!best || lost(g) < lost(best)) best = g; if (lost(g) <= lost(f)) break; }
      if (best && lost(best) > lost(f)) { const g = this.moveRefs(f, sheetId, d.r1, d.c, to.r1, to.c, map, to.sheetId); if (lost(g) < lost(best)) best = g; } // rows that went further than the cells they use
      best ??= f; return best === f && to.r1 === d.r1 && to.c === d.c ? text : best.text({ r: to.r1, c: to.c, sheetName: this.sheetNameOf });
    } catch { return text; }
  }
  /** Send all range-like metadata through a mapping after cells moved on sheet `s`. */
  rewriteMeta(s: Sheet, map: (sheet: number, g: Range) => (Range & { sheet?: number }) | null, textOnly = false, texts = map) {
    const own = (g: Range): Range | null => { if (textOnly) return g; const m = map(s.id, g); return m && { r1: m.r1, c1: m.c1, r2: m.r2, c2: m.c2 }; };
    const list = <T extends { ranges: Range[] }>(l: T[], fx: (t: T, from: Range, to: Range) => T): T[] => {
      let ch = false;
      const out: T[] = [];
      for (const t of l) {
        const ranges = t.ranges.map(own);
        if (ranges.every((g, i) => g && g.r1 === t.ranges[i].r1 && g.c1 === t.ranges[i].c1 && g.r2 === t.ranges[i].r2 && g.c2 === t.ranges[i].c2)) { const n = fx(t, t.ranges[0], t.ranges[0]); if (n !== t) ch = true; out.push(n); continue; }
        ch = true;
        const keep = ranges.filter((g): g is Range => !!g);
        if (keep.length) out.push(fx({ ...t, ranges: keep }, t.ranges[0], keep[0]));
      }
      return ch ? out : l;
    };
    const text = (t: string, sid: number, from?: Range, to?: Range) => this.mapText(t, sid, texts, from?.r1, from?.c1, to?.r1, to?.c1);
    const m = s.meta;
    const merges = m.merges.map(own).filter((g): g is Range => !!g && (g.r1 !== g.r2 || g.c1 !== g.c2));
    if (merges.length !== m.merges.length || merges.some((g, i) => !contains(g, m.merges[i]) || !contains(m.merges[i], g))) this.setMeta(s, 'merges', merges);
    const cfText = (r: any, from: Range, to: Range, sid: number) => {
      const p: any = {};
      for (const k of ['f1', 'f2', 'formula']) if (typeof r[k] === 'string') { const n = text(r[k], sid, from, to); if (n !== r[k]) p[k] = n; }
      return Object.keys(p).length ? { ...r, ...p } : r;
    };
    this.setMeta(s, 'cf', list(m.cf, (r, a, b) => cfText(r, a, b, s.id)));
    this.setMeta(s, 'dv', list(m.dv, (r, a, b) => cfText(r, a, b, s.id)));
    const criteria = (cols: Record<number, any>, ref: Range, g: Range) => { const o: Record<number, any> = {}; for (const k in cols) { const x = ref.c1 + +k, q = own({ r1: ref.r1, r2: ref.r2, c1: x, c2: x }); if (q) o[q.c1 - g.c1] = cols[k]; } return o; };
    const sorted = (l: SortKey[] | undefined, ref: Range) => { const n = l?.flatMap((k) => { const q = own({ r1: ref.r1, r2: ref.r2, c1: k.col, c2: k.col }); return q ? [{ ...k, col: q.c1 }] : []; }); return n?.length ? { sort: n } : { sort: undefined }; };
    if (m.filter) {
      const g = own(m.filter.ref);
      if (!g) this.setMeta(s, 'filter', null);
      else if (g.c1 !== m.filter.ref.c1 || g.r1 !== m.filter.ref.r1 || g.r2 !== m.filter.ref.r2 || g.c2 !== m.filter.ref.c2) {
        this.setMeta(s, 'filter', { ...m.filter, ref: g, cols: criteria(m.filter.cols, m.filter.ref, g), ...(m.filter.sort ? sorted(m.filter.sort, m.filter.ref) : {}) });
      }
    }
    const first = (t: { ref: Range; header: boolean }) => t.ref.r1 + (t.header ? 1 : 0);
    /** Columns whose formulas follow the cells they use. `old`: the table before, with its columns at `from`. */
    const calc = (cols: Table['columns'], old: Table, now: { ref: Range; header: boolean }, sid: number, moves: boolean) => { let ch = false; const l = cols.map((q, i) => { const k = q.formula ? old.columns.findIndex((x) => x.id === q.id) : -1; if (k < 0) return q; const c = old.ref.c1 + k, n = this.columnFormula(q.formula!, sid, { r1: first(old), r2: Math.max(first(old), old.ref.r2 - (old.totals ? 1 : 0)), c }, texts, { r1: first(now), c: now.ref.c1 + i }, moves ? (r) => own(cellRange(r, c))?.r1 ?? null : undefined); if (n === q.formula) return q; ch = true; return { ...q, formula: n }; }); return ch ? l : cols; };
    if (m.tables.length && !textOnly) {
      const tables: Table[] = []; let ch = false;
      for (const t of m.tables) {
        const g = own(t.ref);
        if (!g) { ch = true; continue; }
        if (g.r1 === t.ref.r1 && g.c1 === t.ref.c1 && g.r2 === t.ref.r2 && g.c2 === t.ref.c2) { const columns = calc(t.columns, t, t, s.id, true); if (columns !== t.columns) ch = true; tables.push(columns === t.columns ? t : { ...t, columns }); continue; }
        ch = true;
        // columns: keep those that survive, in order; new gaps become new columns
        const cols: Table['columns'] = new Array(g.c2 - g.c1 + 1);
        t.columns.forEach((col, i) => { const x = own({ r1: t.ref.r1, r2: t.ref.r2, c1: t.ref.c1 + i, c2: t.ref.c1 + i }); if (x && x.c1 >= g.c1 && x.c1 <= g.c2 && !cols[x.c1 - g.c1]) cols[x.c1 - g.c1] = col; });
        const used = new Set(cols.filter(Boolean).map((x) => x.name.toLowerCase()));
        for (let i = 0; i < cols.length; i++) if (!cols[i]) { let k = 1; while (used.has(`column${k}`)) k++; used.add(`column${k}`); /* same id for everyone applying this insert */ let n = k; while (cols.some((x) => x?.id === `${t.id}-${n}`) || t.columns.some((x) => x.id === `${t.id}-${n}`)) n++; cols[i] = { id: `${t.id}-${n}`, name: `Column${k}` }; }
        const headerLost = t.header && !own({ ...t.ref, r2: t.ref.r1 });
        const totalsLost = t.totals && !own({ ...t.ref, r1: t.ref.r2 });
        tables.push({ ...t, ref: g, columns: calc(cols, t, { ref: g, header: t.header && !headerLost }, s.id, true), header: t.header && !headerLost, totals: t.totals && !totalsLost, filter: t.filter && headerLost ? null : t.filter ? { ...t.filter, ref: g, cols: criteria(t.filter.cols, t.ref, g), ...(t.filter.sort ? sorted(t.filter.sort, t.ref) : {}) } : t.filter });
      }
      if (ch) this.setMeta(s, 'tables', tables);
    }
    if (m.print && !textOnly) { // the print area, repeated lines and page breaks stay with their cells
      const p = m.print, n = { ...p }, line = (a: number, b: number) => own({ r1: a, r2: b, c1: 0, c2: MAX_COLS - 1 }), side = (a: number, b: number) => own({ r1: 0, r2: MAX_ROWS - 1, c1: a, c2: b });
      if (p.area) { const g = own(p.area); if (g) n.area = g; else delete n.area; }
      if (p.areas) { n.areas = p.areas.flatMap((a) => { const g = own(a); return g ? [g] : []; }); if (!n.area && n.areas.length) n.area = n.areas.shift(); if (!n.areas.length) delete n.areas; }
      if (p.titleRows) { const g = line(...p.titleRows); if (g) n.titleRows = [g.r1, g.r2]; else delete n.titleRows; }
      if (p.titleCols) { const g = side(...p.titleCols); if (g) n.titleCols = [g.c1, g.c2]; else delete n.titleCols; }
      if (p.breaks) { n.breaks = [...new Set(p.breaks.flatMap((b) => { const g = line(b, b); return g && g.r1 > 0 ? [g.r1] : []; }))]; if (!n.breaks.length) delete n.breaks; }
      if (p.colBreaks) { n.colBreaks = [...new Set(p.colBreaks.flatMap((b) => { const g = side(b, b); return g && g.c1 > 0 ? [g.c1] : []; }))]; if (!n.colBreaks.length) delete n.colBreaks; }
      if (JSON.stringify(n) !== JSON.stringify(p)) this.setMeta(s, 'print', n);
    }
    const pt = (r: number, c: number) => own(cellRange(r, c));
    if (m.sparklines.length) this.setMeta(s, 'sparklines', m.sparklines.flatMap((k) => { const g = pt(k.r, k.c); return g ? [{ ...k, r: g.r1, c: g.c1 }] : []; }));
    if (m.pivots.length) this.setMeta(s, 'pivots', m.pivots.map((p) => { const g = pt(p.r, p.c); return g ? { ...p, r: g.r1, c: g.c1, extent: p.extent && (own(p.extent) ?? undefined) } : p; }));
    if (m.drawings.length) this.setMeta(s, 'drawings', m.drawings.map((d) => { const g = pt(d.anchor.r, d.anchor.c); return g && (g.r1 !== d.anchor.r || g.c1 !== d.anchor.c) ? { ...d, anchor: { ...d.anchor, r: g.r1, c: g.c1 } } : d; }));
    // reference texts anywhere in the workbook that may point at `s`
    for (const sh of this.sheets) {
      if (sh !== s || textOnly) { const l = sh.meta.tables.map((t) => { const columns = calc(t.columns, t, t, sh.id, false); return columns === t.columns ? t : { ...t, columns }; }); if (l.some((t, i) => t !== sh.meta.tables[i])) this.setMeta(sh, 'tables', l); }
      const dr = sh.meta.drawings.map((d) => {
        if (d.kind !== 'chart') return d;
        const tx = (x?: string) => (x === undefined ? undefined : text(x, sh.id));
        const series = d.chart.series.map((q) => { const n = { ...q, name: q.name && /^=|[!:$[]/.test(q.name) ? tx(q.name) : q.name, values: tx(q.values)!, categories: tx(q.categories), sizes: tx(q.sizes) }; return n.values === q.values && n.categories === q.categories && n.name === q.name && n.sizes === q.sizes ? q : n; });
        const source = tx(d.chart.source);
        return series.some((q, i) => q !== d.chart.series[i]) || source !== d.chart.source ? { ...d, chart: { ...d.chart, series, source } } : d;
      });
      if (dr.some((d, i) => d !== sh.meta.drawings[i])) this.setMeta(sh, 'drawings', dr);
      const sp = sh.meta.sparklines.map((k) => { const n = text(k.data, sh.id); return n === k.data ? k : { ...k, data: n }; });
      if (sp.some((d, i) => d !== sh.meta.sparklines[i])) this.setMeta(sh, 'sparklines', sp);
      if (sh !== s) for (const key of ['cf', 'dv'] as const) {
        const l = (sh.meta[key] as any[]).map((r) => cfText(r, r.ranges[0], r.ranges[0], sh.id));
        if (l.some((x, i) => x !== sh.meta[key][i])) this.setMeta(sh, key, l as any);
      }
      const pv = sh.meta.pivots.map((p) => { const n = p.source.includes(':') ? text(p.source, sh.id) : p.source; return n === p.source ? p : { ...p, source: n }; });
      if (pv.some((d, i) => d !== sh.meta.pivots[i])) this.setMeta(sh, 'pivots', pv);
    }
    const names = this.meta.names.map((n) => { const t = text(n.ref, n.scope ?? this.sheets[0].id); return t === n.ref ? n : { ...n, ref: t }; });
    if (names.some((n, i) => n !== this.meta.names[i])) this.setWb('names', names);
  }

  // ---- sheets ------------------------------------------------------------------------------------------------
  uniqueSheetName(base = 'Sheet'): string {
    const m = /^(.*?)(?: \((\d+)\))?$/.exec(base)!;
    if (base !== 'Sheet' && !this.sheet(base)) return base;
    for (let i = base === 'Sheet' ? 1 : 2; ; i++) { const n = base === 'Sheet' ? `Sheet${i}` : `${m[1].slice(0, 26)} (${i})`; if (!this.sheet(n)) return n; }
  }
  static invalidSheetName(name: string): string | null {
    if (!name.trim()) return 'The name cannot be blank.';
    if (name.length > 31) return 'The name cannot exceed 31 characters.';
    if (/[\\/?*[\]:]/.test(name)) return 'The name cannot contain \\ / ? * [ ] or :';
    if (/^'|'$/.test(name)) return 'The name cannot start or end with an apostrophe.';
    return null;
  }
  /** Enter a block of values in one undo step. Text is taken as typed when it starts with `=`; other text stays text. */
  setRange(s: Sheet, r: number, c: number, rows: readonly (readonly (Scalar | Date | undefined)[])[]) {
    const w = rows.reduce((m, x) => Math.max(m, x.length), 1); this.transact('Set Cells', () => followKeys(s, { r1: r, c1: c, r2: r + Math.max(1, rows.length) - 1, c2: c + w - 1 }, () => rows.forEach((row, i) => row.forEach((v, j) => {
      if (v === undefined) return; const o = s.cell(r + i, c + j), st = s.styleId(r + i, c + j);
      if (typeof v === 'string' && v.length > 1 && v[0] === '=') { this.putCell(s, r + i, c + j, { v: null, s: st, x: o?.x, f: this.compile(v.slice(1), r + i, c + j) }); return; }
      const d = v instanceof Date, n = d ? dateToSerial(v) : v; if (n === null && !st && !o?.x) { if (o) this.putCell(s, r + i, c + j, undefined); return; }
      this.putCell(s, r + i, c + j, { v: n, s: d && !this.styles.get(st).nf ? this.styles.patch(st, { nf: (n as number) % 1 ? 'm/d/yyyy h:mm' : 'm/d/yyyy' }) : st, x: o?.x });
    }))));
  }
  addSheet(name?: string, index = this.sheets.length): Sheet {
    const s = new Sheet(this, this.nextSheetId++, name ?? this.uniqueSheetName());
    const go = () => this.push({ t: 'addSheet', index, sheet: s });
    if (this.txn) go(); else this.transact('Insert Sheet', go);
    return s;
  }
  removeSheet(s: Sheet) {
    if (this.sheets.filter((x) => !x.meta.hidden && x !== s).length === 0) throw new Error('A workbook must contain at least one visible sheet.');
    this.transact('Delete Sheet', () => {
      this.deriving++;
      try {
      this.rewriteFormulas((_h, _r, _c, f) => f.mapOps((o) => {
        if (o.t !== 'ref' || (o.sheet !== s.id && o.sheet2 !== s.id)) return o; if (typeof o.sheet !== 'number' || o.sheet2 === undefined || o.sheet === o.sheet2) return { ...o, dead: true };
        // Sheet1:Sheet3 without its end becomes the sheets that are left
        const i = this.sheets.findIndex((x) => x.id === o.sheet), j = this.sheets.findIndex((x) => x.id === o.sheet2), d = i < j ? 1 : -1, a = o.sheet === s.id ? this.sheets[i + d].id : o.sheet, b = o.sheet2 === s.id ? this.sheets[j - d].id : o.sheet2;
        return { ...o, sheet: a, sheet2: a === b ? undefined : b };
      }));
      const names = this.meta.names.filter((n) => n.scope !== s.id);
      if (names.length !== this.meta.names.length) this.setWb('names', names);
      } finally { this.deriving--; }
      this.push({ t: 'delSheet', index: this.sheets.indexOf(s), sheet: s });
    });
  }
  renameSheet(s: Sheet, name: string) {
    const bad = Workbook.invalidSheetName(name) ?? (this.sheet(name) && this.sheet(name) !== s ? 'That name is already taken.' : null);
    if (bad) throw new Error(bad);
    if (name === s.name) return;
    this.transact('Rename Sheet', () => {
      // texts stored outside cells hold the name literally: compile before, print after
      const redo: (() => void)[] = [];
      const re = (t: string | undefined, sid: number, r = 0, c = 0): (() => string | undefined) => {
        if (!t || !t.includes('!')) return () => t;
        try { const f = this.compile(t, r, c); if (!f.ops.some((o) => 'sheet' in o && o.sheet === s.id)) return () => t; void sid; return () => f.text({ r, c, sheetName: this.sheetNameOf }); } catch { return () => t; }
      };
      const names = this.meta.names.map((n) => ({ n, f: re(n.ref, 0) }));
      if (names.length) redo.push(() => this.setWb('names', names.map(({ n, f }) => ({ ...n, ref: f()! }))));
      for (const sh of this.sheets) {
        const dr = sh.meta.drawings.map((d) => (d.kind === 'chart' ? { d, src: re(d.chart.source, 0), ser: d.chart.series.map((q) => ({ q, n: re(q.name, 0), v: re(q.values, 0), c: re(q.categories, 0), z: re(q.sizes, 0) })) } : { d }));
        if (dr.some((x) => 'ser' in x)) redo.push(() => this.setMeta(sh, 'drawings', dr.map((x) => (x.d.kind === 'chart' && 'ser' in x ? { ...x.d, chart: { ...x.d.chart, source: x.src!(), series: x.ser!.map((y) => ({ ...y.q, name: y.n(), values: y.v()!, categories: y.c(), sizes: y.z() })) } } : x.d))));
        if (sh.meta.sparklines.length) { const l = sh.meta.sparklines.map((k) => ({ k, f: re(k.data, 0) })); redo.push(() => this.setMeta(sh, 'sparklines', l.map(({ k, f }) => ({ ...k, data: f()! })))); }
        if (sh.meta.pivots.length) { const l = sh.meta.pivots.map((k) => ({ k, f: re(k.source, 0) })); redo.push(() => this.setMeta(sh, 'pivots', l.map(({ k, f }) => ({ ...k, source: f()! })))); }
        if (sh.meta.tables.some((t) => t.columns.some((q) => q.formula?.includes('!')))) { const l = sh.meta.tables.map((t) => ({ t, f: t.columns.map((q, i) => re(q.formula, 0, t.ref.r1 + (t.header ? 1 : 0), t.ref.c1 + i)) })); redo.push(() => this.setMeta(sh, 'tables', l.map(({ t, f }) => ({ ...t, columns: t.columns.map((q, i) => (q.formula ? { ...q, formula: f[i]() } : q)) })))); }
        for (const key of ['cf', 'dv'] as const) {
          if (!sh.meta[key].length) continue;
          const l = (sh.meta[key] as any[]).map((k) => ({ k, f: ['f1', 'f2', 'formula'].filter((p) => typeof k[p] === 'string').map((p) => [p, re(k[p], 0, k.ranges[0].r1, k.ranges[0].c1)] as const) }));
          redo.push(() => this.setMeta(sh, key, l.map(({ k, f }) => ({ ...k, ...Object.fromEntries(f.map(([p, g]) => [p, g()])) })) as any));
        }
      }
      this.setMeta(s, 'name', name);
      redo.forEach((f) => f());
      // formulas that named a missing sheet may now resolve
      this.rewriteFormulas((_h, _r, _c, f) => f.mapOps((o) => (o.t === 'ref' && o.sheet === -1 && o.sheetName?.toLowerCase() === name.toLowerCase() ? { ...o, sheet: s.id, sheetName: undefined } : o)));
    });
  }
  moveSheet(from: number, to: number) { if (from !== to) this.transact('Move Sheet', () => this.push({ t: 'moveSheet', from, to, id: this.sheets[from].id })); }
  /** Mark every formula dirty, e.g. after registering custom functions. */
  invalidateAll() { this.rebuild(true); this.recalc(); this.emit('change', { ops: [], label: 'Recalculate', source: 'load' }); }
  /** @internal */ reserveSheetId(id: number) { if (id >= this.nextSheetId) this.nextSheetId = id + 1; }
  /** @internal Separate number ranges keep sheets added by different people apart. */ seedSheetIds(id: number) { this.nextSheetId = id; }
  /** @internal Create a sheet with a given id while loading. */
  loadSheet(name: string, id = this.nextSheetId): Sheet { this.reserveSheetId(id); const s = new Sheet(this, id, name); this.sheets.push(s); return s; }
}

const META_LABEL: Record<string, string | undefined> = { names: 'Change Names', gridlines: 'Gridlines', headings: 'Headings', showFormulas: 'Show Formulas', showZeros: 'Show Zeros', tabColor: 'Tab Color', hidden: 'Hide Sheet', protection: 'Protect Sheet', protected: 'Protect Workbook', calc: 'Calculation Options', print: 'Page Setup', freeze: 'Freeze Panes', drawings: 'Edit Object', pivots: 'Edit PivotTable', sparklines: 'Sparklines', cf: 'Conditional Formatting', dv: 'Data Validation' };

/** Columns a node covered when it was marked, so the per-column counts stay balanced if its spill changes. */
function dirty(n: CalcNode) {
  n.state = CalcState.Dirty; n.sheet.dirty++;
  const w = (n.span = n.spill?.cols ?? 1), d = n.sheet.dirtyCols;
  for (let i = n.c; i < n.c + w; i++) { while (d.length <= i) d.push(0); d[i]++; }
}
function undirty(n: CalcNode) { n.sheet.dirty--; const d = n.sheet.dirtyCols; for (let i = n.c; i < n.c + (n.span ?? 1); i++) d[i]--; }

let uidN = 0;
export const uid = () => (Date.now().toString(36) + (uidN++).toString(36) + Math.random().toString(36).slice(2, 6));
const clean = (v: Scalar): Scalar => (v === null ? 0 : typeof v === 'number' ? (Number.isFinite(v) ? (v === 0 ? 0 : v) : ERR.NUM) : v);
const blank = (n: number, data?: (Cell | undefined)[][]) => { const a: (Cell | undefined)[][] = new Array(n); if (data) for (let i = 0; i < data.length; i++) if (data[i]) a[i] = data[i]; return a; };
const blankCells = (n: number, data?: (Cell | undefined)[]) => { const a: (Cell | undefined)[] = new Array(n); if (data) for (let i = 0; i < data.length; i++) a[i] = data[i]; return a; };
function trimRows(s: Sheet) { if (s.rows.length > MAX_ROWS) s.rows.length = MAX_ROWS; }
function fitCse(m: Matrix, size: { rows: number; cols: number }): Matrix {
  return Array.from({ length: size.rows }, (_, i) => Array.from({ length: size.cols }, (_, j) => {
    const row = m.length === 1 ? m[0] : m[i];
    return row ? (row.length === 1 ? row[0] : j < row.length ? row[j] : ERR.NA) : ERR.NA;
  }));
}
function calledNames(f: Formula): string[] {
  const out: string[] = [];
  const go = (n: any) => { if (!n || typeof n !== 'object') return; if (n.t === 'call') out.push(n.name); for (const k of ['a', 'b', 'f']) if (n[k]) go(n[k]); if (n.args) n.args.forEach(go); };
  go(f.ast);
  return out;
}
export function invert(op: Op): Op {
  switch (op.t) {
    case 'cells': return { ...op, auto: undefined, ...(op.sorted ? { sorted: { ...op.sorted, order: op.sorted.order.map((x, i) => [x, i] as const).sort((a, b) => a[0] - b[0]).map((x, _, l) => l[x[1]][0]) } } : {}), ch: op.ch.slice().reverse().map(([r, c, a, b]) => [r, c, b, a] as CellChange) };
    case 'dims': return { ...op, ch: op.ch.slice().reverse().map(([i, a, b]) => [i, b, a] as DimChange) };
    case 'meta': return { ...op, auto: op.late, late: op.auto, a: op.b, b: op.a };
    case 'wb': return { ...op, auto: op.late, late: op.auto, a: op.b, b: op.a };
    case 'splice': return { ...op, n: -op.n, data: op.n < 0 ? op.data : undefined };
    case 'addSheet': return { ...op, t: 'delSheet' };
    case 'delSheet': return { ...op, t: 'addSheet', full: true };
    case 'moveSheet': return { ...op, from: op.to, to: op.from };
  }
}
