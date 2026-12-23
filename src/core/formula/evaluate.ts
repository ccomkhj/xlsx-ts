import { CellError, ERR } from '../errors.js';
import { intersect, MAX_COLS, MAX_ROWS } from '../address.js';
import type { Workbook } from '../workbook.js';
import type { Sheet } from '../sheet.js';
import type { BinOp, NameRef, Node, Ref, SRef } from './ast.js';
import { bool, compare, num, scalar, str } from './coerce.js';
import { refRange, type Formula } from './formula.js';
import { getFunction, type FnSpec } from './registry.js';
import { isMatrix, isRef, isScalar, LambdaVal, MAX_CELLS, OMITTED, RangeVal, trimRange, UnionVal, type Matrix, type Scalar, type Scope, type Value } from './values.js';

const MAX_DEPTH = 1200;

/** Everything a function needs to know about where and when it runs. */
export class EvalContext {
  scope: Scope | null = null;
  depth = 0;
  constructor(readonly wb: Workbook, readonly sheet: Sheet, readonly r: number, readonly c: number, public formula: Formula) {}

  /** Evaluate an AST node. References are returned as RangeVal; errors are returned, not thrown. */
  eval(n: Node): Value {
    try { return this.ev(n); } catch (e) { if (e instanceof CellError) return e; if (e instanceof RangeError) return ERR.CALC; throw e; }
  }
  private ev(n: Node): Value {
    switch (n.t) {
      case 'lit': return n.v;
      case 'arr': return n.v;
      case 'op': return this.operand(n.i);
      case 'missing': return null;
      case 'bin': return this.bin(n.op, this.ev(n.a), this.ev(n.b));
      case 'neg': return lift1(this.ev(n.a), (v) => -num(v));
      case 'pct': return lift1(this.ev(n.a), (v) => num(v) / 100);
      case 'pos': { const v = this.ev(n.a); return v; }
      case 'at': return this.implicit(this.ev(n.a));
      case 'spill': {
        const v = this.ev(n.a);
        if (!(v instanceof RangeVal)) return ERR.REF;
        v.at(0, 0); // force evaluation of the anchor
        const g = v.sheet.spillAt(v.r1, v.c1);
        return g && g.r1 === v.r1 && g.c1 === v.c1 ? new RangeVal(v.sheet, g.r1, g.c1, g.r2, g.c2) : ERR.REF;
      }
      case 'range': {
        const a = this.ev(n.a), b = this.ev(n.b);
        if (a instanceof CellError) return a;
        if (b instanceof CellError) return b;
        if (!(a instanceof RangeVal && b instanceof RangeVal) || a.sheet !== b.sheet) return ERR.VALUE;
        return new RangeVal(a.sheet, Math.min(a.r1, b.r1), Math.min(a.c1, b.c1), Math.max(a.r2, b.r2), Math.max(a.c2, b.c2));
      }
      case 'union': {
        const a = this.ev(n.a), b = this.ev(n.b);
        if (a instanceof CellError) return a;
        if (b instanceof CellError) return b;
        const l = areas(a), m = areas(b);
        return l && m ? new UnionVal([...l, ...m]) : ERR.VALUE;
      }
      case 'isect': {
        const a = this.ev(n.a), b = this.ev(n.b);
        if (a instanceof CellError) return a;
        if (b instanceof CellError) return b;
        const l = areas(a), m = areas(b);
        if (!l || !m) return ERR.VALUE;
        const out: RangeVal[] = [];
        for (const x of l) for (const y of m) { const g = x.sheet === y.sheet && intersect(x, y); if (g) out.push(new RangeVal(x.sheet, g.r1, g.c1, g.r2, g.c2)); }
        return out.length === 0 ? ERR.NULL : out.length === 1 ? out[0] : new UnionVal(out);
      }
      case 'call': return this.callFn(n.name, n.args);
      case 'invoke': {
        const f = this.ev(n.f);
        if (f instanceof CellError) return f;
        if (!(f instanceof LambdaVal)) return ERR.VALUE;
        return this.call(f, n.args.map((a) => (a.t === 'missing' ? OMITTED : this.eval(a))));
      }
    }
  }
  lookupScope(name: string): Value | undefined {
    const u = name.toUpperCase();
    for (let s = this.scope; s; s = s.next) if (s.name === u) return s.value;
    return undefined;
  }
  private operand(i: number): Value {
    const o = this.formula.ops[i];
    switch (o.t) {
      case 'ref': return this.ref(o);
      case 'name': return this.name(o);
      case 'sref': return this.structured(o);
      case 'ext': return ERR.REF;
    }
  }
  private ref(o: Ref): Value {
    if (o.sheet === -1) return ERR.REF;
    const sheet = o.sheet === null ? this.sheet : this.wb.sheetById(o.sheet);
    const g = refRange(o, this.r, this.c);
    if (!sheet || !g) return ERR.REF;
    if (o.sheet2 !== undefined) {
      const sheets = this.wb.sheetsBetween(o.sheet!, o.sheet2);
      return sheets.length ? new UnionVal(sheets.map((s) => new RangeVal(s, g.r1, g.c1, g.r2, g.c2))) : ERR.REF;
    }
    const v = new RangeVal(sheet, g.r1, g.c1, g.r2, g.c2);
    return o.trim ? trimRange(v, o.trim, o.trim) ?? ERR.REF : v;
  }
  private name(o: NameRef): Value {
    if (o.sheet === undefined && !o.sheetName) { const s = this.lookupScope(o.name); if (s !== undefined) return s; }
    if (o.sheet === -1) return ERR.REF;
    const f = this.wb.resolveName(o.name, o.sheet ?? this.sheet.id);
    if (f) return this.withFormula(f, null, () => this.eval(f.ast));
    const t = this.wb.tableByName(o.name);
    if (t) return this.structured({ t: 'sref', table: o.name, items: [] });
    const fn = getFunction(o.name.toUpperCase()); // eta-reduced function, e.g. BYROW(x, SUM)
    if (fn && !fn.lazy) { const l = new LambdaVal([], { t: 'missing' }, null, this, (args) => this.apply(fn, args)); l.name = fn.name; return l; }
    return ERR.NAME;
  }
  private structured(o: SRef): Value {
    const g = this.wb.resolveStructured(o, this.sheet, this.r, this.c);
    if (g instanceof CellError) return g;
    return new RangeVal(g.sheet, g.r1, g.c1, g.r2, g.c2);
  }
  /** Run `fn` with another formula (and lambda scope) current. */
  withFormula<T>(f: Formula, scope: Scope | null, fn: () => T): T {
    const pf = this.formula, ps = this.scope;
    if (++this.depth > MAX_DEPTH) { this.depth--; throw ERR.NUM; }
    this.formula = f; this.scope = scope;
    try { return fn(); } finally { this.formula = pf; this.scope = ps; this.depth--; }
  }
  withBinding<T>(name: string, value: Value, fn: () => T): T {
    const ps = this.scope;
    this.scope = { name: name.toUpperCase(), value, next: ps };
    try { return fn(); } finally { this.scope = ps; }
  }
  /** Invoke a LAMBDA value with already evaluated arguments. */
  call(f: LambdaVal, args: Value[]): Value {
    if (f.native) { try { return f.native(args); } catch (e) { if (e instanceof CellError) return e; throw e; } }
    if (args.length > f.params.length) return ERR.VALUE;
    if (++this.wb.calls > 1e7) throw new TooLong();
    let scope = f.scope;
    for (let i = 0; i < f.params.length; i++) {
      if (i >= args.length && !f.params[i].optional) return ERR.VALUE;
      scope = { name: f.params[i].name.toUpperCase(), value: i < args.length ? args[i] : OMITTED, next: scope };
    }
    try { return this.withFormula(f.host as Formula, scope, () => this.eval(f.body)); } catch (e) { if (e instanceof CellError) return e; throw e; }
  }
  private callFn(name: string, args: Node[]): Value {
    const fn = getFunction(name);
    if (!fn || this.scope) {
      const l = this.lookupScope(name) ?? (fn ? undefined : this.namedLambda(name));
      if (l instanceof LambdaVal) return this.call(l, args.map((a) => (a.t === 'missing' ? OMITTED : this.eval(a))));
      if (l instanceof CellError) return l;
      if (!fn) return ERR.NAME;
    }
    if (args.length < fn.min || args.length > fn.max) return ERR.VALUE;
    if (fn.lazy) return fn.lazy(args, this);
    const vals: Value[] = new Array(args.length);
    for (let i = 0; i < args.length; i++) vals[i] = this.eval(args[i]);
    return this.apply(fn, vals);
  }
  private namedLambda(name: string): Value | undefined {
    const f = this.wb.resolveName(name, this.sheet.id);
    return f ? this.withFormula(f, null, () => this.eval(f.ast)) : undefined;
  }
  /** Apply a function spec to evaluated arguments, handling broadcasting and error propagation. */
  apply(fn: FnSpec, args: Value[]): Value {
    let lifted = false;
    const a = args as any[];
    for (let i = 0; i < a.length; i++) {
      const kind = kindAt(fn, i);
      let v = a[i] as Value;
      if (kind === 'a') continue;
      if (kind === 'm') {
        if (v instanceof CellError) return v;
        if (isRef(v)) a[i] = v instanceof UnionVal ? (v.areas.length === 1 ? v.areas[0].toMatrix() : ERR.VALUE) : v.toMatrix(v.rows === MAX_ROWS || v.cols === MAX_COLS);
        if (a[i] instanceof CellError) return a[i];
        continue;
      }
      if (v instanceof RangeVal) v = a[i] = v.r1 === v.r2 && v.c1 === v.c2 ? v.at(0, 0) : v.toMatrix(v.rows === MAX_ROWS || v.cols === MAX_COLS);
      else if (v instanceof UnionVal) return ERR.VALUE;
      else if (v instanceof LambdaVal) return ERR.VALUE;
      if (isMatrix(v)) { if (v.length === 1 && v[0].length === 1) v = a[i] = v[0][0]; else { lifted = true; continue; } }
      if (v instanceof CellError && kind === 's') { if (!lifted && !a.slice(i + 1).some((x) => isMatrix(x) || isRef(x))) return v; }
    }
    if (!lifted) {
      for (let i = 0; i < a.length; i++) if (a[i] instanceof CellError && kindAt(fn, i) === 's') return a[i];
      try { return fn.fn(a, this); } catch (e) { if (e instanceof CellError) return e; throw e; }
    }
    let R = 1, C = 1;
    const ks = a.map((_, i) => kindAt(fn, i));
    a.forEach((v, i) => { if ((ks[i] === 's' || ks[i] === 'e') && isMatrix(v)) { R = Math.max(R, v.length); C = Math.max(C, v[0].length); } });
    if (R * C > MAX_CELLS) return ERR.NUM;
    const out: Matrix = [];
    for (let i = 0; i < R; i++) {
      const row: Scalar[] = [];
      for (let j = 0; j < C; j++) {
        const one = new Array(a.length);
        let err: CellError | null = null;
        for (let p = 0; p < a.length; p++) {
          const v = a[p];
          if ((ks[p] === 's' || ks[p] === 'e') && isMatrix(v)) one[p] = pick(v, i, j); else one[p] = v;
          if (err === null && ks[p] === 's' && one[p] instanceof CellError) err = one[p];
        }
        if (err) { row.push(err); continue; }
        try { row.push(scalar(fn.fn(one, this))); } catch (e) { if (e instanceof CellError) row.push(e); else throw e; }
      }
      out.push(row);
    }
    return out;
  }
  bin(op: BinOp, a: Value, b: Value): Value {
    if (a instanceof RangeVal && a.r1 === a.r2 && a.c1 === a.c2) a = a.at(0, 0);
    if (b instanceof RangeVal && b.r1 === b.r2 && b.c1 === b.c2) b = b.at(0, 0);
    if (isScalar(a) && isScalar(b)) return binScalar(op, a, b);
    if (a instanceof LambdaVal || b instanceof LambdaVal) return ERR.CALC;
    if (a instanceof UnionVal || b instanceof UnionVal) return ERR.VALUE;
    const x = toArr(a), y = toArr(b);
    const R = Math.max(x.length, y.length), C = Math.max(x[0].length, y[0].length);
    if (R * C > MAX_CELLS) return ERR.NUM;
    const out: Matrix = new Array(R);
    for (let i = 0; i < R; i++) {
      const row: Scalar[] = new Array(C);
      for (let j = 0; j < C; j++) row[j] = binScalar(op, pick(x, i, j), pick(y, i, j));
      out[i] = row;
    }
    return out;
  }
  /** `@` implicit intersection. */
  implicit(v: Value): Value {
    if (v instanceof RangeVal) {
      if (v.rows === 1 && v.cols === 1) return v;
      const r = v.rows === 1 ? v.r1 : this.r, c = v.cols === 1 ? v.c1 : this.c;
      return r >= v.r1 && r <= v.r2 && c >= v.c1 && c <= v.c2 ? new RangeVal(v.sheet, r, c, r, c) : ERR.VALUE;
    }
    return isMatrix(v) ? v[0][0] : v;
  }
}
const kindAt = (fn: FnSpec, i: number) => {
  const k = fn.kinds;
  if (i < k.length) return k[i];
  return fn.repeat > 1 && fn.repeat <= k.length ? k[k.length - fn.repeat + ((i - k.length) % fn.repeat)] : k[k.length - 1];
};
const toArr = (v: Exclude<Value, LambdaVal | UnionVal>): Matrix => v instanceof RangeVal ? v.toMatrix(v.rows === MAX_ROWS || v.cols === MAX_COLS) : isMatrix(v) ? v : [[v as Scalar]];
/** Broadcast read: size-1 dimensions repeat; anything else out of bounds is #N/A. */
const pick = (m: Matrix, i: number, j: number): Scalar => {
  const row = m.length === 1 ? m[0] : m[i];
  if (!row) return ERR.NA;
  return row.length === 1 ? row[0] : j < row.length ? row[j] : ERR.NA;
};
/** A formula that would run for minutes is stopped. */
export class TooLong extends Error {}
const areas = (v: Value): RangeVal[] | null => (v instanceof RangeVal ? [v] : v instanceof UnionVal ? v.areas : null);

export function lift1(v: Value, f: (x: Scalar) => Scalar): Value {
  const g = (x: Scalar): Scalar => { if (x instanceof CellError) return x; try { return f(x); } catch (e) { if (e instanceof CellError) return e; throw e; } };
  if (v instanceof RangeVal) v = v.r1 === v.r2 && v.c1 === v.c2 ? v.at(0, 0) : v.toMatrix(v.rows === MAX_ROWS || v.cols === MAX_COLS);
  if (isMatrix(v)) return v.map((r) => r.map(g));
  if (isScalar(v)) return g(v);
  return ERR.VALUE;
}
const snap = (r: number, a: number) => (r !== 0 && Math.abs(r) < Math.abs(a) * 1e-15 ? 0 : r);
export function binScalar(op: BinOp, a: Scalar, b: Scalar): Scalar {
  if (a instanceof CellError) return a;
  if (b instanceof CellError) return b;
  try {
    switch (op) {
      case '+': { const x = num(a), y = num(b), r = snap(x + y, x); return Number.isFinite(r) ? r : ERR.NUM; }
      case '-': { const x = num(a), y = num(b), r = snap(x - y, x); return Number.isFinite(r) ? r : ERR.NUM; }
      case '*': { const r = num(a) * num(b); return Number.isFinite(r) ? r : ERR.NUM; }
      case '/': { const y = num(b), x = num(a); if (y === 0) return ERR.DIV0; const r = x / y; return Number.isFinite(r) ? r : ERR.NUM; }
      case '^': {
        const x = num(a), y = num(b);
        if (x === 0 && y === 0) return ERR.NUM;
        if (x === 0 && y < 0) return ERR.DIV0;
        const r = Math.pow(x, y); return Number.isFinite(r) ? r : ERR.NUM;
      }
      case '&': return str(a) + str(b);
      case '=': return compare(a, b) === 0;
      case '<>': return compare(a, b) !== 0;
      case '<': return compare(a, b) < 0;
      case '>': return compare(a, b) > 0;
      case '<=': return compare(a, b) <= 0;
      case '>=': return compare(a, b) >= 0;
    }
  } catch (e) { if (e instanceof CellError) return e; throw e; }
}
export { bool };
