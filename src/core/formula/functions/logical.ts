import { MAX_COLS, MAX_ROWS } from '../../address.js';
import { CellError, ERR } from '../../errors.js';
import type { Node } from '../ast.js';
import { bool, equals, eachValue, matrix, scalar } from '../coerce.js';
import type { EvalContext } from '../evaluate.js';
import { def } from '../registry.js';
import { isMatrix, isRef, isScalar, LambdaVal, MAX_CELLS, OMITTED, RangeVal, type Matrix, type Scalar, type Value } from '../values.js';

const never = () => ERR.VALUE;
const deref = (v: Value): Value => (v instanceof RangeVal && v.rows === 1 && v.cols === 1 ? v.at(0, 0) : v);
const at = (m: Value, i: number, j: number): Scalar => {
  if (!isMatrix(m)) return m as Scalar;
  const row = m.length === 1 ? m[0] : m[i];
  return row ? (row.length === 1 ? row[0] : j < row.length ? row[j] : ERR.NA) : ERR.NA;
};
/** Elementwise choice over broadcast matrices. */
function zip(vals: Value[], f: (at: (k: number) => Scalar) => Scalar): Matrix {
  const ms = vals.map((v) => (isRef(v) || isMatrix(v) ? matrix(v) : v));
  let R = 1, C = 1;
  for (const m of ms) if (isMatrix(m)) { R = Math.max(R, m.length); C = Math.max(C, m[0].length); }
  return Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => { try { return f((k) => at(ms[k], i, j)); } catch (e) { if (e instanceof CellError) return e; throw e; } }));
}

def('IF', 'Logical', 'logical_test, [value_if_true], [value_if_false]', 'Returns one value if a condition is true and another if it is false', 'a', never, {
  lazy(a, cx) {
    const t = deref(cx.eval(a[0]));
    if (isScalar(t)) {
      if (t instanceof CellError) return t;
      const b = bool(t);
      if (b) return a.length > 1 ? cx.eval(a[1]) : true;
      return a.length > 2 ? cx.eval(a[2]) : false;
    }
    if (t instanceof LambdaVal) return ERR.VALUE;
    const vals = [t, a.length > 1 ? cx.eval(a[1]) : true, a.length > 2 ? cx.eval(a[2]) : false];
    return zip(vals, (g) => { const c = g(0); if (c instanceof CellError) return c; return bool(c) ? g(1) : g(2); });
  },
});
const orElse = (name: string, desc: string, test: (e: CellError) => boolean) => def(name, 'Logical', name === 'IFNA' ? 'value, value_if_na' : 'value, value_if_error', desc, 'a', never, {
  lazy(a, cx) {
    const v = deref(cx.eval(a[0]));
    if (isScalar(v)) return v instanceof CellError && test(v) ? cx.eval(a[1]) : v;
    if (v instanceof LambdaVal) return v;
    return zip([v, cx.eval(a[1])], (g) => { const x = g(0); return x instanceof CellError && test(x) ? g(1) : x; });
  },
});
orElse('IFERROR', 'Returns a value you specify if a formula evaluates to an error; otherwise returns the result', () => true);
orElse('IFNA', 'Returns the value you specify if the expression resolves to #N/A', (e) => e.code === '#N/A');

def('IFS', 'Logical', 'logical_test1, value_if_true1, [logical_test2], [value_if_true2], ...', 'Checks conditions in order and returns the value for the first that is TRUE', 'a', never, {
  lazy(a, cx) {
    if (a.length % 2) return ERR.VALUE;
    for (let i = 0; i < a.length; i += 2) {
      const t = deref(cx.eval(a[i]));
      if (!isScalar(t)) {
        const vals = a.slice(i).map((n) => cx.eval(n));
        return zip(vals, (g) => { for (let k = 0; k < vals.length; k += 2) { const c = g(k); if (c instanceof CellError) return c; if (bool(c)) return g(k + 1); } return ERR.NA; });
      }
      if (t instanceof CellError) return t;
      if (bool(t)) return cx.eval(a[i + 1]);
    }
    return ERR.NA;
  },
});
def('SWITCH', 'Logical', 'expression, value1, result1, [value2], [result2], ...', 'Evaluates an expression against a list of values and returns the first matching result', 'a', never, {
  lazy(a, cx) {
    const x = deref(cx.eval(a[0])), pairs = Math.floor((a.length - 1) / 2), dflt = (a.length - 1) % 2 ? a[a.length - 1] : null;
    if (!isScalar(x)) {
      const vals = a.map((n) => cx.eval(n));
      return zip(vals, (g) => { const v = g(0); if (v instanceof CellError) return v; for (let k = 0; k < pairs; k++) if (equals(v, g(1 + 2 * k))) return g(2 + 2 * k); return dflt ? g(vals.length - 1) : ERR.NA; });
    }
    if (x instanceof CellError) return x;
    for (let k = 0; k < pairs; k++) {
      const v = scalar(cx.eval(a[1 + 2 * k]));
      if (v instanceof CellError) return v;
      if (equals(x, v)) return cx.eval(a[2 + 2 * k]);
    }
    return dflt ? cx.eval(dflt) : ERR.NA;
  },
});
def('CHOOSE', 'Lookup', 'index_num, value1, [value2], ...', 'Chooses a value from a list by position', 'a', never, {
  lazy(a, cx) {
    const x = deref(cx.eval(a[0]));
    const idx = (v: Scalar) => { if (v instanceof CellError) throw v; const n = Math.trunc(Number(typeof v === 'string' ? v.trim() || NaN : v)); if (!(n >= 1 && n < a.length)) throw ERR.VALUE; return n; };
    if (isScalar(x)) { try { return cx.eval(a[idx(x)]); } catch (e) { if (e instanceof CellError) return e; throw e; } }
    const m = matrix(x), vals = a.slice(1).map((n) => cx.eval(n));
    // CHOOSE({1,2},rangeA,rangeB) assembles columns
    return zip([m, ...vals], (g) => g(idx(g(0))));
  },
});
const junction = (name: string, desc: string, fold: (acc: boolean, b: boolean) => boolean, init: boolean) => def(name, 'Logical', 'logical1, [logical2], ...', desc, 'a', (args) => {
  let acc = init, n = 0;
  eachValue(args, (v, direct) => {
    if (v instanceof CellError) throw v;
    if (typeof v === 'string' && !direct) return;
    if (v === null && !direct) return;
    acc = fold(acc, bool(v)); n++;
  });
  if (!n) throw ERR.VALUE;
  return acc;
});
junction('AND', 'Returns TRUE if all of its arguments are TRUE', (a, b) => a && b, true);
junction('OR', 'Returns TRUE if any argument is TRUE', (a, b) => a || b, false);
junction('XOR', 'Returns a logical exclusive OR of all arguments', (a, b) => a !== b, false);
def('NOT', 'Logical', 'logical', 'Reverses the logic of its argument', 's', ([v]) => !bool(v));
def('TRUE', 'Logical', '', 'Returns the logical value TRUE', 's', () => true);
def('FALSE', 'Logical', '', 'Returns the logical value FALSE', 's', () => false);

// ---- LET / LAMBDA ----------------------------------------------------------------------------------------------
const paramName = (n: Node, cx: EvalContext): string | null => { if (n.t !== 'op') return null; const o = cx.formula.ops[n.i]; return o.t === 'name' ? o.name : null; };
def('LET', 'Logical', 'name1, value1, calculation_or_name2, [value2], [calculation_or_name3], ...', 'Assigns names to calculation results', 'a', never, {
  lazy(a, cx) {
    if (a.length % 2 === 0) return ERR.VALUE;
    const run = (i: number): Value => {
      if (i === a.length - 1) return cx.eval(a[i]);
      const name = paramName(a[i], cx);
      if (!name) return ERR.NAME;
      return cx.withBinding(name, cx.eval(a[i + 1]), () => run(i + 2));
    };
    return run(0);
  },
});
def('LAMBDA', 'Logical', '[parameter1], [parameter2], ..., calculation', 'Creates a custom, reusable function', 'a', never, {
  min: 1, max: 254,
  lazy(a, cx) {
    const params: LambdaVal['params'] = [];
    for (const n of a.slice(0, -1)) {
      let nm = paramName(n, cx), optional = false;
      if (!nm && n.t === 'op') { const o = cx.formula.ops[n.i]; if (o.t === 'sref' && o.table === '' && o.c1) { nm = o.c1; optional = true; } }
      if (!nm) return ERR.VALUE;
      params.push({ name: nm, optional });
    }
    return new LambdaVal(params, a[a.length - 1], cx.scope, cx.formula);
  },
});
def('ISOMITTED', 'Logical', 'argument', 'Checks whether a LAMBDA argument is missing', 'a', ([v]) => v === OMITTED);

const fnArg = (v: Value): LambdaVal => { if (v instanceof LambdaVal) return v; throw v instanceof CellError ? v : ERR.VALUE; };
const one = (v: Value): Scalar => { v = deref(v); if (isScalar(v)) return v; if (isMatrix(v) && v.length === 1 && v[0].length === 1) return v[0][0]; return ERR.CALC; };
const arr = (v: Value): Matrix => { if (v instanceof CellError) throw v; return matrix(v, v instanceof RangeVal && (v.rows === MAX_ROWS || v.cols === MAX_COLS)); };
/** Rows/columns stay references when possible, so SUBTOTAL, COUNTIF etc. work inside the lambda. */
const rowOf = (v: Value, m: Matrix, i: number): Value => (v instanceof RangeVal ? new RangeVal(v.sheet, v.r1 + i, v.c1, v.r1 + i, v.c1 + m[0].length - 1) : [m[i]]);
const colOf = (v: Value, m: Matrix, j: number): Value => (v instanceof RangeVal ? new RangeVal(v.sheet, v.r1, v.c1 + j, v.r1 + m.length - 1, v.c1 + j) : m.map((r) => [r[j]]));

def('BYROW', 'Logical', 'array, lambda', 'Applies a LAMBDA to each row and returns an array of the results', 'a', ([a, f], cx) => { const m = arr(a), l = fnArg(f); return m.map((_, i) => [one(cx.call(l, [rowOf(a, m, i)]))]); });
def('BYCOL', 'Logical', 'array, lambda', 'Applies a LAMBDA to each column and returns an array of the results', 'a', ([a, f], cx) => { const m = arr(a), l = fnArg(f); return [m[0].map((_, j) => one(cx.call(l, [colOf(a, m, j)])))]; });
def('MAP', 'Logical', 'array1, lambda_or_array2, [lambda_or_array3], ...', 'Returns an array formed by mapping each value to a new value with a LAMBDA', 'a', (args, cx) => {
  const l = fnArg(args[args.length - 1]), ms = args.slice(0, -1).map(arr);
  const R = Math.max(...ms.map((m) => m.length)), C = Math.max(...ms.map((m) => m[0].length));
  if (R * C > MAX_CELLS) throw ERR.NUM; return Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => one(cx.call(l, ms.map((m) => at(m, i, j))))));
});
const fold = (args: Value[], cx: EvalContext, step: (acc: Value, i: number, j: number) => void): Value => {
  const l = fnArg(args[2]), m = arr(args[1]);
  let acc: Value = args[0] === undefined ? null : deref(args[0]), first = args[0] === null;
  for (let i = 0; i < m.length; i++) for (let j = 0; j < m[0].length; j++) {
    if (first) { acc = m[i][j]; first = false; } else acc = deref(cx.call(l, [acc, m[i][j]]));
    step(acc, i, j);
  }
  return acc;
};
def('REDUCE', 'Logical', '[initial_value], array, lambda', 'Reduces an array to an accumulated value with a LAMBDA', 'a', (args, cx) => fold(args, cx, () => {}), { min: 3 });
def('SCAN', 'Logical', '[initial_value], array, lambda', 'Scans an array with a LAMBDA and returns each intermediate value', 'a', (args, cx) => {
  const out: Matrix = [];
  fold(args, cx, (acc, i, j) => { (out[i] ??= [])[j] = one(acc); });
  return out;
}, { min: 3 });
def('MAKEARRAY', 'Logical', 'rows, cols, lambda', 'Returns an array of a given size by applying a LAMBDA', 'ssa', ([r, c, f], cx) => {
  const R = Math.trunc(Number(r)), C = Math.trunc(Number(c)), l = fnArg(f);
  if (!(R >= 1 && C >= 1) || R * C > 1e6) throw ERR.VALUE;
  return Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => one(cx.call(l, [i + 1, j + 1]))));
});
