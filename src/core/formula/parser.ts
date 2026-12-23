import type { Scalar } from './values.js';
import type { BinOp, Node, Operand, Token } from './ast.js';

export class FormulaSyntaxError extends Error {
  constructor(message: string, readonly pos: number) { super(message); this.name = 'FormulaSyntaxError'; }
}
const PREC: Record<string, number> = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };

/** Parse tokens to an AST; operands are collected into `ops` and referenced by index. */
export function parse(tokens: Token[]): { ast: Node; ops: Operand[] } {
  const ops: Operand[] = [];
  let i = 0;
  const T = tokens;
  const endPos = T.length ? T[T.length - 1].end : 0;
  const ws = () => { let s = false; while (T[i]?.k === 'ws') { i++; s = true; } return s; };
  const peek = () => { ws(); return T[i]; };
  const fail = (msg: string, t = T[i]): never => { throw new FormulaSyntaxError(msg, t ? t.start : endPos); };
  const isOp = (t: Token | undefined, s: string) => t !== undefined && t.k === 'op' && t.s === s;

  function expr(min: number, union: boolean): Node {
    let a = unary(union);
    for (;;) {
      const t = peek();
      if (!t || t.k !== 'op') break;
      const p = PREC[t.s];
      if (!p || p < min) break;
      i++;
      a = { t: 'bin', op: t.s as BinOp, a, b: expr(p + 1, union) };
    }
    return a;
  }
  function unary(union: boolean): Node {
    const t = peek();
    if (t && t.k === 'op' && (t.s === '-' || t.s === '+' || t.s === '@')) {
      i++;
      const a = unary(union);
      return t.s === '-' ? { t: 'neg', a } : t.s === '+' ? { t: 'pos', a } : { t: 'at', a };
    }
    let a = refExpr(union);
    while (isOp(peek(), '%')) { i++; a = { t: 'pct', a }; }
    return a;
  }
  // reference operators: `:` binds tightest, then intersection (space), then union (comma inside parentheses)
  function refExpr(union: boolean): Node {
    let a = isect();
    while (union && peek()?.k === ',') { i++; a = { t: 'union', a, b: isect() }; }
    return a;
  }
  function isect(): Node {
    let a = rangeExpr();
    for (;;) {
      const save = i;
      if (ws() && T[i] && isRefNode(a) && (T[i].k === 'operand' || T[i].k === '(' || T[i].k === 'func')) a = { t: 'isect', a, b: rangeExpr() };
      else { i = save; return a; }
    }
  }
  const isRefNode = (n: Node): boolean => n.t === 'op' || n.t === 'range' || n.t === 'isect' || n.t === 'union' || n.t === 'spill' || n.t === 'call';
  function rangeExpr(): Node {
    let a = postfix();
    for (;;) { const save = i; if (!isOp(peek(), ':')) { i = save; return a; } i++; ws(); a = { t: 'range', a, b: postfix() }; } // a space may be an intersection
  }
  function postfix(): Node {
    let a = primary();
    for (;;) {
      if (isOp(T[i], '#')) { i++; a = { t: 'spill', a }; }
      else if (T[i]?.k === '(' && (a.t === 'call' || a.t === 'invoke')) { i++; a = { t: 'invoke', f: a, args: args() }; }
      else return a;
    }
  }
  function args(): Node[] {
    const out: Node[] = [];
    if (peek()?.k === ')') { i++; return out; }
    for (;;) {
      const t = peek();
      if (!t) break; // auto-close
      if (t.k === ',' ) { out.push({ t: 'missing' }); i++; continue; }
      if (t.k === ')') { out.push({ t: 'missing' }); i++; return out; }
      out.push(expr(0, false));
      const n = peek();
      if (!n) break;
      i++;
      if (n.k === ')') return out;
      if (n.k !== ',') fail('Expected , or )', n);
      if (!peek()) break;
    }
    return out;
  }
  function primary(): Node {
    const t = peek();
    if (!t) return fail('Formula is incomplete');
    i++;
    switch (t.k) {
      case 'num': case 'str': case 'bool': case 'err': return { t: 'lit', v: t.v! };
      case 'operand': ops.push(t.o!); return { t: 'op', i: ops.length - 1 };
      case 'func': {
        i++; // (
        const a = args();
        if (t.s === 'ANCHORARRAY' && a.length === 1) return { t: 'spill', a: a[0] };
        if (t.s === 'SINGLE' && a.length === 1) return { t: 'at', a: a[0] };
        return { t: 'call', name: t.s, args: a };
      }
      case '(': {
        const e = expr(0, true);
        const c = peek();
        if (c) { if (c.k !== ')') fail('Expected )', c); i++; }
        return e;
      }
      case '{': {
        const rows: Scalar[][] = [[]];
        for (;;) {
          let n = peek(), sign = 1;
          if (n && n.k === 'op' && (n.s === '-' || n.s === '+')) { sign = n.s === '-' ? -1 : 1; i++; n = peek(); }
          if (!n || !(n.k === 'num' || n.k === 'str' || n.k === 'bool' || n.k === 'err')) return fail('Array constants may only contain values', n);
          rows[rows.length - 1].push(n.k === 'num' ? sign * (n.v as number) : n.v!);
          i++;
          const s = peek();
          if (!s) return fail('Expected }');
          i++;
          if (s.k === '}') break;
          if (s.k === ';') rows.push([]);
          else if (s.k !== ',') return fail('Expected , ; or }', s);
        }
        if (rows.some((r) => r.length !== rows[0].length)) return fail('Array rows must have equal length', t);
        return { t: 'arr', v: rows };
      }
      default: return fail(`Unexpected ${t.s}`, t);
    }
  }
  const ast = expr(0, true);
  if (peek()) fail(`Unexpected ${T[i].s}`);
  return { ast, ops };
}
