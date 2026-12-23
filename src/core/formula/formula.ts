import { colName, MAX_COLS, MAX_ROWS, quoteSheet, type Range } from '../address.js';
import type { Node, Operand, Ref } from './ast.js';
import { structuredText, tokenize, type LexContext } from './lexer.js';
import { parse } from './parser.js';
import { isVolatile } from './registry.js';

/** Absolute rectangle of a reference for a host cell, or null when it falls off the sheet. */
export function refRange(o: Ref, r: number, c: number): Range | null {
  if (o.dead) return null;
  let r1 = o.ar1 ? o.r1 : o.r1 + r, r2 = o.ar2 ? o.r2 : o.r2 + r, c1 = o.ac1 ? o.c1 : o.c1 + c, c2 = o.ac2 ? o.c2 : o.c2 + c;
  if (r1 > r2) [r1, r2] = [r2, r1];
  if (c1 > c2) [c1, c2] = [c2, c1];
  return r1 < 0 || c1 < 0 || r2 >= MAX_ROWS || c2 >= MAX_COLS ? null : { r1, c1, r2, c2 };
}
export interface PrintContext { r: number; c: number; sheetName(id: number): string | undefined }

function sheetPrefix(o: { sheet?: number | null; sheet2?: number; sheetName?: string }, cx: PrintContext): string {
  if (o.sheet === null || o.sheet === undefined) return '';
  if (o.sheet === -1) return quoteSheet(o.sheetName ?? '#REF') + '!';
  const a = cx.sheetName(o.sheet);
  if (a === undefined) return '#REF!';
  if (o.sheet2 !== undefined) {
    const b = cx.sheetName(o.sheet2) ?? '#REF';
    const q = quoteSheet(a) !== a || quoteSheet(b) !== b;
    return q ? `'${(a + ':' + b).replace(/'/g, "''")}'!` : `${a}:${b}!`;
  }
  return quoteSheet(a) + '!';
}
export function refText(o: Ref, cx: PrintContext): string {
  const p = sheetPrefix(o, cx);
  if (p === '#REF!') return p;
  const d = (f: boolean) => (f ? '$' : '');
  const r1 = o.ar1 ? o.r1 : o.r1 + cx.r, r2 = o.ar2 ? o.r2 : o.r2 + cx.r, c1 = o.ac1 ? o.c1 : o.c1 + cx.c, c2 = o.ac2 ? o.c2 : o.c2 + cx.c;
  if (o.dead || Math.min(r1, r2, c1, c2) < 0 || Math.max(r1, r2) >= MAX_ROWS || Math.max(c1, c2) >= MAX_COLS) return p + '#REF!';
  const to = o.trim ? ['.:', ':.', '.:.'][o.trim - 1] : ':';
  if (o.kind === 'cols') return `${p}${d(o.ac1)}${colName(c1)}${to}${d(o.ac2)}${colName(c2)}`;
  if (o.kind === 'rows') return `${p}${d(o.ar1)}${r1 + 1}${to}${d(o.ar2)}${r2 + 1}`;
  const a = `${p}${d(o.ac1)}${colName(c1)}${d(o.ar1)}${r1 + 1}`;
  return o.kind === 'cell' ? a : `${a}${to}${d(o.ac2)}${colName(c2)}${d(o.ar2)}${r2 + 1}`;
}
export function operandText(o: Operand, cx: PrintContext): string {
  switch (o.t) {
    case 'ref': return refText(o, cx);
    case 'name': return sheetPrefix(o, cx) + o.name;
    case 'sref': return structuredText(o);
    case 'ext': return o.text;
  }
}

/** An immutable compiled formula, independent of the cell that hosts it. */
export class Formula {
  readonly volatile: boolean;
  /** Has operands whose target depends on workbook metadata (names, tables). */
  readonly symbolic: boolean;
  readonly external: boolean;
  constructor(readonly src: readonly (string | number)[], readonly ops: readonly Operand[], readonly ast: Node, volatile?: boolean,
    /** Legacy Ctrl+Shift+Enter array range size, when entered that way. */
    readonly cse?: { rows: number; cols: number }) {
    this.volatile = volatile ?? hasVolatile(ast);
    this.symbolic = ops.some((o) => o.t === 'name' || o.t === 'sref') || hasUnknownCall(ast);
    this.external = ops.some((o) => o.t === 'ext');
  }
  /** Source text without the leading `=`. */
  text(cx: PrintContext): string {
    let s = '';
    for (const p of this.src) s += typeof p === 'string' ? p : operandText(this.ops[p], cx);
    return s;
  }
  /** Replace operands; returns `this` when nothing changed. */
  mapOps(fn: (o: Operand) => Operand): Formula {
    let changed = false;
    const ops = this.ops.map((o) => { const n = fn(o); if (n !== o) changed = true; return n; });
    return changed ? new Formula(this.src, ops, this.ast, this.volatile, this.cse) : this;
  }
  mapRefs(fn: (o: Ref) => Ref): Formula { return this.mapOps((o) => (o.t === 'ref' ? fn(o) : o)); }
  withCse(cse: { rows: number; cols: number } | undefined) { return new Formula(this.src, this.ops, this.ast, this.volatile, cse); }
}
const walk = (n: Node, f: (n: Node) => boolean): boolean => {
  if (f(n)) return true;
  switch (n.t) {
    case 'bin': case 'range': case 'union': case 'isect': return walk(n.a, f) || walk(n.b, f);
    case 'neg': case 'pos': case 'pct': case 'spill': case 'at': return walk(n.a, f);
    case 'call': return n.args.some((a) => walk(a, f));
    case 'invoke': return walk(n.f, f) || n.args.some((a) => walk(a, f));
    default: return false;
  }
};
export const walkAst = (n: Node, f: (n: Node) => void) => { walk(n, (x) => { f(x); return false; }); };
const hasVolatile = (n: Node) => walk(n, (x) => x.t === 'call' && !!isVolatile(x.name));
const hasUnknownCall = (n: Node) => walk(n, (x) => x.t === 'call' && isVolatile(x.name) === undefined);

const cache = new Map<string, { gen: unknown; f: Formula }>();
/** Compile formula source (no leading `=`). Throws FormulaSyntaxError. */
export function compile(src: string, cx: LexContext, cacheKey?: unknown): Formula {
  const key = cacheKey !== undefined ? `${cx.r},${cx.c}|${src}` : '';
  if (key) { const h = cache.get(key); if (h && h.gen === cacheKey) return h.f; }
  const tokens = tokenize(src, cx);
  const { ast, ops } = parse(tokens);
  const pieces: (string | number)[] = [];
  let n = 0, open = 0;
  for (const t of tokens) {
    if (t.k === '(') open++; else if (t.k === ')') open--;
    if (t.k === 'operand') pieces.push(n++);
    else if (typeof pieces[pieces.length - 1] === 'string') pieces[pieces.length - 1] += t.s;
    else pieces.push(t.s);
  }
  if (open > 0) pieces.push(')'.repeat(open));
  // text form after the final piece must be trimmed of trailing whitespace only
  if (typeof pieces[pieces.length - 1] === 'string') pieces[pieces.length - 1] = (pieces[pieces.length - 1] as string).trimEnd();
  const f = new Formula(pieces, ops, ast);
  if (key) { if (cache.size > 5000) cache.clear(); cache.set(key, { gen: cacheKey, f }); }
  return f;
}
