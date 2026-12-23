import type { EvalContext } from './evaluate.js';
import type { Node } from './ast.js';
import type { Value } from './values.js';

export type FnCategory = 'Math' | 'Statistical' | 'Text' | 'Date' | 'Lookup' | 'Logical' | 'Information' | 'Financial' | 'Engineering' | 'Database' | 'Array' | 'Compatibility' | 'Web' | 'Custom';

export interface FnSpec {
  name: string; category: FnCategory;
  /** Argument signature: `number1, [number2], ...`. Square brackets mark optional arguments; `...` repeats. */
  sig: string; desc: string;
  min: number; max: number;
  /** Number of trailing arguments that repeat (for `...`). */
  repeat: number;
  /**
   * One character per argument (the last repeats):
   *  `s` scalar; arrays/ranges are broadcast (lifted) and errors propagate automatically
   *  `e` scalar; broadcast, but errors are passed to the function
   *  `a` any; the raw value (RangeVal, UnionVal, matrix, scalar, lambda) is passed; errors NOT propagated
   *  `m` like `a`, but references are read into a matrix and scalar errors propagate
   */
  kinds: string;
  volatile: boolean;
  fn: (args: any[], ctx: EvalContext) => Value;
  /** Receives unevaluated argument nodes instead (IF, LET, LAMBDA...). */
  lazy?: (args: Node[], ctx: EvalContext) => Value;
}

const table = new Map<string, FnSpec>();

function parseSig(sig: string) {
  const parts = sig.split(',').map((s) => s.trim()).filter(Boolean);
  const dots = parts.indexOf('...');
  const names = dots >= 0 ? parts.slice(0, dots) : parts;
  const min = names.filter((p) => !p.startsWith('[')).length;
  let repeat = 0;
  if (dots >= 0) {
    // `a1, b1, [a2], [b2], ...` repeats the trailing bracketed group
    repeat = names.length - names.findIndex((p) => p.startsWith('['));
    if (repeat > names.length) repeat = 1;
  }
  return { min, max: dots >= 0 ? 255 : names.length, repeat };
}

export interface DefineOptions { volatile?: boolean; lazy?: FnSpec['lazy']; min?: number; max?: number }
/** Register a function. `min`/`max` arity is derived from `sig`. */
export function def(name: string, category: FnCategory, sig: string, desc: string, kinds: string, fn: FnSpec['fn'], opts: DefineOptions = {}): FnSpec {
  const p = parseSig(sig);
  const spec: FnSpec = { name, category, sig, desc, kinds: kinds || 's', fn, volatile: !!opts.volatile, lazy: opts.lazy, min: opts.min ?? p.min, max: opts.max ?? p.max, repeat: p.repeat };
  table.set(name.toUpperCase(), spec);
  return spec;
}
/** Register `name` as another spelling of `target`. */
export function alias(name: string, target: string, category: FnCategory = 'Compatibility') {
  const t = table.get(target);
  if (!t) throw new Error(`alias target ${target} missing`);
  table.set(name, { ...t, name, category });
}
export const getFunction = (name: string) => table.get(name);
export const isVolatile = (name: string): boolean | undefined => table.get(name)?.volatile;
export const listFunctions = (): FnSpec[] => [...table.values()].sort((a, b) => (a.name < b.name ? -1 : 1));
export const unregister = (name: string) => table.delete(name.toUpperCase());
