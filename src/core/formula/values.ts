import { CellError, ERR } from '../errors.js';
import type { Range } from '../address.js';
import type { Sheet } from '../sheet.js';
import type { Node } from './ast.js';

/** Largest array a formula may build. */
export const MAX_CELLS = 5_000_000;
export type Scalar = number | string | boolean | null | CellError;
/** Rectangular, at least 1x1, rows of columns. */
export type Matrix = Scalar[][];
export type Value = Scalar | Matrix | RangeVal | UnionVal | LambdaVal;

/** A live reference to a rectangle on a sheet. Reading through it evaluates dirty cells on demand. */
export class RangeVal implements Range {
  constructor(readonly sheet: Sheet, readonly r1: number, readonly c1: number, readonly r2: number, readonly c2: number) {}
  get rows() { return this.r2 - this.r1 + 1; }
  get cols() { return this.c2 - this.c1 + 1; }
  /** Zero-based relative read. */
  at(i: number, j: number): Scalar { return this.sheet.read(this.r1 + i, this.c1 + j); }
  /** Rows/cols actually worth iterating: clipped to the sheet's used extent (never below 1). */
  get usedRows() { return Math.max(1, Math.min(this.r2, this.sheet.rowCount - 1) - this.r1 + 1); }
  get usedCols() { return Math.max(1, Math.min(this.c2, this.sheet.colCount - 1) - this.c1 + 1); }
  /** Visit populated cells in row-major order. Return false from `cb` to stop. */
  each(cb: (v: Scalar, i: number, j: number) => void | false): void {
    const { sheet, r1, c1, r2, c2 } = this;
    const last = Math.min(r2, sheet.rowCount - 1);
    for (let r = r1; r <= last; r++) {
      const row = sheet.rows[r];
      if (!row) continue;
      const lc = Math.min(c2, row.length - 1);
      for (let c = c1; c <= lc; c++) {
        const cell = row[c];
        if (!cell) continue;
        const v = cell.node ? sheet.read(r, c) : cell.v;
        if (v !== null && cb(v, r - r1, c - c1) === false) return;
      }
    }
  }
  /** Copy to a matrix. `clip` trims to the used extent. */
  toMatrix(clip = false): Matrix {
    const R = clip ? this.usedRows : this.rows, C = clip ? this.usedCols : this.cols;
    if (R * C > MAX_CELLS) throw ERR.NUM;
    const out: Matrix = [];
    for (let i = 0; i < R; i++) {
      const row: Scalar[] = new Array(C);
      for (let j = 0; j < C; j++) row[j] = this.at(i, j);
      out.push(row);
    }
    return out;
  }
}
/** The range without the empty rows (`R`) and columns (`C`) at its edges: 1 leading, 2 trailing, 3 both. Null when nothing is left. */
export function trimRange(g: RangeVal, R: number, C: number): RangeVal | null {
  let r1 = Infinity, r2 = -1, c1 = Infinity, c2 = -1;
  g.each((_v, i, j) => { if (i < r1) r1 = i; if (i > r2) r2 = i; if (j < c1) c1 = j; if (j > c2) c2 = j; });
  if (r2 < 0) return null;
  return new RangeVal(g.sheet, g.r1 + (R & 1 ? r1 : 0), g.c1 + (C & 1 ? c1 : 0), R & 2 ? g.r1 + r2 : g.r2, C & 2 ? g.c1 + c2 : g.c2);
}
/** Multi-area reference such as (A1:B2,D4). */
export class UnionVal { constructor(readonly areas: RangeVal[]) {} }
/** A LAMBDA closure. Call through `ctx.call(lambda, args)`. */
export class LambdaVal {
  /** Set for built-in functions passed by name. */
  name?: string;
  constructor(readonly params: { name: string; optional: boolean }[], readonly body: Node, readonly scope: Scope | null, readonly host: unknown,
    /** Native implementation, used for eta-reduced lambdas such as `BYROW(x, SUM)`. */
    readonly native?: (args: Value[]) => Value) {}
}
/** Marker bound to optional LAMBDA parameters that were not supplied (see ISOMITTED). */
export const OMITTED: Matrix = [[null]];
export interface Scope { name: string; value: Value; next: Scope | null }

export const isMatrix = (v: unknown): v is Matrix => Array.isArray(v);
export const isRef = (v: unknown): v is RangeVal | UnionVal => v instanceof RangeVal || v instanceof UnionVal;
export const isScalar = (v: Value): v is Scalar => v === null || typeof v !== 'object' || v instanceof CellError;
