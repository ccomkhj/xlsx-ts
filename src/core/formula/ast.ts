import type { Scalar } from './values.js';

/**
 * A reference operand. Coordinates whose `abs` flag is false are offsets from the host cell,
 * so one compiled formula can be shared by every cell it is filled into.
 */
export interface Ref {
  t: 'ref';
  kind: 'cell' | 'area' | 'cols' | 'rows';
  /** Sheet id; null = host sheet; -1 = sheet not found (see `sheetName`). */
  sheet: number | null;
  /** End sheet id for 3D references. */
  sheet2?: number;
  sheetName?: string;
  r1: number; c1: number; r2: number; c2: number;
  ar1: boolean; ac1: boolean; ar2: boolean; ac2: boolean;
  /** `A1:.A9` leaves out empty rows and columns at the end (2), `A1.:A9` at the start (1), `A1.:.A9` both (3). */
  trim?: 1 | 2 | 3;
  /** Target was deleted: evaluates to #REF!. */
  dead?: boolean;
}
export interface NameRef { t: 'name'; name: string; sheet?: number; sheetName?: string }
export type SItem = 'All' | 'Data' | 'Headers' | 'Totals' | 'ThisRow';
export interface SRef { t: 'sref'; table: string; items: SItem[]; c1?: string; c2?: string }
/** Reference into another workbook. Kept verbatim; the cached value is retained. */
export interface ExtRef { t: 'ext'; text: string }
export type Operand = Ref | NameRef | SRef | ExtRef;

export type BinOp = '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<>' | '<' | '>' | '<=' | '>=';
export type Node =
  | { t: 'lit'; v: Scalar }
  | { t: 'arr'; v: Scalar[][] }
  | { t: 'op'; i: number }
  | { t: 'bin'; op: BinOp; a: Node; b: Node }
  | { t: 'neg'; a: Node } | { t: 'pos'; a: Node } | { t: 'pct'; a: Node }
  | { t: 'range'; a: Node; b: Node } | { t: 'union'; a: Node; b: Node } | { t: 'isect'; a: Node; b: Node }
  | { t: 'spill'; a: Node } | { t: 'at'; a: Node }
  | { t: 'call'; name: string; args: Node[] }
  | { t: 'invoke'; f: Node; args: Node[] }
  | { t: 'missing' };

export type TokKind = 'num' | 'str' | 'bool' | 'err' | 'operand' | 'func' | '(' | ')' | '{' | '}' | ',' | ';' | 'op' | 'ws' | 'bad';
export interface Token {
  k: TokKind;
  /** Normalised source text. */
  s: string;
  /** Offsets in the original source. */
  start: number; end: number;
  v?: Scalar;
  o?: Operand;
}
