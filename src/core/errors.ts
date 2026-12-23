export type ErrorCode =
  | '#NULL!' | '#DIV/0!' | '#VALUE!' | '#REF!' | '#NAME?' | '#NUM!' | '#N/A'
  | '#SPILL!' | '#CALC!' | '#CIRC!' | '#GETTING_DATA';

/** An Excel error value. Instances are interned per code (see `ERR`), so `===` works for plain errors. */
export class CellError {
  constructor(readonly code: ErrorCode, readonly detail?: string) {}
  toString() { return this.code; }
  toJSON() { return { e: this.code }; }
}

export const ERR = {
  NULL: new CellError('#NULL!'),
  DIV0: new CellError('#DIV/0!'),
  VALUE: new CellError('#VALUE!'),
  REF: new CellError('#REF!'),
  NAME: new CellError('#NAME?'),
  NUM: new CellError('#NUM!'),
  NA: new CellError('#N/A'),
  SPILL: new CellError('#SPILL!'),
  CALC: new CellError('#CALC!'),
  CIRC: new CellError('#CIRC!'),
  GETTING_DATA: new CellError('#GETTING_DATA'),
} as const;

const byCode = new Map<string, CellError>(Object.values(ERR).map((e) => [e.code, e]));
export const errorFromCode = (s: string): CellError | undefined => byCode.get(s.toUpperCase());
export const isError = (v: unknown): v is CellError => v instanceof CellError;
