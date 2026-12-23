import { parseCell, type Range } from '../../src/core/address.js';
import { CellError } from '../../src/core/errors.js';
import { parseInput } from '../../src/core/parseInput.js';
import type { Scalar, Value } from '../../src/core/formula/values.js';
import { RangeVal } from '../../src/core/formula/values.js';
import { Workbook } from '../../src/core/workbook.js';
import type { Sheet } from '../../src/core/sheet.js';

/** Workbook with cells given as `{ A1: 1, B1: '=A1*2' }`. */
export function book(cells: Record<string, string | number | boolean | null> = {}): Workbook {
  const wb = new Workbook();
  set(wb, cells);
  return wb;
}
export function set(wb: Workbook, cells: Record<string, string | number | boolean | null>, sheet: Sheet = wb.sheets[0]) {
  wb.transact('set', () => {
    for (const [a, v] of Object.entries(cells)) {
      const p = parseCell(a)!;
      const s = sheet.cell(p.r, p.c)?.s ?? 0;
      if (typeof v === 'string' && v[0] === '=') wb.putCell(sheet, p.r, p.c, { v: null, f: wb.compile(v.slice(1), p.r, p.c), s });
      else wb.putCell(sheet, p.r, p.c, v === null ? undefined : { v: typeof v === 'string' ? parseInput(v).v : v, s });
    }
  });
}
const plain = (v: Scalar) => (v instanceof CellError ? v.code : v);
export function get(wb: Workbook, a: string, sheet = wb.sheets[0]) { const p = parseCell(a)!; return plain(sheet.value(p.r, p.c)); }
export function grid(wb: Workbook, g: Range, sheet = wb.sheets[0]) {
  return Array.from({ length: g.r2 - g.r1 + 1 }, (_, i) => Array.from({ length: g.c2 - g.c1 + 1 }, (_, j) => plain(sheet.value(g.r1 + i, g.c1 + j))));
}
export function formula(wb: Workbook, a: string, sheet = wb.sheets[0]) { const p = parseCell(a)!; return wb.formulaText(sheet, p.r, p.c); }
/** Evaluate a formula against a workbook; arrays come back as nested arrays, errors as their code. */
export function ev(f: string, wb: Workbook = new Workbook()): any {
  const v: Value = wb.evaluate(f, wb.sheets[0], 99, 25);
  if (v instanceof RangeVal) return v.rows === 1 && v.cols === 1 ? plain(v.at(0, 0)) : v.toMatrix(true).map((r) => r.map(plain));
  if (Array.isArray(v)) return v.map((r) => r.map(plain));
  return plain(v as Scalar);
}
