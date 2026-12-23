import { textToNumber } from '../../parseInput.js';
import { CellError, ERR } from '../../errors.js';
import { bool, criterion, finite, int, scalar, str, textEq } from '../coerce.js';
import type { EvalContext } from '../evaluate.js';
import { def } from '../registry.js';
import type { RangeVal, Scalar, Value } from '../values.js';
import { refArg } from './criteria.js';
import { sumOf } from './math.js';
import * as st from './stat.js';

type Test = (row: number) => boolean;
/** Database criteria treat plain text as a prefix match; `="=text"` asks for equality. */
const dbCriterion = (c: Scalar) => (typeof c === 'string' && c !== '' && !/^[<>=]/.test(c) && textToNumber(c) === null && !/^(true|false)$/i.test(c) ? criterion(c + '*') : criterion(c));
/** Compile a criteria block: rows are alternatives, cells within a row must all hold. */
function compile(db: RangeVal, crit: RangeVal, cx: EvalContext): Test {
  const heads: Scalar[] = [];
  for (let j = 0; j < db.usedCols; j++) heads.push(db.at(0, j));
  const rows: Test[][] = [];
  const R = Math.min(crit.rows, Math.max(2, crit.usedRows));
  if (crit.rows < 2) throw ERR.VALUE;
  for (let i = 1; i < R; i++) {
    const row: Test[] = [];
    for (let j = 0; j < crit.cols; j++) {
      const h = crit.at(0, j), c = crit.at(i, j);
      const col = h === null || h instanceof CellError ? -1 : heads.findIndex((x) => x !== null && !(x instanceof CellError) && textEq(str(x), str(h)));
      const f = crit.sheet.cell(crit.r1 + i, crit.c1 + j)?.f;
      if (col >= 0) { if (c === null) continue; const p = dbCriterion(c); row.push((r) => p(db.at(r, col))); }
      else if (f) {
        // computed criterion: written for the first record, then moved down with each record
        row.push((r) => { const v = scalar(cx.wb.evalFormula(f, crit.sheet, crit.r1 + i + r - 1, crit.c1 + j)); return !(v instanceof CellError) && typeof v !== 'string' && bool(v); });
      } else if (c !== null) row.push(() => c === true || (typeof c === 'number' && c !== 0));
    }
    rows.push(row);
  }
  return (r) => rows.some((row) => row.every((t) => t(r)));
}
/** Column index of a field given by heading or position; -1 when omitted. */
function fieldOf(db: RangeVal, field: Value): number {
  const f = scalar(field);
  if (f instanceof CellError) throw f;
  if (f === null || f === '') return -1;
  if (typeof f === 'string') {
    for (let j = 0; j < db.usedCols; j++) { const h = db.at(0, j); if (h !== null && !(h instanceof CellError) && textEq(str(h), f)) return j; }
    throw ERR.VALUE;
  }
  const n = int(f);
  if (n < 1 || n > db.cols) throw ERR.VALUE;
  return n - 1;
}
/** Values of the field in matching records (null for blanks). */
function select(args: Value[], cx: EvalContext, optional = false): Scalar[] {
  const db = refArg(args[0]), col = fieldOf(db, args[1]), test = compile(db, refArg(args[2]), cx), out: Scalar[] = [];
  if (col < 0 && !optional) throw ERR.VALUE;
  for (let r = 1; r < Math.min(db.rows, db.usedRows); r++) if (test(r)) out.push(col < 0 ? 1 : db.at(r, col));
  return out;
}
const SIG = 'database, field, criteria';
const db = (name: string, desc: string, f: (v: number[]) => number) => def(name, 'Database', SIG, desc, 'a', (args, cx) => {
  const n: number[] = [];
  for (const v of select(args, cx)) if (typeof v === 'number') n.push(v); else if (v instanceof CellError) throw v;
  return finite(f(n));
});
db('DAVERAGE', 'Returns the average of selected database entries', st.mean);
db('DMAX', 'Returns the maximum value from selected database entries', st.maxOf);
db('DMIN', 'Returns the minimum value from selected database entries', st.minOf);
db('DPRODUCT', 'Multiplies the values in a field of records that match the criteria', (v) => (v.length ? v.reduce((a, b) => a * b, 1) : 0));
db('DSTDEV', 'Estimates the standard deviation based on a sample of selected database entries', (v) => Math.sqrt(st.varS(v)));
db('DSTDEVP', 'Calculates the standard deviation based on the entire population of selected database entries', (v) => Math.sqrt(st.varP(v)));
db('DSUM', 'Adds the numbers in a field of records that match the criteria', sumOf);
db('DVAR', 'Estimates variance based on a sample from selected database entries', st.varS);
db('DVARP', 'Calculates variance based on the entire population of selected database entries', st.varP);
const COUNT = 'database, [field], criteria';
def('DCOUNT', 'Database', COUNT, 'Counts the cells that contain numbers in records that match the criteria', 'a', (args, cx) => select(args, cx, true).filter((v) => typeof v === 'number').length, { min: 3 });
def('DCOUNTA', 'Database', COUNT, 'Counts nonblank cells in records that match the criteria', 'a', (args, cx) => select(args, cx, true).filter((v) => v !== null).length, { min: 3 });
def('DGET', 'Database', SIG, 'Extracts a single record that matches the criteria', 'a', (args, cx) => { const v = select(args, cx); if (!v.length) throw ERR.VALUE; if (v.length > 1) throw ERR.NUM; return v[0]; });
