import { ERR } from '../../errors.js';
import { eachNumber, int, num } from '../coerce.js';
import { def } from '../registry.js';

/** Neumaier-compensated sum. */
export function ksum(add: (cb: (n: number) => void) => void): number {
  let s = 0, c = 0;
  add((n) => { const t = s + n; c += Math.abs(s) >= Math.abs(n) ? s - t + n : n - t + s; s = t; });
  return s + c;
}
def('SUM', 'Math', 'number1, [number2], ...', 'Adds its arguments', 'a', (args) => ksum((cb) => eachNumber(args, cb)));
def('SEQUENCE', 'Array', 'rows, [columns], [start], [step]', 'Generates a list of sequential numbers in an array', 's', ([r, c, s, st]) => {
  const R = r === null ? 1 : int(r), C = c === undefined || c === null ? 1 : int(c), a = s === undefined || s === null ? 1 : num(s), d = st === undefined || st === null ? 1 : num(st);
  if (R < 1 || C < 1) throw ERR.CALC;
  if (R * C > 5e6) throw ERR.NUM;
  return Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => a + (i * C + j) * d));
});
