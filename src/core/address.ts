export const MAX_ROWS = 1048576;
export const MAX_COLS = 16384;

/** Inclusive, zero-based, normalised rectangle. */
export interface Range { r1: number; c1: number; r2: number; c2: number }
export interface CellPos { r: number; c: number }

const colCache: string[] = [];
export function colName(c: number): string {
  const hit = colCache[c];
  if (hit) return hit;
  let s = '';
  for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return (colCache[c] = s);
}
export function colIndex(name: string): number {
  let n = 0;
  for (let i = 0; i < name.length; i++) n = n * 26 + ((name.charCodeAt(i) & 0xdf) - 64);
  return n - 1;
}
export const cellName = (r: number, c: number) => colName(c) + (r + 1);

export function parseCell(a: string): CellPos | null {
  const m = /^\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})$/.exec(a.trim());
  if (!m) return null;
  const c = colIndex(m[1]), r = +m[2] - 1;
  return c < MAX_COLS && r < MAX_ROWS ? { r, c } : null;
}

/** Parse `A1`, `A1:B2`, `A:C`, `2:5` (absolute markers allowed). */
export function parseRange(a: string): Range | null {
  const s = a.trim().replace(/\$/g, '');
  const i = s.indexOf(':');
  if (i < 0) {
    const p = parseCell(s);
    return p && { r1: p.r, c1: p.c, r2: p.r, c2: p.c };
  }
  const x = s.slice(0, i), y = s.slice(i + 1);
  const p = parseCell(x), q = parseCell(y);
  if (p && q) return normRange(p.r, p.c, q.r, q.c);
  if (/^[A-Za-z]{1,3}$/.test(x) && /^[A-Za-z]{1,3}$/.test(y)) {
    const g = normRange(0, colIndex(x), MAX_ROWS - 1, colIndex(y));
    return g.c2 < MAX_COLS ? g : null;
  }
  if (/^\d{1,7}$/.test(x) && /^\d{1,7}$/.test(y)) {
    const g = normRange(+x - 1, 0, +y - 1, MAX_COLS - 1);
    return g.r1 >= 0 && g.r2 < MAX_ROWS ? g : null;
  }
  return null;
}
export const normRange = (r1: number, c1: number, r2: number, c2: number): Range => ({
  r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2),
});
export function rangeName(g: Range, abs = false): string {
  const d = abs ? '$' : '';
  if (g.r1 === 0 && g.r2 === MAX_ROWS - 1) return `${d}${colName(g.c1)}:${d}${colName(g.c2)}`;
  if (g.c1 === 0 && g.c2 === MAX_COLS - 1) return `${d}${g.r1 + 1}:${d}${g.r2 + 1}`;
  const a = `${d}${colName(g.c1)}${d}${g.r1 + 1}`;
  return g.r1 === g.r2 && g.c1 === g.c2 ? a : `${a}:${d}${colName(g.c2)}${d}${g.r2 + 1}`;
}
export const inRange = (g: Range, r: number, c: number) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2;
export const contains = (a: Range, b: Range) => a.r1 <= b.r1 && a.c1 <= b.c1 && a.r2 >= b.r2 && a.c2 >= b.c2;
export const intersects = (a: Range, b: Range) => a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
export function intersect(a: Range, b: Range): Range | null {
  return intersects(a, b)
    ? { r1: Math.max(a.r1, b.r1), c1: Math.max(a.c1, b.c1), r2: Math.min(a.r2, b.r2), c2: Math.min(a.c2, b.c2) }
    : null;
}
export const unionRange = (a: Range, b: Range): Range => ({
  r1: Math.min(a.r1, b.r1), c1: Math.min(a.c1, b.c1), r2: Math.max(a.r2, b.r2), c2: Math.max(a.c2, b.c2),
});
export const sameRange = (a: Range, b: Range) => a.r1 === b.r1 && a.c1 === b.c1 && a.r2 === b.r2 && a.c2 === b.c2;
export const cellRange = (r: number, c: number): Range => ({ r1: r, c1: c, r2: r, c2: c });
/** a minus b, as up to four rectangles. */
export function subtractRange(a: Range, b: Range): Range[] {
  const x = intersect(a, b);
  if (!x) return [a];
  const out: Range[] = [];
  if (x.r1 > a.r1) out.push({ ...a, r2: x.r1 - 1 });
  if (x.r2 < a.r2) out.push({ ...a, r1: x.r2 + 1 });
  if (x.c1 > a.c1) out.push({ r1: x.r1, r2: x.r2, c1: a.c1, c2: x.c1 - 1 });
  if (x.c2 < a.c2) out.push({ r1: x.r1, r2: x.r2, c1: x.c2 + 1, c2: a.c2 });
  return out;
}

export type Axis = 'row' | 'col';
/** Shift an inclusive [a,b] span for an insert (n>0) or delete (n<0) at `at`. Returns null when wholly deleted. */
export function shiftSpan(a: number, b: number, at: number, n: number, max: number): [number, number] | null {
  if (n > 0) {
    if (at <= a) return a + n >= max ? null : [a + n, Math.min(b + n, max - 1)];
    return at <= b ? [a, Math.min(b + n, max - 1)] : [a, b];
  }
  const end = at - n; // exclusive end of the deleted span
  if (end <= a) return [a + n, b + n];
  if (at > b) return [a, b];
  if (at <= a && end > b) return null;
  if (at <= a) return [at, b + n];
  return [a, end > b ? at - 1 : b + n];
}
export function shiftRange(g: Range, axis: Axis, at: number, n: number): Range | null {
  if (axis === 'row') {
    if (g.r1 === 0 && g.r2 === MAX_ROWS - 1) return g;
    const s = shiftSpan(g.r1, g.r2, at, n, MAX_ROWS);
    return s && { ...g, r1: s[0], r2: s[1] };
  }
  if (g.c1 === 0 && g.c2 === MAX_COLS - 1) return g;
  const s = shiftSpan(g.c1, g.c2, at, n, MAX_COLS);
  return s && { ...g, c1: s[0], c2: s[1] };
}
/** Quote a sheet name for use in a formula when needed. */
export function quoteSheet(name: string): string {
  return /^[A-Za-z_\u0080-\uffff][\w.\u0080-\uffff]*$/.test(name) && !parseCell(name) && !/^(r|c|rc|r\d+c?\d*|c\d+|true|false)$/i.test(name)
    ? name : `'${name.replace(/'/g, "''")}'`;
}
