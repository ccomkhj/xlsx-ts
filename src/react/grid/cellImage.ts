import type { Formula } from '../../core/formula/formula.js';
import type { Node } from '../../core/formula/ast.js';
import type { Cell } from '../../core/model.js';

/** Sizing as in Excel: 0 fit, 1 fill, 2 original size, 3 the given height and width. */
export interface CellImage { url: string; sizing: number; height?: number; width?: number }
type Args = { sizing: number; height?: number; width?: number };
const known = new WeakMap<Formula, Args | null>();
const find = (n: Node): Extract<Node, { t: 'call' }> | null => {
  if (n.t !== 'call') return null; if (n.name === 'IMAGE') return n;
  if (/^(IF|IFERROR|IFNA|IFS|SWITCH|CHOOSE|LET)$/.test(n.name)) for (const a of n.args) { const h = find(a); if (h) return h; }
  return null;
};
/** The picture a cell shows when its formula calls IMAGE. The value of the cell is the address. */
export function cellImage(cell: Cell | undefined): CellImage | null {
  if (!cell?.f || typeof cell.v !== 'string') return null;
  let a = known.get(cell.f);
  if (a === undefined) { const n = find(cell.f.ast), num = (i: number) => { const x = n!.args[i]; return x?.t === 'lit' && typeof x.v === 'number' ? x.v : undefined; }; known.set(cell.f, (a = n ? { sizing: num(2) ?? 0, height: num(3), width: num(4) } : null)); }
  return a && /^(https?:\/\/|data:image\/|blob:|\.{0,2}\/)/i.test(cell.v) ? { url: cell.v, ...a } : null;
}
/** Address of another site a picture would be loaded from, or null when nothing leaves the page's own site. */
export function imageHost(url: string): string | null {
  if (/^(data|blob):/i.test(url)) return null;
  try { const u = new URL(url, location.href); return u.origin === location.origin ? null : u.host; } catch { return null; }
}
/** Where a picture of size `iw` x `ih` goes in a box. */
export function placeImage(im: CellImage, b: { x: number; y: number; w: number; h: number }, iw: number, ih: number, z: number) {
  const k = im.sizing === 0 ? Math.min(b.w / iw, b.h / ih) : 1;
  let w = im.sizing === 1 ? b.w : iw * k, h = im.sizing === 1 ? b.h : ih * k;
  if (im.sizing === 2) { w = iw * z; h = ih * z; }
  if (im.sizing === 3) { h = im.height ? im.height * z : ((im.width! * ih) / iw) * z; w = im.width ? im.width * z : ((im.height! * iw) / ih) * z; }
  return { x: b.x + (b.w - w) / 2, y: b.y + (b.h - h) / 2, w, h };
}
