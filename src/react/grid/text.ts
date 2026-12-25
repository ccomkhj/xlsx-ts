import { canvas2d } from './canvas2d.js';
import type { Style } from '../../core/style.js';
import { DEFAULT_FONT, DEFAULT_SIZE } from './theme.js';

let FONT = DEFAULT_FONT, SIZE = DEFAULT_SIZE;
/** Font of cells without one of their own. Spreadsheets on one page can differ, so each sets it before it measures or paints. */
export const useBase = (t?: { font: string; size?: number; cells?: { size: number } } | null) => { FONT = t?.font ?? DEFAULT_FONT; SIZE = t?.cells?.size ?? t?.size ?? DEFAULT_SIZE; };

const widths = new Map<string, Map<string, number>>();
let cx: CanvasRenderingContext2D | null = null;
const context = () => (cx ??= canvas2d(document.createElement('canvas')));
export const fontPx = (size: number | undefined, z: number) => ((size ?? SIZE) * 96 * z) / 72;
export function fontOf(s: Pick<Style, 'font' | 'size' | 'bold' | 'italic' | 'vertAlign'>, z: number): string {
  const px = fontPx(s.size, z) * (s.vertAlign ? 0.65 : 1), fam = s.font ? (s.font.includes(',') ? s.font : `"${s.font.replace(/"/g, '')}", ${/^(Calibri|Aptos)/i.test(s.font) ? 'Carlito, ' : /^Cambria/i.test(s.font) ? 'Caladea, serif, ' : /^(Consolas|Courier)/i.test(s.font) ? 'monospace, ' : ''}${DEFAULT_FONT}`) : FONT;
  return `${s.italic ? 'italic ' : ''}${s.bold ? '700 ' : ''}${Math.round(px * 100) / 100}px ${fam}`;
}
export function measure(font: string, text: string): number {
  let m = widths.get(font);
  if (!m) { if (widths.size > 200) widths.clear(); widths.set(font, (m = new Map())); }
  let w = m.get(text);
  if (w === undefined) { const c = context(); if (c.font !== font) c.font = font; w = c.measureText(text).width; if (m.size > 20000) m.clear(); m.set(text, w); }
  return w;
}
const wraps = new Map<string, string[]>();
/** Greedy word wrap; long words break by character. */
export function wrapLines(font: string, text: string, width: number): string[] {
  const k = `${font}|${Math.round(width)}|${text}`;
  let out = wraps.get(k);
  if (out) return out;
  out = [];
  for (const para of text.split('\n')) {
    if (measure(font, para) <= width) { out.push(para); continue; }
    let line = '';
    for (const word of para.match(/\s+|[^\s-]+-?|-/g) ?? []) {
      if (measure(font, line + word.trimEnd()) <= width) { line += word; continue; }
      if (line) { out.push(line.trimEnd()); line = ''; }
      if (/^\s+$/.test(word)) continue;
      let w = word;
      while (measure(font, w) > width && w.length > 1) { let n = 1; while (n < w.length && measure(font, w.slice(0, n + 1)) <= width) n++; out.push(w.slice(0, n)); w = w.slice(n); }
      line = w;
    }
    out.push(line.trimEnd());
  }
  if (wraps.size > 5000) wraps.clear();
  wraps.set(k, out);
  return out;
}
export const lineHeight = (s: Pick<Style, 'size'>, z: number) => Math.round(fontPx(s.size, z) * 1.26);
export function ellipsis(font: string, text: string, w: number): string {
  if (measure(font, text) <= w) return text;
  let lo = 0, hi = text.length;
  while (lo < hi) { const m = (lo + hi + 1) >> 1; if (measure(font, text.slice(0, m) + '…') <= w) lo = m; else hi = m - 1; }
  return lo ? text.slice(0, lo) + '…' : '';
}
