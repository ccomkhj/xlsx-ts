import type { Drawing } from '../core/model.js';

/** CSS transform of a turned or mirrored object, if it is one. */
export function turnCss(d: Drawing): string | undefined { const t = [d.rot ? `rotate(${+d.rot}deg)` : '', d.flipH ? 'scaleX(-1)' : '', d.flipV ? 'scaleY(-1)' : ''].filter(Boolean).join(' '); return t || undefined; }
/** Place of the whole picture inside its frame, in percent of the frame, when parts of it are cut off. */
export function cropBox(d: Drawing): { left: number; top: number; width: number; height: number } | null {
  if (d.kind !== 'image' || !d.crop) return null; const [l, t, r, b] = d.crop.map(Number), w = 1 - l - r, h = 1 - t - b; return w > 0 && h > 0 ? { left: (-l / w) * 100, top: (-t / h) * 100, width: 100 / w, height: 100 / h } : null;
}
