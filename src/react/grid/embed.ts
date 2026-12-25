import { canvas2d } from './canvas2d.js';
import { displayText } from '../../core/display.js';
import type { Workbook } from '../../core/workbook.js';
import { fontOf, measure, useBase } from './text.js';
import { DEFAULT_FONT, gridTheme, skinTheme, type GridTheme } from './theme.js';
import { blendHex, type Skin } from '../../core/themes.js';

/** What the page around the spreadsheet looks like. */
export interface HostLook { bg: string; fg: string; font: string; /** Text size in pixels. */ size: number; dark: boolean }
type RGB = [number, number, number];
let probe: CanvasRenderingContext2D | null = null;
/** Any CSS colour, also oklch() and color-mix(), as numbers. */
function rgba(css: string): [...RGB, number] {
  probe ??= canvas2d(Object.assign(document.createElement('canvas'), { width: 1, height: 1 }), { willReadFrequently: true });
  probe.clearRect(0, 0, 1, 1); probe.fillStyle = '#000'; probe.fillStyle = css; probe.fillRect(0, 0, 1, 1); const d = probe.getImageData(0, 0, 1, 1).data; return [d[0], d[1], d[2], d[3] / 255];
}
const hex = (c: RGB) => '#' + c.map((x) => Math.round(x).toString(16).padStart(2, '0')).join('');
const blend = (a: RGB, b: RGB, k: number): RGB => [0, 1, 2].map((i) => a[i] + (b[i] - a[i]) * k) as RGB;
const light = (c: RGB) => (c[0] * 0.299 + c[1] * 0.587 + c[2] * 0.114) / 255;

/** Read the background, text colour and font that the element sits in. */
export function hostLook(el: HTMLElement): HostLook {
  const up = (e: Element): Element | null => e.parentElement ?? (e.getRootNode() instanceof ShadowRoot ? (e.getRootNode() as ShadowRoot).host : null), at = up(el) ?? el, st = getComputedStyle(at), layers: [...RGB, number][] = [];
  for (let e: Element | null = at; e; e = up(e)) { const q = rgba(getComputedStyle(e).backgroundColor); if (q[3] > 0) layers.push(q); if (q[3] > 0.99) break; }
  const scheme = getComputedStyle(at).colorScheme; let bg: RGB = /dark/.test(scheme) && !/light/.test(scheme) && !layers.some((l) => l[3] > 0.99) ? [18, 18, 18] : [255, 255, 255];
  for (const [r, g, b, a] of layers.reverse()) bg = blend(bg, [r, g, b], a);
  const f = rgba(st.color); return { bg: hex(bg), fg: hex(blend(bg, [f[0], f[1], f[2]], f[3])), font: st.fontFamily || DEFAULT_FONT, size: parseFloat(st.fontSize) || 14, dark: light(bg) < 0.45 };
}
/** Call `f` when the page may have changed its look: a class or attribute on any element around, or the system setting. */
export function watchLook(el: HTMLElement, f: () => void): () => void {
  let t = 0; const go = () => { f(); clearTimeout(t); t = window.setTimeout(f, 380); /* once more when a colour transition has ended */ }, mo = new MutationObserver(go), mq = matchMedia('(prefers-color-scheme: dark)');
  for (let e = el.parentElement; e; e = e.parentElement) mo.observe(e, { attributes: true, attributeFilter: ['class', 'style', 'data-theme', 'data-mode', 'data-color-scheme'] });
  mq.addEventListener('change', go); return () => { clearTimeout(t); mo.disconnect(); mq.removeEventListener('change', go); };
}
/** The same for menus, bars and dialogs, as CSS variables. */
export const hostVars = (h: HostLook): Record<string, string> => { const bg = rgba(h.bg).slice(0, 3) as RGB, fg = rgba(h.fg).slice(0, 3) as RGB, on = (k: number) => hex(blend(bg, fg, k)), d = h.dark ? 1 : 0; return { '--xbg': on(d * 0.04), '--xfg': h.fg, '--xpanel': on(0.03 + d * 0.05), '--xmute': on(0.64), '--xline': on(0.13 + d * 0.05), '--xline2': on(0.24), '--xhover': on(0.07 + d * 0.05), '--xinput': h.bg }; };
export const NO_VARS: Record<string, string> = Object.fromEntries(['--xbg', '--xfg', '--xpanel', '--xmute', '--xline', '--xline2', '--xhover', '--xinput', '--xa-ink'].map((k) => [k, '']));
/** Grid colours made from the page's own. */
export function cellsTheme(h: HostLook, accent: string): GridTheme {
  const bg = rgba(h.bg).slice(0, 3) as RGB, fg = rgba(h.fg).slice(0, 3) as RGB, on = (k: number) => hex(blend(bg, fg, k)), line = on(h.dark ? 0.15 : 0.11);
  return { ...gridTheme(h.dark, accent), bg: h.bg, fg: h.fg, grid: line, freeze: line, hdrBg: h.bg, hdrFg: on(0.5), hdrSelFg: accent, muted: on(0.55), ctl: on(0.28), font: h.font, cells: { size: (h.size * 72) / 96, pad: 10, headBg: on(0.04), headFg: on(0.66) } };
}
/** A theme for cells inside a page, which lends its text size. */
export function skinCells(k: Skin, h: HostLook): GridTheme { const t = skinTheme(k); return { ...t, freeze: k.line, hdrBg: k.paper, hdrFg: blendHex(k.paper, k.ink, 0.6), font: k.font ?? h.font, cells: { size: ((h.size * 72) / 96) * ((k.size ?? 11) / 11), pad: 10, headBg: k.headBg, headFg: k.headInk } }; }
/** Roomier rows, and columns as wide as their content, for content that brings no sizes of its own. */
export function comfort(wb: Workbook, h: HostLook, all = false) {
  useBase({ font: h.font, cells: { size: (h.size * 72) / 96 } }); const row = Math.max(30, Math.round(h.size * 2.5));
  wb.load(() => {
    for (const s of wb.sheets) {
      if (!all && ([...s.rowInfo.values()].some((d) => d.size !== undefined && d.fixed) || [...s.colInfo.values()].some((d) => d.size !== undefined))) continue; for (const [r, d] of s.rowInfo) if (d.size !== undefined && !d.fixed && d.size < row + 6) wb.putDim(s, 'row', r, { size: undefined }); // grown for a larger font, which fits now
      if (s.meta.defaultRowHeight === 20) wb.setMeta(s, 'defaultRowHeight', row); if (s.meta.defaultColWidth === 64) wb.setMeta(s, 'defaultColWidth', 110); s.invalidateGeometry();
      const n = Math.min(s.rowCount, 300); for (let c = 0; c < Math.min(s.colCount, 60); c++) { if (s.colInfo.get(c)?.size !== undefined) continue; let w = 0; for (let r = 0; r < n; r++) { const t = displayText(s, r, c); if (t) w = Math.max(w, measure(fontOf(s.style(r, c), 1), t) + 26); } if (w > s.meta.defaultColWidth) wb.putDim(s, 'col', c, { size: Math.min(360, Math.ceil(w)) }); }
    }
  }, true);
}
