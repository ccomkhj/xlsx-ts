import type { Palette } from '../../core/tables.js';
import { blendHex, contrast, type Skin } from '../../core/themes.js';

/** Canvas colours; the DOM chrome uses matching CSS variables from styles.ts. */
export interface GridTheme {
  dark: boolean; bg: string; fg: string; grid: string; freeze: string; hdrBg: string; hdrFg: string; hdrLine: string; hdrSel: string; hdrSelFg: string; hdrFull: string; hdrFullFg: string;
  accent: string; selFill: string; link: string; muted: string; error: string; ctl: string; chipFg: string; font: string;
  /** What `theme:4` and the like stand for on screen. */ palette?: Palette; /** Text on the accent colour. */ onAccent?: string; /** With a theme: which lines are drawn, every other row, the space around the cells, default text size in points. */ lines?: 'all' | 'rows' | 'none'; band?: string; out?: string; size?: number;
  /** Set when only the cells are shown, inside another page: text size in points, room beside text, and the header row of tables. */
  cells?: { size: number; pad: number; headBg: string; headFg: string };
}
export const DEFAULT_FONT = 'Aptos, Calibri, Carlito, "Segoe UI", "Helvetica Neue", Arial, sans-serif';
export const DEFAULT_SIZE = 11;
export function gridTheme(dark: boolean, accent: string): GridTheme {
  const a = (x: number) => { const n = parseInt(accent.slice(1), 16); return `rgba(${n >> 16},${(n >> 8) & 255},${n & 255},${x})`; };
  return dark
    ? { dark, bg: '#1b1d1f', fg: '#e8eaed', grid: '#33373b', freeze: '#6b7177', hdrBg: '#25282b', hdrFg: '#a9afb5', hdrLine: '#3a3f44', hdrSel: '#33423b', hdrSelFg: '#8fdcb8', hdrFull: accent, hdrFullFg: '#ffffff', accent, selFill: a(0.18), link: '#7ab8ff', muted: '#8b9198', error: '#ff7b72', ctl: '#4a5056', chipFg: '#1c2024', font: DEFAULT_FONT }
    : { dark, bg: '#ffffff', fg: '#1b1f23', grid: '#e1e4e7', freeze: '#9aa1a8', hdrBg: '#f5f6f7', hdrFg: '#5b636b', hdrLine: '#d8dcdf', hdrSel: '#dcebe3', hdrSelFg: '#0b5a3c', hdrFull: accent, hdrFullFg: '#ffffff', accent, selFill: a(0.09), link: '#0563c1', muted: '#7a828a', error: '#c62828', ctl: '#b9c0c6', chipFg: '#1c2024', font: DEFAULT_FONT };
}
/** Colours for formula references, in order of appearance. */
export const REF_COLORS = ['#1f6feb', '#c93c37', '#8250df', '#1a7f37', '#bf3989', '#9a6700', '#0f8b8d', '#e16f24'];

/** The colours of cells on screen: those of the workbook, or of the theme, on the paper of the theme. */
export function paletteOf(skin: Skin | null, own: string[] | undefined, dark = false): Palette | undefined {
  if (!skin) return own; const p = Object.assign((own ?? skin.palette).slice(), { paper: skin.paper, ink: skin.ink, dark, line: skin.line, band: skin.band, head: { bg: skin.headBg, ink: skin.headInk } }) as Palette; return p;
}
/** Grid colours of a theme. */
export function skinTheme(k: Skin): GridTheme {
  const on = (x: number) => blendHex(k.paper, k.ink, x), n = parseInt(k.accent.slice(1), 16), sel = blendHex(k.panel, k.accent, k.dark ? 0.3 : 0.18), strong = (b: string) => { let c = k.accent; for (let i = 0; i < 8 && contrast(c, b) < 4.5; i++) c = blendHex(c, k.ink, 0.25); return c; };
  return { dark: k.dark, bg: k.paper, fg: k.ink, grid: k.line, freeze: blendHex(k.line, k.ink, 0.35), hdrBg: k.panel, hdrFg: blendHex(k.panel, k.ink, 0.66), hdrLine: blendHex(k.line, k.ink, 0.06), hdrSel: sel, hdrSelFg: strong(sel), hdrFull: k.accent, hdrFullFg: k.onAccent, accent: k.accent, selFill: `rgba(${n >> 16},${(n >> 8) & 255},${n & 255},${k.dark ? 0.2 : 0.1})`, link: k.dark ? '#9cc9ff' : '#0b57b8', muted: on(0.62), error: k.dark ? '#ff8f87' : '#c0271c', ctl: on(0.32), chipFg: '#1c2024', font: k.font ?? DEFAULT_FONT, onAccent: k.onAccent, lines: k.lines, band: k.band, out: blendHex(k.panel, k.ink, k.dark ? 0.03 : 0.035), size: k.size };
}
/** The same for menus, bars and dialogs, as CSS variables. */
export const skinVars = (k: Skin): Record<string, string> => { const on = (x: number) => blendHex(k.paper, k.ink, x); return { '--xa': k.accent, '--xa-ink': k.onAccent, '--xbg': k.dark ? on(0.03) : k.paper, '--xfg': k.ink, '--xpanel': k.panel, '--xmute': on(0.7), '--xline': k.line, '--xline2': blendHex(k.line, k.ink, 0.16), '--xhover': blendHex(k.panel, k.ink, k.dark ? 0.1 : 0.06), '--xinput': k.paper }; };
