/** Canvas colours; the DOM chrome uses matching CSS variables from styles.ts. */
export interface GridTheme {
  dark: boolean; bg: string; fg: string; grid: string; freeze: string; hdrBg: string; hdrFg: string; hdrLine: string; hdrSel: string; hdrSelFg: string; hdrFull: string; hdrFullFg: string;
  accent: string; selFill: string; link: string; muted: string; error: string; ctl: string; chipFg: string; font: string;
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
