import type { SheetMeta } from './model.js';
import type { Sheet } from './sheet.js';
import type { Workbook } from './workbook.js';

/** How a spreadsheet looks. Colours are `#rrggbb`. Only `name`, `paper`, `ink` and `accent` are needed; the rest follows from them. */
export interface SheetTheme {
  /** Shown in the list of themes. */ name: string;
  /** Behind the cells. */ paper: string; /** Text. */ ink: string; /** Selection, buttons and other marks. */ accent: string;
  /** Six colours for charts, tables, decorated cells and the colour menus. White text should be readable on them. */ colors?: string[];
  /** Toolbars, row numbers and column letters. */ panel?: string;
  /** Lines between cells, and which of them are drawn. */ line?: string; lines?: 'all' | 'rows' | 'none';
  /** Every other row. */ band?: string;
  /** Header row of tables and of records shown with `rows`. */ header?: { bg?: string; ink?: string };
  /** CSS font list for cells without a font of their own. The page has to load fonts that aren't installed. */ font?: string; /** Text size in points, for fonts that run large or wide. 11 when left out. */ size?: number;
  /** With `chrome="cells"`: how round the corners are, in pixels. */ radius?: number;
  /** What changes in dark mode. Without it, a dark version is made from the colours. A theme with dark paper looks the same in both. */ dark?: Partial<Omit<SheetTheme, 'name' | 'dark'>>;
}
type RGB = [number, number, number];
const rgb = (h: string): RGB => { const n = parseInt(h.slice(1, 7), 16); return [n >> 16, (n >> 8) & 255, n & 255]; };
/** `a` with a share `k` of `b`. */
export const blendHex = (a: string, b: string, k: number): string => { const x = rgb(a), y = rgb(b); return '#' + x.map((v, i) => Math.round(v + (y[i] - v) * k).toString(16).padStart(2, '0')).join(''); };
export const luminance = (h: string): number => { const [r, g, b] = rgb(h).map((x) => { x /= 255; return x <= 0.03928 ? x / 12.92 : ((x + 0.055) / 1.055) ** 2.4; }); return 0.2126 * r + 0.7152 * g + 0.0722 * b; };
export const contrast = (a: string, b: string): number => { const x = luminance(a), y = luminance(b); return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05); };
/** Black or white, whichever reads better on the colour. */
export const inkFor = (bg: string): string => (contrast(bg, '#ffffff') >= 3.4 || luminance(bg) < 0.2 ? '#ffffff' : '#14171a');

const SERIF = '"Iowan Old Style", Palatino, "Palatino Linotype", "Book Antiqua", Charter, "Bitstream Charter", Cambria, serif', MONO = '"JetBrains Mono", "SF Mono", ui-monospace, Menlo, Consolas, "Liberation Mono", monospace', GROTESK = '"Helvetica Neue", Helvetica, Inter, Arial, sans-serif', SOFT = '"SF Pro Rounded", ui-rounded, Nunito, Quicksand, "Segoe UI", Inter, sans-serif', HUMAN = 'Optima, "Gill Sans", "Gill Sans MT", "Trebuchet MS", "Noto Sans", Carlito, sans-serif';
/** The themes that come with the spreadsheet. */
export const THEMES = {
  slate: { name: 'Slate', paper: '#ffffff', ink: '#1c2733', accent: '#3b5b7c', colors: ['#3b5b7c', '#c2573a', '#5f8a6b', '#a8842c', '#7a5c99', '#2f8296'], panel: '#eff2f5', line: '#dde3e9', header: { bg: '#e3e9ef', ink: '#1c2733' }, font: GROTESK, size: 10, radius: 8 },
  manuscript: { name: 'Manuscript', paper: '#fdfcf8', ink: '#24211c', accent: '#34508f', colors: ['#34508f', '#9b2f3f', '#4f7350', '#97731f', '#6b4a7d', '#3d7480'], panel: '#f5f2ea', line: '#e5dfd1', lines: 'rows', header: { bg: '#fdfcf8', ink: '#34508f' }, font: SERIF, radius: 2 },
  ledger: { name: 'Ledger', paper: '#fcfefa', ink: '#17271c', accent: '#1f7040', colors: ['#1f7040', '#b0432f', '#2f6690', '#937317', '#6f5289', '#4c7f7d'], panel: '#e9f2e6', line: '#cfe0cb', band: '#eef6ea', header: { bg: '#1f7040', ink: '#ffffff' }, font: HUMAN, size: 10, radius: 4, dark: { band: '#1a2a20' } },
  mono: { name: 'Mono', paper: '#ffffff', ink: '#0b0b0b', accent: '#0b0b0b', colors: ['#1a1a1a', '#d0021b', '#5c5c5c', '#8a8a8a', '#7a0010', '#3d3d3d'], panel: '#f4f4f4', line: '#dcdcdc', lines: 'rows', header: { bg: '#0b0b0b', ink: '#ffffff' }, font: GROTESK, size: 10, radius: 0, dark: { paper: '#0b0b0b', ink: '#f5f5f5', accent: '#f5f5f5', panel: '#1a1a1a', line: '#2e2e2e', header: { bg: '#f5f5f5', ink: '#0b0b0b' } } },
  lagoon: { name: 'Lagoon', paper: '#f8fdfd', ink: '#0f2e36', accent: '#0a7583', colors: ['#0a7583', '#d0532f', '#2d6fb0', '#a07a12', '#43875a', '#8a4f86'], panel: '#e2f2f3', line: '#cde5e7', band: '#eef8f8', header: { bg: '#0a7583', ink: '#ffffff' }, font: HUMAN, size: 10, radius: 12 },
  lavender: { name: 'Lavender', paper: '#fcfbff', ink: '#29233f', accent: '#6a4cc4', colors: ['#6a4cc4', '#c23e7c', '#2a7f8c', '#a8701a', '#4169c9', '#5d7f35'], panel: '#f0ecfb', line: '#e2dcf4', header: { bg: '#e6dffa', ink: '#412b8c' }, font: SOFT, size: 10, radius: 14 },
  blossom: { name: 'Blossom', paper: '#fffbfc', ink: '#3c1f2c', accent: '#bf2d67', colors: ['#bf2d67', '#4d7a4f', '#b8621b', '#7550a8', '#2f7a92', '#93503f'], panel: '#fceaf0', line: '#f3d7e1', band: '#fef3f6', header: { bg: '#f9d3e0', ink: '#7d1541' }, font: SOFT, size: 10, radius: 16 },
  citrus: { name: 'Citrus', paper: '#fffef7', ink: '#2c2a12', accent: '#a65a00', colors: ['#b45f06', '#4f7a1e', '#c0392b', '#8a6d00', '#1f7a6b', '#7a4b9a'], panel: '#fdf3cc', line: '#eee6bd', header: { bg: '#ffd84d', ink: '#2c2a12' }, font: SOFT, size: 10, radius: 10, dark: { accent: '#ffc53d', header: { bg: '#ffd84d', ink: '#2c2a12' } } },
  midnight: { name: 'Midnight', paper: '#101830', ink: '#e4eaf8', accent: '#86a8ff', colors: ['#4a72e0', '#d9487d', '#1b8a8f', '#b36a14', '#8558d6', '#3f8a4d'], panel: '#182241', line: '#26335a', header: { bg: '#22305c', ink: '#c9d7ff' }, font: GROTESK, size: 10, radius: 10 },
  graphite: { name: 'Graphite', paper: '#1d1d1f', ink: '#ededee', accent: '#ff9d4d', colors: ['#c8651b', '#3a7fc4', '#4b8a52', '#b0457a', '#8267c7', '#98791f'], panel: '#28282b', line: '#36363a', band: '#232326', header: { bg: '#323236', ink: '#ffc79c' }, font: GROTESK, size: 10, radius: 8 },
  blueprint: { name: 'Blueprint', paper: '#143a6b', ink: '#eef5ff', accent: '#ffd45e', colors: ['#2f78c4', '#c4572f', '#2c8a74', '#a17a10', '#8a62c4', '#b84a76'], panel: '#0f2f59', line: '#2f5a92', header: { bg: '#0f2f59', ink: '#ffd45e' }, font: MONO, size: 9.5, radius: 0 },
  terminal: { name: 'Terminal', paper: '#0c130e', ink: '#a5efb4', accent: '#4be377', colors: ['#1f8a45', '#a87408', '#2b7fa3', '#b8483c', '#8a62b8', '#5d7d1f'], panel: '#121d15', line: '#1d3324', lines: 'rows', header: { bg: '#163522', ink: '#c9ffd5' }, font: MONO, size: 9.5, radius: 0 },
  contrast: { name: 'Contrast', paper: '#ffffff', ink: '#000000', accent: '#0000b8', colors: ['#0000b8', '#b00000', '#005c1f', '#6b4200', '#5a0082', '#00515c'], panel: '#ffffff', line: '#6b6b6b', header: { bg: '#000000', ink: '#ffffff' }, font: GROTESK, size: 10, radius: 0, dark: { paper: '#000000', ink: '#ffffff', accent: '#ffe600', panel: '#000000', line: '#949494', header: { bg: '#ffffff', ink: '#000000' } } },
} satisfies Record<string, SheetTheme>;
export type ThemeName = keyof typeof THEMES;
/** What `theme` and `workbook.meta.design` take: the name of a theme that comes with the spreadsheet, or one of your own. */
export type ThemeChoice = ThemeName | SheetTheme;
export const themeOf = (t: ThemeChoice | string | null | undefined): SheetTheme | undefined => (!t ? undefined : typeof t === 'object' ? t : Object.hasOwn(THEMES, t) ? (THEMES as Record<string, SheetTheme>)[t] : undefined);

/** A theme with everything filled in, for light or dark surroundings. */
export interface Skin { dark: boolean; paper: string; ink: string; accent: string; onAccent: string; panel: string; line: string; lines: 'all' | 'rows' | 'none'; band?: string; headBg: string; headInk: string; font?: string; size?: number; radius: number; /** In the order of `workbook.meta.theme`. */ palette: string[] }
const skins = new WeakMap<SheetTheme, [Skin?, Skin?]>();
export function skinOf(t: SheetTheme, dark: boolean): Skin {
  let two = skins.get(t); if (!two) skins.set(t, (two = [])); const have = two[dark ? 1 : 0]; if (have) return have;
  let q: Omit<SheetTheme, 'name'> = t; const night = luminance(t.paper) < 0.18;
  if (dark && !night) {
    const paper = t.dark?.paper ?? blendHex('#17191c', t.accent, 0.07), ink = t.dark?.ink ?? blendHex('#eceef1', t.paper, 0.3); let accent = t.dark?.accent ?? t.accent; for (let i = 0; i < 9 && contrast(accent, paper) < 5; i++) accent = blendHex(accent, '#ffffff', 0.14);
    q = { colors: t.colors, lines: t.lines, font: t.font, size: t.size, radius: t.radius, paper, ink, accent, panel: blendHex(paper, ink, 0.07), line: blendHex(paper, ink, 0.14), band: t.band && blendHex(paper, ink, 0.035), header: { bg: blendHex(paper, accent, 0.24), ink: blendHex(ink, '#ffffff', 0.4) }, ...t.dark };
  }
  const { paper, ink, accent } = q, headBg = q.header?.bg ?? blendHex(paper, accent, 0.12), c = [...(t.colors ?? []), ...DEFAULT_COLORS.slice(t.colors?.length ?? 0)].slice(0, 6); if (!t.colors) c[0] = t.accent;
  const out: Skin = { dark: luminance(paper) < 0.18, paper, ink, accent, onAccent: inkFor(accent), panel: q.panel ?? blendHex(paper, ink, 0.04), line: q.line ?? blendHex(paper, ink, 0.13), lines: q.lines ?? 'all', band: q.band, headBg, headInk: q.header?.ink ?? (contrast(headBg, ink) >= 4.5 ? ink : inkFor(headBg)), font: q.font, size: q.size, radius: q.radius ?? 0, palette: ['#ffffff', '#000000', blendHex('#ffffff', c[0], 0.1), blendHex(c[0], '#000000', 0.55), ...c, c[0], c[4]] };
  two[dark ? 1 : 0] = out; return out;
}
const DEFAULT_COLORS = ['#3b5b7c', '#c2573a', '#5f8a6b', '#a8842c', '#7a5c99', '#2f8296'];
const HEX = /^#[0-9a-f]{6}$/i, FONT = /^[^;{}<>()\\]{1,300}$/;
/** Whether something read from a file can be used as a theme. */
export function isTheme(t: any): t is ThemeChoice {
  if (typeof t === 'string') return Object.hasOwn(THEMES, t); if (!t || typeof t !== 'object' || typeof t.name !== 'string' || t.name.length > 80) return false;
  const opt = (v: unknown, f: (x: any) => boolean) => v === undefined || f(v), hex = (v: unknown) => typeof v === 'string' && HEX.test(v), rest = (o: any, all: boolean): boolean => o && typeof o === 'object' && ['paper', 'ink', 'accent'].every((k) => (all ? hex(o[k]) : opt(o[k], hex))) && ['panel', 'line', 'band'].every((k) => opt(o[k], hex)) && opt(o.colors, (l) => Array.isArray(l) && l.length <= 6 && l.every(hex)) && opt(o.header, (h) => h && typeof h === 'object' && opt(h.bg, hex) && opt(h.ink, hex)) && opt(o.lines, (l) => l === 'all' || l === 'rows' || l === 'none') && opt(o.font, (f) => typeof f === 'string' && FONT.test(f)) && opt(o.size, (n) => typeof n === 'number' && n >= 6 && n <= 20) && opt(o.radius, (n) => typeof n === 'number' && n >= 0 && n <= 40);
  return rest(t, true) && opt(t.dark, (d) => rest(d, false));
}
/** Give the workbook a theme, as one step to undo. Its colours also go into Excel files. `null` takes it away again. */
export function setTheme(wb: Workbook, t: ThemeChoice | null) {
  if (t && !isTheme(t)) throw new Error(typeof t === 'string' ? `There is no theme named "${t}".` : 'A theme needs a name, and paper, ink and accent as #rrggbb.');
  wb.transact('Theme', () => { wb.setWb('design', t ?? undefined); wb.setWb('theme', t ? skinOf(themeOf(t)!, false).palette : undefined); });
}
/** A picture behind the cells of a sheet. `strength` goes from 0 (invisible) to 1. */
export function setBackground(s: Sheet, src: string | null, strength = 0.25) { const b: SheetMeta['background'] = src ? { src, strength: Math.max(0.02, Math.min(1, strength)) } : undefined; s.wb.transact('Background', () => s.wb.setMeta(s, 'background', b)); }
