import { shadeOf, THEME, tint, type Palette } from '../../core/tables.js';
import { blendHex, contrast } from '../../core/themes.js';
import type { GridTheme } from './theme.js';

/** `#rrggbb`, `theme:<n>[:tint]`, or undefined. For text, white stays white, as it stands on a fill; black is left to the background. */
export function resolveColor(c: string | undefined, theme: Palette = THEME, text = false): string | undefined {
  if (!c || c[0] === '#') return c || undefined;
  const m = /^theme:(\d+)(?::(-?[\d.]+))?$/.exec(c);
  if (!m) return c;
  const n = +m[1], t = m[2] ? +m[2] : 0; if (text && theme.paper && !t && n < 2) return n ? undefined : '#ffffff';
  return shadeOf(theme, n, t);
}
export function lum(hex: string): number {
  if (hex[0] !== '#' || hex.length < 7) return 0.5;
  const n = parseInt(hex.slice(1, 7), 16), f = (x: number) => { x /= 255; return x <= 0.03928 ? x / 12.92 : ((x + 0.055) / 1.055) ** 2.4; };
  return 0.2126 * f(n >> 16) + 0.7152 * f((n >> 8) & 255) + 0.0722 * f(n & 255);
}
/** Text colour that stays readable: explicit colours are kept, except near-black on the dark canvas. */
export function ink(color: string | undefined, bg: string | undefined, t: GridTheme): string {
  const p = t.palette?.paper;
  if (p) { // a theme: the better readable of its two colours, and coloured text strong enough for its paper
    const auto = (b: string) => { const [k, w] = t.dark ? ['#14171a', t.fg] : [t.fg, '#ffffff']; return contrast(b, k) >= contrast(b, w) ? k : w; };
    if (!color || color[0] !== '#') return color || (bg ? auto(bg) : t.fg); if (!t.dark) return color; if (bg) return contrast(color, bg) < 2 ? auto(bg) : color; let k = color; if (contrast(k, t.bg) < 3.4) for (let i = 0; i < 12 && contrast(k, t.bg) < 4.5; i++) k = blendHex(k, t.fg, 0.2); return k;
  }
  if (color) return t.dark && !bg && lum(color) < 0.16 ? tint(color, lum(color) < 0.02 ? 0.88 : 0.55) : color;
  if (!bg) return t.fg;
  return lum(bg) > 0.36 ? '#1b1f23' : t.dark || lum(bg) < 0.12 ? '#ffffff' : '#1b1f23';
}
