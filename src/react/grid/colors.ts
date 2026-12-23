import { THEME, tint } from '../../core/tables.js';
import type { GridTheme } from './theme.js';

/** `#rrggbb`, `theme:<n>[:tint]`, or undefined. */
export function resolveColor(c: string | undefined, theme: string[] = THEME): string | undefined {
  if (!c || c[0] === '#') return c || undefined;
  const m = /^theme:(\d+)(?::(-?[\d.]+))?$/.exec(c);
  if (!m) return c;
  const b = theme[+m[1]] ?? THEME[+m[1]] ?? '#000000';
  return m[2] ? tint(b, +m[2]) : b;
}
export function lum(hex: string): number {
  if (hex[0] !== '#' || hex.length < 7) return 0.5;
  const n = parseInt(hex.slice(1, 7), 16), f = (x: number) => { x /= 255; return x <= 0.03928 ? x / 12.92 : ((x + 0.055) / 1.055) ** 2.4; };
  return 0.2126 * f(n >> 16) + 0.7152 * f((n >> 8) & 255) + 0.0722 * f(n & 255);
}
/** Text colour that stays readable: explicit colours are kept, except near-black on the dark canvas. */
export function ink(color: string | undefined, bg: string | undefined, t: GridTheme): string {
  if (color) return t.dark && !bg && lum(color) < 0.16 ? tint(color, lum(color) < 0.02 ? 0.88 : 0.55) : color;
  if (!bg) return t.fg;
  return lum(bg) > 0.36 ? '#1b1f23' : t.dark || lum(bg) < 0.12 ? '#ffffff' : '#1b1f23';
}
