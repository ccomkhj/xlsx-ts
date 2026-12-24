import type { XNode } from './xml.js';

/** Office 2013-2022 colours in the order used by `theme="n"` attributes: lt1, dk1, lt2, dk2, accent1-6, hlink, folHlink. */
export const DEFAULT_THEME: readonly string[] = ['#ffffff', '#000000', '#e7e6e6', '#44546a', '#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47', '#0563c1', '#954f72'];
const BASE8 = ['#000000', '#ffffff', '#ff0000', '#00ff00', '#0000ff', '#ffff00', '#ff00ff', '#00ffff'];
/** Legacy indexed palette (0-63). 64 and 65 are the system foreground and background. */
export const INDEXED: readonly string[] = [...BASE8, ...BASE8,
  '#800000', '#008000', '#000080', '#808000', '#800080', '#008080', '#c0c0c0', '#808080', '#9999ff', '#993366', '#ffffcc', '#ccffff', '#660066', '#ff8080', '#0066cc', '#ccccff',
  '#000080', '#ff00ff', '#ffff00', '#00ffff', '#800080', '#800000', '#008080', '#0000ff', '#00ccff', '#ccffff', '#ccffcc', '#ffff99', '#99ccff', '#ff99cc', '#cc99ff', '#ffcc99',
  '#3366ff', '#33cccc', '#99cc00', '#ffcc00', '#ff9900', '#ff6600', '#666699', '#969696', '#003366', '#339966', '#003300', '#333300', '#993300', '#993366', '#333399', '#333333'];

type HSL = [number, number, number];
const parse = (h: string) => [parseInt(h.slice(1, 3), 16), parseInt(h.slice(3, 5), 16), parseInt(h.slice(5, 7), 16)] as const;
const hex = (r: number, g: number, b: number) => '#' + [r, g, b].map((x) => Math.max(0, Math.min(255, Math.round(x))).toString(16).padStart(2, '0')).join('');
function toHsl(c: string): HSL {
  const [r, g, b] = parse(c).map((x) => x / 255), mx = Math.max(r, g, b), mn = Math.min(r, g, b), l = (mx + mn) / 2, d = mx - mn;
  if (!d) return [0, 0, l];
  const s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn);
  const h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h / 6, s, l];
}
function fromHsl([h, s, l]: HSL): string {
  if (!s) return hex(l * 255, l * 255, l * 255);
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
  const f = (t: number) => { t = (t + 1) % 1; return t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p; };
  return hex(f(h + 1 / 3) * 255, f(h) * 255, f(h - 1 / 3) * 255);
}
/**
 * SpreadsheetML tint: negative darkens, positive lightens, applied to HSL luminance. Uses the integer
 * HLS arithmetic (range 0-240) of the Windows colour API, which reproduces Excel's results exactly.
 */
export function applyTint(color: string, t: number): string {
  if (!t) return color;
  const [r, g, b] = parse(color), mx = Math.max(r, g, b), mn = Math.min(r, g, b), sum = mx + mn, d = mx - mn, i = Math.trunc;
  let L = i((sum * 240 + 255) / 510), S = 0, H = 160;
  if (d) {
    S = L <= 120 ? i((d * 240 + i(sum / 2)) / sum) : i((d * 240 + i((510 - sum) / 2)) / (510 - sum));
    const q = (x: number) => i(((mx - x) * 40 + i(d / 2)) / d);
    H = mx === r ? q(b) - q(g) : mx === g ? 80 + q(r) - q(b) : 160 + q(g) - q(r);
    H = (H + 240) % 240;
  }
  L = Math.max(0, Math.min(240, t < 0 ? i(L * (1 + t)) : i(L * (1 - t)) + 240 - i(240 * (1 - t))));
  if (!S) return hex(L * 255 / 240, L * 255 / 240, L * 255 / 240);
  const m2 = L <= 120 ? i((L * (240 + S) + 120) / 240) : L + S - i((L * S + 120) / 240), m1 = 2 * L - m2;
  const f = (h: number) => {
    h = (h + 240) % 240;
    const v = h < 40 ? m1 + i(((m2 - m1) * h + 20) / 40) : h < 120 ? m2 : h < 160 ? m1 + i(((m2 - m1) * (160 - h) + 20) / 40) : m1;
    return i((v * 255 + 120) / 240);
  };
  return hex(f(H + 80), f(H), f(H - 80));
}
/** Resolve `#rrggbb` or `theme:<n>[:tint]` to `#rrggbb`. */
export function resolveColor(c: string, theme: readonly string[] = DEFAULT_THEME): string {
  if (!c.startsWith('theme:')) return c;
  const [, n, t] = c.split(':');
  return applyTint(theme[+n] ?? DEFAULT_THEME[+n] ?? '#000000', +(t ?? 0) || 0);
}
/** Normalise CSS-ish hex colours to six lower-case digits, or undefined. */
export function hexColor(c: string | undefined): string | undefined {
  const m = c && /^#?(?:[0-9a-fA-F]{2})?([0-9a-fA-F]{6})$/.exec(c);
  if (m) return '#' + m[1].toLowerCase();
  const k = c && /^#([0-9a-fA-F])([0-9a-fA-F])([0-9a-fA-F])$/.exec(c);
  return k ? `#${k[1]}${k[1]}${k[2]}${k[2]}${k[3]}${k[3]}`.toLowerCase() : undefined;
}

export interface Palette { theme: readonly string[]; indexed: readonly string[] }
/** Colour of a SpreadsheetML CT_Color element. Automatic and system colours give undefined. */
export function readColor(n: XNode | undefined, p: Palette): string | undefined {
  if (!n || n.bool('auto')) return undefined;
  const tint = n.num('tint') ?? 0;
  const rgb = hexColor(n.a('rgb'));
  if (rgb) return applyTint(rgb, tint);
  const th = n.num('theme');
  if (th !== undefined) { const c = p.theme[th]; return c && applyTint(c, tint); }
  const ix = n.num('indexed');
  if (ix !== undefined) { const c = p.indexed[ix]; return c && applyTint(c, tint); }
  return undefined;
}

/** The same for cell formats: a theme colour stays one, so that it follows when the workbook gets another theme. */
export function readStyleColor(n: XNode | undefined, p: Palette): string | undefined {
  const c = readColor(n, p), th = n?.num('theme'); if (!c || th === undefined || n!.a('rgb')) return c; const t = Math.round((n!.num('tint') ?? 0) * 1e4) / 1e4; return `theme:${th}${t ? ':' + t : ''}`;
}
const SCHEME: Record<string, number> = { lt1: 0, bg1: 0, dk1: 1, tx1: 1, lt2: 2, bg2: 2, dk2: 3, tx2: 3, accent1: 4, accent2: 5, accent3: 6, accent4: 7, accent5: 8, accent6: 9, hlink: 10, folHlink: 11 };
const PRESET: Record<string, string> = { black: '#000000', white: '#ffffff', red: '#ff0000', green: '#008000', blue: '#0000ff', yellow: '#ffff00', gray: '#808080', grey: '#808080', orange: '#ffa500', purple: '#800080', cyan: '#00ffff', magenta: '#ff00ff', lime: '#00ff00', navy: '#000080', teal: '#008080', maroon: '#800000', olive: '#808000', silver: '#c0c0c0', darkGray: '#a9a9a9', lightGray: '#d3d3d3' };
/** Colour inside a DrawingML solidFill (or any element holding one colour choice). */
export function readDrawingColor(n: XNode | undefined, theme: readonly string[]): string | undefined {
  const k = n?.kids.find((x) => /Clr$/.test(x.name));
  if (!k) return undefined;
  const v = k.a('val') ?? '';
  let c = k.name === 'srgbClr' ? hexColor(v) : k.name === 'schemeClr' ? theme[SCHEME[v] ?? 1] : k.name === 'sysClr' ? hexColor(k.a('lastClr')) ?? (v === 'window' ? '#ffffff' : '#000000')
    : k.name === 'prstClr' ? PRESET[v] : k.name === 'scrgbClr' ? hex(...(['r', 'g', 'b'].map((q) => (k.num(q) ?? 0) / 100000 * 255) as [number, number, number])) : undefined;
  if (!c) return undefined;
  for (const m of k.kids) {
    const x = (m.num('val') ?? 0) / 100000, h = toHsl(c);
    if (m.name === 'lumMod') { h[2] = Math.min(1, h[2] * x); c = fromHsl(h); }
    else if (m.name === 'lumOff') { h[2] = Math.max(0, Math.min(1, h[2] + x)); c = fromHsl(h); }
    else if (m.name === 'satMod') { h[1] = Math.min(1, h[1] * x); c = fromHsl(h); }
    else if (m.name === 'tint') { const [r, g, b] = parse(c); c = hex(255 - (255 - r) * x, 255 - (255 - g) * x, 255 - (255 - b) * x); }
    else if (m.name === 'shade') { const [r, g, b] = parse(c); c = hex(r * x, g * x, b * x); }
  }
  return c;
}
/** Theme colours of xl/theme/theme1.xml in our order. */
export function readTheme(root: XNode | undefined): string[] | undefined {
  const s = root?.find('clrScheme');
  if (!s) return undefined;
  const get = (n: string, d: string) => readDrawingColor(s.c(n), DEFAULT_THEME) ?? d;
  return ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map((n, i) => get(n, DEFAULT_THEME[i]));
}

/** A complete Office theme part carrying the given colours. */
export function themeXml(colors: readonly string[] = DEFAULT_THEME): string {
  const c = (n: string, i: number) => `<a:${n}><a:srgbClr val="${(hexColor(colors[i]) ?? DEFAULT_THEME[i]).slice(1).toUpperCase()}"/></a:${n}>`;
  const sys = (n: string, i: number, v: string, d: string) => ((hexColor(colors[i]) ?? d) === d ? `<a:${n}><a:sysClr val="${v}" lastClr="${d.slice(1).toUpperCase()}"/></a:${n}>` : c(n, i));
  const font = (n: string, f: string) => `<a:${n}><a:latin typeface="${f}"/><a:ea typeface=""/><a:cs typeface=""/></a:${n}>`;
  const ph = (mods = '') => `<a:schemeClr val="phClr">${mods}</a:schemeClr>`;
  const solid = `<a:solidFill>${ph()}</a:solidFill>`;
  const grad = (a: string, b: string, z: string) => `<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0">${ph(a)}</a:gs><a:gs pos="50000">${ph(b)}</a:gs><a:gs pos="100000">${ph(z)}</a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>`;
  const m = (l: number, s: number, t: number) => `<a:lumMod val="${l}"/><a:satMod val="${s}"/><a:tint val="${t}"/>`;
  const ln = (w: number) => `<a:ln w="${w}" cap="flat" cmpd="sng" algn="ctr">${solid}<a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements><a:clrScheme name="Office">${sys('dk1', 1, 'windowText', '#000000')}${sys('lt1', 0, 'window', '#ffffff')}${c('dk2', 3)}${c('lt2', 2)}${[1, 2, 3, 4, 5, 6].map((i) => c('accent' + i, 3 + i)).join('')}${c('hlink', 10)}${c('folHlink', 11)}</a:clrScheme><a:fontScheme name="Office">${font('majorFont', 'Calibri Light')}${font('minorFont', 'Calibri')}</a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst>${solid}${grad(m(110000, 105000, 67000), m(105000, 103000, 73000), m(105000, 109000, 81000))}${grad(m(94000, 103000, 98000), m(100000, 110000, 100000), m(99000, 120000, 100000))}</a:fillStyleLst><a:lnStyleLst>${ln(6350)}${ln(12700)}${ln(19050)}</a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst>${solid}<a:solidFill>${ph('<a:tint val="95000"/><a:satMod val="170000"/>')}</a:solidFill>${grad('<a:tint val="93000"/><a:satMod val="150000"/><a:shade val="98000"/><a:lumMod val="102000"/>', '<a:tint val="98000"/><a:satMod val="130000"/><a:shade val="90000"/><a:lumMod val="103000"/>', '<a:shade val="63000"/><a:satMod val="120000"/>')}</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
}
