import type { ClipCell } from '../../core/clipboard.js';
import type { Range } from '../../core/address.js';
import { parseInput } from '../../core/parseInput.js';
import type { Style, Border, BorderStyle } from '../../core/style.js';
import type { Workbook } from '../../core/workbook.js';

const hex = (v: string | undefined): string | undefined => {
  if (!v || /transparent|inherit|initial|windowtext|automatic|none/i.test(v)) return undefined;
  const m = /rgba?\((\d+)[,\s]+(\d+)[,\s]+(\d+)(?:[,/\s]+([\d.]+))?/.exec(v);
  if (m) return m[4] !== undefined && +m[4] === 0 ? undefined : '#' + [m[1], m[2], m[3]].map((x) => (+x).toString(16).padStart(2, '0')).join('');
  if (/^#[0-9a-f]{6}$/i.test(v)) return v.toLowerCase(); if (/^#[0-9a-f]{3}$/i.test(v)) return '#' + [...v.slice(1)].map((x) => x + x).join('').toLowerCase();
  const c = document.createElement('canvas').getContext('2d')!; c.fillStyle = '#010203'; c.fillStyle = v; return c.fillStyle === '#010203' ? undefined : (c.fillStyle as string);
};
const decls = (css: string) => { const o: Record<string, string> = {}; for (const d of css.match(/[\w-]+\s*:\s*(?:"[^"]*"|'[^']*'|[^;"'])+/g) ?? []) { const i = d.indexOf(':'); o[d.slice(0, i).trim().toLowerCase()] = d.slice(i + 1).trim(); } return o; };
const pt = (v: string | undefined) => { const m = v && /([\d.]+)\s*(pt|px|em|rem)?/.exec(v); return !m ? undefined : m[2] === 'px' ? Math.round(+m[1] * 0.75 * 2) / 2 : m[2] === 'em' || m[2] === 'rem' ? +m[1] * 11 : +m[1]; };
function border(v: string | undefined): Border | undefined {
  if (!v || /none|hidden/.test(v)) return undefined; const w = /([\d.]+)\s*(pt|px)/.exec(v), px = w ? +w[1] * (w[2] === 'pt' ? 1.33 : 1) : 1; if (w && +w[1] === 0) return undefined;
  const style: BorderStyle = /double/.test(v) ? 'double' : /hairline/.test(v) ? 'hair' : /dashed/.test(v) ? (px > 1.5 ? 'mediumDashed' : 'dashed') : /dotted/.test(v) ? 'dotted' : px > 2.2 ? 'thick' : px > 1.5 ? 'medium' : 'thin';
  const col = hex(/(rgba?\([^)]*\)|#[0-9a-f]{3,8}|\b(?!solid|double|dashed|dotted|hairline|thin|medium|thick|pt|px)[a-z]{3,}\b)/i.exec(v.replace(/[\d.]+(pt|px)/g, ''))?.[0]); return col && col !== '#000000' ? { style, color: col } : { style };
}
export interface HtmlTable { rows: number[]; cols: number[]; cells: (ClipCell | null)[][]; merges: Range[]; widths: (number | undefined)[] }
/** Read a table copied from Excel, Google Sheets, or a web page. */
export function parseHtmlTable(html: string, wb: Workbook): HtmlTable | null {
  const doc = new DOMParser().parseFromString(html, 'text/html'), table = [...doc.querySelectorAll('table')].sort((a, b) => b.rows.length - a.rows.length)[0]; if (!table) return null;
  const css: Record<string, Record<string, string>> = {};
  for (const st of doc.querySelectorAll('style')) for (const m of (st.textContent ?? '').replace(/<!--|-->|\/\*[\s\S]*?\*\//g, '').matchAll(/([^{}]+)\{([^}]*)\}/g)) for (const sel of m[1].split(',')) { const k = sel.trim(); if (/^(td|\.[\w-]+|font|td\.[\w-]+)$/.test(k)) css[k.replace(/^td\./, '.')] = { ...css[k.replace(/^td\./, '.')], ...decls(m[2]) }; }
  const rowsOut: (ClipCell | null)[][] = [], merges: Range[] = [], taken = new Set<string>(), L = wb.locale; let W = 0;
  const trs = [...table.rows]; if (trs.length > 100000) return null;
  trs.forEach((tr, r) => {
    rowsOut[r] ??= []; let c = 0;
    for (const td of [...tr.cells]) {
      while (taken.has(r + ',' + c)) c++;
      const el = td as HTMLTableCellElement, d: Record<string, string> = { ...css.td, ...decls(tr.getAttribute('style') ?? '') }; for (const k of el.classList) Object.assign(d, css['.' + k]); Object.assign(d, decls(el.getAttribute('style') ?? ''));
      const inner = el.querySelector('span,font,b,strong,i,em,a'), only = inner && (inner.textContent ?? '').trim() === (el.textContent ?? '').trim() ? inner : null; if (only) { Object.assign(d, only.classList.length ? css['.' + only.classList[0]] : {}, decls(only.getAttribute('style') ?? '')); }
      const s: Style = {}, bg = hex(d['background-color'] ?? d.background ?? el.getAttribute('bgcolor') ?? undefined), color = hex(d.color);
      if (bg && bg !== '#ffffff') s.bg = bg; if (color && color !== '#000000' && only?.tagName !== 'A') s.color = color;
      if (/bold|[6-9]00/.test(d['font-weight'] ?? '') || el.tagName === 'TH' || /^(B|STRONG)$/.test(only?.tagName ?? '')) s.bold = true; if (/italic/.test(d['font-style'] ?? '') || /^(I|EM)$/.test(only?.tagName ?? '')) s.italic = true;
      const deco = (d['text-decoration'] ?? '') + (d['text-decoration-line'] ?? ''); if (/underline/.test(deco) && only?.tagName !== 'A') s.underline = true; if (/line-through/.test(deco)) s.strike = true;
      const al = d['text-align'] ?? el.getAttribute('align'); if (al === 'center' || al === 'right' || al === 'left' || al === 'justify') s.align = al; const va = d['vertical-align'] ?? el.getAttribute('valign'); if (va === 'top' || va === 'middle') s.valign = va;
      const fs = pt(d['font-size']); if (fs && Math.abs(fs - 11) > 0.6 && fs >= 5) s.size = Math.min(72, Math.round(fs)); const ff = d['font-family']?.split(',')[0].replace(/["']/g, '').trim(); if (ff && !/^(Aptos|Calibri|docs-|inherit|-apple|system|var)/i.test(ff) && ff.length < 40) s.font = ff;
      if (/pre-wrap|normal/.test(d['white-space'] ?? '') && /mso-|wrap/.test(el.getAttribute('style') ?? '') || el.querySelector('br')) s.wrap = true;
      const all = d.border; for (const [side, k] of [['top', 'bt'], ['right', 'br'], ['bottom', 'bb'], ['left', 'bl']] as const) { const b = border(d['border-' + side] ?? all); if (b && !/#ccc|rgb\(204, 204, 204\)|#d4d4d4/i.test(d['border-' + side] ?? all ?? '')) s[k] = b; }
      const mso = d['mso-number-format']?.replace(/^["']|["']$/g, '').replace(/\\([0-9a-f]{4})/gi, (_, h) => String.fromCharCode(parseInt(h, 16))).replace(/\\(.)/g, '$1').replace(/\\/g, '');
      const NAMED: Record<string, string> = { Percent: '0.00%', 'Short Date': 'm/d/yyyy', Standard: '#,##0.00', Fixed: '0.00', Scientific: '0.00E+00', Currency: '$#,##0.00', 'Medium Date': 'd-mmm-yy', 'Short Time': 'h:mm' }; if (mso && mso !== 'General') s.nf = NAMED[mso] ?? mso;
      const clone = el.cloneNode(true) as HTMLElement; clone.querySelectorAll('br').forEach((b) => b.replaceWith('\u0001')); const text = (clone.textContent ?? '').replace(/[ \t\r\n]+/g, ' ').replace(/ ?\u0001 ?/g, '\n').replace(/\u00a0/g, ' ').trim();
      const a = el.querySelector('a[href]') as HTMLAnchorElement | null, href = a?.getAttribute('href') ?? '', sheets = el.getAttribute('data-sheets-value'); let v: ClipCell['v'] = null;
      const raw = el.getAttribute('x:num') ?? el.getAttribute('data-value'); let f: string | undefined;
      if (raw && /^-?[\d.]+(e[-+]?\d+)?$/i.test(raw)) v = +raw; else if (text) { if (s.nf === '@') v = text; else { const p = parseInput(text, L); v = p.v as ClipCell['v']; if (p.nf && !s.nf) s.nf = p.nf; } }
      if (sheets) try { const j = JSON.parse(sheets); const n = j['1'] ?? j[1]; if (n === 3 && typeof j['3'] === 'number') { v = j['3']; if (!s.nf && text) { const p = parseInput(text, L); if (p.nf) s.nf = p.nf; } } else if (n === 2 && typeof j['2'] === 'string') v = j['2']; else if (n === 4) v = !!j['4']; } catch { /* plain text already read */ }
      const nf = el.getAttribute('data-sheets-numberformat'); if (nf) try { const j = JSON.parse(nf); if (j['2']) s.nf = String(j['2']); } catch { /* ignore */ }
      f = el.getAttribute('x:fmla') ?? undefined;
      rowsOut[r][c] = { v, t: text, ...(f ? { f } : {}), ...(Object.keys(s).length ? { s } : {}), ...(/^(https?:|mailto:)/i.test(href) ? { x: { link: { url: href } } } : {}) };
      const rs = Math.min(el.rowSpan || 1, trs.length - r), cs = Math.min(el.colSpan || 1, 1000); if (rs > 1 || cs > 1) { merges.push({ r1: r, c1: c, r2: r + rs - 1, c2: c + cs - 1 }); for (let i = 0; i < rs; i++) for (let j = 0; j < cs; j++) if (i || j) taken.add(`${r + i},${c + j}`); }
      c += cs; W = Math.max(W, c);
    }
  });
  const cols = [...table.querySelectorAll('col')].flatMap((k) => Array(Math.min(+(k.getAttribute('span') ?? 1), 500)).fill(+(k.getAttribute('width') ?? 0) || undefined)) as (number | undefined)[];
  const cells = rowsOut.map((row) => Array.from({ length: W }, (_, i) => row[i] ?? null)); if (!W || !cells.length) return null;
  return { rows: cells.map((_, i) => i), cols: Array.from({ length: W }, (_, i) => i), cells, merges, widths: Array.from({ length: W }, (_, i) => cols[i]) };
}
