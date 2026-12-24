import { display } from '../core/display.js';
import { slicerState } from '../core/slicer.js';
import { colName, inRange, MAX_COLS, MAX_ROWS, type Range } from '../core/address.js';
import { CellError } from '../core/errors.js';
import { formatValue } from '../core/numfmt.js';
import { nowSerial } from '../core/fields.js';
import { fontOf, lineHeight, measure } from './grid/text.js';
import { Painter, type Item } from './grid/paint.js';
import { resolveChart } from '../core/chartData.js';
import { chartToSvgString } from './charts/ChartView.js';
import type { Controller } from './controller.js';
import { ink, resolveColor } from './grid/colors.js';
import { lookAt } from './grid/looks.js';
import { cellImage } from './grid/cellImage.js';
import { gridTheme } from './grid/theme.js';
import { cropBox, turnCss } from './art.js';

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
/** Paper sizes in inches by their number in Excel files. */
const PAPER: Record<number, [number, number]> = { 1: [8.5, 11], 3: [11, 17], 5: [8.5, 14], 7: [7.25, 10.5], 8: [11.69, 16.54], 9: [8.27, 11.69], 11: [5.83, 8.27], 12: [9.84, 13.9], 13: [6.93, 9.84] };
/** Margin boxes for a header or footer written with Excel's codes (`&LLeft&CPage &P of &N&R&D`). */
function band(t: string | undefined, edge: 'top' | 'bottom', c: Controller): string {
  if (!t) return ''; const now = nowSerial(), part: Record<string, string[]> = { L: [], C: [], R: [] }; let at = 'C', cur = '';
  const q = (x: string) => `"${x.replace(/\\/g, '\\\\').replace(/"/g, '\\"').replace(/</g, '\\3c ').replace(/\r?\n/g, '\\a ')}"`, flush = () => { if (cur) part[at].push(q(cur)); cur = ''; };
  for (let i = 0; i < t.length; i++) {
    if (t[i] !== '&') { cur += t[i]; continue; } const k = (t[++i] ?? '').toUpperCase();
    if (k === '&') cur += '&'; else if (/[LCR]/.test(k) && k) { flush(); at = k; } else if (k === 'P') { flush(); part[at].push('counter(page)'); } else if (k === 'N') { flush(); part[at].push('counter(pages)'); }
    else if (k === 'D') cur += formatValue(Math.floor(now), 'm/d/yyyy', c.wb.locale).text; else if (k === 'T') cur += formatValue(now % 1, 'h:mm AM/PM', c.wb.locale).text; else if (k === 'A') cur += c.sheet.name; else if (k === 'F') cur += c.options.printTitle ?? c.sheet.name;
    else if (k === '"') { while (++i < t.length && t[i] !== '"'); } else if (/\d/.test(k)) { while (/\d/.test(t[i + 1] ?? '')) i++; } else if (k === 'K') i += 6; // fonts, sizes and colours are not printed
  } flush();
  return Object.entries(part).map(([k, v]) => (v.length ? `@${edge}-${{ L: 'left', C: 'center', R: 'right' }[k]}{content:${v.join(' ')};font:12px Aptos,Calibri,Carlito,sans-serif;white-space:pre-line}` : '')).join('');
}
/** Rows printed at most; more would take the browser minutes. */
const MAX_PRINT = 50000;
/** Without a chosen paper: Letter for US and Canadian English, else A4. */
export const autoPaper = (c: Controller) => (/^en-(us|ca)$|^en$/i.test(c.wb.locale.id) ? 'Letter' : 'A4');
const size = (p: { paper?: number }, c: Controller) => PAPER[p.paper ?? 0] ?? PAPER[autoPaper(c) === 'A4' ? 9 : 1];
/** The cells to print: the print area, or everything used including pictures and text that runs past the last column. */
function printed(c: Controller, a = c.sheet.meta.print?.area): { g: Range; cut: boolean } {
  const s = c.sheet, u = a ? { ...a } : { ...(s.usedRange(true) ?? { r1: 0, c1: 0, r2: 0, c2: 0 }) };
  if (a) { if (u.r1 === 0 && u.r2 >= MAX_ROWS - 1) u.r2 = Math.max(0, s.rowCount - 1); if (u.c1 === 0 && u.c2 >= MAX_COLS - 1) u.c2 = Math.max(0, s.colCount - 1); }
  else {
    let x = 0, y = 0; for (const { anchor: d } of s.meta.drawings) { x = Math.max(x, s.colGeom.offset(d.c) + +d.dx + +d.w); y = Math.max(y, s.rowGeom.offset(d.r) + +d.dy + +d.h); }
    for (let r = u.r1; r <= Math.min(u.r2, u.r1 + 5000); r++) { const row = s.rows[r]; if (!row) continue; let k = Math.min(row.length - 1, u.c2); while (k >= 0 && (!row[k] || (row[k]!.v === null && !row[k]!.f))) k--; const cell = row[k]!, v = k >= 0 ? cell.v : null; if (typeof v !== 'string' || v.length < 4 || s.mergeAt(r, k)) continue; const st = s.style(r, k); if (!st.wrap && !st.rotate && (!st.align || st.align === 'left') && !s.tableAt(r, k)) x = Math.max(x, s.colGeom.offset(k) + (cell.x?.rich ? cell.x.rich.reduce((n, k) => n + measure(fontOf({ ...st, ...k.style }, 1), k.text), 0) : measure(fontOf(st, 1), v)) + (st.indent ?? 0) * 9 + 5); }
    if (x) u.c2 = Math.max(u.c2, s.colGeom.indexAt(x - 1)); if (y) u.r2 = Math.max(u.r2, s.rowGeom.indexAt(y - 1));
  }
  const cut = u.r2 - u.r1 >= MAX_PRINT; if (cut) u.r2 = u.r1 + MAX_PRINT - 1; return { g: u, cut };
}
const line = (b: { style: string; color?: any }, c: Controller) => `${b.style === 'double' ? '3px double' : `${b.style === 'thick' ? 3 : /^medium/.test(b.style) ? 2 : 1}px ${/dash/i.test(b.style) ? 'dashed' : b.style === 'dotted' ? 'dotted' : 'solid'}`} ${resolveColor(b.color, c.wb.meta.theme ?? c.look.skin?.palette) ?? '#000'}`;

/** HTML pages of the active sheet, or of every sheet selected together with it, honouring print area, titles, orientation, scale and page breaks. Cells are laid out like on screen. */
export function printHtml(c: Controller): string {
  const home = c.sheet, l = c.grouped.length ? c.wb.sheets.filter((s) => s === home || c.grouped.includes(s)) : [home], parts: ReturnType<typeof sheetHtml>[] = [];
  try { for (const s of l) { c.sheet = s; if (l.length === 1 || s.usedRange() || s.meta.drawings.length) for (const a of [s.meta.print?.area, ...(s.meta.print?.area ? s.meta.print.areas ?? [] : [])]) parts.push(sheetHtml(c, a)); } if (!parts.length) { c.sheet = home; parts.push(sheetHtml(c)); } } finally { c.sheet = home; }
  const one = parts.length === 1, alone = l.length === 1, start = l[0].meta.print?.firstPage;
  return `<!doctype html><html><head><meta charset="utf-8"><title>${esc(c.options.printTitle ?? (alone ? home.name : c.fileName ?? home.name))}</title><style>${start !== undefined ? `@page:first{counter-set:page ${Math.round(+start) || 1}}` : ''}${parts.map((p, i) => `@page${one ? '' : ` s${i}`}{${p.page}}${p.even === null ? '' : `@page${one ? '' : ` s${i}`}:${start !== undefined && Math.round(+start) % 2 === 0 ? 'right' : 'left'}{${p.even}}`}${p.first === null || i ? '' : `@page${one ? '' : ` s${i}`}:first{${p.first}}`}${one ? '' : `main.s${i}{page:s${i}}`}`).join('')}*{-webkit-print-color-adjust:exact;print-color-adjust:exact;box-sizing:border-box}body{margin:0;font:14.67px Aptos,Calibri,Carlito,sans-serif}section{position:relative;overflow:hidden;contain:strict}section+section,main+main{break-before:page}.q,.q>*,section>b,.t>span{position:absolute}.q,.t{overflow:hidden;contain:strict}.t>span{white-space:pre}.d{width:100%;height:100%;overflow:hidden}i{background:#d0d4d8}section>b{background:#f1f3f4;color:#444;border:1px solid #c5cace;text-align:center;font:12px sans-serif;overflow:hidden}</style></head><body>${parts.map((p, i) => p.main.replace('<main', `<main class="s${i}"`)).join('')}</body></html>`;
}
function sheetHtml(c: Controller, area?: Range): { page: string; main: string; first: string | null; even: string | null } {
  const s = c.sheet, p = s.meta.print ?? {}, u = printed(c, area).g, th = { ...gridTheme(false, '#117a55'), palette: c.wb.meta.theme ?? c.look.skin?.palette, ...(c.look.skin?.font ? { font: c.look.skin.font, size: c.look.skin.size } : null) }, cf = c.cf(s), mg = p.margins ?? { l: 0.7, r: 0.7, t: 0.75, b: 0.75 }, m = { l: +mg.l || 0, r: +mg.r || 0, t: +mg.t || 0, b: +mg.b || 0 }, land = p.orientation === 'landscape', [pw, ph] = size(p, c), wpx = Math.max(50, ((land ? ph : pw) - m.l - m.r) * 96), hpx = Math.max(50, ((land ? pw : ph) - m.t - m.b) * 96);
  const X = (k: number) => s.colGeom.offset(k), Y = (r: number) => s.rowGeom.offset(r), H = p.headings ? 20 : 0, W = p.headings ? 40 : 0, pt = Painter.still(c, th, c.view?.images ?? ({ get: () => null, failed: () => false } as any)), covered = new Set<number>();
  type Bit = { x: number; w: number; under: string; over: (dx: number, dy: number) => string };
  const pos = (x: number, y: number, w: number, h: number) => `left:${x}px;top:${y}px;width:${w}px;height:${h}px`;
  /** One cell, or a merged range, as pieces placed relative to the sheet. */
  const bit = (r: number, k: number, g: Range | null): Bit | null => {
    const cell = s.cell(r, k), l = lookAt(s, cf, r, k, th), st = l.st, x = X(k), y = Y(r), w = (g ? X(g.c2 + 1) : X(k + 1)) - x, h = (g ? Y(g.r2 + 1) : Y(r + 1)) - y; if (!w || !h) return null;
    const it: Item = { r, c: k, x, y, w, h, cell, look: l, merge: g }, art = pt.art(r, k, w - 1, h - 1, l, th), im = cellImage(cell), pic = im && c.imageState(im.url) === 'show', edge = (q: 'bt' | 'bb' | 'bl' | 'br') => (l.cf?.style as any)?.[q] ?? (g && (q === 'bb' || q === 'br') ? s.style(g.r2, g.c2)[q] : undefined) ?? st[q];
    const bs = ([['bt', 'top'], ['bb', 'bottom'], ['bl', 'left'], ['br', 'right']] as const).flatMap(([q, n]) => { const b = edge(q); return b ? [`border-${n}:${line(b, c)}`] : []; });
    let hold = '';
    const parts: ((dx: number, dy: number) => string)[] = [], q = art.over || pic ? null : pt.layout(it, th, 1, covered); let x0 = x, x1 = x + w;
    if ((l.bg && !p.blackWhite) || g) hold = `background:${(!p.blackWhite && l.bg) || '#fff'}`;
    if (art.under) parts.push((dx, dy) => `<img src="${art.under}" style="${pos(x - dx, y - dy, w - 1, h - 1)}">`);
    if (pic) parts.push((dx, dy) => `<img referrerpolicy="no-referrer" src="${esc(im!.url)}" style="${pos(x - dx, y - dy, im!.sizing === 3 && im!.width ? im!.width : w - 1, im!.sizing === 3 && im!.height ? im!.height : h - 1)};object-fit:${im!.sizing === 1 ? 'fill' : im!.sizing === 2 ? 'none' : im!.sizing ? 'fill' : 'contain'}">`);
    if (art.over) parts.push((dx, dy) => `<img src="${art.over}" alt="${esc(display(s, r, k).text)}" style="${pos(x - dx, y - dy, w - 1, h - 1)}">`);
    if (q) {
      const lh = lineHeight(st, 1), lines = q.lines ?? [q.text], link = cell?.x?.link, err = cell?.v instanceof CellError, color = p.blackWhite ? '#000' : !l.hasColor && link ? '#0563c1' : !l.hasColor && err && !l.bg ? th.error : q.fmt.color ? ink(q.fmt.color, l.bg, th) : l.fg, n = lines.length, va = st.valign ?? 'bottom', sup = st.vertAlign === 'super' ? -0.35 : st.vertAlign === 'sub' ? 0.12 : 0;
      let top = va === 'top' ? 1 : va === 'middle' ? (h - 1 - n * lh) / 2 : h - 1 - n * lh; if (va !== 'top' && top < 0 && n > 1) top = 1; if (sup) top += sup * lh; x0 = q.ox; x1 = q.ox + q.ow;
      const deco = [st.underline || link ? 'underline' : '', st.strike ? 'line-through' : ''].filter(Boolean).join(' '), css = `top:${Math.round(top * 2) / 2}px;${deco ? `text-decoration:${deco}${st.underline === 'double' ? ' double' : ''};` : ''}`, side = (a: 'left' | 'right' | 'center', t: string) => `<span style="${css}${a === 'left' ? `left:${q.x - q.ox}px` : a === 'right' ? `right:${q.ox + q.ow - 1 - q.x - q.w}px;text-align:right` : `left:${q.x + q.w / 2 - q.ox}px;transform:translateX(-50%);text-align:center`}">${t}</span>`;
      const f = q.fmt.fill !== undefined && q.fmt.fillAt !== undefined && !q.lines && q.text === q.fmt.text ? q.fmt.fillAt : -1, body = f >= 0 ? side('left', esc(q.text.slice(0, f))) + side('right', esc(q.text.slice(f))) : side(q.align, cell?.x?.rich && !cell.f && !q.lines ? cell.x.rich.map((k) => { const m = { ...st, ...k.style }, u = [m.underline ? 'underline' : '', m.strike ? 'line-through' : ''].filter(Boolean).join(' '); return `<span style="${esc(`font:${fontOf(m, 1)};line-height:inherit;${k.style?.color ? `color:${resolveColor(k.style.color, th.palette)};` : ''}${u ? `text-decoration:${u}` : ''}`)}">${esc(k.text)}</span>`; }).join('') : lines.map(esc).join('<br>'));
      parts.push((dx, dy) => `<div class="t" style="${esc(`${pos(q.ox - dx, y - dy, q.ow - 1, h - 1)};font:${q.font};line-height:${lh}px;color:${color}`)}">${body}</div>`);
    }
    if (bs.length) parts.push((dx, dy) => `<div style="${pos(x - 1 - dx, y - 1 - dy, w + 1, h + 1)};${esc(bs.join(';'))}"></div>`);
    if (!hold && !parts.length) return null;
    return { x: x0, w: x1 - x0, under: hold ? `${hold}|${x - 1}|${y - 1}|${w + 1}|${h + 1}` : '', over: (dx, dy) => parts.map((f) => f(dx, dy)).join('') };
  };
  const memo = new Map<number, Bit[]>(), rowBits = (r: number) => { let l = memo.get(r); if (!l) { if (memo.size > 400) memo.clear(); l = []; for (let k = u.c1; k <= u.c2; k++) if (s.colGeom.size(k) && !s.mergeAt(r, k)) { const b = bit(r, k, null); if (b) l.push(b); } memo.set(r, l); } return l; };
  const turn = (d: (typeof s.meta.drawings)[number]) => { const t = turnCss(d); return t ? `transform:${t}` : ''; }, drawings = new Map<string, string>(), drawn = (d: (typeof s.meta.drawings)[number], w: number, h: number): string => { let t = drawings.get(d.id); if (t === undefined) drawings.set(d.id, (t = d.kind === 'chart' ? `<div class="d" style="background:#fff">${chartToSvgString(resolveChart(c.wb, s, d.chart), d.chart, w, h, c.look.skin ? { dark: false, paper: '#ffffff', ink: '#1b1f23', line: '#e4e6e8', palette: c.look.skin.palette } : 'light')}</div>` : d.kind === 'slicer' ? (() => { const x = slicerState(c.wb, d.slicer); return `<div class="d" style="border:1px solid #b9c0c6;background:#fff;padding:6px"><b>${esc(d.slicer.title || x?.name || d.slicer.field)}</b>${(x?.items ?? []).map((i) => `<div style="margin-top:3px;padding:2px 6px;border:1px solid #d0d4d8;${i.on ? 'background:#cfe8dc' : 'color:#8a9299'}">${esc(i.label || '(blank)')}</div>`).join('')}</div>`; })() : d.kind === 'image' ? (() => { const b = cropBox(d); return b ? `<div class="d" style="position:relative;${turn(d)}"><img src="${esc(d.src)}" style="position:absolute;left:${b.left}%;top:${b.top}%;width:${b.width}%;height:${b.height}%"></div>` : `<img class="d" style="${turn(d)}" src="${esc(d.src)}">`; })() : `<div class="d" style="border:${+(d.strokeWidth ?? 1) || 0}px solid ${esc(resolveColor(d.stroke) ?? 'transparent')};background:${esc(resolveColor(d.fill) ?? 'none')};border-radius:${d.shape === 'ellipse' ? '50%' : d.shape === 'roundRect' ? '10px' : 0};padding:6px;${turn(d)}">${esc(d.text ?? '')}</div>`)); return t; };
  /** A block of rows and columns, cut at its edges. */
  const quad = (r1: number, r2: number, c1: number, c2: number, x: number, y: number): string => {
    const dx = X(c1) - 1, dy = Y(r1) - 1, w = X(c2 + 1) - X(c1), h = Y(r2 + 1) - Y(r1), end = dx + 1 + w, out: string[] = [], bits: Bit[] = [];
    for (let r = r1; r <= r2; r++) if (s.rowGeom.size(r)) for (const b of rowBits(r)) if (b.x < end && b.x + b.w > dx) bits.push(b);
    for (const g of s.meta.merges) if (g.r1 <= r2 && g.r2 >= r1 && g.c1 <= c2 && g.c2 >= c1) { const b = bit(g.r1, g.c1, g); if (b) bits.push(b); }
    if (p.gridlines) { for (let r = r1; r <= r2 + 1; r++) out.push(`<i style="${pos(0, Y(r) - 1 - dy, w + 1, 1)}"></i>`); for (let k = c1; k <= c2 + 1; k++) { let a = r1; for (let r = r1; r <= r2 + 1; r++) if (r > r2 || covered.has(r * MAX_COLS + k - 1)) { if (r > a) out.push(`<i style="${pos(X(k) - 1 - dx, Y(a) - dy, 1, Y(r) - Y(a))}"></i>`); a = r + 1; } } }
    for (const b of bits) if (b.under) { const [css, bx, by, bw, bh] = b.under.split('|'); out.push(`<div style="${esc(css)};${pos(+bx - dx, +by - dy, +bw, +bh)}"></div>`); }
    for (const b of bits) out.push(b.over(dx, dy));
    for (const d of s.meta.drawings) { const a = d.anchor, w1 = +a.w || 0, h1 = +a.h || 0, x1 = X(a.c) + (+a.dx || 0), y1 = Y(a.r) + (+a.dy || 0); if (x1 >= end || x1 + w1 <= dx + 1 || y1 >= dy + 1 + h || y1 + h1 <= dy + 1 || (p.area && !inRange(u, a.r, a.c))) continue; out.push(`<div style="${pos(x1 - dx, y1 - dy, w1, h1)}">${drawn(d, w1, h1)}</div>`); }
    return `<div class="q" style="${pos(x, y, w + 1, h + 1)}">${out.join('')}</div>`;
  };
  const vis = (geom: typeof s.rowGeom, a: number, b: number) => { for (let i = a; i <= b; i++) if (geom.size(i)) return true; return false; }, tr = p.titleRows && vis(s.rowGeom, ...p.titleRows) ? p.titleRows : null, tc = p.titleCols && vis(s.colGeom, ...p.titleCols) ? p.titleCols : null, len = (geom: typeof s.rowGeom, t: [number, number] | null) => (t ? geom.offset(t[1] + 1) - geom.offset(t[0]) : 0);
  /** Split lines into pages. Repeated lines appear on every page after their own. */
  const split = (geom: typeof s.rowGeom, a: number, b: number, room: number, title: [number, number] | null, breaks: number[]): { a: number; b: number; t: boolean }[] => {
    const out: { a: number; b: number; t: boolean }[] = [], tl = len(geom, title), bs = [...breaks].sort((x, y) => x - y); let i = a, bi = 0;
    while (i <= b) {
      const t = !!title && i > title[0]; let k = t && i <= title![1] ? title![1] + 1 : i; if (k > b) break; const start = k, max = Math.max(20, room - (t ? tl : 0)); let used = 0; while (bi < bs.length && bs[bi] <= start) bi++;
      while (k <= b) { const z = geom.size(k); if (k > start && ((bi < bs.length && bs[bi] <= k) || (z && used && used + z > max + 0.5))) break; used += z; k++; }
      if (used || !out.length) out.push({ a: start, b: k - 1, t }); i = k;
    } return out;
  };
  const cb = (p.colBreaks ?? []).filter((b) => b > u.c1 && b <= u.c2).sort((a, b) => a - b), ends = [u.c1, ...cb, u.c2 + 1]; // without a chosen width, the widest part between column breaks fits the page
  const wide = (p.fitWidth === undefined ? Math.max(...ends.slice(1).map((e, i) => X(e) - X(ends[i]))) : X(u.c2 + 1) - X(u.c1)) + W, fixed = p.scale && p.fitWidth === undefined && p.fitHeight === undefined; let zoom = fixed ? Math.max(0.1, Math.min(4, p.scale! / 100)) : Math.max(0.1, Math.min(1, p.fitWidth === 0 ? 1 : (wpx * Math.max(1, p.fitWidth ?? 1)) / Math.max(1, wide)));
  const across = () => split(s.colGeom, u.c1, u.c2, wpx / zoom - W + 1, tc, cb), down = () => split(s.rowGeom, u.r1, u.r2, (hpx - 2) / zoom - H - 1, tr, p.breaks ?? []); let rows = down(); const most = Math.max(p.fitHeight ?? 0, (p.breaks ?? []).filter((b) => b > u.r1 && b <= u.r2).length + 1);
  if (!fixed && p.fitHeight) while (rows.length > most && zoom > 0.1) { zoom *= 0.97; rows = down(); } const cols = across(), pages: string[] = [];
  const own = (x: number, y: number, w: number, h: number, t: string) => `<b style="${pos(x, y, w + 1, h + 1)};line-height:${h - 1}px">${t}</b>`;
  const order = p.over ? rows.flatMap((r) => cols.map((k) => [k, r] as const)) : cols.flatMap((k) => rows.map((r) => [k, r] as const));
  for (const [k, r] of order) {
    const tw = k.t ? len(s.colGeom, tc) : 0, tall = r.t ? len(s.rowGeom, tr) : 0, w = X(k.b + 1) - X(k.a), h = Y(r.b + 1) - Y(r.a), out: string[] = [], xs: [number, number, number][] = [...(k.t ? [[tc![0], tc![1], W] as [number, number, number]] : []), [k.a, k.b, W + tw]], ys: [number, number, number][] = [...(r.t ? [[tr![0], tr![1], H] as [number, number, number]] : []), [r.a, r.b, H + tall]];
    for (const [r1, r2, y] of ys) for (const [c1, c2, x] of xs) out.push(quad(r1, r2, c1, c2, x, y));
    if (W) { for (const [c1, c2, x] of xs) for (let q = c1; q <= c2; q++) if (s.colGeom.size(q)) out.push(own(x + X(q) - X(c1), 0, s.colGeom.size(q), H, colName(q))); for (const [r1, r2, y] of ys) for (let q = r1; q <= r2; q++) if (s.rowGeom.size(q)) out.push(own(0, y + Y(q) - Y(r1), W, s.rowGeom.size(q), String(q + 1))); }
    const mid = (on: boolean | undefined, room: number, need: number) => (on ? Math.max(0, (room / zoom - need) / 2) : 0), dl = mid(p.centerH, wpx, W + tw + w + 1), dt = mid(p.centerV, hpx, H + tall + h + 1);
    pages.push(`<section style="width:${W + tw + w + 1}px;height:${H + tall + h + 1}px${dl || dt ? `;left:${dl.toFixed(1)}px;top:${dt.toFixed(1)}px` : ''}">${out.join('')}</section>`);
  }
  const both = (q: { header?: string; footer?: string }) => band(q.header, 'top', c) + band(q.footer, 'bottom', c), hf = both(p), none = ['top', 'bottom'].map((e) => ['left', 'center', 'right'].map((k) => `@${e}-${k}{content:none}`).join('')).join('');
  return { first: p.first ? none + both(p.first) : null, even: p.even ? none + both(p.even) : null, page: `size:${land ? ph : pw}in ${land ? pw : ph}in;margin:${m.t}in ${m.r}in ${m.b}in ${m.l}in;${hf}`, main: `<main style="zoom:${zoom.toFixed(4)}">${pages.join('')}</main>` };
}
export function printSheet(c: Controller) {
  if (printed(c).cut || c.sheet.meta.print?.areas?.some((a) => printed(c, a).cut)) c.toast(`Only the first ${MAX_PRINT.toLocaleString()} rows are printed. Set a print area for the rest.`, 'error');
  const f = document.createElement('iframe'); f.style.cssText = 'position:fixed;width:0;height:0;border:0;right:0;bottom:0'; f.setAttribute('aria-hidden', 'true'); f.setAttribute('sandbox', 'allow-same-origin allow-modals'); /* the page needs no scripts */ document.body.appendChild(f); const w = f.contentWindow!, d = w.document; d.open(); d.write(printHtml(c)); d.close();
  const go = () => { w.focus(); w.print(); setTimeout(() => f.remove(), 60000); }; const imgs = [...d.images].filter((i) => !i.complete); if (!imgs.length) setTimeout(go, 30); else void Promise.all(imgs.map((i) => new Promise((r) => { i.onload = i.onerror = r; }))).then(go);
}
