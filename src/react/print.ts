import { display } from '../core/display.js';
import { styleCss } from '../core/clipboard.js';
import { slicerState } from '../core/slicer.js';
import { colName, inRange } from '../core/address.js';
import { fitNumber, formatValue } from '../core/numfmt.js';
import { nowSerial } from '../core/fields.js';
import { fontOf, measure } from './grid/text.js';
import { resolveChart } from '../core/chartData.js';
import { chartToSvgString } from './charts/ChartView.js';
import type { Controller } from './controller.js';
import { resolveColor } from './grid/colors.js';
import { lookAt } from './grid/looks.js';
import { cellImage } from './grid/cellImage.js';
import { gridTheme } from './grid/theme.js';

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
/** HTML page of the active sheet, honouring print area, titles, orientation, scale and page breaks. */
export function printHtml(c: Controller): string {
  const s = c.sheet, p = s.meta.print ?? {}, u = p.area ?? s.usedRange(true) ?? { r1: 0, c1: 0, r2: 0, c2: 0 }, th = gridTheme(false, '#117a55'), cf = c.cf(s), rows: string[] = [], head: string[] = [], mg = p.margins ?? { l: 0.7, r: 0.7, t: 0.75, b: 0.75 }, m = { l: +mg.l || 0, r: +mg.r || 0, t: +mg.t || 0, b: +mg.b || 0 }, land = p.orientation === 'landscape', [pw, ph] = PAPER[p.paper ?? 0] ?? (/^en-(us|ca)$|^en$/i.test(c.wb.locale.id) ? PAPER[1] : PAPER[9]), wpx = ((land ? ph : pw) - m.l - m.r) * 96, hpx = ((land ? pw : ph) - m.t - m.b) * 96;
  let c2 = u.c2; for (const d of s.meta.drawings) if (!p.area) { const x = s.colGeom.offset(d.anchor.c) + d.anchor.dx + d.anchor.w; c2 = Math.max(c2, s.colGeom.indexAt(x)); } const cols: number[] = []; for (let k = u.c1; k <= c2; k++) if (s.colGeom.size(k) > 0) cols.push(k); const total = cols.reduce((n, k) => n + s.colGeom.size(k), 0);
  let r2 = Math.min(u.r2, u.r1 + 20000); if (!p.area) for (const d of s.meta.drawings) r2 = Math.max(r2, s.rowGeom.indexAt(s.rowGeom.offset(d.anchor.r) + d.anchor.dy + d.anchor.h));
  const own = (t: string) => `<td class="h">${t}</td>`, letters = p.headings ? `<tr>${own('')}${cols.map((k) => own(colName(k))).join('')}</tr>` : '', wide = p.headings ? 40 : 0;
  /** Text runs over empty neighbours like on screen and is cut at filled ones. */
  const room = (r: number, k: number, d: 1 | -1, want: number) => { let got = 0, i = cols.indexOf(k) + d; for (; got < want && i >= 0 && i < cols.length; i += d) { const x = s.cell(r, cols[i]); if ((x && (x.v !== null || x.f || x.x?.files)) || s.mergeAt(r, cols[i])) break; got += s.colGeom.size(cols[i]); } return Math.min(got, want); };
  const line = (r: number) => {
    if (!s.rowGeom.size(r)) return ''; const td = cols.map((k) => {
      const g = s.mergeAt(r, k); if (g && (g.r1 !== r || g.c1 !== k) && !(r === u.r1 && k === g.c1)) return ''; const l = lookAt(s, cf, r, k, th), v = display(s, r, k), st = l.st, num = typeof s.value(r, k) === 'number', css = [styleCss({ ...st, bg: undefined, color: undefined, bt: undefined, bb: undefined, bl: undefined, br: undefined }), l.bg ? `background:${l.bg}` : '', `color:${v.color ?? l.fg}`, !st.align && num ? 'text-align:right' : '', p.gridlines ? 'border:1px solid #d0d4d8' : ''];
      for (const [q, n] of [['bt', 'top'], ['bb', 'bottom'], ['bl', 'left'], ['br', 'right']] as const) { const b = (l as any)[q] ?? st[q]; if (b) css.push(`border-${n}:${b.style === 'double' ? '3px double' : `${b.style === 'thick' ? 2 : /^medium/.test(b.style) ? 1.5 : 1}px ${/dash/i.test(b.style) ? 'dashed' : b.style === 'dotted' ? 'dotted' : 'solid'}`} ${resolveColor(b.color, c.wb.meta.theme) ?? '#000'}`); }
      const im = cellImage(s.cell(r, k)), pic = im && c.imageState(im.url) === 'show' ? `<img referrerpolicy="no-referrer" src="${esc(im.url)}" style="display:block;margin:auto;${im.sizing === 2 ? '' : im.sizing === 3 ? `${im.width ? `width:${im.width}px;` : ''}${im.height ? `height:${im.height}px;` : ''}` : `width:100%;height:${(g ? s.rowGeom.offset(g.r2 + 1) - s.rowGeom.offset(g.r1) : s.rowGeom.size(r)) - 1}px;object-fit:${im.sizing ? 'fill' : 'contain'}`}">` : null;
      const wpc = g ? s.colGeom.offset(g.c2 + 1) - s.colGeom.offset(g.c1) : s.colGeom.size(k), w = wpc - 7 - (st.indent ?? 0) * 9, hc = (g ? s.rowGeom.offset(g.r2 + 1) - s.rowGeom.offset(g.r1) : s.rowGeom.size(r)) - 1, font = fontOf(st, 1); const art = c.view?.painter.art(r, k, wpc - 1, hc, l, th) ?? {}, hide = l.cf?.icon?.hideValue || l.cf?.bar?.hideValue; let text = hide ? '' : v.text, box = `max-height:${hc}px`; if (art.under) css.push(`background-image:url(${art.under});background-size:${wpc - 1}px ${hc}px;background-repeat:no-repeat`, l.cf?.icon && !num ? 'padding-left:20px' : '');
      if (text && !st.rotate && !pic) { const tw = measure(font, st.wrap ? '' : text); if (num && tw > w + 1 && !st.shrink) text = ((!st.nf || st.nf === 'General') && !l.field?.type ? fitNumber(s.value(r, k) as number, c.wb.locale, (q) => measure(font, q) <= w + 1) : null) ?? '#'.repeat(Math.max(1, Math.floor(w / measure(font, '#')))); else if (tw > w && !st.wrap && typeof s.value(r, k) === 'string' && !g && !l.field) { const al = st.align, q = tw - w + 2, a = al === 'right' ? room(r, k, -1, q) : al === 'center' ? room(r, k, -1, q / 2) : 0, b = al === 'right' ? 0 : room(r, k, 1, al === 'center' ? q / 2 : q); box += `;width:${w + a + b}px${a ? `;margin-left:-${a}px` : ''}`; } else if (st.shrink && tw > w) box += `;font-size:${Math.max(0.2, w / tw).toFixed(3)}em`; }
      return `<td${g ? ` colspan="${cols.filter((x) => x >= g.c1 && x <= g.c2).length}" rowspan="${g.r2 - g.r1 + 1}"` : ''} style="${esc(css.filter(Boolean).join(';'))}">${pic ?? (art.over ? `<img src="${art.over}" style="display:block;margin:0 -3px;width:${wpc - 1}px;height:${hc}px" alt="${esc(v.text)}">` : `<div style="${box}">${esc(text)}</div>`)}</td>`;
    }).join(''); return `<tr style="height:${s.rowGeom.size(r)}px${p.breaks?.includes(r) ? ';break-before:page' : ''}">${wide ? own(String(r + 1)) : ''}${td}</tr>`;
  };
  if (letters) head.push(letters);
  if (p.titleRows) for (let r = p.titleRows[0]; r <= p.titleRows[1]; r++) head.push(line(r)); for (let r = u.r1; r <= r2; r++) if (!p.titleRows || r < p.titleRows[0] || r > p.titleRows[1]) rows.push(line(r));
  const x0 = s.colGeom.offset(u.c1), y0 = s.rowGeom.offset(u.r1), draw = s.meta.drawings.filter((d) => !p.area || inRange(u, d.anchor.r, d.anchor.c)).map((d) => { const q = d.anchor, a = { r: q.r, c: q.c, dx: +q.dx || 0, dy: +q.dy || 0, w: +q.w || 0, h: +q.h || 0 }, pos = `position:absolute;left:${s.colGeom.offset(a.c) + a.dx - x0 + wide}px;top:${s.rowGeom.offset(a.r) + a.dy - y0 + (wide ? 20 : 0)}px;width:${a.w}px;height:${a.h}px`; return d.kind === 'chart' ? `<div style="${pos};background:#fff">${chartToSvgString(resolveChart(c.wb, s, d.chart), d.chart, a.w, a.h)}</div>` : d.kind === 'slicer' ? (() => { const x = slicerState(c.wb, d.slicer); return `<div style="${pos};border:1px solid #b9c0c6;background:#fff;padding:6px;box-sizing:border-box;overflow:hidden"><b>${esc(d.slicer.title || x?.name || d.slicer.field)}</b>${(x?.items ?? []).map((i) => `<div style="margin-top:3px;padding:2px 6px;border:1px solid #d0d4d8;${i.on ? 'background:#cfe8dc' : 'color:#8a9299'}">${esc(i.label || '(blank)')}</div>`).join('')}</div>`; })() : d.kind === 'image' ? `<img src="${esc(d.src)}" style="${pos}">` : `<div style="${pos};border:${+(d.strokeWidth ?? 1) || 0}px solid ${esc(resolveColor(d.stroke) ?? 'transparent')};background:${esc(resolveColor(d.fill) ?? 'none')};border-radius:${d.shape === 'ellipse' ? '50%' : d.shape === 'roundRect' ? '10px' : 0};padding:6px;box-sizing:border-box">${esc(d.text ?? '')}</div>`; }).join('');
  const full = total + wide, tall = s.rowGeom.offset(r2 + 1) - s.rowGeom.offset(u.r1) + (wide ? 20 : 0), zoom = p.scale && p.fitWidth === undefined && p.fitHeight === undefined ? p.scale / 100 : Math.max(0.1, Math.min(1, p.fitWidth === 0 ? 1 : (wpx * Math.max(1, p.fitWidth ?? 1)) / Math.max(1, full), p.fitHeight ? (hpx * p.fitHeight * 0.995) / Math.max(1, tall) : 1));
  const hf = `${band(p.header, 'top', c)}${band(p.footer, 'bottom', c)}`;
  return `<!doctype html><html><head><meta charset="utf-8"><title>${esc(c.options.printTitle ?? s.name)}</title><style>@page{size:${PAPER[p.paper ?? 0] ? `${land ? ph : pw}in ${land ? pw : ph}in` : land ? 'landscape' : 'portrait'};margin:${m.t}in ${m.r}in ${m.b}in ${m.l}in;${hf}}*{-webkit-print-color-adjust:exact;print-color-adjust:exact}body{margin:0;font:14.67px Aptos,Calibri,Carlito,sans-serif}main{position:relative;zoom:${zoom.toFixed(4)};width:${full}px}table{border-collapse:collapse;table-layout:fixed;width:${full}px}td{padding:0 3px;vertical-align:bottom;white-space:nowrap}td>div{overflow:hidden}td.h{background:#f1f3f4;color:#444;border:1px solid #c5cace;text-align:center;vertical-align:middle;font-size:12px;height:19px}tr{break-inside:avoid}</style></head><body><main><table><colgroup>${wide ? `<col style="width:${wide}px">` : ''}${cols.map((k) => `<col style="width:${s.colGeom.size(k)}px">`).join('')}</colgroup>${head.length ? `<thead>${head.join('')}</thead>` : ''}<tbody>${rows.join('')}</tbody></table>${draw}</main></body></html>`;
}
export function printSheet(c: Controller) {
  const f = document.createElement('iframe'); f.style.cssText = 'position:fixed;width:0;height:0;border:0;right:0;bottom:0'; f.setAttribute('aria-hidden', 'true'); f.setAttribute('sandbox', 'allow-same-origin allow-modals'); /* the page needs no scripts */ document.body.appendChild(f); const w = f.contentWindow!, d = w.document; d.open(); d.write(printHtml(c)); d.close();
  const go = () => { w.focus(); w.print(); setTimeout(() => f.remove(), 60000); }; const imgs = [...d.images].filter((i) => !i.complete); if (!imgs.length) setTimeout(go, 30); else void Promise.all(imgs.map((i) => new Promise((r) => { i.onload = i.onerror = r; }))).then(go);
}
