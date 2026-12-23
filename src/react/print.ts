import { display } from '../core/display.js';
import { styleCss } from '../core/clipboard.js';
import { slicerState } from '../core/slicer.js';
import { inRange } from '../core/address.js';
import { resolveChart } from '../core/chartData.js';
import { chartToSvgString } from './charts/ChartView.js';
import type { Controller } from './controller.js';
import { resolveColor } from './grid/colors.js';
import { lookAt } from './grid/looks.js';
import { cellImage } from './grid/cellImage.js';
import { gridTheme } from './grid/theme.js';

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
/** HTML page of the active sheet, honouring print area, titles, orientation, scale and page breaks. */
export function printHtml(c: Controller): string {
  const s = c.sheet, p = s.meta.print ?? {}, u = p.area ?? s.usedRange(true) ?? { r1: 0, c1: 0, r2: 0, c2: 0 }, th = gridTheme(false, '#117a55'), cf = c.cf(s), rows: string[] = [], head: string[] = [], mg = p.margins ?? { l: 0.7, r: 0.7, t: 0.75, b: 0.75 }, m = { l: +mg.l || 0, r: +mg.r || 0, t: +mg.t || 0, b: +mg.b || 0 }, land = p.orientation === 'landscape', wpx = ((land ? 11 : 8.5) - m.l - m.r) * 96;
  let c2 = u.c2; for (const d of s.meta.drawings) if (!p.area) { const x = s.colGeom.offset(d.anchor.c) + d.anchor.dx + d.anchor.w; c2 = Math.max(c2, s.colGeom.indexAt(x)); } const cols: number[] = []; for (let k = u.c1; k <= c2; k++) if (s.colGeom.size(k) > 0) cols.push(k); const total = cols.reduce((n, k) => n + s.colGeom.size(k), 0);
  let r2 = Math.min(u.r2, u.r1 + 20000); if (!p.area) for (const d of s.meta.drawings) r2 = Math.max(r2, s.rowGeom.indexAt(s.rowGeom.offset(d.anchor.r) + d.anchor.dy + d.anchor.h));
  const line = (r: number) => {
    if (!s.rowGeom.size(r)) return ''; const td = cols.map((k) => {
      const g = s.mergeAt(r, k); if (g && (g.r1 !== r || g.c1 !== k) && !(r === u.r1 && k === g.c1)) return ''; const l = lookAt(s, cf, r, k, th), v = display(s, r, k), st = l.st, num = typeof s.value(r, k) === 'number', css = [styleCss({ ...st, bg: undefined, color: undefined, bt: undefined, bb: undefined, bl: undefined, br: undefined }), l.bg ? `background:${l.bg}` : '', `color:${v.color ?? l.fg}`, !st.align && num ? 'text-align:right' : '', p.gridlines ? 'border:1px solid #d0d4d8' : ''];
      for (const [q, n] of [['bt', 'top'], ['bb', 'bottom'], ['bl', 'left'], ['br', 'right']] as const) { const b = (l as any)[q] ?? st[q]; if (b) css.push(`border-${n}:${b.style === 'double' ? '3px double' : `${b.style === 'thick' ? 2 : /^medium/.test(b.style) ? 1.5 : 1}px ${/dash/i.test(b.style) ? 'dashed' : b.style === 'dotted' ? 'dotted' : 'solid'}`} ${resolveColor(b.color, c.wb.meta.theme) ?? '#000'}`); }
      const im = cellImage(s.cell(r, k)), pic = im && c.imageState(im.url) === 'show' ? `<img referrerpolicy="no-referrer" src="${esc(im.url)}" style="display:block;margin:auto;${im.sizing === 2 ? '' : im.sizing === 3 ? `${im.width ? `width:${im.width}px;` : ''}${im.height ? `height:${im.height}px;` : ''}` : `width:100%;height:${(g ? s.rowGeom.offset(g.r2 + 1) - s.rowGeom.offset(g.r1) : s.rowGeom.size(r)) - 1}px;object-fit:${im.sizing ? 'fill' : 'contain'}`}">` : null;
      return `<td${g ? ` colspan="${cols.filter((x) => x >= g.c1 && x <= g.c2).length}" rowspan="${g.r2 - g.r1 + 1}"` : ''} style="${esc(css.filter(Boolean).join(';'))}">${pic ?? `<div>${esc(v.text)}</div>`}</td>`;
    }).join(''); return `<tr style="height:${s.rowGeom.size(r)}px${p.breaks?.includes(r) ? ';break-before:page' : ''}">${td}</tr>`;
  };
  if (p.titleRows) for (let r = p.titleRows[0]; r <= p.titleRows[1]; r++) head.push(line(r)); for (let r = u.r1; r <= r2; r++) if (!p.titleRows || r < p.titleRows[0] || r > p.titleRows[1]) rows.push(line(r));
  const x0 = s.colGeom.offset(u.c1), y0 = s.rowGeom.offset(u.r1), draw = s.meta.drawings.filter((d) => !p.area || inRange(u, d.anchor.r, d.anchor.c)).map((d) => { const q = d.anchor, a = { r: q.r, c: q.c, dx: +q.dx || 0, dy: +q.dy || 0, w: +q.w || 0, h: +q.h || 0 }, pos = `position:absolute;left:${s.colGeom.offset(a.c) + a.dx - x0}px;top:${s.rowGeom.offset(a.r) + a.dy - y0}px;width:${a.w}px;height:${a.h}px`; return d.kind === 'chart' ? `<div style="${pos};background:#fff">${chartToSvgString(resolveChart(c.wb, s, d.chart), d.chart, a.w, a.h)}</div>` : d.kind === 'slicer' ? (() => { const x = slicerState(c.wb, d.slicer); return `<div style="${pos};border:1px solid #b9c0c6;background:#fff;padding:6px;box-sizing:border-box;overflow:hidden"><b>${esc(d.slicer.title || x?.name || d.slicer.field)}</b>${(x?.items ?? []).map((i) => `<div style="margin-top:3px;padding:2px 6px;border:1px solid #d0d4d8;${i.on ? 'background:#cfe8dc' : 'color:#8a9299'}">${esc(i.label || '(blank)')}</div>`).join('')}</div>`; })() : d.kind === 'image' ? `<img src="${esc(d.src)}" style="${pos}">` : `<div style="${pos};border:${+(d.strokeWidth ?? 1) || 0}px solid ${esc(resolveColor(d.stroke) ?? 'transparent')};background:${esc(resolveColor(d.fill) ?? 'none')};border-radius:${d.shape === 'ellipse' ? '50%' : d.shape === 'roundRect' ? '10px' : 0};padding:6px;box-sizing:border-box">${esc(d.text ?? '')}</div>`; }).join('');
  const zoom = p.fitWidth !== undefined || !p.scale ? Math.min(1, wpx / Math.max(1, total)) : p.scale / 100;
  return `<!doctype html><html><head><meta charset="utf-8"><title>${esc(c.options.printTitle ?? s.name)}</title><style>@page{size:${land ? 'landscape' : 'portrait'};margin:${m.t}in ${m.r}in ${m.b}in ${m.l}in}*{-webkit-print-color-adjust:exact;print-color-adjust:exact}body{margin:0;font:14.67px Aptos,Calibri,Carlito,sans-serif}main{position:relative;zoom:${zoom.toFixed(4)};width:${total}px}table{border-collapse:collapse;table-layout:fixed;width:${total}px}td{padding:0 3px;vertical-align:bottom;white-space:nowrap}td>div{overflow:visible}tr{break-inside:avoid}</style></head><body><main><table><colgroup>${cols.map((k) => `<col style="width:${s.colGeom.size(k)}px">`).join('')}</colgroup>${head.length ? `<thead>${head.join('')}</thead>` : ''}<tbody>${rows.join('')}</tbody></table>${draw}</main></body></html>`;
}
export function printSheet(c: Controller) {
  const f = document.createElement('iframe'); f.style.cssText = 'position:fixed;width:0;height:0;border:0;right:0;bottom:0'; f.setAttribute('aria-hidden', 'true'); f.setAttribute('sandbox', 'allow-same-origin allow-modals'); /* the page needs no scripts */ document.body.appendChild(f); const w = f.contentWindow!, d = w.document; d.open(); d.write(printHtml(c)); d.close();
  const go = () => { w.focus(); w.print(); setTimeout(() => f.remove(), 60000); }; const imgs = [...d.images].filter((i) => !i.complete); if (!imgs.length) setTimeout(go, 30); else void Promise.all(imgs.map((i) => new Promise((r) => { i.onload = i.onerror = r; }))).then(go);
}
