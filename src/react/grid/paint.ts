import { cellImage, placeImage } from './cellImage.js';
import { colName, inRange, type Range } from '../../core/address.js';
import { display } from '../../core/display.js';
import { CellError } from '../../core/errors.js';
import type { Border, Style } from '../../core/style.js';
import { fitNumber, type Formatted } from '../../core/numfmt.js';
import { matrix } from '../../core/formula/coerce.js';
import type { Attachment, Cell, Sparkline } from '../../core/model.js';
import type { Sheet } from '../../core/sheet.js';
import { isFilterActive } from '../../core/sortfilter.js';
import { partsOf } from '../../core/fields.js';
import { shadeOf } from '../../core/tables.js';
import { blendHex } from '../../core/themes.js';
import { drawSparkline } from '../charts/sparkline.js';
import type { Controller } from '../controller.js';
import { ink, resolveColor } from './colors.js';
import { checkbox, paintField, paintFiles, rr, type Box, type FieldHit, type ImageCache } from './fields.js';
import { drawIcon } from './iconset.js';
import { lookAt, type Look } from './looks.js';
import { ellipsis, fontOf, fontPx, lineHeight, measure, useBase, wrapLines } from './text.js';
import type { GridTheme } from './theme.js';
import type { GridView } from './view.js';

export type CellHit = { box: Box; r: number; c: number } & ({ kind: 'filter' } | { kind: 'list' } | { kind: 'check' } | { kind: 'field'; hit: FieldHit });
export interface PaneInfo { rows: number[]; cols: number[]; /** Clip rectangle in canvas pixels. */ x: number; y: number; w: number; h: number; fr: boolean; fc: boolean }
export interface Item { r: number; c: number; x: number; y: number; w: number; h: number; cell: Cell | undefined; look: Look; merge: Range | null }
export interface TextItem { it: Item; text: string; fmt: Formatted; font: string; align: 'left' | 'center' | 'right'; x: number; w: number; /** Width including overflow. */ ox: number; ow: number; lines?: string[] }

const isEmpty = (cell: Cell | undefined) => !cell || (cell.v === null && !cell.f && !cell.x?.files && !cell.x?.checkbox);

export class Painter {
  hits: CellHit[] = [];
  private filters: { f: { ref: Range; cols: Record<number, any>; sort?: any }; r: number }[] = [];
  constructor(private v: GridView, private c: CanvasRenderingContext2D, private ctl: Controller, private img: ImageCache) {}

  pane(p: PaneInfo, t: GridTheme) {
    const { c, v } = this, s = this.ctl.sheet, z = v.zoom;
    if (!p.rows.length || !p.cols.length) return;
    const ex = t.cells && p.cols[0] === 0 && !v.scrollX ? 2 : 0, ey = t.cells && p.rows[0] === 0 && !v.scrollY ? 2 : 0; // the outer line of the first cells lies beside them
    c.save(); c.beginPath(); c.rect(p.x - ex, p.y - ey, p.w + ex, p.h + ey); c.clip();
    const cfe = this.ctl.cf(s), items: Item[] = [], merges = new Map<Range, Item>();
    this.filters = [];
    if (s.meta.filter) this.filters.push({ f: s.meta.filter, r: s.meta.filter.ref.r1 });
    for (const tb of s.meta.tables) if (tb.filter && tb.header) this.filters.push({ f: { ...tb.filter, ref: tb.ref }, r: tb.ref.r1 });
    const xs = p.cols.map((k) => v.colX(k)), ws = p.cols.map((k) => v.colW(k)), hasMerge = s.meta.merges.length > 0;
    for (const r of p.rows) {
      const y = v.rowY(r), h = v.rowH(r);
      for (let j = 0; j < p.cols.length; j++) {
        const k = p.cols[j], m = hasMerge ? s.mergeAt(r, k) : null;
        if (m) { if (!merges.has(m)) { const b = v.box(m), it: Item = { r: m.r1, c: m.c1, x: b.x, y: b.y, w: b.w, h: b.h, cell: s.cell(m.r1, m.c1), look: lookAt(s, cfe, m.r1, m.c1, t), merge: m }; merges.set(m, it); } continue; }
        items.push({ r, c: k, x: xs[j], y, w: ws[j], h, cell: s.cell(r, k), look: lookAt(s, cfe, r, k, t), merge: null });
      }
    }
    const all = merges.size ? [...items, ...merges.values()] : items, edit = this.ctl.edit;
    // text layout first: overflow decides which grid lines are hidden
    const texts: TextItem[] = [], covered = new Set<number>(), KEY = 16384;
    const edited = (r: number, k: number) => !!edit && edit.sheet === s && edit.r === r && edit.c === k;
    for (const it of all) if (!edited(it.r, it.c)) { const q = this.layout(it, t, z, covered); if (q) texts.push(q); }
    // text spilling in from cells beyond the pane edges
    for (const r of p.rows) {
      const row = s.rows[r]; if (!row) continue;
      const y = v.rowY(r), h = v.rowH(r);
      const probe = (from: number, d: 1 | -1) => {
        if (!isEmpty(row[from])) return;
        for (let k = from + d, n = 0; k >= 0 && k < row.length && n < 60; k += d, n++) {
          const cell = row[k]; if (!cell || isEmpty(cell)) continue;
          if (typeof cell.v === 'string' && !edited(r, k) && !s.mergeAt(r, k)) { const it: Item = { r, c: k, x: v.colX(k), y, w: v.colW(k), h, cell, look: lookAt(s, cfe, r, k, t), merge: null }, q = this.layout(it, t, z, covered); if (q && q.ow > q.w) texts.push(q); }
          return;
        }
      };
      if (p.cols[0] > 0) probe(p.cols[0], -1);
      probe(p.cols[p.cols.length - 1], 1);
    }
    // backgrounds
    this.pal = t.palette; c.fillStyle = t.bg; c.fillRect(p.x, p.y, p.w, p.h);
    if (t.band && !covered.size) { c.fillStyle = t.band; const w = Math.min(p.x + p.w, xs[xs.length - 1] + ws[ws.length - 1]) - p.x; for (const r of p.rows) if (r & 1) c.fillRect(p.x, v.rowY(r), w, v.rowH(r)); }
    this.background(p, t);
    if (s.meta.gridlines && t.lines !== 'none') {
      c.fillStyle = t.grid;
      const y0 = Math.max(p.y, v.rowY(p.rows[0])), y1 = Math.min(p.y + p.h, v.rowY(p.rows[p.rows.length - 1]) + v.rowH(p.rows[p.rows.length - 1]));
      const x1 = Math.min(p.x + p.w, xs[xs.length - 1] + ws[ws.length - 1]);
      for (const r of p.rows) { const y = v.rowY(r) + v.rowH(r) - 1; if (y >= p.y) c.fillRect(p.x, y, x1 - p.x, 1); }
      if (t.lines === 'rows') { /* no lines between columns */ } else if (!covered.size) for (let j = 0; j < xs.length; j++) c.fillRect(xs[j] + ws[j] - 1, y0, 1, y1 - y0);
      else for (const r of p.rows) { const y = v.rowY(r), h = v.rowH(r); for (let j = 0; j < xs.length; j++) if (!covered.has(r * KEY + p.cols[j])) c.fillRect(xs[j] + ws[j] - 1, y, 1, h); }
    }
    for (const it of all) {
      const { bg, st } = it.look;
      if (bg) { c.fillStyle = bg; c.fillRect(it.x - 1, it.y - 1, it.w + 1, it.h + 1); }
      else if (it.merge) { c.fillStyle = t.bg; c.fillRect(it.x, it.y, it.w - 1, it.h - 1); }
      if (st.pattern) this.pattern(it, st, t);
    }
    // data bars and sparklines sit under the text
    for (const it of all) { const b = it.look.cf?.bar; if (b) this.bar(it, b, t); }
    for (const sp of s.meta.sparklines) {
      const it = all.find((x) => x.r === sp.r && x.c === sp.c); if (!it) continue;
      c.save(); c.beginPath(); c.rect(it.x, it.y, it.w - 1, it.h - 1); c.clip();
      drawSparkline(c, t.palette?.paper && !sp.color ? { ...sp, color: shadeOf(t.palette, 4, t.dark ? -0.1 : 0) } : sp, this.sparkValues(s, sp), it.x + 2, it.y + 2, it.w - 5, it.h - 5); c.restore();
    }
    for (const it of all) if (!edited(it.r, it.c)) this.content(it, t, z);
    for (const q of texts) this.text(q, t, z);
    this.borders(p, t, z, all);
    for (const it of all) this.marks(it, t, z);
    c.restore();
  }

  /** Colours in effect while painting. */ private pal: GridTheme['palette'];
  /** The picture behind the cells, repeated from the first cell on. */
  private background(p: { x: number; y: number; w: number; h: number }, t: GridTheme) {
    const b = this.ctl.sheet.meta.background; if (!b) return; if (/^https?:/i.test(b.src) && this.ctl.imageState(b.src) !== 'show') return; const i = this.img.get(b.src); if (!i) return;
    const { c, v } = this, z = v.zoom, w = i.naturalWidth * z, h = i.naturalHeight * z, x0 = v.colX(0), y0 = v.rowY(0); if (w < 4 || h < 4) return; c.save(); c.globalAlpha = b.strength ?? 0.25; const w0 = Math.min(p.w, v.cellsX - p.x), h0 = Math.min(p.h, v.cellsY - p.y); c.beginPath(); c.rect(p.x, p.y, w0, h0); c.clip();
    for (let y = y0 + Math.floor((p.y - y0) / h) * h; y < p.y + h0; y += h) for (let x = x0 + Math.floor((p.x - x0) / w) * w; x < p.x + w0; x += w) c.drawImage(i, x, y, w, h); c.restore(); void t;
  }
  private sparks = new Map<string, { v: number; data: string; out: (number | null)[] }>();
  private sparkValues(s: Sheet, sp: Sparkline): (number | null)[] {
    const o = this.sparks.get(sp.id);
    if (o && o.v === s.wb.version && o.data === sp.data) return o.out;
    let out: (number | null)[] = [];
    try { out = matrix(s.wb.evaluate(sp.data, s, sp.r, sp.c), true).flat().map((x) => (typeof x === 'number' ? x : null)); } catch { /* bad reference: draw nothing */ }
    this.sparks.set(sp.id, { v: s.wb.version, data: sp.data, out });
    return out;
  }
  /** Controls and typed fields. */
  private content(it: Item, t: GridTheme, z: number) {
    const { cell, look } = it, s = this.ctl.sheet, c = this.c;
    const box = { x: it.x, y: it.y, w: it.w - 1, h: it.h - 1 };
    const ic = look.cf?.icon;
    if (ic) { const sz = Math.min(13 * z, it.h - 3); drawIcon(c, ic.set, ic.index, ic.count, it.x + 3 * z, it.y + (it.h - sz) / 2 - 0.5, sz); }
    if (cell?.x?.checkbox && !look.field) { const b = checkbox(c, box, cell.v === true, t, z, look.st.align === 'left' ? 'left' : look.st.align === 'right' ? 'right' : 'center'); this.hits.push({ box: b, r: it.r, c: it.c, kind: 'check' }); return; }
    const a = this.ctl.sel.active, active = a.r === it.r && a.c === it.c && !this.ctl.readOnly;
    if (look.field?.type && !(cell?.v instanceof CellError)) {
      const hits: FieldHit[] = [];
      c.save(); c.beginPath(); c.rect(box.x, box.y, box.w, box.h); c.clip();
      const v = cell?.v ?? null, txt = v === null ? '' : display(s, it.r, it.c).text;
      paintField(c, look.field, v, txt, cell?.x?.files, box, look.bg ? { ...t, fg: look.fg } : t, z, this.img, fontOf(look.st, z), active, hits, look.field.type === 'link' ? partsOf(s, look.field, v) : undefined);
      c.restore();
      for (const h of hits) this.hits.push({ box: h.box, r: it.r, c: it.c, kind: 'field', hit: h });
      return;
    }
    const im = this.picture(cell);
    if (im) {
      const ok = this.ctl.imageState(im.url) === 'show', pic = ok ? this.img.get(im.url, true) : null;
      c.save(); c.beginPath(); c.rect(box.x, box.y, box.w, box.h); c.clip();
      if (pic) { const q = placeImage(im, box, pic.naturalWidth, pic.naturalHeight, z); c.drawImage(pic, q.x, q.y, q.w, q.h); }
      else if (!ok || this.img.failed(im.url)) { c.font = fontOf(look.st, z); c.fillStyle = ok ? t.muted : t.accent; c.textAlign = 'left'; c.textBaseline = 'middle'; c.fillText(ok ? 'Picture not found' : 'Show picture', box.x + 3 * z, box.y + box.h / 2); if (!ok) this.hits.push({ box: { ...box, w: Math.min(box.w, measure(c.font, 'Show picture') + 6 * z) }, r: it.r, c: it.c, kind: 'field', hit: { box, kind: 'image', index: 0, value: im.url } }); }
      c.restore();
    }
    if (cell?.x?.files) {
      const hits: FieldHit[] = [];
      c.save(); c.beginPath(); c.rect(box.x, box.y, box.w, box.h); c.clip(); paintFiles(c, cell.x.files as Attachment[], box, t, z, this.img, active, hits); c.restore();
      for (const h of hits) this.hits.push({ box: h.box, r: it.r, c: it.c, kind: 'field', hit: h });
    }
  }

  private arts = new Map<string, string>();
  /** What a cell shows besides its text, as image addresses for printing: `under` goes below the text, `over` replaces it. */
  art(r: number, c: number, w: number, h: number, look: Look, t: GridTheme): { under?: string; over?: string } {
    const s = this.ctl.sheet, cell = s.cell(r, c), it: Item = { r, c, x: 0, y: 0, w: w + 1, h: h + 1, cell, look, merge: null }, ty = look.field?.type, out: { under?: string; over?: string } = {}, sp = s.meta.sparklines.filter((q) => q.r === r && q.c === c), ic = look.cf?.icon, bar = look.cf?.bar;
    const draw = (fn: (p: Painter) => void): string | undefined => {
      for (const img of [this.img, { get: () => null, failed: () => false } as unknown as ImageCache]) { // pictures from other sites can't be copied: use the plain look then
        const cv = document.createElement('canvas'), x = cv.getContext('2d'); if (!x) return undefined; cv.width = Math.ceil(w * 3); cv.height = Math.ceil(h * 3); x.scale(3, 3); try { const pt = new Painter(this.v, x, this.ctl, img); pt.pal = t.palette; fn(pt); return cv.toDataURL(); } catch { /* next */ }
      } return undefined;
    };
    if (bar || sp.length || ic) out.under = draw((p) => { if (bar) p.bar(it, bar, t); for (const q of sp) drawSparkline(p.c, q, p.sparkValues(s, q), 2, 2, w - 4, h - 4); if (ic) { const sz = Math.min(13, h - 2); drawIcon(p.c, ic.set, ic.index, ic.count, 3, (h - sz) / 2, sz); } });
    if (look.st.rotate || (cell?.x?.rich && !cell.f)) { const q = this.layout(it, t, 1, new Set()); if (q && (look.st.rotate || q.lines)) out.over = draw((p) => p.text(q, t, 1)); }
    else if (cell?.x?.files || cell?.x?.checkbox || (ty && FIELD_PAINTED.has(ty) && !/^(url|email|phone)$/.test(ty) && !(cell?.v instanceof CellError) && (ty === 'checkbox' || (cell && cell.v !== null)))) { // the same chip or check box many times is drawn once
      const key = cell?.x ? '' : JSON.stringify([look.field?.id, look.field?.name, ty, cell?.v ?? null, w, h, look.bg, look.fg, look.st]); out.over = this.arts.get(key); if (!out.over) { out.over = draw((p) => p.content({ ...it, look: { ...look, cf: null } }, t, 1)); if (key && out.over) { if (this.arts.size > 3000) this.arts.clear(); this.arts.set(key, out.over); } }
    }
    return out;
  }
  /** The picture an IMAGE formula shows here, unless the address is to be shown instead. */
  private picture(cell: Cell | undefined) { const im = this.ctl.sheet.meta.showFormulas ? null : cellImage(cell); return im && this.ctl.imageState(im.url) !== 'text' ? im : null; }
  /** A painter for printing: columns at their real width, whatever the zoom. */
  static still(ctl: Controller, t: GridTheme, img: ImageCache) { useBase(t); const x = document.createElement('canvas').getContext('2d')!; return new Painter({ colW: (k: number) => ctl.sheet.colGeom.size(k) } as unknown as GridView, x, ctl, img); }
  layout(it: Item, t: GridTheme, z: number, covered: Set<number>): TextItem | null {
    const { cell, look } = it, s = this.ctl.sheet;
    if (!cell || cell.v === null || cell.v === '') { if (!(cell?.f && s.meta.showFormulas)) return null; }
    if (cell!.x?.checkbox && !look.field) return null;
    if (this.picture(cell)) return null;
    if (cell!.x?.files || look.cf?.icon?.hideValue || look.cf?.bar?.hideValue) return null;
    if (look.field && FIELD_PAINTED.has(look.field.type ?? 'text') && !(cell!.v instanceof CellError) && !(look.field.type === 'progress' && typeof cell!.v !== 'number')) return null;
    const st = look.st, v = cell!.v, fmt = display(s, it.r, it.c); let text = fmt.text;
    if (!text && !fmt.fill) return null;
    const formulas = s.meta.showFormulas && !!cell!.f, num = typeof v === 'number' && !formulas;
    let align: 'left' | 'center' | 'right' = st.align === 'center' || st.align === 'centerContinuous' || st.align === 'distributed' ? 'center' : st.align === 'right' ? 'right' : st.align === 'left' || st.align === 'fill' || st.align === 'justify' ? 'left' : num ? 'right' : (typeof v === 'boolean' || v instanceof CellError) && !formulas ? 'center' : 'left';
    if (look.field?.type === 'autoNumber') align = 'left';
    const pad = (t.cells?.pad ?? 3) * z, ind = (st.indent ?? 0) * 9 * z, icon = look.cf?.icon ? 17 * z : 0;
    const btn = this.hasFilter(it.r, it.c) ? 18 * z : 0;
    let x = it.x + pad + (align === 'left' ? ind : 0) + (align === 'left' || align === 'center' ? icon : 0), w = it.w - 1 - pad * 2 - ind - icon - (align === 'right' && btn ? 0 : btn);
    let font = fontOf(st, z);
    if (st.rotate) return { it, text, fmt, font, align, x, w, ox: it.x, ow: it.w };
    const wrap = !!st.wrap || st.align === 'justify' || st.align === 'distributed' || (look.field?.type === 'longText');
    if (!wrap && text.includes('\n')) text = text.replace(/\r?\n/g, ' ');
    if (st.align === 'fill' && text) { const n = Math.floor(w / Math.max(1, measure(font, text))); text = n > 1 ? text.repeat(n) : text; return { it, text, fmt, font, align: 'left', x, w, ox: it.x, ow: it.w }; }
    if (wrap && !num) return { it, text, fmt, font, align, x, w, ox: it.x, ow: it.w, lines: wrapLines(font, text, Math.max(4, w)) };
    let tw = cell!.x?.rich ? richWidth(cell!.x.rich, st, z) : measure(font, text);
    if (st.shrink && tw > w) { const k = Math.max(0.2, w / tw); font = fontOf({ ...st, size: (st.size ?? 11) * k }, z); return { it, text, fmt, font, align, x, w, ox: it.x, ow: it.w }; }
    if (num && tw > w + 1) {
      const nf = st.nf;
      if ((!nf || nf === 'General') && !look.field?.type) { const t = fitNumber(v as number, s.wb.locale, (q) => measure(font, q) <= w + 1); if (t !== null) { text = t; tw = 0; } }
      if (tw > w + 1) text = '#'.repeat(Math.max(1, Math.floor(w / measure(font, '#'))));
      return { it, text, fmt: { text }, font, align: 'right', x, w, ox: it.x, ow: it.w };
    }
    let ox = it.x, ow = it.w;
    const spanAll = st.align === 'centerContinuous';
    if ((tw > w || spanAll) && !num && typeof v === 'string' && !it.merge && !look.field) {
      const need = tw - w, row = s.rows[it.r], vv = this.v;
      const grow = (d: 1 | -1, want: number) => {
        let got = 0, k = it.c + d, n = 0;
        while ((got < want || spanAll) && k >= 0 && k < 16384 && n++ < 80 && isEmpty(row?.[k]) && !s.mergeAt(it.r, k) && (!spanAll || s.style(it.r, k).align === 'centerContinuous')) { covered.add(it.r * 16384 + (d > 0 ? k - 1 : k)); got += vv.colW(k); k += d; }
        return got;
      };
      if (spanAll) { const g = grow(1, need); ow += g; w += g; }
      else if (align === 'left') ow += grow(1, need);
      else if (align === 'right') { const g = grow(-1, need); ox -= g; ow += g; }
      else { const a = grow(-1, need / 2), b = grow(1, need / 2); ox -= a; ow += a + b; }
    }
    return { it, text, fmt, font, align, x, w, ox, ow };
  }

  private text(q: TextItem, t: GridTheme, z: number) {
    const c = this.c, { it, font } = q, st = it.look.st, cell = it.cell!, bot = it.y + it.h - 1;
    let color = q.fmt.color ? ink(q.fmt.color, it.look.bg, t) : it.look.fg;
    const link = cell.x?.link;
    if (link && !it.look.hasColor) color = it.look.bg ? '#0563c1' : t.link;
    if (cell.v instanceof CellError && !it.look.hasColor) color = it.look.bg ? it.look.fg : t.error;
    c.save(); c.beginPath(); c.rect(q.ox, it.y, q.ow - 1, it.h - 1); c.clip();
    c.font = font; c.fillStyle = color; c.textBaseline = 'alphabetic';
    const px = fontPx(st.size, z), lh = lineHeight(st, z), asc = px * 0.93, desc = lh - asc;
    if (st.rotate) { this.rotated(q, color, px, lh); c.restore(); return; }
    const rich = cell.x?.rich && !cell.f ? cell.x.rich : null;
    if (rich && !q.lines) { this.richLine(q, rich, st, color, z, vy(1)); c.restore(); return; }
    const lines = q.lines ?? [q.text], under = st.underline || link;
    let y = vy(lines.length);
    c.textAlign = q.align;
    const ax = q.align === 'left' ? q.x : q.align === 'right' ? q.x + q.w : q.x + q.w / 2;
    if (rich) { this.richWrapped(q, rich, st, color, z, y, lh); c.restore(); return; }
    for (const ln of lines) {
      if (y - asc > bot) break;
      if (q.fmt.fill !== undefined && q.fmt.fillAt !== undefined && !q.lines && q.text === q.fmt.text) { // `* ` accounting fill
        const a = q.text.slice(0, q.fmt.fillAt), b = q.text.slice(q.fmt.fillAt); c.textAlign = 'left'; c.fillText(a, q.x, y);
        const aw = measure(font, a), bw = measure(font, b), gap = q.w - aw - bw, fw = measure(font, q.fmt.fill);
        if (q.fmt.fill !== ' ' && fw > 0 && gap > fw) c.fillText(q.fmt.fill.repeat(Math.floor(gap / fw)), q.x + aw, y);
        c.textAlign = 'right'; c.fillText(b, q.x + q.w, y);
      } else c.fillText(ln, ax, y);
      if (under || st.strike) {
        const w = measure(font, ln), x = q.align === 'left' ? ax : q.align === 'right' ? ax - w : ax - w / 2, th = Math.max(1, Math.round(px / 14));
        if (under) { c.fillRect(x, y + 2 * z, w, th); if (st.underline === 'double') c.fillRect(x, y + 2 * z + th * 2, w, th); }
        if (st.strike) c.fillRect(x, y - px * 0.28, w, th);
      }
      y += lh;
    }
    c.restore();
    function vy(n: number) {
      const H = n * lh, va = st.valign ?? 'bottom', sup = st.vertAlign === 'super' ? -px * 0.35 : st.vertAlign === 'sub' ? px * 0.12 : 0;
      let top = va === 'top' ? it.y + 1 : va === 'middle' ? it.y + (it.h - 1 - H) / 2 : bot - H;
      if (va !== 'top' && top < it.y && n > 1) top = it.y + 1;
      return Math.round(top + asc + sup - (desc > 3 ? 0.5 : 0));
    }
  }
  private rotated(q: TextItem, color: string, px: number, lh: number) {
    const c = this.c, { it } = q, a = it.look.st.rotate!, st = it.look.st;
    c.textBaseline = 'middle';
    if (a === 255) { c.textAlign = 'center'; const ch = [...q.text]; let y = it.y + it.h - ch.length * lh + lh / 2 - 2; if (st.valign === 'top') y = it.y + lh / 2; else if (st.valign === 'middle') y = it.y + (it.h - ch.length * lh) / 2 + lh / 2; for (const k of ch) { c.fillText(k, it.x + it.w / 2, y); y += lh; } return; }
    const w = measure(q.font, q.text), rad = (-a * Math.PI) / 180, bw = Math.abs(Math.cos(rad)) * w + Math.abs(Math.sin(rad)) * px, bh = Math.abs(Math.sin(rad)) * w + Math.abs(Math.cos(rad)) * px;
    const cx = q.align === 'right' ? it.x + it.w - 4 - bw / 2 : st.align === 'left' ? it.x + 4 + bw / 2 : it.x + it.w / 2;
    const cy = st.valign === 'top' ? it.y + 3 + bh / 2 : st.valign === 'middle' ? it.y + it.h / 2 : it.y + it.h - 4 - bh / 2;
    c.translate(cx, cy); c.rotate(rad); c.textAlign = 'center'; c.fillStyle = color; c.fillText(q.text, 0, 0);
  }
  private richLine(q: TextItem, runs: { text: string; style?: any }[], st: Style, color: string, z: number, y: number) {
    const w = richWidth(runs, st, z); let x = q.align === 'left' ? q.x : q.align === 'right' ? q.x + q.w - w : q.x + (q.w - w) / 2;
    for (const run of runs) x = this.run(run, st, color, z, x, y, run.text);
  }
  private run(run: { style?: any }, st: Style, color: string, z: number, x: number, y: number, text: string): number {
    const c = this.c, m: Style = { ...st, ...run.style }, f = fontOf(m, z), px = fontPx(m.size, z); c.font = f; c.textAlign = 'left';
    c.fillStyle = run.style?.color ? resolveColor(run.style.color, this.pal ?? this.ctl.wb.meta.theme, true) ?? color : color;
    const yy = m.vertAlign === 'super' ? y - px * 0.35 : m.vertAlign === 'sub' ? y + px * 0.12 : y, w = measure(f, text);
    c.fillText(text, x, yy); if (m.underline) c.fillRect(x, yy + 2 * z, w, 1); if (m.strike) c.fillRect(x, yy - px * 0.28, w, 1);
    return x + w;
  }
  private richWrapped(q: TextItem, runs: { text: string; style?: any }[], st: Style, color: string, z: number, y: number, lh: number) {
    const words: { t: string; run: any; w: number }[][] = [[]]; let used = 0;
    for (const run of runs) for (const p of run.text.match(/\n|[^\S\n]+|[^\s]+/g) ?? []) {
      if (p === '\n') { words.push([]); used = 0; continue; }
      const w = measure(fontOf({ ...st, ...run.style }, z), p);
      if (used + w > q.w && used > 0 && p.trim()) { words.push([]); used = 0; }
      words[words.length - 1].push({ t: p, run, w }); used += w;
    }
    const n0 = q.lines!.length; if (words.length !== n0 && (st.valign ?? 'bottom') !== 'top') y -= ((words.length - n0) * lh) / (st.valign === 'middle' ? 2 : 1);
    for (const ln of words) { const w = ln.reduce((a, b) => a + b.w, 0); let x = q.align === 'left' ? q.x : q.align === 'right' ? q.x + q.w - w : q.x + (q.w - w) / 2; for (const p of ln) x = this.run(p.run, st, color, z, x, y, p.t); y += lh; }
  }

  private bar(it: Item, b: NonNullable<NonNullable<Look['cf']>['bar']>, t: GridTheme) {
    const c = this.c, x0 = it.x + 2, w = it.w - 5, y = it.y + 2, h = it.h - 5, x = x0 + b.from * w, bw = Math.max(1, (b.to - b.from) * w);
    if (b.to <= b.from) return;
    if (b.gradient) { const g = c.createLinearGradient(b.negative ? x + bw : x, 0, b.negative ? x : x + bw, 0); g.addColorStop(0, b.color); g.addColorStop(1, t.dark ? b.color + '40' : t.bg); c.fillStyle = g; } else c.fillStyle = b.color;
    c.fillRect(x, y, bw, h);
    if (b.gradient) { c.strokeStyle = b.color; c.lineWidth = 1; c.strokeRect(x + 0.5, y + 0.5, bw - 1, h - 1); }
    if (b.axis > 0 && b.axis < 1) { c.strokeStyle = t.muted; c.setLineDash([2, 2]); c.beginPath(); c.moveTo(x0 + b.axis * w, it.y); c.lineTo(x0 + b.axis * w, it.y + it.h); c.stroke(); c.setLineDash([]); }
  }
  private pattern(it: Item, st: Style, t: GridTheme) {
    const c = this.c, col = resolveColor(st.patternColor, t.palette ?? this.ctl.wb.meta.theme) ?? t.fg, p = st.pattern!;
    c.save(); c.beginPath(); c.rect(it.x - 1, it.y - 1, it.w + 1, it.h + 1); c.clip(); c.strokeStyle = c.fillStyle = col; c.lineWidth = /^light/.test(p) ? 0.7 : 1.4;
    const g = { gray125: 0.125, gray0625: 0.0625, lightGray: 0.25, mediumGray: 0.5, darkGray: 0.75 }[p];
    if (g) { c.globalAlpha = g; c.fillRect(it.x - 1, it.y - 1, it.w + 1, it.h + 1); }
    else {
      c.beginPath(); const step = 4;
      if (/Horizontal|Trellis|Grid/.test(p)) for (let y = it.y; y < it.y + it.h; y += step) { c.moveTo(it.x, y); c.lineTo(it.x + it.w, y); }
      if (/Vertical|Grid/.test(p)) for (let x = it.x; x < it.x + it.w; x += step) { c.moveTo(x, it.y); c.lineTo(x, it.y + it.h); }
      if (/Down|Trellis/.test(p)) for (let x = it.x - it.h; x < it.x + it.w; x += step) { c.moveTo(x, it.y); c.lineTo(x + it.h, it.y + it.h); }
      if (/Up|Trellis/.test(p)) for (let x = it.x; x < it.x + it.w + it.h; x += step) { c.moveTo(x, it.y); c.lineTo(x - it.h, it.y + it.h); }
      c.stroke();
    }
    c.restore();
  }

  private borders(p: PaneInfo, t: GridTheme, z: number, all: Item[]) {
    const s = this.ctl.sheet, v = this.v, rows = p.rows, cols = p.cols;
    // include the neighbours above/left, whose bottom/right borders touch the pane edge
    const edge = (r: number, k: number) => { const cf = s.meta.cf.length ? this.ctl.cf(s).at(r, k)?.style : undefined; const st = s.style(r, k); return cf && (cf.bt || cf.bb || cf.bl || cf.br) ? { ...st, ...(cf as Style) } : st; };
    const merged = s.meta.merges.length > 0;
    for (const r of rows) for (const k of cols) {
      let st = edge(r, k); const m = merged ? s.mergeAt(r, k) : null; if (m) st = { ...st, bt: r === m.r1 ? st.bt : undefined, bb: r === m.r2 ? st.bb : undefined, bl: k === m.c1 ? st.bl : undefined, br: k === m.c2 ? st.br : undefined }; // no lines through a merged cell
      if (!(st.bt || st.bb || st.bl || st.br || st.dd || st.du)) continue;
      const x = v.colX(k), y = v.rowY(r), w = v.colW(k), h = v.rowH(r);
      if (st.bt) this.edgeLine(st.bt, x - 1, y - 1, w + 1, true, t, z);
      if (st.bl) this.edgeLine(st.bl, x - 1, y - 1, h + 1, false, t, z);
      if (st.bb) this.edgeLine(st.bb, x - 1, y + h - 1, w + 1, true, t, z);
      if (st.br) this.edgeLine(st.br, x + w - 1, y - 1, h + 1, false, t, z);
      if (st.dd || st.du) { const b = (st.dd ?? st.du)!, c = this.c; c.save(); c.beginPath(); c.rect(x, y, w, h); c.clip(); c.beginPath(); if (st.dd) { c.moveTo(x, y); c.lineTo(x + w, y + h); } if (st.du) { c.moveTo(x, y + h); c.lineTo(x + w, y); } c.strokeStyle = this.bcolor(b, t); c.lineWidth = /thick/.test(b.style) ? 3 : /medium/i.test(b.style) ? 2 : 1; c.stroke(); c.restore(); }
    }
    // first visible row/col: borders owned by the neighbour just outside
    const r0 = rows[0], c0 = cols[0];
    if (r0 > 0) for (const k of cols) { const b = s.style(r0 - 1, k).bb; if (b && !s.isRowHidden(r0 - 1)) this.edgeLine(b, v.colX(k) - 1, v.rowY(r0) - 1, v.colW(k) + 1, true, t, z); }
    if (c0 > 0) for (const r of rows) { const b = s.style(r, c0 - 1).br; if (b) this.edgeLine(b, v.colX(c0) - 1, v.rowY(r) - 1, v.rowH(r) + 1, false, t, z); }
    // table outlines and inner lines
    const c = this.c;
    for (const tb of s.meta.tables) {
      if (!tb.style) continue;
      const it = all.find((x) => x.look.table === tb), tc = it?.look.tc; if (!tc) continue;
      const b = v.box(tb.ref); if (b.x + b.w < p.x || b.y + b.h < p.y || b.x > p.x + p.w || b.y > p.y + p.h) continue;
      const soften = (x: string) => (t.dark && !t.palette?.paper && x === '#ffffff' ? t.bg : x);
      const y0 = Math.max(b.y, p.y - 2), y1 = Math.min(b.y + b.h, p.y + p.h + 2), x0 = Math.max(b.x, p.x - 2), x1 = Math.min(b.x + b.w, p.x + p.w + 2);
      if (tc.inner) { c.fillStyle = soften(tc.inner); for (const r of rows) if (r >= tb.ref.r1 && r < tb.ref.r2) c.fillRect(x0 - 1, v.rowY(r) + v.rowH(r) - 1, x1 - x0 + 1, 1); if (tc.inner !== tc.border || tc.inner === '#ffffff' || tc.border === '#000000') for (const k of cols) if (k >= tb.ref.c1 && k < tb.ref.c2) c.fillRect(v.colX(k) + v.colW(k) - 1, y0, 1, y1 - y0); }
      if (tc.border) { c.fillStyle = soften(tc.border); c.fillRect(x0 - 1, b.y - 1, x1 - x0 + 1, 1); c.fillRect(x0 - 1, b.y + b.h - 1, x1 - x0 + 1, 1); c.fillRect(b.x - 1, y0 - 1, 1, y1 - y0 + 1); c.fillRect(b.x + b.w - 1, y0 - 1, 1, y1 - y0 + 1); }
      if (tc.headerLine && tb.header) { c.fillStyle = tc.headerLine; const y = v.rowY(tb.ref.r1) + v.rowH(tb.ref.r1) - 1; c.fillRect(x0 - 1, y, x1 - x0 + 1, 1); }
      if (tc.totalBorder && tb.totals) { c.fillStyle = soften(tc.totalBorder); const y = v.rowY(tb.ref.r2) - 1; c.fillRect(x0 - 1, y - 1, x1 - x0 + 1, 1); c.fillRect(x0 - 1, y + 1, x1 - x0 + 1, 1); }
      if (tb.header || !tc.border) { c.fillStyle = t.dark ? '#9aa3ab' : '#6b7780'; if (!this.ctl.readOnly && !t.cells && b.x + b.w <= p.x + p.w && b.y + b.h <= p.y + p.h) { c.fillRect(b.x + b.w - 5, b.y + b.h - 2, 4, 1); c.fillRect(b.x + b.w - 2, b.y + b.h - 5, 1, 4); } }
    }
  }
  private bcolor(b: Border, t: GridTheme) { return b.color ? /^theme:/.test(b.color) && t.palette?.paper ? resolveColor(b.color, t.palette)! : ink(resolveColor(b.color, t.palette ?? this.ctl.wb.meta.theme), undefined, t) : t.palette?.paper ? t.fg : t.dark ? '#d5d9dd' : '#000000'; }
  /** Draw a border along a 1px grid track starting at (x, y). */
  private edgeLine(b: Border, x: number, y: number, len: number, horiz: boolean, t: GridTheme, _z: number) {
    const c = this.c; c.fillStyle = this.bcolor(b, t);
    const seg = (a: number, n: number, off: number, th: number) => (horiz ? c.fillRect(x + a, y + off, n, th) : c.fillRect(x + off, y + a, th, n));
    const dash = (pat: number[], th: number, off: number) => { let a = 0, i = 0; while (a < len) { const n = Math.min(pat[i % pat.length], len - a); if (i % 2 === 0) seg(a, n, off, th); a += n; i++; } };
    switch (b.style) {
      case 'thick': seg(-1, len + 2, -1, 3); break; case 'medium': seg(0, len, -1, 2); break;
      case 'double': seg(-1, len + 2, -1, 1); seg(-1, len + 2, 1, 1); c.fillStyle = t.bg; seg(0, len, 0, 1); break;
      case 'dashed': dash([3, 1], 1, 0); break; case 'dotted': dash([1, 1], 1, 0); break; case 'hair': c.globalAlpha = 0.6; dash([1, 1], 1, 0); c.globalAlpha = 1; break;
      case 'mediumDashed': dash([9, 3], 2, -1); break; case 'dashDot': dash([8, 3, 3, 3], 1, 0); break; case 'mediumDashDot': case 'slantDashDot': dash([9, 3, 3, 3], 2, -1); break;
      case 'dashDotDot': dash([8, 3, 3, 3, 3, 3], 1, 0); break; case 'mediumDashDotDot': dash([9, 3, 3, 3, 3, 3], 2, -1); break;
      default: seg(0, len, 0, 1);
    }
  }

  hasFilter(r: number, c: number) { return this.filters.some((x) => x.r === r && c >= x.f.ref.c1 && c <= x.f.ref.c2); }
  /** Corner indicators, filter buttons. */
  private marks(it: Item, t: GridTheme, z: number) {
    const c = this.c, x = it.cell?.x, tri = (px: number, py: number, d: number, col: string) => { c.beginPath(); c.moveTo(px, py); c.lineTo(px + d, py); c.lineTo(px, py + Math.abs(d)); c.closePath(); c.fillStyle = col; c.fill(); };
    const right = it.x + it.w - 1;
    if (x?.note) tri(right, it.y, -6 * z, '#e5484d');
    if (x?.thread) { const w = 8 * z, h = 7 * z; c.fillStyle = x.thread.resolved ? t.muted : '#8250df'; rr(c, right - w, it.y, w, h, 1.5 * z); c.fill(); }
    if (it.cell && !it.look.field && (it.cell.v instanceof CellError ? !!it.cell.f : typeof it.cell.v === 'string' && !it.cell.f && it.look.st.nf !== '@' && it.cell.v.length < 24 && /^\s*[-+]?[$€£]?\d[\d,]*(\.\d+)?%?\s*$/.test(it.cell.v))) tri(it.x, it.y, 5.5 * z, '#1f8a4c');
    for (const q of this.filters) if (q.r === it.r && it.c >= q.f.ref.c1 && it.c <= q.f.ref.c2) {
      const k = it.c - q.f.ref.c1, on = !!q.f.cols[k], sort = q.f.sort?.find((o: any) => o.col === it.c), sz = Math.min(17 * z, it.h - 3), soft = !!t.cells, bx = right - sz - (soft ? 5 * z : 1), by = soft ? it.y + (it.h - sz) / 2 : it.y + it.h - 2 - sz;
      if (!soft) { rr(c, bx + 0.5, by + 0.5, sz - 1, sz - 1, 2.5 * z); c.fillStyle = t.palette?.paper ? t.bg : t.dark ? '#33383d' : '#ffffff'; c.fill(); c.strokeStyle = on ? t.accent : t.ctl; c.lineWidth = 1; c.stroke(); }
      c.fillStyle = soft && t.palette?.paper ? blendHex(it.look.bg ?? t.bg, it.look.fg, on || sort ? 1 : 0.6) : on || sort ? t.accent : soft ? t.ctl : t.dark ? '#c9ced3' : '#4b545c'; c.strokeStyle = c.fillStyle;
      const mx = bx + sz / 2, my = by + sz / 2, u = sz / 17;
      if (on) { c.beginPath(); c.moveTo(mx - 5 * u, my - 4 * u); c.lineTo(mx + 5 * u, my - 4 * u); c.lineTo(mx + 1.4 * u, my + 0.3 * u); c.lineTo(mx + 1.4 * u, my + 5 * u); c.lineTo(mx - 1.4 * u, my + 3.4 * u); c.lineTo(mx - 1.4 * u, my + 0.3 * u); c.closePath(); c.fill(); }
      else if (sort) { const d = sort.desc ? 1 : -1; c.lineWidth = 1.4 * u; c.beginPath(); c.moveTo(mx, my - 4 * u); c.lineTo(mx, my + 4 * u); c.moveTo(mx - 3 * u, my + d * 1.2 * u); c.lineTo(mx, my + d * 4.2 * u); c.lineTo(mx + 3 * u, my + d * 1.2 * u); c.stroke(); }
      else { c.beginPath(); c.moveTo(mx - 3.4 * u, my - 1.6 * u); c.lineTo(mx + 3.4 * u, my - 1.6 * u); c.lineTo(mx, my + 2.4 * u); c.closePath(); c.fill(); }
      void isFilterActive;
      this.hits.push({ box: { x: bx - 1, y: by - 1, w: sz + 2, h: sz + 2 }, r: it.r, c: it.c, kind: 'filter' });
    }
  }

  /** Row numbers and column letters without a frame, faded in while the cells are in use. */
  frame(t: GridTheme) { const { c, v } = this; if (this.ctl.sheet.meta.gridlines && t.lines !== 'none') { c.fillStyle = t.grid; c.fillRect(v.x0 - 1, v.y0 - 1, v.cellsX - v.x0 + 1, 1); if (t.lines !== 'rows') c.fillRect(v.x0 - 1, v.y0 - 1, 1, v.cellsY - v.y0 + 1); } }
  names(t: GridTheme, cols: number[], rows: number[], show: number) {
    const { c, v } = this, s = this.ctl.sheet, { x0, y0, cellsX: X, cellsY: Y } = v, fw = v.frozenW, fh = v.frozenH;
    if (show && v.hw > 2) {
      const sel = this.ctl.sel.ranges, live = this.ctl.focused || !!this.ctl.edit; c.save(); c.globalAlpha = show; c.textAlign = 'center'; c.textBaseline = 'middle';
      const put = (text: string, x: number, y: number, on: boolean) => { c.font = `${on ? '600 ' : ''}11px ${t.font}`; c.fillStyle = on ? t.accent : t.hdrFg; c.fillText(text, x, y); };
      const part = (x: number, y: number, w: number, h: number, f: () => void) => { if (w <= 0 || h <= 0) return; c.save(); c.beginPath(); c.rect(x, y, w, h); c.clip(); f(); c.restore(); };
      const across = (l: number[]) => () => { for (const k of l) { const x = v.colX(k), w = v.colW(k), on = live && sel.some((g) => k >= g.c1 && k <= g.c2); if (on) { c.fillStyle = t.accent; c.fillRect(x - 1, y0 - 2, w, 2); } if (w > 8) put(colName(k), x + w / 2, y0 - 10, on); } };
      const down = (l: number[]) => () => { for (const k of l) { const y = v.rowY(k), h = v.rowH(k), on = live && sel.some((g) => k >= g.r1 && k <= g.r2); if (on) { c.fillStyle = t.accent; c.fillRect(x0 - 2, y - 1, 2, h); } if (h > 8) put(String(k + 1), v.gx + (v.hw - 3) / 2, y + h / 2 + 0.5, on); } };
      part(x0, 0, fw, y0, across(cols.filter((k) => k < v.freeze.c))); part(x0 + fw, 0, X - x0 - fw, y0, across(cols.filter((k) => k >= v.freeze.c)));
      part(0, y0, x0, fh, down(rows.filter((k) => k < v.freeze.r))); part(0, y0 + fh, x0, Y - y0 - fh, down(rows.filter((k) => k >= v.freeze.r))); c.restore();
    }
    this.gutters(t, cols, rows);
  }
  // ---- headers -------------------------------------------------------------------------------------------------
  headers(t: GridTheme, cols: number[], rows: number[]) {
    const { c, v } = this, s = this.ctl.sheet, z = v.zoom, W = v.width, H = v.height, { x0, y0, hw, hh } = v;
    if (!s.meta.headings) return;
    const sel = this.ctl.sel.ranges, fw = v.frozenW, fh = v.frozenH;
    c.fillStyle = t.hdrBg; c.fillRect(0, 0, W, y0); c.fillRect(0, 0, x0, H);
    c.font = `${Math.round(12 * Math.min(1.4, Math.max(0.7, z)) * 10) / 10}px ${t.font}`; c.textBaseline = 'middle'; c.textAlign = 'center';
    const fullR = sel.some((g) => g.c1 === 0 && g.c2 === 16383), fullC = sel.some((g) => g.r1 === 0 && g.r2 === 1048575);
    // table column names replace letters while scrolling inside a table
    const a = this.ctl.sel.active, tb = s.tableAt(a.r, a.c), sticky = tb && tb.header && v.rowY(tb.ref.r1) + v.rowH(tb.ref.r1) <= y0 + fh && tb.ref.r1 >= v.freeze.r && v.rowY(tb.ref.r2) > y0 + fh ? tb : null;
    const colPart = (list: number[], cx: number, cw: number) => {
      c.save(); c.beginPath(); c.rect(cx, 0, cw, y0); c.clip();
      for (const k of list) {
        const x = v.colX(k), w = v.colW(k), on = sel.some((g) => k >= g.c1 && k <= g.c2), full = fullC && sel.some((g) => k >= g.c1 && k <= g.c2 && g.r1 === 0 && g.r2 === 1048575);
        if (on) { c.fillStyle = full ? t.hdrFull : t.hdrSel; c.fillRect(x, y0 - hh, w, hh); }
        c.fillStyle = t.hdrLine; c.fillRect(x + w - 1, y0 - hh + (full ? 0 : 4 * z), 1, hh - (full ? 0 : 4 * z)); if (s.colInfo.get(k + 1)?.hidden) c.fillRect(x + w - 3, y0 - hh, 1, hh);
        c.fillStyle = full ? t.hdrFullFg : on ? t.hdrSelFg : t.hdrFg;
        const nm = sticky && k >= sticky.ref.c1 && k <= sticky.ref.c2 ? sticky.columns[k - sticky.ref.c1].name : colName(k);
        if (w > 6) c.fillText(ellipsis(c.font, nm, w - 4), x + w / 2 - 0.5, y0 - hh / 2 + 0.5);
      }
      c.restore();
    };
    const nf = cols.filter((k) => k < v.freeze.c); colPart(nf, x0, fw); colPart(cols.filter((k) => k >= v.freeze.c), x0 + fw, W - x0 - fw);
    const rowPart = (list: number[], cy: number, ch: number) => {
      c.save(); c.beginPath(); c.rect(0, cy, x0, ch); c.clip();
      for (const k of list) {
        const y = v.rowY(k), h = v.rowH(k), on = sel.some((g) => k >= g.r1 && k <= g.r2), full = fullR && sel.some((g) => k >= g.r1 && k <= g.r2 && g.c1 === 0 && g.c2 === 16383), flt = s.rowInfo.size > 0 && !!s.meta.filter && isFilterActive(s.meta.filter) && inRange({ ...s.meta.filter.ref, c1: 0, c2: 0 }, k, 0);
        if (on) { c.fillStyle = full ? t.hdrFull : t.hdrSel; c.fillRect(x0 - hw, y, hw, h); }
        c.fillStyle = t.hdrLine; c.fillRect(x0 - hw + (full ? 0 : 4 * z), y + h - 1, hw - (full ? 0 : 4 * z), 1); const nx = s.rowInfo.get(k + 1); if (nx?.hidden && !nx.filtered) c.fillRect(x0 - hw, y + h - 3, hw, 1);
        c.fillStyle = full ? t.hdrFullFg : on ? t.hdrSelFg : flt ? '#1f6feb' : t.hdrFg;
        if (h > 7) c.fillText(String(k + 1), x0 - hw / 2, y + h / 2 + 0.5);
      }
      c.restore();
    };
    rowPart(rows.filter((k) => k < v.freeze.r), y0, fh); rowPart(rows.filter((k) => k >= v.freeze.r), y0 + fh, H - y0 - fh);
    c.fillStyle = t.hdrBg; c.fillRect(0, 0, x0, y0);
    c.fillStyle = t.hdrLine; c.fillRect(0, y0 - 1, W, 1); c.fillRect(x0 - 1, 0, 1, H);
    const q = Math.min(11, hh - 8); c.beginPath(); c.moveTo(x0 - 4, y0 - 4 - q); c.lineTo(x0 - 4, y0 - 4); c.lineTo(x0 - 4 - q, y0 - 4); c.closePath(); c.fillStyle = fullC && fullR ? t.accent : t.ctl; c.fill();
    this.gutters(t, cols, rows);
  }
  /** Outline brackets and buttons beside the headers. */
  private gutters(t: GridTheme, cols: number[], rows: number[]) {
    const { c, v } = this, s = this.ctl.sheet; v.outline = [];
    const btn = (x: number, y: number, txt: string, act: (typeof v.outline)[number]['act']) => { rr(c, x + 0.5, y + 0.5, 12, 12, 2); c.fillStyle = t.bg; c.fill(); c.strokeStyle = t.ctl; c.lineWidth = 1; c.stroke(); c.fillStyle = t.fg; c.font = `10px ${t.font}`; c.textAlign = 'center'; c.textBaseline = 'middle'; c.fillText(txt, x + 6.5, y + 7); v.outline.push({ x, y, w: 13, h: 13, act }); };
    const run = (axis: 'row' | 'col', levels: number) => {
      const info = axis === 'row' ? s.rowInfo : s.colInfo, list = axis === 'row' ? rows : cols, below = axis === 'row' ? s.meta.summaryBelow !== false : s.meta.summaryRight !== false;
      const pos = (i: number) => (axis === 'row' ? [v.rowY(i), v.rowH(i)] : [v.colX(i), v.colW(i)]), lim = axis === 'row' ? v.y0 : v.x0;
      c.save(); c.beginPath(); if (axis === 'row') c.rect(0, v.y0, v.gx, v.height); else c.rect(v.x0, 0, v.width, v.gy); c.clip();
      for (const i of list) {
        const lv = info.get(i)?.level ?? 0, [a, n] = pos(i); if (a + n < lim) continue;
        for (let k = 1; k <= lv; k++) { c.fillStyle = t.muted; const o = (k - 1) * 14 + 8; if (axis === 'row') c.fillRect(o, a, 1.5, n); else c.fillRect(a, o, n, 1.5); }
        const side = below ? i - 1 : i + 1, sl = info.get(side)?.level ?? 0;
        if (sl > lv) for (let k = lv + 1; k <= sl; k++) {
          let hid = true; for (let j = side, d = below ? -1 : 1; (info.get(j)?.level ?? 0) >= k; j += d) if (!info.get(j)?.hidden) { hid = false; break; }
          const o = (k - 1) * 14 + 2, m = a + n / 2 - 6; btn(axis === 'row' ? o : m, axis === 'row' ? m : o, hid ? '+' : '–', { axis, i: side, level: k, collapse: !hid });
        }
      }
      c.restore();
      for (let k = 1; k <= levels + 1; k++) btn(axis === 'row' ? (k - 1) * 14 + 2 : v.gx + 4, axis === 'row' ? v.gy + 4 : (k - 1) * 14 + 2, String(k), { axis, i: -1, level: k, collapse: false });
    };
    if (v.gx) run('row', v.levelsR); if (v.gy) run('col', v.levelsC);
  }
}
const FIELD_PAINTED = new Set(['checkbox', 'rating', 'progress', 'singleSelect', 'multiSelect', 'user', 'link', 'attachment', 'url', 'email', 'phone', 'button', 'barcode']);
const richWidth = (runs: { text: string; style?: any }[], st: Style, z: number) => runs.reduce((a, r) => a + measure(fontOf({ ...st, ...r.style }, z), r.text), 0);
export type { Sheet };
