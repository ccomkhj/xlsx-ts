import { canvas2d } from './canvas2d.js';
import { cellRange, intersects, MAX_COLS, MAX_ROWS, type Range } from '../../core/address.js';
import { display } from '../../core/display.js';
import type { Axis } from '../../core/address.js';
import type { Sheet } from '../../core/sheet.js';
import type { Controller, Pos } from '../controller.js';
import { ImageCache, type Box } from './fields.js';
import { parseHtmlTable } from './htmlPaste.js';
import { lookAt } from './looks.js';
import { paintOverlay } from './overlay.js';
import { Painter, type CellHit } from './paint.js';
import { Pointer } from './pointer.js';
import { fontOf, lineHeight, measure, useBase, wrapLines } from './text.js';
import { gridTheme, type GridTheme } from './theme.js';

export interface ViewDom { root: HTMLElement; base: HTMLCanvasElement; over: HTMLCanvasElement; editor: HTMLElement | null; vbar: HTMLElement; hbar: HTMLElement; panes: (HTMLElement | null)[]; /** Buttons that add a row and a column. */ adds?: { row: HTMLElement | null; col: HTMLElement | null } }
export interface OutlineButton extends Box { act: { axis: Axis; i: number; level: number; collapse: boolean } }

/** Scrolling, geometry and painting of the visible sheet. Imperative on purpose: React never re-renders on scroll. */
export class GridView {
  width = 0; height = 0;
  /** Scroll offset past the frozen panes, in unzoomed pixels. */
  scrollX = 0; scrollY = 0;
  dragging = false;
  theme: GridTheme = gridTheme(false, '#117a55');
  outline: OutlineButton[] = [];
  hits: CellHit[] = [];
  /** Outline depth and gutter sizes. */
  levelsR = 0; levelsC = 0; gx = 0; gy = 0; hw = 0; hh = 0;
  /** In-progress drags drawn by the overlay. */
  fillPreview: Range | null = null; movePreview: { g: Range; insert?: 'down' | 'right' } | null = null; resizeLine: { axis: Axis; at: number } | null = null; dropCell: Pos | null = null;
  onLayout: (() => void) | null = null;
  readonly images = new ImageCache(() => this.invalidate());
  readonly pointer: Pointer;
  private dpr = 1; private raf = 0; readonly painter: Painter; private antTimer = 0; private ro: ResizeObserver; private font: (() => void) | null = null; private dead = false;
  private bc: CanvasRenderingContext2D; private oc: CanvasRenderingContext2D;

  constructor(readonly ctl: Controller, readonly dom: ViewDom) {
    this.bc = canvas2d(dom.base, { alpha: false }); this.oc = canvas2d(dom.over);
    this.painter = new Painter(this, this.bc, ctl, this.images);
    this.pointer = new Pointer(this);
    this.ro = new ResizeObserver(() => { if (this.measure()) this.flush(); }); this.ro.observe(dom.root);
    // out of the flow even while the style sheet is missing, or the canvas would push its container to grow for ever
    dom.root.style.position = 'relative'; dom.root.style.overflow = 'hidden'; for (const c of [dom.base, dom.over]) { c.style.position = 'absolute'; c.style.top = c.style.left = '0'; }
    this.measure(); ctl.view = this;
    this.antTimer = window.setInterval(() => { if (this.ctl.ants && document.visibilityState === 'visible') this.paintOver(); }, 90);
    this.font = () => this.invalidate(); document.fonts?.addEventListener?.('loadingdone', this.font);
    this.invalidate();
  }
  dispose() { this.dead = true; cancelAnimationFrame(this.raf); clearInterval(this.antTimer); this.ro.disconnect(); this.pointer.dispose(); if (this.font) document.fonts?.removeEventListener?.('loadingdone', this.font); if (this.ctl.view === this) this.ctl.view = null; }

  get sheet(): Sheet { return this.ctl.sheet; }
  get zoom() { return this.sheet.meta.zoom || 1; }
  // ---- only the cells, inside another page: the grid ends where the content ends, and its columns fill the width
  /** Last row and column shown, or null for an endless sheet. */
  end: Pos | null = null;
  /** Columns are drawn this much wider, so that they fill the width. The document keeps its widths. */
  private stretch = 1; /** Rooms kept free for the add buttons. */ rr = 0; rb = 0; /** How far the row and column names are faded in. */ private shown = 0; near = false;
  /** Horizontal scale. */
  get zx() { return this.zoom * this.stretch; }
  private fitCells() {
    const c = this.ctl; if (!c.cells) { if (this.end) { this.end = null; this.stretch = 1; this.rr = this.rb = 0; } return; }
    const s = this.sheet, e = c.cellsEnd(), f = this.fillPreview, m = this.movePreview?.g, z = this.zoom; this.end = { r: Math.min(MAX_ROWS - 1, Math.max(e.r, f?.r2 ?? 0, m?.r2 ?? 0)), c: Math.min(MAX_COLS - 1, Math.max(e.c, f?.c2 ?? 0, m?.c2 ?? 0)) };
    const w = s.colGeom.offset(this.end.c + 1) * z; this.rr = this.hw > 2 || (!c.readOnly && c.canAddColumns) ? 26 : 1; this.rb = (c.readOnly ? 1 : 26) + (w > this.width - this.x0 - this.rr + 0.5 ? 12 : 0) /* a scrollbar below the add button */; const room = this.width - this.x0 - this.rr; this.stretch = w > 0 && w < room ? room / w : 1;
    const main = this.dom.root.parentElement; if (!main) return; let h = s.rowGeom.offset(this.end.r + 1); for (const d of s.meta.drawings) h = Math.max(h, s.rowGeom.offset(d.anchor.r) + d.anchor.dy + d.anchor.h + 8);
    const px = Math.ceil(Math.min(h * z, 1e6) + this.y0 + this.rb) + 'px'; if (main.style.getPropertyValue('--xh') !== px) { main.style.setProperty('--xh', px); this.measure(); }
  }
  /** Right and bottom edge of the part that scrolls. */
  get x1() { return this.width - this.rr; }
  get y1() { return this.height - this.rb; }
  /** Right and bottom edge of the cells. */
  get cellsX() { return this.end ? Math.min(this.x1, this.colX(this.end.c) + this.colW(this.end.c)) : this.width; }
  get cellsY() { return this.end ? Math.min(this.y1, this.rowY(this.end.r) + this.rowH(this.end.r)) : this.height; }
  /** Row and column names come and go with the pointer and the focus. */
  private fade(): number {
    if (!this.end) return 1; const to = this.near || this.ctl.focused || !!this.ctl.menu ? 1 : 0; if (Math.abs(to - this.shown) < 0.04 || matchMedia('(prefers-reduced-motion: reduce)').matches) this.shown = to; else { this.shown += (to - this.shown) * 0.34; this.invalidate(); } return this.shown;
  }
  get x0() { return this.gx + this.hw; }
  get y0() { return this.gy + this.hh; }
  /** Frozen rows and columns, or none while they would leave no room to scroll. */
  get freeze(): { r: number; c: number } { return this.fzOf === this.sheet.meta.freeze ? this.fz : this.fitFreeze(); }
  private fz = { r: 0, c: 0 }; private fzOf: unknown = null;
  private fitFreeze() { const s = this.sheet, f = s.meta.freeze, z = this.zoom; this.fzOf = f; this.fz = { r: f.r && this.height > 120 && s.rowGeom.offset(f.r) * z > this.y1 - (this.ctl.cells ? 0 : 70) ? 0 : f.r, c: f.c && this.width > 160 && s.colGeom.offset(f.c) * z > this.x1 - 100 ? 0 : f.c }; return this.fz; }
  get frozenW() { return this.sheet.colGeom.offset(this.freeze.c) * this.zx; }
  get frozenH() { return this.sheet.rowGeom.offset(this.freeze.r) * this.zoom; }

  private measure(): boolean {
    const w = Math.floor(this.dom.root.clientWidth), h = Math.floor(this.dom.root.clientHeight), d = window.devicePixelRatio || 1;
    if (w === this.width && h === this.height && d === this.dpr) return false;
    this.width = w; this.height = h; this.dpr = d;
    for (const c of [this.dom.base, this.dom.over]) { c.width = Math.round(w * d); c.height = Math.round(h * d); c.style.width = w + 'px'; c.style.height = h + 'px'; }
    return true;
  }
  private headers() {
    const s = this.sheet, z = this.zoom; let lr = 0, lc = 0;
    for (const d of s.rowInfo.values()) if (d.level && d.level > lr) lr = d.level;
    for (const d of s.colInfo.values()) if (d.level && d.level > lc) lc = d.level;
    this.fitFreeze(); this.levelsR = lr; this.levelsC = lc; this.gx = lr ? (lr + 1) * 14 + 4 : 0; this.gy = lc ? (lc + 1) * 14 + 4 : 0;
    if (!s.meta.headings || (this.ctl.cells && this.ctl.options.headings === false)) { this.hw = this.hh = this.ctl.cells ? 1 : 0; return; }
    if (this.ctl.cells) { this.hh = 20; this.hw = Math.round(12 + Math.max(2, String(this.ctl.cellsEnd().r + 1).length) * 7); return; }
    this.hh = Math.round(22 * Math.min(1.6, Math.max(0.7, z)));
    const last = s.rowGeom.indexAt(s.rowGeom.offset(this.freeze.r) + this.scrollY + this.height / z) + 1, digits = Math.max(2, String(last).length);
    this.hw = Math.round((14 + digits * 7.6) * Math.min(1.5, Math.max(0.75, z)));
  }

  // ---- geometry (canvas pixels) ----------------------------------------------------------------------------------
  colX(c: number): number { const g = this.sheet.colGeom, f = this.freeze.c; return this.x0 + Math.round((g.offset(c) - (c >= f ? this.scrollX : 0)) * this.zx); }
  rowY(r: number): number { const g = this.sheet.rowGeom, f = this.freeze.r; return this.y0 + Math.round((g.offset(r) - (r >= f ? this.scrollY : 0)) * this.zoom); }
  colW(c: number): number { const g = this.sheet.colGeom, f = c >= this.freeze.c ? this.scrollX : 0, z = this.zx, o = g.offset(c); return Math.round((o + g.size(c) - f) * z) - Math.round((o - f) * z); }
  rowH(r: number): number { const g = this.sheet.rowGeom, f = r >= this.freeze.r ? this.scrollY : 0, z = this.zoom, o = g.offset(r); return Math.round((o + g.size(r) - f) * z) - Math.round((o - f) * z); }
  /** Rectangle of a range. When it spans a freeze boundary the scrolled part follows the scroll. */
  box(g: Range): Box {
    const x = this.colX(g.c1), y = this.rowY(g.r1), x2 = this.colX(g.c2) + this.colW(g.c2), y2 = this.rowY(g.r2) + this.rowH(g.r2);
    return { x, y, w: Math.max(0, x2 - x), h: Math.max(0, y2 - y) };
  }
  colAt(x: number, open = false): number { const s = this.sheet, z = this.zx, f = this.freeze.c, px = x - this.x0, c = s.colGeom.indexAt(px < this.frozenW && f ? Math.max(0, px / z) : px / z + this.scrollX); return this.end && !open ? Math.min(this.end.c, c) : c; }
  rowAt(y: number, open = false): number { const s = this.sheet, z = this.zoom, f = this.freeze.r, py = y - this.y0, r = s.rowGeom.indexAt(py < this.frozenH && f ? Math.max(0, py / z) : py / z + this.scrollY); return this.end && !open ? Math.min(this.end.r, r) : r; }
  /** `open`: also past the last cell shown, for drags that make the content grow. */
  cellAt(x: number, y: number, open = false): Pos { return { r: this.rowAt(y, open), c: this.colAt(x, open) }; }
  visibleCols(): number[] { return this.visible('col'); }
  visibleRows(): number[] { return this.visible('row'); }
  private visible(axis: Axis): number[] {
    const s = this.sheet, g = axis === 'row' ? s.rowGeom : s.colGeom, f = axis === 'row' ? this.freeze.r : this.freeze.c, z = axis === 'row' ? this.zoom : this.zx, scroll = axis === 'row' ? this.scrollY : this.scrollX;
    const room = (axis === 'row' ? this.y1 - this.y0 : this.x1 - this.x0) / z, out: number[] = [], fsz = g.offset(f), n = this.end ? (axis === 'row' ? this.end.r : this.end.c) + 1 : g.count;
    for (let i = 0; i < f && g.offset(i) < room; i++) if (g.size(i)) out.push(i);
    if (fsz >= room) return out;
    const end = fsz + scroll + (room - fsz); let i = Math.max(f, g.indexAt(fsz + scroll)), o = g.offset(i);
    for (; i < n && o < end; i++) { const k = g.size(i); if (k) out.push(i); o += k; if (!k) { const j = g.step(i, 1); if (j === i) break; i = j - 1; o = g.offset(j); } }
    return out;
  }
  /** Extents for scrollbars: the used area plus some room, growing as you scroll. */
  extent(): { w: number; h: number; vw: number; vh: number } {
    const s = this.sheet, z = this.zoom, zx = this.zx, fw = this.frozenW, fh = this.frozenH, vw = Math.max(1, this.x1 - this.x0 - fw) / zx, vh = Math.max(1, this.y1 - this.y0 - fh) / z;
    if (this.end) return { w: s.colGeom.offset(this.end.c + 1) - fw / zx, h: s.rowGeom.offset(this.end.r + 1) - fh / z, vw, vh };
    const cw = s.colGeom.offset(Math.min(MAX_COLS, s.colCount + 1)) - fw / z, ch = s.rowGeom.offset(Math.min(MAX_ROWS, s.rowCount + 1)) - fh / z;
    let dw = 0, dh = 0; for (const d of s.meta.drawings) { dw = Math.max(dw, s.colGeom.offset(d.anchor.c) + d.anchor.dx + d.anchor.w + 40); dh = Math.max(dh, s.rowGeom.offset(d.anchor.r) + d.anchor.dy + d.anchor.h + 40); }
    return { w: Math.min(s.colGeom.total - fw / z, Math.max(cw, dw, this.scrollX, 0) + vw), h: Math.min(s.rowGeom.total - fh / z, Math.max(ch, dh, this.scrollY, 0) + vh), vw, vh };
  }

  // ---- scrolling -------------------------------------------------------------------------------------------------
  scrollTo(x: number, y: number) {
    if (this.end) { const e = this.extent(), nx = Math.max(0, Math.min(e.w - e.vw, x)), ny = Math.max(0, Math.min(e.h - e.vh, y)); if (nx !== this.scrollX || ny !== this.scrollY) { this.scrollX = nx; this.scrollY = ny; this.invalidate(); } return; }
    const s = this.sheet, z = this.zoom, maxX = s.colGeom.total - this.frozenW / z - Math.max(40, this.width - this.x0 - this.frozenW) / z, maxY = s.rowGeom.total - this.frozenH / z - Math.max(40, this.height - this.y0 - this.frozenH) / z;
    const nx = Math.max(0, Math.min(maxX, x)), ny = Math.max(0, Math.min(maxY, y));
    if (nx === this.scrollX && ny === this.scrollY) return;
    this.scrollX = nx; this.scrollY = ny; this.invalidate();
  }
  scrollBy(dx: number, dy: number) { this.scrollTo(this.scrollX + dx, this.scrollY + dy); }
  scrollIntoView(r: number, c: number, align: 'near' | 'center' = 'near') {
    const s = this.sheet, z = this.zoom, f = this.freeze; let x = this.scrollX, y = this.scrollY; this.headers(); this.fitCells(); const zx = this.zx, slack = this.end ? 0 : 14;
    const m = s.mergeAt(r, c), g = m ?? cellRange(r, c);
    if (c >= f.c) { const o = s.colGeom.offset(g.c1) - s.colGeom.offset(f.c), w = s.colGeom.offset(g.c2 + 1) - s.colGeom.offset(g.c1), room = (this.x1 - this.x0 - this.frozenW - slack) / zx; if (align === 'center' && (o < x || o + w > x + room)) x = o - room / 2; else if (o < x || w > room) x = o; else if (o + w > x + room) x = o + w - room; }
    if (r >= f.r) { const o = s.rowGeom.offset(g.r1) - s.rowGeom.offset(f.r), h = s.rowGeom.offset(g.r2 + 1) - s.rowGeom.offset(g.r1), room = (this.y1 - this.y0 - this.frozenH - slack) / z; if (align === 'center' && (o < y || o + h > y + room)) y = o - room / 2; else if (o < y || h > room) y = o; else if (o + h > y + room) y = o + h - room; }
    this.scrollTo(x, y);
  }
  /** Rows (or columns) moved by Page Down. */
  page(axis: Axis): number { const l = axis === 'row' ? this.visibleRows().filter((r) => r >= this.freeze.r) : this.visibleCols().filter((c) => c >= this.freeze.c); return Math.max(1, l.length - 2); }
  setZoom(z: number, at?: { x: number; y: number }) {
    z = Math.max(0.1, Math.min(4, Math.round(z * 100) / 100)); const s = this.sheet, o = this.zoom; if (z === o) return;
    const px = at ? at.x - this.x0 - this.frozenW : 0, py = at ? at.y - this.y0 - this.frozenH : 0;
    s.meta = { ...s.meta, zoom: z };
    this.scrollTo(this.scrollX + px / o - px / z, this.scrollY + py / o - py / z); this.ctl.notify();
  }

  // ---- painting --------------------------------------------------------------------------------------------------
  invalidate() { if (!this.raf && !this.dead) this.raf = requestAnimationFrame(() => { this.raf = 0; this.paint(); }); }
  /** Paint now, e.g. in the same frame as a resize. */
  flush() { cancelAnimationFrame(this.raf); this.raf = 0; this.paint(); }
  private paint() {
    if (this.dead || !this.width || (!this.height && !this.ctl.cells)) return;
    useBase(this.theme); this.measure(); this.headers(); this.fitCells(); if (!this.height) return; if (this.end) this.scrollTo(this.scrollX, this.scrollY);
    const s = this.sheet, c = this.bc, t = this.theme, { x0, y0, frozenW: fw, frozenH: fh, x1: W, y1: H } = this;
    c.setTransform(this.dpr, 0, 0, this.dpr, 0, 0); c.fillStyle = this.end ? t.bg : t.out ? t.out : t.dark ? '#141618' : '#eef0f1'; c.fillRect(0, 0, this.width, this.height);
    const cols = this.visibleCols(), rows = this.visibleRows(), f = this.freeze, fc = cols.filter((k) => k < f.c), sc = cols.filter((k) => k >= f.c), fr = rows.filter((k) => k < f.r), sr = rows.filter((k) => k >= f.r);
    const p = this.painter; p.hits = []; if (this.end) p.frame(t);
    p.pane({ rows: sr, cols: sc, x: x0 + fw, y: y0 + fh, w: W - x0 - fw, h: H - y0 - fh, fr: false, fc: false }, t);
    if (fr.length) p.pane({ rows: fr, cols: sc, x: x0 + fw, y: y0, w: W - x0 - fw, h: fh, fr: true, fc: false }, t);
    if (fc.length) p.pane({ rows: sr, cols: fc, x: x0, y: y0 + fh, w: fw, h: H - y0 - fh, fr: false, fc: true }, t);
    if (fr.length && fc.length) p.pane({ rows: fr, cols: fc, x: x0, y: y0, w: fw, h: fh, fr: true, fc: true }, t);
    this.hits = p.hits;
    if (this.end) p.names(t, cols, rows, this.fade()); else p.headers(t, cols, rows);
    c.fillStyle = t.freeze; if (f.r) c.fillRect(x0, y0 + fh - 1, this.cellsX - x0, 1); if (f.c) c.fillRect(x0 + fw - 1, y0, 1, this.cellsY - y0);
    this.paintOver(); this.layoutDom(); this.onLayout?.();
  }
  paintOver() { const c = this.oc; c.setTransform(this.dpr, 0, 0, this.dpr, 0, 0); c.clearRect(0, 0, this.width, this.height); paintOverlay(c, this, this.ctl, this.theme); }
  /** Move scrollbars and drawing panes. Index of a pane: bit 0 = frozen columns, bit 1 = frozen rows. */
  private layoutDom() {
    const { x0, y0, frozenW: fw, frozenH: fh, x1: W, y1: H, zoom: z, zx } = this, e = this.extent(), edge = this.end ? 0 : 12;
    if (this.end) { const { row, col } = this.dom.adds ?? {}, cy = this.cellsY; if (row) row.style.cssText = `left:${x0}px;top:${cy}px;width:${Math.max(0, this.cellsX - x0)}px`; if (col) col.style.cssText = `left:${this.cellsX}px;top:${y0}px;height:${Math.max(0, cy - y0)}px`; this.dom.root.style.touchAction = e.h > e.vh + 0.5 ? 'none' : e.w > e.vw + 0.5 ? 'pan-y' : 'pan-x pan-y'; }
    const bar = (el: HTMLElement, vert: boolean, from: number, len: number, total: number, view: number, scroll: number) => {
      const th = el.firstElementChild as HTMLElement, size = Math.max(28, (len * view) / total), room = len - size, p = total > view ? (room * scroll) / (total - view) : 0, hide = total <= view + 0.5;
      el.style.display = len < 40 || (hide && this.end) ? 'none' : ''; th.style.visibility = hide ? 'hidden' : '';
      if (vert) { el.style.top = from + 'px'; el.style.height = len + 'px'; th.style.height = size + 'px'; th.style.transform = `translateY(${p}px)`; } else { el.style.left = from + 'px'; el.style.width = len + 'px'; th.style.width = size + 'px'; th.style.transform = `translateX(${p}px)`; }
    };
    bar(this.dom.vbar, true, y0 + fh, H - y0 - fh - edge, e.h, e.vh, this.scrollY); bar(this.dom.hbar, false, x0 + fw, W - x0 - fw - edge, e.w, e.vw, this.scrollX);
    this.dom.panes.forEach((el, i) => {
      if (!el) return; const fx = !!(i & 1), fy = !!(i & 2), st = el.style;
      st.left = (fx ? x0 : x0 + fw) + 'px'; st.top = (fy ? y0 : y0 + fh) + 'px'; st.width = Math.max(0, fx ? fw : W - x0 - fw) + 'px'; st.height = Math.max(0, fy ? fh : H - y0 - fh) + 'px';
      (el.firstElementChild as HTMLElement).style.transform = `translate(${fx ? 0 : -(fw + this.scrollX * zx)}px, ${fy ? 0 : -(fh + this.scrollY * z)}px)`;
    });
  }

  // ---- measuring -------------------------------------------------------------------------------------------------
  /** Height a row needs for its content, or undefined for the default height. */
  neededHeight(s: Sheet, r: number): number | undefined {
    const row = s.rows[r]; let need = s.meta.defaultRowHeight; if (!row) return undefined; useBase(this.theme); const air = this.theme.cells ? 12 : 2, side = this.theme.cells ? this.theme.cells.pad * 2 + 1 : 7;
    for (let c = 0; c < row.length; c++) {
      const x = row[c]; if (!x || x.v === null || x.v === '') continue;
      const st = s.style(r, c); if (!st.wrap && !st.size && !st.rotate && !x.x?.rich && !st.font) continue;
      if (s.mergeAt(r, c)) { need = Math.max(need, Math.ceil(lineHeight(st, 1)) + air); continue; }
      const font = fontOf(st, 1), lh = lineHeight(st, 1), text = x.x?.rich && !x.f ? x.x.rich.map((k) => k.text).join('') : display(s, r, c).text; let h = lh;
      if (st.rotate) { const w = measure(font, text), a = (Math.abs(st.rotate) * Math.PI) / 180; h = st.rotate === 255 ? text.length * lh : Math.sin(a) * w + Math.cos(a) * lh; }
      else if (st.wrap) h = lh * wrapLines(font, text, Math.max(4, s.colGeom.size(c) - side - (st.indent ?? 0) * 9)).length;
      if (x.x?.rich) for (const k of x.x.rich) h = Math.max(h, lineHeight({ size: k.style?.size ?? st.size }, 1));
      need = Math.max(need, Math.ceil(h) + air);
    }
    return need > s.meta.defaultRowHeight ? Math.min(need, 546) : undefined;
  }
  autoRowHeight(s: Sheet, r1: number, r2: number, force = false) {
    const todo: [number, number | undefined][] = [];
    for (let r = r1; r <= Math.min(r2, Math.max(s.rowCount - 1, r1)); r++) { const d = s.rowInfo.get(r); if (d?.fixed && !force) continue; const h = this.neededHeight(s, r); if (h !== d?.size || (force && d?.fixed)) todo.push([r, h]); }
    if (todo.length) s.wb.amend(() => { for (const [r, h] of todo) s.wb.putDim(s, 'row', r, { size: h, fixed: undefined }); });
  }
  /** Numbers and dates typed into a column that never got a width of its own widen it instead of showing ####. */
  widenFor(s: Sheet, r: number, c: number) {
    const d = s.colInfo.get(c); if (typeof s.value(r, c) !== 'number' || (d?.size !== undefined && !d.fit) || s.mergeAt(r, c) || s.style(r, c).wrap || s.style(r, c).shrink) return;
    const w = this.neededWidth(s, c, r, r); if (w && w > s.colGeom.size(c)) s.wb.amend(() => s.wb.putDim(s, 'col', c, { size: w, fit: true }));
  }
  /** The same for a new number format on a selection. */
  widenRange(s: Sheet, g: { r1: number; c1: number; r2: number; c2: number }) {
    const todo: [number, number][] = [];
    for (let c = g.c1; c <= Math.min(g.c2, g.c1 + 200); c++) { const d = s.colInfo.get(c); if (d?.size !== undefined && !d.fit) continue; const w = this.neededWidth(s, c, g.r1, Math.min(g.r2, g.r1 + 5000), true); if (w && w > s.colGeom.size(c)) todo.push([c, w]); }
    if (todo.length) s.wb.amend(() => { for (const [c, w] of todo) s.wb.putDim(s, 'col', c, { size: w, fit: true }); });
  }
  /** Width needed by a column's visible content. */
  neededWidth(s: Sheet, c: number, r1 = 0, r2 = s.rowCount - 1, numbers = false): number | undefined {
    useBase(this.theme); let w = 0; const extra = this.theme.cells ? this.theme.cells.pad * 2 + 3 : 9, cf = this.ctl.cf(s), wide = new Map<string, number>(); let n = 0;
    for (let r = r1; r <= Math.min(r2, s.rowCount - 1); r++) {
      const x = s.rows[r]?.[c]; if (!x || x.v === null || s.isRowHidden(r) || (numbers && typeof x.v !== 'number')) continue;
      const m = s.mergeAt(r, c); if (m && m.c1 !== m.c2) continue;
      const files = x.x?.files; if (files) { w = Math.max(w, files.length * s.rowGeom.size(r) * 1.1 + 8); continue; }
      const text = display(s, r, c).text; if (!text) continue;
      const k = `${x.s}|${text.length}`; if (++n > 5000 && (wide.get(k) ?? -1) >= 0) continue;
      const look = lookAt(s, cf, r, c, this.theme), font = fontOf(look.st, 1), t = look.st.wrap ? text.split('\n') : [text.replace(/\n/g, ' ')], ty = look.field?.type;
      const chips = ty === 'multiSelect' || ty === 'link' || ty === 'user' ? text.split(',').length * 20 + 4 : ty === 'singleSelect' ? 16 : 0;
      const q = Math.max(...t.map((l) => measure(font, l))) + extra + (look.st.indent ?? 0) * 9 + chips + (this.painter.hasFilter(r, c) ? 20 : 0) + (look.cf?.icon ? 17 : 0);
      wide.set(k, q); if (q > w) w = q;
    }
    return w ? Math.min(Math.ceil(w), 1790) : undefined;
  }
  parseHtmlTable(html: string) { return parseHtmlTable(html, this.sheet.wb); }
  /** True when any part of a range is on screen. */
  isVisible(g: Range) { const r = this.visibleRows(), c = this.visibleCols(); return r.length > 0 && c.length > 0 && intersects(g, { r1: r[0], r2: r[r.length - 1], c1: c[0], c2: c[c.length - 1] }); }
}
