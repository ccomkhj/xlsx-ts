import { cellRange, colName, inRange, intersects, MAX_COLS, MAX_ROWS, normRange, sameRange, type Axis, type Range } from '../../core/address.js';
import * as E from '../../core/edit.js';
import { cellFormat, fieldAt } from '../../core/display.js';
import type { FillMode } from '../../core/fill.js';
import { isDateFormat } from '../../core/numfmt.js';
import { validationAt } from '../../core/validation.js';
import type { Pos } from '../controller.js';
import type { Box } from './fields.js';
import type { CellHit } from './paint.js';
import type { GridView } from './view.js';

type Hit = { t: 'corner' | 'none' } | { t: 'col' | 'row'; i: number } | { t: 'resizeCol' | 'resizeRow'; i: number } | { t: 'cell'; r: number; c: number; hit?: CellHit } | { t: 'fill' } | { t: 'move' } | { t: 'list' } | { t: 'tableCorner'; id: string }
  | { t: 'outline'; k: number } | { t: 'touch'; end: 0 | 1 };
interface Drag { t: 'sel' | 'col' | 'row' | 'resize' | 'fill' | 'move' | 'point' | 'pan' | 'table' | 'touchSel'; axis?: Axis; i?: number; start: Pos; x: number; y: number; size?: number; ctrl?: boolean; add?: boolean; right?: boolean; ins?: { r: number; c: number; dir: 'down' | 'right' }; src?: Range; dst?: Range | null; moved?: boolean; id?: string; vx?: number; vy?: number; lt?: number; sx?: number; sy?: number; end?: 0 | 1 }
const inBox = (b: Box, x: number, y: number) => x >= b.x && x < b.x + b.w && y >= b.y && y < b.y + b.h;
const isMac = typeof navigator !== 'undefined' && /Mac|iP(hone|ad)/.test(navigator.platform);
export const mod = (e: { ctrlKey: boolean; metaKey: boolean }) => (isMac ? e.metaKey : e.ctrlKey);

/** Mouse, touch and wheel input for the grid. */
export class Pointer {
  touch = false;
  hover: { r: number; c: number; x: number; y: number } | null = null;
  onHover: ((h: { r: number; c: number } | null) => void) | null = null;
  private drag: Drag | null = null; private last = { t: 0, x: 0, y: 0, n: 0, v: 0 }; private auto = 0; private at = { x: 0, y: 0 }; private hold = 0; private inertia = 0; private off: (() => void)[] = [];
  private el: HTMLElement; /** The right button started on an edge or handle of the selection. */ private right = false;

  constructor(private v: GridView) {
    const el = (this.el = v.dom.base); // the overlay lets events through
    const on = (t: EventTarget, n: string, f: (e: any) => void, o?: AddEventListenerOptions) => { t.addEventListener(n, f, o); this.off.push(() => t.removeEventListener(n, f, o)); };
    on(el, 'pointerdown', (e: PointerEvent) => this.down(e)); on(el, 'pointermove', (e: PointerEvent) => this.move(e)); on(el, 'pointerup', (e: PointerEvent) => this.up(e)); on(el, 'pointercancel', (e: PointerEvent) => this.up(e, true));
    on(el, 'pointerleave', () => { if (!this.drag) this.setHover(null); }); on(el, 'contextmenu', (e: MouseEvent) => this.context(e)); on(v.dom.root, 'wheel', (e: WheelEvent) => this.wheel(e), { passive: false });
    on(el, 'mousedown', (e: MouseEvent) => e.preventDefault());
    this.scrollbar(v.dom.vbar, 'row'); this.scrollbar(v.dom.hbar, 'col');
    on(el, 'dragover', (e: DragEvent) => this.dragOver(e)); on(el, 'dragleave', () => { v.dropCell = null; v.invalidate(); }); on(el, 'drop', (e: DragEvent) => this.drop(e));
  }
  dispose() { for (const f of this.off) f(); cancelAnimationFrame(this.auto); cancelAnimationFrame(this.inertia); clearTimeout(this.hold); }
  private pos(e: { clientX: number; clientY: number }) { const b = this.el.getBoundingClientRect(), k = b.width ? this.v.width / b.width : 1; return { x: (e.clientX - b.left) * k, y: (e.clientY - b.top) * k }; }
  private listen(n: string, f: (e: any) => void, el: HTMLElement) { el.addEventListener(n, f); this.off.push(() => el.removeEventListener(n, f)); }

  // ---- affordances -----------------------------------------------------------------------------------------------
  /** Fill handle rectangle for a single-range selection. */
  handle(): Box | null {
    const v = this.v, g = v.ctl.range; if (v.ctl.sel.ranges.length !== 1 || v.ctl.readOnly) return null;
    if (E.isFullRows(g) && E.isFullCols(g)) return null;
    if (E.isFullCols(g)) return { x: v.colX(g.c2) + v.colW(g.c2) - 4, y: v.y0, w: 6, h: 6 };
    if (E.isFullRows(g)) return { x: v.x0, y: v.rowY(g.r2) + v.rowH(g.r2) - 4, w: 6, h: 6 };
    return { x: v.colX(g.c2) + v.colW(g.c2) - 4, y: v.rowY(g.r2) + v.rowH(g.r2) - 4, w: 6, h: 6 };
  }
  touchHandles(): { x: number; y: number }[] { const v = this.v, g = v.ctl.range; if (E.isFullCols(g) || E.isFullRows(g)) return []; const b = v.box(g); return [{ x: b.x, y: b.y }, { x: b.x + b.w, y: b.y + b.h }]; }
  /** Drop-down button beside the active cell when it has a list. */
  listButton(): Box | null {
    const v = this.v, c = v.ctl, { r, c: k } = c.sel.active; if (c.readOnly || c.drawing) return null;
    const f = fieldAt(v.sheet, r, k), dv = f ? null : validationAt(v.sheet, r, k);
    if (dv ? dv.type === 'list' && dv.dropdown !== false : f && /^(singleSelect|multiSelect|user|link|date|datetime)$/.test(f.type ?? '')) {
      const b = v.box(v.sheet.mergeAt(r, k) ?? cellRange(r, k)), h = Math.min(20 * v.zoom, b.h + 1);
      return f ? { x: b.x + b.w - 19 * v.zoom, y: b.y + (b.h - Math.min(18 * v.zoom, b.h - 2)) / 2, w: 17 * v.zoom, h: Math.min(18 * v.zoom, b.h - 2) } : { x: b.x + b.w, y: b.y + b.h - h, w: 17 * v.zoom, h };
    }
    return null;
  }

  hitTest(x: number, y: number, touch = false): Hit {
    const v = this.v, s = v.sheet, { x0, y0 } = v;
    if (x < 0 || y < 0 || x > v.width || y > v.height) return { t: 'none' };
    for (let k = 0; k < v.outline.length; k++) if (inBox(v.outline[k], x, y)) return { t: 'outline', k };
    if (x < v.gx || y < v.gy) return { t: 'none' };
    const tol = touch ? 10 : 4;
    if (y < y0 && x < x0) return { t: 'corner' };
    if (y < y0) {
      const c = v.colAt(x), cx = v.colX(c), w = v.colW(c);
      if (x > cx + w - tol) { // a hidden run after this column is unhidden by dragging its edge
        return { t: 'resizeCol', i: x > cx + w - 1 && s.colInfo.get(c + 1)?.hidden ? s.colGeom.step(c, 1) - 1 : c };
      }
      if (x < cx + tol && c > 0) { const p = c - 1; return { t: 'resizeCol', i: s.colGeom.size(p) ? p : p }; }
      return { t: 'col', i: c };
    }
    if (x < x0) {
      const r = v.rowAt(y), ry = v.rowY(r), h = v.rowH(r);
      if (y > ry + h - Math.min(tol, h / 3)) return { t: 'resizeRow', i: r };
      if (y < ry + Math.min(tol, h / 4) && r > 0) return { t: 'resizeRow', i: r - 1 };
      return { t: 'row', i: r };
    }
    const ctl = v.ctl; if (v.end && (x > v.cellsX + 6 || y > v.cellsY + 6)) return { t: 'none' };
    if (touch && ctl.edit === null) { const hs = this.touchHandles(); for (let i = 0; i < hs.length; i++) if (Math.hypot(hs[i].x - x, hs[i].y - y) < 18) return { t: 'touch', end: i as 0 | 1 }; }
    if (!ctl.edit && !ctl.drawing) {
      const h = this.handle(); if (h && !touch && inBox({ x: h.x - 2, y: h.y - 2, w: h.w + 5, h: h.h + 5 }, x, y)) return { t: 'fill' };
      const lb = this.listButton(); if (lb && inBox(lb, x, y)) return { t: 'list' };
    }
    const p = v.cellAt(x, y);
    if (!ctl.readOnly && !touch) for (const t of s.meta.tables) if (t.ref.r2 === p.r && t.ref.c2 === p.c) { const b = v.box(cellRange(p.r, p.c)); if (x > b.x + b.w - 7 && y > b.y + b.h - 7) return { t: 'tableCorner', id: t.id }; }
    if (!ctl.edit && !ctl.drawing && !ctl.readOnly && !touch && ctl.sel.ranges.length === 1) {
      const g = ctl.range, b = v.box(g), near = 3, px = Math.abs(x - b.x + 0.5) <= near || Math.abs(x - b.x - b.w + 1) <= near, py = Math.abs(y - b.y + 0.5) <= near || Math.abs(y - b.y - b.h + 1) <= near;
      const spanX = x >= b.x - near && x <= b.x + b.w + near, spanY = y >= b.y - near && y <= b.y + b.h + near;
      if ((px && spanY) || (py && spanX)) return { t: 'move' };
    }
    const m = s.mergeAt(p.r, p.c), r = m?.r1 ?? p.r, c = m?.c1 ?? p.c;
    for (let i = v.hits.length - 1; i >= 0; i--) { const h = v.hits[i]; if (h.r === r && h.c === c && inBox(h.box, x, y)) return { t: 'cell', r, c, hit: h }; }
    return { t: 'cell', r, c };
  }

  // ---- press -----------------------------------------------------------------------------------------------------
  private down(e: PointerEvent) {
    const v = this.v, ctl = v.ctl, { x, y } = this.pos(e); this.touch = e.pointerType === 'touch'; cancelAnimationFrame(this.inertia);
    if (e.button === 1) { e.preventDefault(); return; }
    if (e.button === 2) {
      const h = this.hitTest(x, y); if (ctl.edit || ctl.readOnly || (h.t !== 'fill' && h.t !== 'move')) return;
      ctl.closeMenu(); this.at = { x, y }; try { this.el.setPointerCapture(e.pointerId); } catch { /* synthetic events */ }
      this.press(h, x, y, e, false, v.cellAt(x, y)); if (this.drag) { this.right = this.drag.right = true; } return;
    }
    ctl.closeMenu();
    const now = performance.now(), near = Math.hypot(x - this.last.x, y - this.last.y) < (this.touch ? 20 : 5); this.last = { t: now, x, y, n: near && now - this.last.t < 450 && this.last.v === this.v.ctl.wb.version ? this.last.n + 1 : 1, v: this.v.ctl.wb.version };
    const h = this.hitTest(x, y, this.touch), add = mod(e), start = v.cellAt(x, y);
    this.at = { x, y }; try { this.el.setPointerCapture(e.pointerId); } catch { /* synthetic events */ }
    if (this.touch && h.t !== 'touch' && h.t !== 'resizeCol' && h.t !== 'resizeRow') { this.drag = { t: 'pan', start, x, y, sx: v.scrollX, sy: v.scrollY, vx: 0, vy: 0, lt: now }; clearTimeout(this.hold); this.hold = window.setTimeout(() => { const d = this.drag; if (d?.t === 'pan' && !d.moved) { this.drag = null; this.menuAt(x, y, e.clientX, e.clientY); } }, 550); return; }
    this.press(h, x, y, e, add, start);
  }
  private press(h: Hit, x: number, y: number, e: { shiftKey: boolean; altKey: boolean; ctrlKey: boolean; metaKey: boolean; detail?: number }, add: boolean, start: Pos) {
    const v = this.v, ctl = v.ctl, s = v.sheet, dbl = this.last.n === 2, far = e.shiftKey || ctl.extend === 'extend';
    const point = ctl.canPoint(true) && !(ctl.edit!.sheet === s && !ctl.edit!.point && h.t === 'cell' && h.r === ctl.edit!.r && h.c === ctl.edit!.c);
    if (point && (h.t === 'cell' || h.t === 'col' || h.t === 'row')) {
      if (!v.ctl.root?.contains((v.ctl.root.getRootNode() as Document | ShadowRoot).activeElement)) ctl.focus(); // back from another part of the page
      const p = h.t === 'cell' ? { r: h.r, c: h.c } : h.t === 'col' ? { r: -1, c: h.i } : { r: h.i, c: -1 }, prev = ctl.edit!.point;
      if (e.shiftKey && prev) { ctl.pointAt(prev.anchor, p); this.drag = { t: 'point', start: prev.anchor, x, y }; } else { ctl.pointAt(p, p, add && !!prev); this.drag = { t: 'point', start: p, x, y }; }
      return;
    }
    if (ctl.dialog?.pick) { // range picker field in an open dialog
      if (h.t === 'cell' || h.t === 'col' || h.t === 'row') { const g = h.t === 'cell' ? E.expandToMerges(s, cellRange(h.r, h.c)) : h.t === 'col' ? { r1: 0, r2: MAX_ROWS - 1, c1: h.i, c2: h.i } : { r1: h.i, r2: h.i, c1: 0, c2: MAX_COLS - 1 }; this.pickStart = { g, start: h.t === 'cell' ? start : { r: h.t === 'col' ? -1 : h.i, c: h.t === 'row' ? -1 : h.i } }; ctl.dialog.pick(g, false); this.drag = { t: 'sel', start: this.pickStart.start, x, y, id: 'pick' }; }
      return;
    }
    if (ctl.edit) {
      if (h.t === 'cell' && h.r === ctl.edit.r && h.c === ctl.edit.c && ctl.edit.sheet === s) { ctl.focus(); return; }
      if (!ctl.commit()) return;
    }
    if (ctl.drawing) { ctl.drawing = null; ctl.notify(); }
    ctl.focus();
    const full = (i: number, axis: Axis): Range => (axis === 'col' ? { r1: 0, r2: MAX_ROWS - 1, c1: i, c2: i } : { r1: i, r2: i, c1: 0, c2: MAX_COLS - 1 });
    switch (h.t) {
      case 'none': return;
      case 'corner': ctl.selectRange({ r1: 0, c1: 0, r2: MAX_ROWS - 1, c2: MAX_COLS - 1 }, v.cellAt(v.x0 + v.frozenW + 1, v.y0 + v.frozenH + 1)); return;
      case 'outline': { const { axis, i, level, collapse } = v.outline[h.k].act; ctl.run(() => (i < 0 ? E.showOutlineLevel(s, axis, level) : E.toggleGroup(s, axis, i, collapse))); return; }
      case 'col': case 'row': {
        const axis: Axis = h.t, on = ctl.sel.ranges.some((g) => (axis === 'col' ? E.isFullCols(g) && h.i >= g.c1 && h.i <= g.c2 : E.isFullRows(g) && h.i >= g.r1 && h.i <= g.r2));
        void on; v.dragging = true;
        if (far) { if (axis === 'col') { ctl.selectRange(normRange(0, ctl.sel.anchor.c, MAX_ROWS - 1, h.i), { r: 0, c: ctl.sel.anchor.c }); } else ctl.selectRange(normRange(ctl.sel.anchor.r, 0, h.i, MAX_COLS - 1), { r: ctl.sel.anchor.r, c: 0 }); }
        else { const vis = axis === 'col' ? { r: v.rowAt(v.y0 + 1), c: h.i } : { r: h.i, c: v.colAt(v.x0 + 1) }; ctl.selectRange(full(h.i, axis), vis, add); }
        this.drag = { t: axis, axis, start: axis === 'col' ? { r: 0, c: ctl.sel.anchor.c } : { r: ctl.sel.anchor.r, c: 0 }, x, y, add }; v.dragging = true; return;
      }
      case 'resizeCol': case 'resizeRow': {
        const axis: Axis = h.t === 'resizeCol' ? 'col' : 'row';
        if (!ctl.allowed(axis === 'col' ? 'formatCols' : 'formatRows')) return;
        if (dbl) { this.autofit(axis, h.i); return; }
        const g = axis === 'col' ? s.colGeom : s.rowGeom; this.drag = { t: 'resize', axis, i: h.i, start, x, y, size: g.size(h.i) }; v.resizeLine = { axis, at: axis === 'col' ? v.colX(h.i) + v.colW(h.i) : v.rowY(h.i) + v.rowH(h.i) }; v.invalidate(); return;
      }
      case 'fill': if (dbl) { this.fillDown(); return; } this.drag = { t: 'fill', start, x, y, src: ctl.range, dst: null }; return;
      case 'move': if (dbl) { const g = ctl.range, b = v.box(g), dir = y < b.y + 4 ? [-1, 0] : y > b.y + b.h - 4 ? [1, 0] : x < b.x + 4 ? [0, -1] : [0, 1]; ctl.moveEdge(dir[0], dir[1], e.shiftKey); return; } this.drag = { t: 'move', start: { r: Math.max(ctl.range.r1, Math.min(ctl.range.r2, start.r)), c: Math.max(ctl.range.c1, Math.min(ctl.range.c2, start.c)) }, x, y, src: E.clipToUsed(s, ctl.range), ctrl: add }; return;
      case 'tableCorner': { const t = s.meta.tables.find((k) => k.id === h.id)!; this.drag = { t: 'table', start, x, y, id: h.id, src: t.ref }; return; }
      case 'list': ctl.exec('openList'); return;
      case 'touch': { const g = ctl.range; ctl.selectRange(g, h.end ? { r: g.r1, c: g.c1 } : { r: g.r2, c: g.c2 }); this.drag = { t: 'sel', start: ctl.sel.anchor, x, y }; v.dragging = true; return; }
      case 'cell': {
        const hit = h.hit;
        if (hit && !far && this.clickHit(hit, h, add, dbl)) return;
        if (dbl && !far && !add && inRange(s.mergeAt(h.r, h.c) ?? cellRange(h.r, h.c), ctl.sel.active.r, ctl.sel.active.c)) { if (!ctl.painter) ctl.exec('openCell', { x: x, y }); return; }
        const link = s.cell(h.r, h.c)?.x?.link; if (link && add) { ctl.selectCell(h.r, h.c, false); ctl.exec('followLink', { url: link.url }); return; }
        v.dragging = true; // the format painter waits for the end of the drag
        if (far) ctl.extendTo(h.r, h.c, false);
        else if (add || ctl.extend === 'add') {
          const i = ctl.sel.ranges.findIndex((g) => sameRange(g, cellRange(h.r, h.c)));
          if (i >= 0 && ctl.sel.ranges.length > 1) { const rs = ctl.sel.ranges.filter((_, k) => k !== i); v.dragging = false; ctl.selectRanges(rs); return; } // Ctrl+click again deselects
          ctl.selectRange(cellRange(h.r, h.c), { r: h.r, c: h.c }, true);
        } else ctl.selectCell(h.r, h.c, false);
        this.drag = { t: 'sel', start: { r: h.r, c: h.c }, x, y }; v.dragging = true;
      }
    }
  }
  private pickStart: { g: Range; start: Pos } | null = null;
  /** Click on a control inside a cell. Returns true when handled. */
  private clickHit(h: CellHit, p: { r: number; c: number }, add: boolean, dbl: boolean): boolean {
    const v = this.v, ctl = v.ctl, wasActive = ctl.sel.active.r === p.r && ctl.sel.active.c === p.c && ctl.single;
    if (h.kind === 'filter') { ctl.selectCell(p.r, p.c, false); ctl.openMenu({ type: 'filter', ...this.client(h.box.x + h.box.w, h.box.y + h.box.h), r: p.r, c: p.c, right: true }); return true; }
    if (h.kind === 'field' && h.hit.kind === 'image') { ctl.selectCell(p.r, p.c, false); ctl.showImages(h.hit.value!); return true; }
    if (ctl.readOnly && !(h.kind === 'field' && /^(file|link|record|button)$/.test(h.hit.kind))) return false;
    if (h.kind === 'check' || (h.kind === 'field' && h.hit.kind === 'check')) { ctl.selectCell(p.r, p.c, false); if (!dbl || true) ctl.exec('toggleCheck', p); return true; }
    if (h.kind !== 'field') return false;
    switch (h.hit.kind) {
      case 'rating': if (!wasActive) return false; ctl.exec('setRating', { ...p, n: h.hit.index }); return true;
      case 'file': if (!wasActive && !dbl) { ctl.selectCell(p.r, p.c, false); return true; } ctl.viewer = { files: v.sheet.cell(p.r, p.c)?.x?.files ?? [], index: h.hit.index }; ctl.notify(); return true;
      case 'addFile': ctl.exec('attach', p); return true;
      case 'button': ctl.selectCell(p.r, p.c, false); ctl.exec('pressButton', p); return true;
      case 'link': if (!wasActive && !add) return false; ctl.exec('followLink', { url: h.hit.value }); return true;
      case 'record': if (!wasActive) return false; ctl.exec('openLinked', { ...p, name: h.hit.value, index: h.hit.index }); return true;
    }
    return false;
  }
  client(x: number, y: number) { const b = this.el.getBoundingClientRect(), k = b.width ? b.width / this.v.width : 1; return { x: b.left + x * k, y: b.top + y * k }; }

  autofit(axis: Axis, i: number) {
    const v = this.v, ctl = v.ctl, s = v.sheet, full = ctl.sel.ranges.filter((g) => (axis === 'col' ? E.isFullCols(g) : E.isFullRows(g))), on = full.some((g) => (axis === 'col' ? i >= g.c1 && i <= g.c2 : i >= g.r1 && i <= g.r2));
    const spans = on ? E.spansOf(full.map((g) => E.clipToUsed(s, g)), axis) : [[i, i] as [number, number]];
    ctl.together(() => { const s = ctl.sheet; ctl.run(() => s.wb.transact('AutoFit', () => { for (const [a, b] of spans) if (axis === 'row') v.autoRowHeight(s, a, b, true); else for (let k = a; k <= b; k++) E.setSize(s, 'col', [[k, k]], v.neededWidth(s, k)); })); });
  }
  /** Double-click on the fill handle: fill down as far as the neighbouring column goes. */
  private fillDown() {
    const { ctl, sheet: s } = this.v, g = ctl.range; if (g.r2 >= MAX_ROWS - 1) return;
    const under = s.value(g.r2 + 1, g.c1) !== null; let to = under ? ctl.edge({ r: g.r2 + 1, c: g.c1 }, 1, 0).r : s.currentRegion(g.r1, g.c1).r2; // blanks in the neighbouring column don't end the data
    if (!under) for (let c = g.c1; c <= g.c2; c++) { const n = ctl.edge({ r: g.r2 + 1, c }, 1, 0).r; if (n <= to && s.value(n, c) !== null) to = n - 1; }
    if (to > g.r2 && to < MAX_ROWS - 1) ctl.fillTo({ ...g, r2: to });
  }

  // ---- drag ------------------------------------------------------------------------------------------------------
  private move(e: PointerEvent) {
    const { x, y } = this.pos(e), v = this.v; this.at = { x, y };
    const d = this.drag;
    if (!d) { this.hoverAt(x, y, e); return; }
    if (d.t === 'pan') {
      if (!d.moved && Math.hypot(x - d.x, y - d.y) < 8) return;
      if (!d.moved) { d.moved = true; clearTimeout(this.hold); }
      const now = performance.now(), dt = Math.max(1, now - d.lt!), z = v.zoom, ox = v.scrollX, oy = v.scrollY; v.scrollTo(d.sx! - (x - d.x) / v.zx, d.sy! - (y - d.y) / z);
      d.vx = 0.7 * ((v.scrollX - ox) / dt) + 0.3 * d.vx!; d.vy = 0.7 * ((v.scrollY - oy) / dt) + 0.3 * d.vy!; d.lt = now; return;
    }
    if (!d.moved && Math.hypot(x - d.x, y - d.y) < 3) return;
    d.moved = true; d.ctrl = mod(e) || (isMac && e.altKey); this.track(e.shiftKey); this.autoscroll();
  }
  private track(shift = this.drag?.t === 'move' && !!this.drag.add) {
    const d = this.drag!, v = this.v, ctl = v.ctl, s = v.sheet, z = v.zoom, { x, y } = this.at;
    const grow = !!v.end && (d.t === 'fill' || d.t === 'move'), e = v.end && grow ? v.extent() : null, cx = Math.max(v.x0, e && e.w <= e.vw + 0.5 ? x : Math.min(v.x1 - 2, x)), cy = Math.max(v.y0, e && e.h <= e.vh + 0.5 ? y : Math.min(v.y1 - 2, y)), p = v.cellAt(cx, cy, grow);
    switch (d.t) {
      case 'sel': if (d.id === 'pick') { const st = d.start; const g = st.r < 0 ? normRange(0, st.c, MAX_ROWS - 1, p.c) : st.c < 0 ? normRange(st.r, 0, p.r, MAX_COLS - 1) : E.expandToMerges(s, normRange(st.r, st.c, p.r, p.c)); ctl.dialog?.pick?.(g, false); return; } { const f = ctl.focusCell; if (f.r !== p.r || f.c !== p.c) ctl.extendTo(p.r, p.c, false); } return;
      case 'col': ctl.extendTo(-1, p.c, false); return; case 'row': ctl.extendTo(p.r, -1, false); return;
      case 'point': ctl.pointAt(d.start, d.start.r < 0 ? { r: -1, c: p.c } : d.start.c < 0 ? { r: p.r, c: -1 } : p); return;
      case 'resize': { const n = Math.max(0, d.axis === 'col' ? d.size! + (x - d.x) / v.zx : d.size! + (y - d.y) / z), g = d.axis === 'col' ? v.colX(d.i!) : v.rowY(d.i!); d.vx = Math.round(Math.min(d.axis === 'col' ? 1790 : 546, n)); v.resizeLine = { axis: d.axis!, at: g + d.vx * (d.axis === 'col' ? v.zx : z) }; v.invalidate(); this.tip(d.axis === 'col' ? `Width: ${d.vx} px` : `Height: ${d.vx} px`); return; }
      case 'fill': {
        const g = d.src!; if (inRange(g, p.r, p.c)) { d.dst = shrink(g, p, d.start); v.fillPreview = d.dst ?? null; v.invalidate(); return; }
        const dr = p.r > g.r2 ? p.r - g.r2 : p.r < g.r1 ? p.r - g.r1 : 0, dc = p.c > g.c2 ? p.c - g.c2 : p.c < g.c1 ? p.c - g.c1 : 0, b = v.box(g);
        const py = dr > 0 ? y - b.y - b.h : dr < 0 ? b.y - y : 0, px = dc > 0 ? x - b.x - b.w : dc < 0 ? b.x - x : 0, vert = !E.isFullCols(g) && (E.isFullRows(g) || (dr !== 0 && (dc === 0 || py >= px)));
        d.dst = vert ? { ...g, r1: Math.min(g.r1, p.r), r2: Math.max(g.r2, p.r) } : { ...g, c1: Math.min(g.c1, p.c), c2: Math.max(g.c2, p.c) }; v.fillPreview = d.dst; v.invalidate(); return;
      }
      case 'move': {
        const g = d.src!, r = E.isFullCols(ctl.range) ? 0 : Math.max(0, Math.min(MAX_ROWS - 1 - (g.r2 - g.r1), g.r1 + p.r - d.start.r)), c = E.isFullRows(ctl.range) ? 0 : Math.max(0, Math.min(MAX_COLS - 1 - (g.c2 - g.c1), g.c1 + p.c - d.start.c)); d.add = shift;
        d.dst = { r1: r, c1: c, r2: r + g.r2 - g.r1, c2: c + g.c2 - g.c1 }; const whole = E.isFullCols(ctl.range) ? { r1: 0, r2: MAX_ROWS - 1 } : E.isFullRows(ctl.range) ? { c1: 0, c2: MAX_COLS - 1 } : {};
        d.ins = undefined;
        if (shift) { // Shift inserts between cells
          const q = v.box(cellRange(p.r, p.c)), fx = (cx - q.x) / Math.max(1, q.w), fy = (cy - q.y) / Math.max(1, q.h), fc = E.isFullCols(ctl.range), fr = E.isFullRows(ctl.range), dir = fc || (!fr && Math.min(fx, 1 - fx) * q.w < Math.min(fy, 1 - fy) * q.h) ? 'right' : 'down';
          d.ins = dir === 'down' ? { r: p.r + (fy > 0.5 ? 1 : 0), c, dir } : { r, c: p.c + (fx > 0.5 ? 1 : 0), dir };
          const at = { r1: d.ins.r, c1: d.ins.c, r2: d.ins.r + g.r2 - g.r1, c2: d.ins.c + g.c2 - g.c1 }; v.movePreview = { g: { ...at, ...whole }, insert: dir }; this.tip(`Insert at ${colName(d.ins.c)}${d.ins.r + 1}`); v.invalidate(); return;
        }
        v.movePreview = { g: { ...d.dst, ...whole } }; this.tip(`${d.ctrl ? 'Copy to ' : ''}${colName(c)}${r + 1}`); v.invalidate(); return;
      }
      case 'table': { const g = d.src!; d.dst = { ...g, r2: Math.max(g.r1 + 1, p.r), c2: Math.max(g.c1, p.c) }; v.fillPreview = d.dst; v.invalidate(); }
    }
  }
  /** Keep scrolling while a drag is held beyond the edge. */
  private autoscroll() {
    if (this.auto) return;
    const go = () => {
      this.auto = 0; const d = this.drag, v = this.v; if (!d || d.t === 'resize' || d.t === 'pan') return;
      const { x, y } = this.at, left = v.x0 + (d.start.c >= v.freeze.c ? v.frozenW : 0), top = v.y0 + (d.start.r >= v.freeze.r ? v.frozenH : 0), sp = (o: number) => Math.sign(o) * Math.min(60, 4 + Math.abs(o) * 0.45);
      const dx = d.t === 'row' ? 0 : x < left ? sp(x - left) : x > v.x1 - 16 && !(v.end && v.extent().w <= v.extent().vw + 0.5) ? sp(x - v.x1 + 16) : 0, dy = d.t === 'col' ? 0 : y < top ? sp(y - top) : y > v.y1 - 16 && !(v.end && v.extent().h <= v.extent().vh + 0.5) ? sp(y - v.y1 + 16) : 0;
      if (!dx && !dy) return; const ox = v.scrollX, oy = v.scrollY; v.scrollBy(dx, dy); if (ox !== v.scrollX || oy !== v.scrollY) this.track(); this.auto = requestAnimationFrame(go);
    };
    this.auto = requestAnimationFrame(go);
  }
  private up(e: PointerEvent, cancel = false) {
    const d = this.drag, v = this.v, ctl = v.ctl, s = v.sheet; this.drag = null; v.dragging = false; cancelAnimationFrame(this.auto); this.auto = 0; clearTimeout(this.hold); this.tip(null);
    v.fillPreview = v.movePreview = v.resizeLine = null; v.invalidate(); if (!d) return;
    if (d.t === 'pan') {
      if (d.moved) { let { vx = 0, vy = 0 } = d, t = performance.now(); if (t - d.lt! > 60) return; const run = () => { const n = performance.now(), dt = n - t; t = n; v.scrollBy(vx * dt, vy * dt); const k = Math.exp(-dt / 320); vx *= k; vy *= k; if (Math.hypot(vx, vy) > 0.03) this.inertia = requestAnimationFrame(run); }; run(); return; }
      if (!cancel) this.press(this.hitTest(d.x, d.y), d.x, d.y, e, false, d.start); if (this.drag && ctl.painter) ctl.applyPainter(); this.drag = null; v.dragging = false; return;
    }
    if (d.right) setTimeout(() => { this.right = false; }, 60);
    if (cancel) { ctl.notify(); return; }
    if (d.right) { if (!d.moved) this.menuAt(d.x, d.y, e.clientX, e.clientY); else this.dropMenu(d, e.clientX, e.clientY); return; }
    switch (d.t) {
      case 'sel': if (d.id === 'pick') { if (this.pickStart) ctl.dialog?.pick?.(null, true); this.pickStart = null; return; } if (ctl.painter) ctl.applyPainter(); break;
      case 'col': case 'row': if (ctl.painter) ctl.applyPainter(); break;
      case 'resize': if (d.vx !== undefined && d.moved) {
        const axis = d.axis!, full = ctl.sel.ranges.filter((g) => (axis === 'col' ? E.isFullCols(g) : E.isFullRows(g))), on = full.some((g) => (axis === 'col' ? d.i! >= g.c1 && d.i! <= g.c2 : d.i! >= g.r1 && d.i! <= g.r2));
        ctl.together(() => { const s = ctl.sheet; ctl.run(() => { E.setSize(s, axis, on ? E.spansOf(full, axis) : [[d.i!, d.i!]], d.vx); if (axis === 'col' && s.rowCount < 5000) v.autoRowHeight(s, 0, s.rowCount - 1); }); });
      } break;
      case 'fill': if (d.dst) { const g = d.src!, q = d.dst; if (contained(g, q) && !sameRange(g, q)) { // dragged inwards: clear what was left out
        const cut = q.r2 < g.r2 ? { ...g, r1: q.r2 + 1 } : { ...g, c1: q.c2 + 1 }; if (ctl.guard([cut])) ctl.run(() => { ctl.onGroup('Clear', (t) => E.clearContents(t, [cut])); ctl.selectRange(q); }); } else if (!sameRange(g, q)) ctl.fillTo(q, d.ctrl ? (this.plainNumbers(g, q) ? 'series' : 'copy') : 'auto'); } break;
      case 'move': if (d.ins && d.moved) ctl.exec('insertMoved', { src: ctl.range, at: d.ins, dir: d.ins.dir, copy: d.ctrl }); else if (d.dst && d.moved && !sameRange(d.dst, d.src!)) {
        const src = d.src!, dst = d.dst, cols = E.isFullCols(ctl.range), rows = E.isFullRows(ctl.range); if (!ctl.guard([src, dst]) || (!d.ctrl && !ctl.oneSheet())) break;
        const hit = !d.ctrl && nonEmpty(v, dst, src), go = () => ctl.together(() => ctl.run(() => { if (d.ctrl) ctl.exec('copyTo', { src, dst }); else E.moveRange(s, src, s, dst.r1, dst.c1); ctl.selectRange(cols ? { ...dst, r1: 0, r2: MAX_ROWS - 1 } : rows ? { ...dst, c1: 0, c2: MAX_COLS - 1 } : dst); }));
        if (hit) ctl.openDialog('confirm', { title: 'Replace existing data?', text: "There's already data here. Do you want to replace it?", ok: 'Replace', onOk: go }); else go();
      } break;
      case 'table': if (d.dst && d.moved) ctl.exec('resizeTable', { id: d.id, ref: d.dst }); break;
    }
    ctl.notify();
  }

  /** Ctrl swaps copying and counting up: single numbers count, everything that would form a series is copied. */
  private plainNumbers(g: Range, q: Range) { const s = this.v.sheet, one = q.r1 !== g.r1 || q.r2 !== g.r2 ? g.r1 === g.r2 : g.c1 === g.c2; if (!one) return false; let ok = true; s.each(g, (x, r, c) => { if (typeof x.v !== 'number' || x.f || isDateFormat(cellFormat(s, r, c))) ok = false; }); return ok; }
  /** What a drag with the right button offers when it ends. */
  private dropMenu(d: Drag, x: number, y: number) {
    const ctl = this.v.ctl, g = d.src!, q = d.dst; ctl.notify(); if (!q || sameRange(g, q)) return; const open = (items: unknown[]) => ctl.openMenu({ type: 'custom', x, y, items });
    if (d.t === 'fill') {
      if (contained(g, q)) return; const f = (label: string, mode: FillMode) => ({ label, run: () => ctl.fillTo(q, mode) });
      open([f('Copy cells', 'copy'), f('Fill series', 'series'), f('Fill formatting only', 'formats'), f('Fill without formatting', 'values'), '-', f('Fill days', 'days'), f('Fill weekdays', 'weekdays'), f('Fill months', 'months'), f('Fill years', 'years'), '-', f('Growth trend', 'growth')]); return;
    }
    const src = ctl.range, put = (label: string, o: object) => ({ label, run: () => ctl.exec('dropCells', { src, dst: q, ...o }) }), ins = (label: string, dir: string, copy: boolean) => ({ label, run: () => ctl.exec('insertMoved', { src, at: { r: q.r1, c: q.c1 }, dir, copy }) });
    open([put('Move here', { move: true }), put('Copy here', {}), put('Copy here as values only', { mode: 'values' }), put('Copy here as formats only', { mode: 'formats' }), put('Link here', { mode: 'link' }), '-', ins('Shift down and copy', 'down', true), ins('Shift right and copy', 'right', true), ins('Shift down and move', 'down', false), ins('Shift right and move', 'right', false)]);
  }

  // ---- hover, wheel, menus ---------------------------------------------------------------------------------------
  private tipEl: HTMLElement | null = null;
  private tip(text: string | null) {
    if (!text) { this.tipEl?.remove(); this.tipEl = null; return; }
    if (!this.tipEl) { this.tipEl = document.createElement('div'); this.tipEl.className = 'xts-dragtip'; this.v.dom.root.appendChild(this.tipEl); }
    this.tipEl.textContent = text; this.tipEl.style.transform = `translate(${Math.min(this.at.x + 14, this.v.width - 110)}px, ${Math.max(2, this.at.y - 26)}px)`;
  }
  private hoverAt(x: number, y: number, e: PointerEvent) {
    if (e.pointerType === 'touch') return; const h = this.hitTest(x, y), ctl = this.v.ctl; let cur = 'cell';
    switch (h.t) {
      case 'col': cur = 'default'; break; case 'row': cur = 'default'; break; case 'resizeCol': cur = 'col-resize'; break; case 'resizeRow': cur = 'row-resize'; break;
      case 'fill': cur = 'crosshair'; break; case 'move': cur = 'move'; break; case 'list': case 'outline': cur = 'pointer'; break; case 'tableCorner': cur = 'nwse-resize'; break; case 'corner': case 'none': cur = 'default'; break;
      case 'cell': if (h.hit && (h.hit.kind !== 'field' || h.hit.hit.kind !== 'rating' || !ctl.readOnly)) cur = 'pointer'; else if (mod(e) && this.v.sheet.cell(h.r, h.c)?.x?.link) cur = 'pointer'; else if (ctl.painter) cur = 'copy';
    }
    if (this.el.style.cursor !== cur) this.el.style.cursor = cur;
    this.setHover(h.t === 'cell' ? { r: h.r, c: h.c, x, y } : null);
  }
  private setHover(h: Pointer['hover']) { const o = this.hover; this.hover = h; if (o?.r !== h?.r || o?.c !== h?.c) this.onHover?.(h); }
  private wheel(e: WheelEvent) {
    const v = this.v; if ((e.target as HTMLElement).closest?.('[data-own-scroll]')) return;
    if (v.end) { // the page goes on scrolling where the cells have nothing more to show
      if (e.ctrlKey || e.metaKey) return; const n = e.deltaMode === 1 ? 20 : e.deltaMode === 2 ? v.height : 1, a = v.extent(), side = e.shiftKey && !e.deltaX, dx = ((side ? e.deltaY : e.deltaX) * n) / v.zx, dy = side ? 0 : (e.deltaY * n) / v.zoom, can = (p: number, q: number, max: number) => (q < 0 ? p > 0.5 : q > 0 && p < max - 0.5);
      if (Math.abs(dx) > Math.abs(dy) ? !can(v.scrollX, dx, a.w - a.vw) : !can(v.scrollY, dy, a.h - a.vh)) return; e.preventDefault(); if (v.ctl.menu) v.ctl.closeMenu(); v.scrollBy(dx, dy); if (this.drag && this.drag.t !== 'resize') this.track(); return;
    }
    e.preventDefault();
    if (e.ctrlKey || e.metaKey) { const p = this.pos(e); v.setZoom(v.zoom * (Math.abs(e.deltaY) < 40 ? Math.exp(-e.deltaY / 100) : e.deltaY < 0 ? 1.1 : 1 / 1.1), p); return; }
    const k = e.deltaMode === 1 ? 20 : e.deltaMode === 2 ? v.height : 1, z = v.zoom; let dx = (e.deltaX * k) / z, dy = (e.deltaY * k) / z; if (e.shiftKey && !dx) { dx = dy; dy = 0; }
    if (this.v.ctl.menu) this.v.ctl.closeMenu(); v.scrollBy(dx, dy); if (this.drag && this.drag.t !== 'resize') this.track();
  }
  private context(e: MouseEvent) { e.preventDefault(); if (this.touch || this.right) return; const { x, y } = this.pos(e); this.menuAt(x, y, e.clientX, e.clientY); }
  private menuAt(x: number, y: number, cx: number, cy: number) {
    const v = this.v, ctl = v.ctl, h = this.hitTest(x, y); if (ctl.edit && !ctl.commit()) return; ctl.focus();
    const at = v.cellAt(x, y);
    if (h.t === 'col' || h.t === 'resizeCol') { const i = h.i; if (!ctl.sel.ranges.some((g) => E.isFullCols(g) && i >= g.c1 && i <= g.c2)) ctl.selectRange({ r1: 0, r2: MAX_ROWS - 1, c1: i, c2: i }, { r: v.rowAt(v.y0 + 1), c: i }); ctl.openMenu({ type: 'col', x: cx, y: cy }); return; }
    if (h.t === 'row' || h.t === 'resizeRow') { const i = h.i; if (!ctl.sel.ranges.some((g) => E.isFullRows(g) && i >= g.r1 && i <= g.r2)) ctl.selectRange({ c1: 0, c2: MAX_COLS - 1, r1: i, r2: i }, { r: i, c: v.colAt(v.x0 + 1) }); ctl.openMenu({ type: 'row', x: cx, y: cy }); return; }
    if (h.t === 'corner') { ctl.selectRange({ r1: 0, c1: 0, r2: MAX_ROWS - 1, c2: MAX_COLS - 1 }); ctl.openMenu({ type: 'cell', x: cx, y: cy }); return; }
    if (h.t === 'none' || h.t === 'outline') return;
    if (!ctl.isSelected(at.r, at.c)) ctl.selectCell(at.r, at.c, false);
    ctl.openMenu({ type: 'cell', x: cx, y: cy, r: at.r, c: at.c });
  }
  private scrollbar(el: HTMLElement, axis: Axis) {
    const th = el.firstElementChild as HTMLElement; let d: { p: number; s: number } | null = null;
    const size = () => { const v = this.v, e = v.extent(), vert = axis === 'row', len = vert ? el.clientHeight : el.clientWidth, tl = vert ? th.offsetHeight : th.offsetWidth; return { room: Math.max(1, len - tl), range: vert ? e.h - e.vh : e.w - e.vw, page: vert ? e.vh : e.vw }; }; let k = 1;
    this.listen('pointerdown', (e: PointerEvent) => {
      e.preventDefault(); const v = this.v, p = axis === 'row' ? e.clientY : e.clientX, sc = axis === 'row' ? v.scrollY : v.scrollX, q = size();
      if (e.target === th) { d = { p, s: sc }; k = q.range / q.room; el.setPointerCapture(e.pointerId); el.dataset.drag = '1'; } else { const b = th.getBoundingClientRect(), dir = p < (axis === 'row' ? b.top : b.left) ? -1 : 1; v.scrollBy(axis === 'col' ? dir * q.page * 0.9 : 0, axis === 'row' ? dir * q.page * 0.9 : 0); }
    }, el);
    this.listen('pointermove', (e: PointerEvent) => { if (!d) return; const n = d.s + ((axis === 'row' ? e.clientY : e.clientX) - d.p) * k; this.v.scrollTo(axis === 'col' ? n : this.v.scrollX, axis === 'row' ? n : this.v.scrollY); }, el);
    const end = () => { d = null; delete el.dataset.drag; this.v.invalidate(); }; this.listen('pointerup', end, el); this.listen('pointercancel', end, el);
  }

  // ---- files dropped from the desktop ----------------------------------------------------------------------------
  private dragOver(e: DragEvent) { if (!e.dataTransfer?.types.includes('Files') || this.v.ctl.readOnly) return; e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; const { x, y } = this.pos(e); if (x < this.v.x0 || y < this.v.y0) return; const p = this.v.cellAt(x, y), o = this.v.dropCell; if (o?.r !== p.r || o?.c !== p.c) { this.v.dropCell = p; this.v.invalidate(); } }
  private drop(e: DragEvent) { const fs = [...(e.dataTransfer?.files ?? [])]; const p = this.v.dropCell; this.v.dropCell = null; this.v.invalidate(); if (!fs.length || !p) return; e.preventDefault(); const c = this.v.ctl; c.selectCell(p.r, p.c, false); c.exec('dropFiles', { files: fs, ...p }); }
}
const contained = (a: Range, b: Range) => b.r1 >= a.r1 && b.r2 <= a.r2 && b.c1 >= a.c1 && b.c2 <= a.c2;
function shrink(g: Range, p: Pos, _s: Pos): Range | null { if (g.r1 === g.r2 && g.c1 === g.c2) return null; if (p.r === g.r2 && p.c === g.c2) return null; return p.r < g.r2 && (g.r2 - p.r) * 3 >= g.c2 - p.c ? { ...g, r2: p.r } : p.c < g.c2 ? { ...g, c2: p.c } : null; }
function nonEmpty(v: GridView, dst: Range, src: Range): boolean { let hit = false; v.sheet.each(dst, (x, r, c) => { if (!hit && (x.v !== null || x.f) && !inRange(src, r, c)) hit = true; }); void intersects; return hit; }
