import { intersect, MAX_COLS, MAX_ROWS, type Range } from '../../core/address.js';
import { rangeOfRef, refsIn } from '../refs.js';
import type { Controller } from '../controller.js';
import type { Box } from './fields.js';
import { REF_COLORS, type GridTheme } from './theme.js';
import type { GridView } from './view.js';

/** Selection, handles and other transient marks. Drawn once per pane so frozen parts clip correctly. */
export function paintOverlay(c: CanvasRenderingContext2D, v: GridView, ctl: Controller, t: GridTheme) {
  const { x0, y0, frozenW: fw, frozenH: fh, x1: W, y1: H } = v, f = v.freeze;
  const panes: { x: number; y: number; w: number; h: number; g: Range }[] = [
    { x: x0 + fw, y: y0 + fh, w: W - x0 - fw, h: H - y0 - fh, g: { r1: f.r, c1: f.c, r2: MAX_ROWS - 1, c2: MAX_COLS - 1 } },
  ];
  if (f.r) panes.push({ x: x0 + fw, y: y0, w: W - x0 - fw, h: fh, g: { r1: 0, c1: f.c, r2: f.r - 1, c2: MAX_COLS - 1 } });
  if (f.c) panes.push({ x: x0, y: y0 + fh, w: fw, h: H - y0 - fh, g: { r1: f.r, c1: 0, r2: MAX_ROWS - 1, c2: f.c - 1 } });
  if (f.r && f.c) panes.push({ x: x0, y: y0, w: fw, h: fh, g: { r1: 0, c1: 0, r2: f.r - 1, c2: f.c - 1 } });
  for (const p of panes) {
    if (p.w <= 0 || p.h <= 0) continue;
    c.save(); c.beginPath(); c.rect(p.x - 1, p.y - 1, p.w + 1, p.h + 1); c.clip(); layer(c, v, ctl, t, p.g, p); c.restore();
  }
  if (v.resizeLine) { c.fillStyle = t.muted; if (v.resizeLine.axis === 'col') c.fillRect(v.resizeLine.at - 1, 0, 1, H); else c.fillRect(0, v.resizeLine.at - 1, W, 1); }
}
function layer(c: CanvasRenderingContext2D, v: GridView, ctl: Controller, t: GridTheme, pane: Range, clip: Box) {
  const s = v.sheet, sel = ctl.sel, edit = ctl.edit;
  /** Box of the part of a range in this pane, clamped near the viewport to keep paths small. */
  const part = (g: Range): (Box & { l: boolean; r: boolean; t: boolean; b: boolean }) | null => {
    if (v.end) g = { r1: g.r1, c1: g.c1, r2: g.r2 >= MAX_ROWS - 1 ? v.end.r : g.r2, c2: g.c2 >= MAX_COLS - 1 ? v.end.c : g.c2 };
    const q = intersect(g, pane); if (!q) return null;
    const b = v.box(q); if (b.x > clip.x + clip.w || b.y > clip.y + clip.h || b.x + b.w < clip.x || b.y + b.h < clip.y) return null;
    const x1 = Math.max(b.x, clip.x - 20), y1 = Math.max(b.y, clip.y - 20), x2 = Math.min(b.x + b.w, clip.x + clip.w + 20), y2 = Math.min(b.y + b.h, clip.y + clip.h + 20);
    return { x: x1, y: y1, w: x2 - x1, h: y2 - y1, l: q.c1 === g.c1, r: q.c2 === g.c2, t: q.r1 === g.r1, b: q.r2 === g.r2 };
  };
  const frame = (g: Range, color: string, w: number, dash?: number[], off = 0) => {
    const b = part(g); if (!b) return;
    c.strokeStyle = color; c.lineWidth = w; c.setLineDash(dash ?? []); c.lineDashOffset = off;
    const o = w === 2 ? 0 : -0.5, x = b.x - 1 + (w === 2 ? 0.5 : 0) + (o ? 0.5 + 0 : 0), y = b.y - 1 + (w === 2 ? 0.5 : 0) + (o ? 0.5 : 0);
    c.beginPath();
    if (b.t) { c.moveTo(x, y); c.lineTo(x + b.w, y); } if (b.r) { c.moveTo(x + b.w, y); c.lineTo(x + b.w, y + b.h); } if (b.b) { c.moveTo(x + b.w, y + b.h); c.lineTo(x, y + b.h); } if (b.l) { c.moveTo(x, y + b.h); c.lineTo(x, y); }
    c.stroke(); c.setLineDash([]);
  };
  const pointing = !!edit && edit.text[0] === '=';
  // spill outline of the active cell
  if (!edit) { const sp = s.spillAt(sel.active.r, sel.active.c); if (sp) { c.save(); c.shadowColor = 'rgba(31,111,235,.55)'; c.shadowBlur = 4; frame(sp, '#1f6feb', 1); c.restore(); } }
  // selection
  const quiet = !!v.end && !ctl.busy; // in a page, a selection the user has left is only hinted at
  if (quiet && ctl.touched && !ctl.drawing) for (const g of sel.ranges) frame(g, t.ctl, 1);
  if (!ctl.drawing && !quiet) {
    const act = s.mergeAt(sel.active.r, sel.active.c) ?? { r1: sel.active.r, c1: sel.active.c, r2: sel.active.r, c2: sel.active.c }, multi = sel.ranges.length > 1;
    if (!edit || !pointing) {
      const ab = part(act);
      c.fillStyle = t.selFill; c.save(); c.beginPath(); c.rect(clip.x - 30, clip.y - 30, clip.w + 60, clip.h + 60); if (ab) c.rect(ab.x + ab.w - 1, ab.y, -(ab.w - 1), ab.h - 1); c.clip('evenodd');
      for (const g of sel.ranges) { const b = part(g); if (b && !(g.r1 === act.r1 && g.r2 === act.r2 && g.c1 === act.c1 && g.c2 === act.c2)) c.fillRect(b.x, b.y, b.w - 1, b.h - 1); }
      c.restore();
    }
    if (multi) { for (const g of sel.ranges) frame(g, t.accent, 1); frame(act, t.accent, 1); }
    else if (!v.fillPreview || true) frame(sel.ranges[0], t.accent, 2);
    if (!multi && !edit && !ctl.readOnly) { const h = v.pointer.handle(); if (h && inside(h, clip)) { c.fillStyle = t.bg; c.fillRect(h.x - 1, h.y - 1, 8, 8); c.fillStyle = t.accent; c.fillRect(h.x, h.y, 6, 6); } }
    if (v.pointer.touch && !edit && !multi) for (const h of v.pointer.touchHandles()) if (inside({ x: h.x - 6, y: h.y - 6, w: 12, h: 12 }, clip)) { c.beginPath(); c.arc(h.x, h.y, 6, 0, 7); c.fillStyle = t.bg; c.fill(); c.strokeStyle = t.accent; c.lineWidth = 2; c.stroke(); }
  }
  // list drop-down button next to the active cell
  const lb = v.pointer.listButton();
  if (lb && inside(lb, clip) && !edit && !quiet) { c.fillStyle = t.palette?.paper ? t.bg : t.dark ? '#33383d' : '#fff'; c.strokeStyle = t.ctl; c.lineWidth = 1; c.beginPath(); c.rect(lb.x + 0.5, lb.y + 0.5, lb.w - 1, lb.h - 1); c.fill(); c.stroke(); const mx = lb.x + lb.w / 2, my = lb.y + lb.h / 2; c.fillStyle = t.fg; c.beginPath(); c.moveTo(mx - 4, my - 2); c.lineTo(mx + 4, my - 2); c.lineTo(mx, my + 3); c.closePath(); c.fill(); }
  // clipboard
  if (ctl.ants && ctl.ants.sheet === s && !edit) for (const g of ctl.ants.ranges) { frame(g, t.bg, 2); frame(g, t.accent, 2, [5, 3], -(Math.floor(performance.now() / 90) % 8)); }
  // references of the formula being edited
  if (pointing) {
    const seen: string[] = [];
    for (const ref of refsIn(edit!.text)) {
      const k = ref.text.toUpperCase().replace(/\$/g, ''); let i = seen.indexOf(k); if (i < 0) i = seen.push(k) - 1;
      const g = rangeOfRef(ctl.wb, edit!.sheet, ref.text, edit!.r, edit!.c); if (!g || g.sheet !== s) continue;
      const col = REF_COLORS[i % REF_COLORS.length], b = part(g); if (!b) continue;
      c.fillStyle = col + '1c'; c.fillRect(b.x, b.y, b.w - 1, b.h - 1); frame(g, col, 2);
      c.fillStyle = col; for (const [x, y, ok] of [[b.x - 3, b.y - 3, b.l && b.t], [b.x + b.w - 4, b.y - 3, b.r && b.t], [b.x - 3, b.y + b.h - 4, b.l && b.b], [b.x + b.w - 4, b.y + b.h - 4, b.r && b.b]] as const) if (ok) c.fillRect(x, y, 5, 5);
    }
    if (edit!.point?.sheet === s) { const p = edit!.point, g = { r1: Math.max(0, Math.min(p.anchor.r, p.focus.r)), r2: p.focus.r < 0 ? MAX_ROWS - 1 : Math.max(p.anchor.r, p.focus.r), c1: Math.max(0, Math.min(p.anchor.c, p.focus.c)), c2: p.focus.c < 0 ? MAX_COLS - 1 : Math.max(p.anchor.c, p.focus.c) }; frame(g, t.bg, 2); frame(g, t.fg, 2, [5, 3], -(Math.floor(performance.now() / 90) % 8)); }
  }
  if (ctl.dialog?.highlight && ctl.dialog.highlight.sheet === s) for (const g of ctl.dialog.highlight.ranges as Range[]) { frame(g, t.bg, 2); frame(g, t.accent, 2, [5, 3]); }
  if (v.fillPreview) frame(v.fillPreview, t.muted, 2, [3, 2]);
  if (v.movePreview) { if (v.movePreview.insert) { const b = part(v.movePreview.g); if (b) { c.fillStyle = t.accent; if (v.movePreview.insert === 'down') c.fillRect(b.x - 1, b.y - 2, b.w, 3); else c.fillRect(b.x - 2, b.y - 1, 3, b.h); } } else frame(v.movePreview.g, t.accent, 2, [3, 2]); }
  if (v.dropCell) { const g = { r1: v.dropCell.r, r2: v.dropCell.r, c1: v.dropCell.c, c2: v.dropCell.c }, b = part(g); if (b) { c.fillStyle = t.accent + '33'; c.fillRect(b.x, b.y, b.w - 1, b.h - 1); frame(g, t.accent, 2); } }
  // collaborators
  for (const k of ctl.cursors) if (k.sheet === s.name) for (const g of k.ranges) {
    const b = part(g); if (!b) continue; c.fillStyle = k.color; c.globalAlpha = 0.13; c.fillRect(b.x, b.y, b.w - 1, b.h - 1); c.globalAlpha = 1; frame(g, k.color, 2);
    c.font = `600 10px ${t.font}`; const w = c.measureText(k.name).width + 8, ty = b.y - 15 < clip.y ? b.y + b.h : b.y - 15; c.fillStyle = k.color; c.fillRect(b.x - 1, ty, w, 14); c.fillStyle = '#fff'; c.textAlign = 'left'; c.textBaseline = 'middle'; c.fillText(k.name, b.x + 3, ty + 7.5);
  }
  // trace arrows
  for (const a of ctl.traces) {
    const here = (q: { sheet: any; g: Range }) => q.sheet === s; if (!here(a.from) && !here(a.to)) continue;
    const mid = (g: Range) => { const b = v.box({ r1: g.r1, c1: g.c1, r2: g.r1, c2: g.c1 }); return { x: b.x + Math.min(b.w / 2, 24), y: b.y + b.h / 2 }; };
    const to = here(a.to) ? mid(a.to.g) : (() => { const m = mid(a.from.g); return { x: m.x + 34, y: m.y - 24 }; })(), from = here(a.from) ? mid(a.from.g) : { x: to.x - 34, y: to.y - 24 };
    if (here(a.from) && (a.from.g.r1 !== a.from.g.r2 || a.from.g.c1 !== a.from.g.c2)) frame(a.from.g, '#1f6feb', 1);
    const ext = !here(a.from) || !here(a.to); c.strokeStyle = c.fillStyle = ext ? t.muted : '#1f6feb'; c.lineWidth = 1.4; c.setLineDash(ext ? [4, 3] : []); c.beginPath(); c.moveTo(from.x, from.y); c.lineTo(to.x, to.y); c.stroke(); c.setLineDash([]);
    c.beginPath(); c.arc(from.x, from.y, 3, 0, 7); c.fill(); const an = Math.atan2(to.y - from.y, to.x - from.x); c.beginPath(); c.moveTo(to.x, to.y); c.lineTo(to.x - 9 * Math.cos(an - 0.4), to.y - 9 * Math.sin(an - 0.4)); c.lineTo(to.x - 9 * Math.cos(an + 0.4), to.y - 9 * Math.sin(an + 0.4)); c.closePath(); c.fill();
  }
}
const inside = (b: Box, k: Box) => b.x + b.w > k.x && b.y + b.h > k.y && b.x < k.x + k.w && b.y < k.y + k.h;
