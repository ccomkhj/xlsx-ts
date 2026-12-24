import { memo, useMemo, useRef, useState, type PointerEvent as RPE } from 'react';
import { resolveChart } from '../core/chartData.js';
import type { Drawing } from '../core/model.js';
import type { Sheet } from '../core/sheet.js';
import { Slicer } from './Slicer.js';
import { ChartView } from './charts/ChartView.js';
import { anchorAt } from './commands.js';
import { contrast, type Skin } from '../core/themes.js';
import { resolveColor } from './grid/colors.js';
import { cropBox, turnCss } from './art.js';
import { styleCss } from '../core/clipboard.js';
import { cx, useCtl, useUi } from './ui.js';

export interface Frame { x: number; y: number; w: number; h: number }
export function frameOf(s: Sheet, d: Drawing): Frame { const a = d.anchor; return { x: s.colGeom.offset(a.c) + a.dx, y: s.rowGeom.offset(a.r) + a.dy, w: a.w, h: a.h }; }
const Chart = memo(function Chart({ d, sheet, version, w, h, dark, skin }: { d: Extract<Drawing, { kind: 'chart' }>; sheet: Sheet; version: number; w: number; h: number; dark: boolean; skin?: Skin | null }) {
  const chart = useMemo(() => resolveChart(sheet.wb, sheet, d.chart), [sheet, d.chart, version]);
  return <ChartView chart={chart} spec={d.chart} width={w} height={h} theme={skin ?? (dark ? 'dark' : 'light')} animate={false} />;
});
function Picture({ d }: { d: Extract<Drawing, { kind: 'image' }> }) {
  const b = cropBox(d), img = <img src={d.src} alt={d.alt ?? ''} draggable={false} style={b ? { position: 'absolute', left: b.left + '%', top: b.top + '%', width: b.width + '%', height: b.height + '%', maxWidth: 'none' } : { width: '100%', height: '100%', display: 'block' }} />, t = turnCss(d);
  return b || t ? <div style={{ position: 'absolute', inset: 0, overflow: 'hidden', transform: t }}>{img}</div> : img;
}
function Shape({ d, dark }: { d: Extract<Drawing, { kind: 'shape' }>; dark: boolean }) {
  const { w, h } = d.anchor, c = useCtl(), th = c.palette, stroke = resolveColor(d.stroke, th) ?? 'none', fill = resolveColor(d.fill, th) ?? 'none', k = d.strokeWidth ?? 1, i = k / 2, line = d.shape === 'line' || d.shape === 'arrow';
  return (<><svg width={w} height={h} style={{ position: 'absolute', inset: 0, overflow: 'visible' }} aria-hidden="true">
    {d.shape === 'ellipse' ? <ellipse cx={w / 2} cy={h / 2} rx={Math.max(0, w / 2 - i)} ry={Math.max(0, h / 2 - i)} fill={fill} stroke={stroke} strokeWidth={k} /> : line ? <><line x1={2} y1={2} x2={w - 3} y2={h - 3} stroke={stroke} strokeWidth={k} />{d.shape === 'arrow' && (() => { const a = Math.atan2(h - 5, w - 5), n = 6 + k * 2.5, x = w - 2, y = h - 2; return <path d={`M${x} ${y}L${x - n * Math.cos(a - 0.45)} ${y - n * Math.sin(a - 0.45)}L${x - n * Math.cos(a + 0.45)} ${y - n * Math.sin(a + 0.45)}Z`} fill={stroke} />; })()}</> : <rect x={i} y={i} width={Math.max(0, w - k)} height={Math.max(0, h - k)} rx={d.shape === 'roundRect' ? Math.min(w, h) * 0.14 : 0} fill={fill} stroke={stroke} strokeWidth={k} />}
  </svg>{!line && <div className={cx('xts-shape-text', d.shape === 'text' && 'xts-textbox')} style={{ color: fill === 'none' ? 'var(--xfg)' : fill[0] === '#' && contrast(fill, '#1b1f23') < 4 ? '#ffffff' : '#1b1f23', ...css(d.style ? styleCss(d.style) : '') }}>{d.text}</div>}</>);
}
const css = (t: string) => Object.fromEntries(t.split(';').filter(Boolean).map((x) => { const i = x.indexOf(':'); return [x.slice(0, i).trim().replace(/-(\w)/g, (_, k) => k.toUpperCase()), x.slice(i + 1).trim()]; }));
const HANDLES = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'] as const;

/** Charts, pictures and shapes of one pane. Bit 0 of `pane` = frozen columns, bit 1 = frozen rows. */
export function Drawings({ pane }: { pane: number }) {
  const c = useCtl(), { dark, skin } = useUi(), s = c.sheet, z = s.meta.zoom || 1, zx = c.view?.zx ?? z, f = c.view?.freeze ?? s.meta.freeze, [live, setLive] = useState<{ id: string; f: Frame } | null>(null), [editing, setEditing] = useState<string | null>(null), dragged = useRef(false), drag = useRef<{ id: string; how: string; x: number; y: number; f: Frame; moved: boolean } | null>(null);
  if ((pane & 1 && !f.c) || (pane & 2 && !f.r)) return null; const fw = s.colGeom.offset(f.c), fh = s.rowGeom.offset(f.r);
  const down = (e: RPE, d: Drawing, how: string) => { if (e.button !== 0 || editing === d.id) return; e.stopPropagation(); if (c.edit && !c.commit()) return; c.closeMenu(); c.drawing = d.id; c.focus(); c.notify(); if (c.panel?.type === 'chart' && d.kind === 'chart') c.openPanel('chart', { id: d.id }); if (c.readOnly) return; dragged.current = false; drag.current = { id: d.id, how, x: e.clientX, y: e.clientY, f: frameOf(s, d), moved: false }; (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId); };
  const next = (e: RPE): Frame | null => {
    const q = drag.current; if (!q) return null; const dx = (e.clientX - q.x) / (q.how === 'move' ? zx : z), dy = (e.clientY - q.y) / z; if (!q.moved && Math.hypot(dx, dy) < 3) return null; q.moved = true; let { x, y, w, h } = q.f;
    if (q.how === 'move') { if (e.shiftKey) { if (Math.abs(dx) > Math.abs(dy)) x += dx; else y += dy; } else { x += dx; y += dy; } } else { const r = w / h; if (q.how.includes('e')) w += dx; if (q.how.includes('s')) h += dy; if (q.how.includes('w')) { x += dx; w -= dx; } if (q.how.includes('n')) { y += dy; h -= dy; } if (w < 20) { if (q.how.includes('w')) x = q.f.x + q.f.w - 20; w = 20; } if (h < 16) { if (q.how.includes('n')) y = q.f.y + q.f.h - 16; h = 16; } if (q.how.length === 2 && (e.shiftKey || s.meta.drawings.find((d) => d.id === q.id)?.kind === 'image')) { const nh = w / r; if (q.how.includes('n')) y += h - nh; h = nh; } }
    if (e.altKey) { const g = anchorAt(s, x, y, w, h); x -= g.dx; y -= g.dy; } return { x: Math.max(0, x), y: Math.max(0, y), w, h };
  };
  const up = (e: RPE) => { const q = drag.current, n = next(e); drag.current = null; setLive(null); dragged.current = !!q?.moved; if (q && n) c.updateDrawing(q.id, (d) => ({ ...d, anchor: anchorAt(s, n.x, n.y, n.w, n.h) }), q.how === 'move' ? 'Move Object' : 'Resize Object'); };
  return <>{s.meta.drawings.map((d) => {
    const q = live?.id === d.id ? live.f : frameOf(s, d); if (pane & 1 ? q.x >= fw : q.x + q.w <= fw && f.c) return null; if (pane & 2 ? q.y >= fh : q.y + q.h <= fh && f.r) return null; const on = c.drawing === d.id;
    return (
      <div key={d.id} className={cx('xts-drawing', on && 'xts-on', d.kind === 'chart' && 'xts-drawing-chart')} title={d.link} onClick={(e) => { if (d.link && editing !== d.id && !dragged.current && !e.shiftKey) c.exec('followLink', { url: d.link }); }} style={{ cursor: d.link ? 'pointer' : undefined, left: q.x * zx, top: q.y * z, width: q.w * z, height: q.h * z }} role="group" aria-label={d.name ?? d.kind} data-drawing={d.id}
        onMouseDown={(e) => { if (editing !== d.id) e.preventDefault(); }} onPointerDown={(e) => down(e, d, 'move')} onPointerMove={(e) => { const n = next(e); if (n) setLive({ id: d.id, f: n }); }} onPointerUp={up} onPointerCancel={() => { drag.current = null; setLive(null); }}
        onDoubleClick={() => { if (c.readOnly) return; if (d.kind === 'chart') c.exec('editChart', d.id); else if (d.kind === 'shape' && d.shape !== 'line' && d.shape !== 'arrow') setEditing(d.id); }} onContextMenu={(e) => { e.preventDefault(); e.stopPropagation(); c.drawing = d.id; c.openMenu({ type: 'drawing', x: e.clientX, y: e.clientY }); }}>
        <div style={{ width: q.w, height: q.h, transform: z === 1 ? undefined : `scale(${z})`, transformOrigin: '0 0', position: 'relative' }}>
          {d.kind === 'chart' ? <Chart d={d} sheet={s} version={c.wb.version} w={Math.round(q.w)} h={Math.round(q.h)} dark={dark} skin={skin} /> : d.kind === 'image' ? <Picture d={d} /> : d.kind === 'slicer' ? <Slicer d={d} /> : editing === d.id ? <textarea className="xts-shape-edit" autoFocus defaultValue={d.text} onFocus={(e) => e.target.select()} onBlur={(e) => { const t = e.target.value; setEditing(null); if (t !== d.text) c.updateDrawing(d.id, (x) => ({ ...x, text: t }) as Drawing, 'Edit Text'); }} onKeyDown={(e) => { e.stopPropagation(); if (e.key === 'Escape') { e.currentTarget.blur(); c.focus(); } }} /> : <div style={{ position: 'absolute', inset: 0, transform: turnCss(d) }}><Shape d={{ ...d, anchor: { ...d.anchor, w: q.w, h: q.h } }} dark={dark} /></div>}
        </div>
        {on && !c.readOnly && HANDLES.map((k) => <span key={k} className={`xts-handle xts-h-${k}`} onPointerDown={(e) => down(e, d, k)} onPointerMove={(e) => { const n = next(e); if (n) setLive({ id: d.id, f: n }); }} onPointerUp={(e) => { e.stopPropagation(); up(e); }} />)}
      </div>);
  })}</>;
}
