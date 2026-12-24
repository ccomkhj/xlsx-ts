import { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { formatValue } from '../core/numfmt.js';
import { selectionStats } from '../core/tools.js';
import { Decorations } from './Design.js';
import { ColorBtn, FORMATS, kindName } from './Ribbon.js';
import { Btn, Colors, Drop, DropMenu, Menu, useCtl, useUi } from './ui.js';

let lastFill = '#fff2cc', lastFont = '#c00000';
/** A small bar at the selection, where only the cells are shown: format, sort, totals. A single formula shows itself there. */
export function CellsBar() {
  const c = useCtl(), { portal } = useUi(), v = c.view, ref = useRef<HTMLDivElement>(null), [pos, setPos] = useState<{ left: number; top: number } | null>(null), [, moved] = useState(0);
  const own = () => { const r = portal?.getRootNode() as Document | ShadowRoot | undefined; return !!ref.current && (ref.current.contains(r?.activeElement ?? null) || !!ref.current.querySelector('[aria-expanded=true]')); };
  const a = c.sel.active, cell = c.sheet.cell(a.r, a.c), many = !c.single, fx = !many && !!cell?.f && !(c.sheet.meta.protection && c.sheet.style(a.r, a.c).hiddenFormula), idle = !v || v.dragging || !!c.edit || !!c.dialog || !!c.menu || !!c.drawing || !!c.record || !!c.viewer, show = !idle && (many || fx) && (c.focused || own());
  useEffect(() => { if (!show) return; const f = () => moved((n) => n + 1); window.addEventListener('scroll', f, true); window.addEventListener('resize', f); return () => { window.removeEventListener('scroll', f, true); window.removeEventListener('resize', f); }; }, [show]);
  useLayoutEffect(() => {
    const el = ref.current; if (!show || !v || !el) { if (pos) setPos(null); return; }
    const g = c.range, b = v.box({ r1: g.r1, c1: g.c1, r2: Math.min(g.r2, v.end?.r ?? g.r2), c2: Math.min(g.c2, v.end?.c ?? g.c2) }), top = Math.max(b.y, v.y0), low = Math.min(b.y + b.h, v.cellsY), p = v.pointer.client(Math.max(b.x, v.x0), top), q = v.pointer.client(0, low), w = el.offsetWidth, h = el.offsetHeight;
    const ceil = v.pointer.client(0, 0).y, hug = p.y - h - 8, over = hug < ceil + v.y0 + 30 ? Math.min(ceil - h + 2, hug) : hug /* near the top it goes above the column names, so that it covers no header */, edge = v.pointer.client(v.cellsX, 0).x, start = v.pointer.client(v.x0, 0).x, next = { left: Math.round(Math.max(8, Math.min(window.innerWidth - w - 8, Math.max(Math.min(start, p.x), Math.min(p.x, edge - w))))), top: Math.round(over >= 8 ? over : Math.min(window.innerHeight - h - 8, q.y + 8)) }; if (!pos || pos.left !== next.left || pos.top !== next.top) setPos(next);
  });
  const stats = useMemo(() => (show && many ? selectionStats(c.sheet, c.sel.ranges) : null), [show, many, c.sel.ranges, c.wb.version, c.sheet]);
  if (!show || !portal) return null;
  const x = (n: string, o?: unknown) => () => c.exec(n, o), st = c.activeStyle, fmt = (n: number) => { const f = c.activeFormat; return formatValue(Math.abs(n) >= 1 && !(f && f !== '@') ? Math.round(n * 100) / 100 : +n.toPrecision(12), f && f !== '@' ? f : undefined, c.wb.locale).text.trim(); }, copy = (l: string, t: string) => () => { void navigator.clipboard?.writeText(t).then(() => c.toast(`${l} copied.`), () => {}); };
  const style = pos ?? { left: 0, top: 0, visibility: 'hidden' as const };
  if (fx) return createPortal(<div ref={ref} className="xts-bar xts-bar-fx" style={style} title={c.readOnly ? undefined : 'Edit the formula (F2)'} onMouseDown={(e) => e.preventDefault()} onClick={() => { if (!c.readOnly) c.exec('openCell'); }}><i aria-hidden="true">fx</i><code>{c.wb.formulaText(c.sheet, a.r, a.c)}</code></div>, portal);
  return createPortal(<div ref={ref} className="xts-bar" role="toolbar" aria-label="Selected cells" style={style} onContextMenu={(e) => e.preventDefault()}>
    {!c.readOnly && <>
      <Drop title="Number format" label={kindName(c.activeFormat)} className="xts-combo" width={230} caret>{(close: () => void) => <Menu onDone={close} items={FORMATS.map(([l, f, i]) => ({ label: l, icon: i, on: kindName(c.activeFormat) === l || undefined, run: x('numFmt', f) }))} />}</Drop><span className="xts-sep" />
      <Btn icon="bold" title="Bold" hint="Ctrl+B" on={!!st.bold} onClick={x('bold')} /><Btn icon="italic" title="Italic" hint="Ctrl+I" on={!!st.italic} onClick={x('italic')} />
      <ColorBtn icon="paint-bucket" title="Fill color" color={lastFill} onUse={x('style', { bg: lastFill })}>{(close) => <Colors live value={st.bg} onPick={(k) => { if (k) lastFill = k; c.exec('style', { bg: k, pattern: null, patternColor: null }); close(); }} />}</ColorBtn>
      <ColorBtn icon="baseline" title="Font color" color={lastFont} onUse={x('style', { color: lastFont })}>{(close) => <Colors live value={st.color} none="Automatic" onPick={(k) => { if (k) lastFont = k; c.exec('style', { color: k }); close(); }} />}</ColorBtn>
      <DropMenu icon={st.align === 'center' ? 'text-align-center' : st.align === 'right' ? 'text-align-end' : 'text-align-start'} title="Alignment" items={() => [{ label: 'Left', icon: 'text-align-start', on: st.align === 'left' || undefined, run: x('align', 'left') }, { label: 'Center', icon: 'text-align-center', on: st.align === 'center' || undefined, run: x('align', 'center') }, { label: 'Right', icon: 'text-align-end', on: st.align === 'right' || undefined, run: x('align', 'right') }, '-', { label: 'Wrap text', icon: 'text-wrap', on: !!st.wrap || undefined, run: x('wrap') }]} />
      <Drop icon="palette" title="Design" width={286}>{(close: () => void) => <div className="xts-pad"><Decorations onDone={close} />{!!c.look.list.length && <Btn icon="palette" label="Themes and more…" title="Themes and more" className="xts-wide" onClick={() => { close(); c.openPanel('design'); }} />}</div>}</Drop>
      <Btn icon="ellipsis" title="More" onClick={(e) => { const b = e.currentTarget.getBoundingClientRect(); c.focus(); c.openMenu({ type: 'cell', x: b.left, y: b.bottom + 6, r: a.r, c: a.c }); }} />
    </>}
    {!!stats?.nums && stats.nums > 1 && <>{!c.readOnly && <span className="xts-sep" />}<button type="button" className="xts-stat" title="Copy sum" onMouseDown={(e) => e.preventDefault()} onClick={copy('Sum', fmt(stats.sum))}>Sum <b>{fmt(stats.sum)}</b></button><button type="button" className="xts-stat" title="Copy average" onMouseDown={(e) => e.preventDefault()} onClick={copy('Average', fmt(stats.avg))}>Avg <b>{fmt(stats.avg)}</b></button></>}
  </div>, portal);
}
