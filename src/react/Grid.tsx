import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { cellRange, colName, MAX_COLS, MAX_ROWS } from '../core/address.js';
import { displayText } from '../core/display.js';
import { validationAt } from '../core/validation.js';
import { Drawings } from './Drawings.js';
import { CellEditor } from './Editor.js';
import { GridView } from './grid/view.js';
import { cellsTheme, skinCells } from './grid/embed.js';
import { gridTheme, skinTheme } from './grid/theme.js';
import { CellsBar } from './CellsBar.js';
import { Btn, DropMenu, Icon, useCtl, useUi } from './ui.js';

/** Follow a view. Outside the component, so that the view doesn't keep the render it was made in, and with it the view before. */
function listen(v: GridView, bump: (fn: (n: number) => number) => void, setHover: (h: { r: number; c: number } | null) => void, overCard: { current: boolean }) {
  let last = ''; v.onLayout = () => { const k = `${v.scrollX}|${v.scrollY}|${v.zoom}|${v.x0}|${v.y0}|${v.width}|${v.height}`; if (k !== last) { last = k; bump((n) => n + 1); } };
  let t = 0; v.pointer.onHover = (h) => { clearTimeout(t); t = window.setTimeout(() => { if (!overCard.current) setHover(h); }, h ? 260 : 220); };
  return () => { clearTimeout(t); v.dispose(); };
}
/** Canvas grid with its editor, objects and hover cards. */
export function Grid() {
  const { ctl, dark, accent, host, skin, palette } = useUi(), addR = useRef<HTMLButtonElement>(null), addC = useRef<HTMLButtonElement>(null), root = useRef<HTMLDivElement>(null), base = useRef<HTMLCanvasElement>(null), over = useRef<HTMLCanvasElement>(null), ed = useRef<HTMLDivElement>(null), vb = useRef<HTMLDivElement>(null), hb = useRef<HTMLDivElement>(null), p0 = useRef<HTMLDivElement>(null), p1 = useRef<HTMLDivElement>(null), p2 = useRef<HTMLDivElement>(null), p3 = useRef<HTMLDivElement>(null);
  const [view, setView] = useState<GridView | null>(null), [, bump] = useState(0), [hover, setHover] = useState<{ r: number; c: number } | null>(null), overCard = useRef(false);
  useLayoutEffect(() => {
    const v = new GridView(ctl, { root: root.current!, base: base.current!, over: over.current!, editor: ed.current, vbar: vb.current!, hbar: hb.current!, panes: [p0.current, p1.current, p2.current, p3.current], adds: { row: addR.current, col: addC.current } });
    setView(v); return listen(v, bump, setHover, overCard);
  }, [ctl]);
  useLayoutEffect(() => { if (view) { view.theme = { ...(skin ? (host ? skinCells(skin, host) : skinTheme(skin)) : host ? cellsTheme(host, accent) : gridTheme(dark, accent)), palette }; view.invalidate(); } }, [view, dark, accent, host, skin, palette]);
  const pane = (r: React.RefObject<HTMLDivElement | null>, i: number) => <div ref={r} className="xts-pane"><div>{view && <Drawings pane={i} />}</div></div>;
  return (
    <div ref={root} className="xts-grid" dir="ltr" onPointerEnter={() => { if (view) { view.near = true; view.invalidate(); } }} onPointerLeave={() => { if (view) { view.near = false; view.invalidate(); } }}>
      <canvas ref={base} aria-hidden="true" /><canvas ref={over} className="xts-over" aria-hidden="true" />
      {pane(p0, 0)}{pane(p1, 1)}{pane(p2, 2)}{pane(p3, 3)}
      <div ref={vb} className="xts-sbar xts-v" aria-hidden="true"><div /></div><div ref={hb} className="xts-sbar xts-hz" aria-hidden="true"><div /></div>
      {view && <><CellEditor box={ed} /><Smart /><Cards hover={hover} setOver={(on) => { overCard.current = on; if (!on) setHover(null); }} /></>}
      {ctl.cells && !ctl.readOnly && <><button ref={addR} type="button" className="xts-add xts-add-row" title="Add a row" aria-label="Add a row" onMouseDown={(e) => e.preventDefault()} onClick={() => ctl.addLine('row')}><Icon name="plus" size={14} /></button>{ctl.canAddColumns && <button ref={addC} type="button" className="xts-add xts-add-col" title="Add a column" aria-label="Add a column" onMouseDown={(e) => e.preventDefault()} onClick={() => ctl.addLine('col')}><Icon name="plus" size={14} /></button>}</>}
      {ctl.cells && view && <CellsBar />}
      <Live />
    </div>
  );
}
/** Announces the active cell to assistive technology. */
function Live() {
  const c = useCtl(), { r, c: k } = c.sel.active, cell = c.sheet.cell(r, k), t = displayText(c.sheet, r, k), x = cell?.x, g = c.range, n = c.sel.ranges.length;
  const many = c.single ? '' : n > 1 ? `, ${n} ranges selected` : g.r2 - g.r1 + 1 >= MAX_ROWS ? (g.c1 === g.c2 ? ', whole column selected' : `, columns ${colName(g.c1)} to ${colName(g.c2)} selected`) : g.c2 - g.c1 + 1 >= MAX_COLS ? (g.r1 === g.r2 ? ', whole row selected' : `, rows ${g.r1 + 1} to ${g.r2 + 1} selected`) : `, ${colName(g.c1)}${g.r1 + 1} to ${colName(g.c2)}${g.r2 + 1} selected, ${g.r2 - g.r1 + 1} by ${g.c2 - g.c1 + 1}`;
  return <div id="xts-live" className="xts-sr" aria-live="polite" aria-atomic="true">{colName(k) + (r + 1)} {t || 'empty'}{cell?.f ? ', has formula' : ''}{x?.note || x?.thread ? ', has comment' : ''}{x?.files ? `, ${x.files.length} attachments` : ''}{many}</div>;
}
/** Paste Options and Auto Fill Options buttons. */
function Smart() {
  const c = useCtl(), v = c.view; if (!v || c.edit || c.readOnly) return null;
  const p = c.lastPaste, f = c.lastFill, g = p?.sheet === c.sheet ? p.range : f?.sheet === c.sheet ? f.dst : null; if (!g || !v.isVisible(cellRange(g.r2, g.c2))) return null; const b = v.box(cellRange(g.r2, g.c2)), st = { left: Math.min(v.width - 46, b.x + b.w + 5), top: Math.min(v.height - 38, b.y + b.h + 5) };
  const redo = (fn: () => void) => { c.wb.undo(); fn(); };
  return <div className="xts-smart" style={st}>{p?.clip ? <DropMenu icon="clipboard-paste" title="Paste options" items={() => { const { clip } = p, o = (mode: any, x: any = {}) => () => redo(() => c.paste({ mode, ...x }, clip!, p.target)); return [{ title: 'Paste' }, { label: 'Keep all', icon: 'clipboard-paste', run: o('all') }, { label: 'Formulas', icon: 'function-square', run: o('formulas') }, { label: 'Values', icon: 'hash', run: o('values') }, { label: 'Values and number formats', icon: 'percent', run: o('valuesFormats') }, { label: 'Formatting only', icon: 'paintbrush', run: o('formats') }, { label: 'No borders', icon: 'square-dashed', run: o('noBorders') }, { label: 'Transpose', icon: 'arrow-right-left', run: o('all', { transpose: true }) }, { label: 'Paste link', icon: 'link', run: o('link') }]; }} /> : f?.sheet === c.sheet && !p ? <DropMenu icon="square-plus" title="Auto fill options" items={() => { const o = (mode: any) => () => redo(() => { c.selectRange(f.src); c.fillTo(f.dst, mode); }); return [{ label: 'Copy cells', run: o('copy') }, { label: 'Fill series', run: o('series') }, { label: 'Fill formatting only', run: o('formats') }, { label: 'Fill without formatting', run: o('values') }, '-', { label: 'Fill days', run: o('days') }, { label: 'Fill weekdays', run: o('weekdays') }, { label: 'Fill months', run: o('months') }, { label: 'Fill years', run: o('years') }]; }} /> : null}</div>;
}
/** Notes, comment threads, links and input messages shown beside a cell. */
function Cards({ hover, setOver }: { hover: { r: number; c: number } | null; setOver: (on: boolean) => void }) {
  const c = useCtl(), v = c.view, s = c.sheet; useEffect(() => { setOver(false); }, [c.sheet]); if (!v || c.edit || c.menu || v.dragging) return null; const a = c.sel.active, h = hover ?? null;
  const at = h && s.cell(h.r, h.c)?.x, x = at && (at.note || at.thread || at.link) ? at : null, p = x ? h! : a, own = x ?? (c.focused && s.cell(a.r, a.c)?.x?.link ? { link: s.cell(a.r, a.c)!.x!.link } : null), dv = !x && c.focused ? validationAt(s, a.r, a.c) : null, prompt = dv && dv.showPrompt !== false && (dv.prompt || dv.promptTitle) ? dv : null; if ((!own && !prompt) || !v.isVisible(cellRange(p.r, p.c))) return null;
  const b = v.box(s.mergeAt(p.r, p.c) ?? cellRange(p.r, p.c)), note = own && 'note' in own ? own.note : undefined, thread = own && 'thread' in own ? own.thread : undefined, link = own?.link, side = !!(note || thread); let left = side ? b.x + b.w + 8 : b.x, top = side ? b.y : b.y + b.h + 5; if (left + 270 > v.width) left = side ? Math.max(4, b.x - 278) : Math.max(4, v.width - 274); if (top + 90 > v.height) top = Math.max(4, side ? v.height - 120 : b.y - 46);
  return (
    <div className="xts-card" style={{ left, top }} onMouseEnter={() => setOver(true)} onMouseLeave={() => setOver(false)} data-own-scroll>
      {note && <p className="xts-note">{note}</p>}
      {thread && <div className="xts-thread">{thread.entries.slice(-3).map((e) => <div key={e.id}><b>{e.author}</b> <time>{new Date(e.at).toLocaleString([], { dateStyle: 'medium', timeStyle: 'short' })}</time><p>{e.text}</p></div>)}<button type="button" className="xts-link" onClick={() => { c.selectCell(p.r, p.c, false); c.exec('comment'); }}>{thread.entries.length > 3 ? `Open all ${thread.entries.length} comments` : 'Open thread'}</button></div>}
      {link && <div className="xts-linkcard"><Icon name={link.url[0] === '#' ? 'arrow-right' : 'external-link'} size={14} /><a href={link.url[0] === '#' ? undefined : link.url} tabIndex={-1} onClick={(e) => { e.preventDefault(); c.exec('followLink', { url: link.url }); }}>{link.tip || link.url.replace(/^#/, '')}</a>{!c.readOnly && <><Btn icon="pencil" title="Edit link" onClick={() => { c.selectCell(p.r, p.c, false); c.exec('insertLink'); }} /><Btn icon="unlink" title="Remove link" onClick={() => { c.selectCell(p.r, p.c, false); c.exec('clear', 'links'); }} /></>}</div>}
      {prompt && <div className="xts-prompt">{prompt.promptTitle && <b>{prompt.promptTitle}</b>}{prompt.prompt && <p>{prompt.prompt}</p>}</div>}
    </div>
  );
}
