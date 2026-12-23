import { useMemo, useState } from 'react';
import type { Drawing } from '../core/model.js';
import { setSlicer, slicerState } from '../core/slicer.js';
import { cx, Icon, useCtl } from './ui.js';

/** Buttons that filter a table or PivotTables. A click shows one item; Ctrl-click, or the list button, adds and removes items. */
export function Slicer({ d }: { d: Extract<Drawing, { kind: 'slicer' }> }) {
  const c = useCtl(), sp = d.slicer, st = useMemo(() => slicerState(c.wb, sp), [c.wb, sp, c.wb.version]), [multi, setMulti] = useState(false), off = c.readOnly, title = sp.title || st?.name || sp.field;
  const set = (l: string[] | null) => c.run(() => setSlicer(c.wb, sp, l));
  const pick = (label: string, add: boolean) => {
    if (!st) return; const on = st.items.filter((x) => x.on).map((x) => x.label);
    if (!add) { set(st.filtered && on.length === 1 && on[0] === label ? null : [label]); return; }
    const l = !st.filtered ? (multi ? on.filter((x) => x !== label) : [label]) : on.includes(label) ? on.filter((x) => x !== label) : [...on, label]; set(!l.length || l.length === st.items.length ? null : l);
  };
  const stop = (e: { stopPropagation(): void }) => e.stopPropagation();
  return <div className="xts-slicer">
    <div className="xts-slicer-head"><span className="xts-grow" title={title}>{title}</span>
      <button type="button" className={cx('xts-btn', multi && 'xts-on')} aria-pressed={multi} aria-label="Select several" title="Select several" disabled={off} onPointerDown={stop} onClick={() => setMulti(!multi)}><Icon name="list-checks" size={14} /></button>
      <button type="button" className="xts-btn" aria-label={`Clear filter on ${title}`} title="Clear filter" disabled={off || !st?.filtered} onPointerDown={stop} onClick={() => set(null)}><Icon name="filter-x" size={14} /></button></div>
    {st ? <div className="xts-slicer-items" role="group" aria-label={title} style={{ gridTemplateColumns: `repeat(${Math.max(1, sp.columns ?? 1)},minmax(0,1fr))` }} onPointerDown={stop} onKeyDown={(e) => { stop(e); if (e.key === 'Escape') { c.drawing = d.id; c.focus(); c.notify(); } }} onWheel={stop}>
      {[...st.items].sort((a, b) => +b.used - +a.used).map((x) => <button key={x.label} type="button" disabled={off} aria-pressed={x.on} className={cx('xts-slicer-item', x.on && 'xts-on', !x.used && 'xts-dim')} title={x.label || '(blank)'} onClick={(e) => pick(x.label, multi || e.ctrlKey || e.metaKey)}>{x.label || '(blank)'}</button>)}
    </div> : <div className="xts-hint" style={{ padding: 8 }}>The field this slicer used is gone.</div>}
  </div>;
}
