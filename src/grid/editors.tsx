import { createElement, useEffect, useLayoutEffect, useRef, useState, type ComponentType, type KeyboardEvent, type RefObject } from 'react';
import type { Editing, GridCore } from './core.js';

/** Drawn, not typed: the first ▲ on a page makes the browser look for a font that has it, which takes longer than sorting. */
export const Arrow = ({ up }: { up: boolean }) => <svg width="8" height="7" viewBox="0 0 8 7" aria-hidden="true"><path d={up ? 'M4 0l4 7H0z' : 'M4 7l4-7H0z'} fill="currentColor" /></svg>;

interface Props { g: GridCore; e: Editing; params: Record<string, any> }
const p2 = (n: number) => String(n).padStart(2, '0');
const dayOf = (v: any): string => (v instanceof Date ? (Number.isNaN(v.getTime()) ? '' : `${v.getFullYear()}-${p2(v.getMonth() + 1)}-${p2(v.getDate())}`) : typeof v === 'string' ? (/^\d{4}-\d\d-\d\d/.exec(v)?.[0] ?? '') : '');
/** Take the focus. Text the person hasn't typed is selected, so that typing replaces it. */
function useStart(ref: RefObject<HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement | null>, typed: boolean) {
  useLayoutEffect(() => { const el = ref.current; if (!el) return; el.focus({ preventScroll: true }); if (el instanceof HTMLSelectElement || el.type === 'date') return; const n = el.value.length; if (typed) el.setSelectionRange(n, n); else el.select(); }, []);
}
/** The first text of an editor: the key it was started with, or nothing after Backspace and Delete. */
const firstText = (e: Editing, shown: string) => (e.eventKey === null || e.eventKey === 'F2' || e.eventKey === 'Enter' ? shown : e.eventKey === 'Backspace' || e.eventKey === 'Delete' ? '' : e.eventKey.length === 1 ? e.eventKey : shown);

function TextEditor({ g, e, params, long }: Props & { long?: boolean }) {
  const ref = useRef<HTMLInputElement & HTMLTextAreaElement>(null), shown = params.useFormatter ? g.text(e.node, e.col, e.start) : e.start === null || e.start === undefined ? '' : String(e.start), first = firstText(e, shown), [text, setText] = useState(first); useStart(ref, first !== shown); useEffect(() => { if (first !== shown) g.type(first); }, []);
  const common = { ref, value: text, maxLength: params.maxLength, 'aria-label': g.nameOf(e.col, 'header'), onChange: (x: { target: { value: string } }) => { setText(x.target.value); g.type(x.target.value); } }; return long ? <textarea {...common} rows={params.rows ?? 5} /> : <input type="text" autoComplete="off" {...common} />;
}
function NumberEditor({ g, e, params }: Props) {
  const { min, max, precision, step = 1, showStepperButtons } = params as { min?: number; max?: number; precision?: number; step?: number; showStepperButtons?: boolean }, ref = useRef<HTMLInputElement>(null);
  const show = (n: any) => (typeof n === 'number' && Number.isFinite(n) ? String(n).replace('.', g.decimal) : n === null || n === undefined ? '' : String(n)), shown = show(e.start), first = firstText(e, shown), [text, setText] = useState(first);
  /** Letters and decimals past the precision are not taken. The decimal mark stays: were it dropped, the next digit would join the whole number and 12.7 would become 127. */
  const clean = (t: string) => { t = t.replace(/[^\d.,+\-\s'’]/g, ''); if (precision !== undefined) { const at = t.lastIndexOf(g.decimal); if (at >= 0) t = t.slice(0, at + 1 + precision); } return t; };
  /** The number typed, cut to the precision. */
  const read = (t: string) => { const n = t.trim() === '' ? null : g.number(t); return n === null || precision === undefined ? n : Math.trunc(+(n * 10 ** precision).toPrecision(15)) / 10 ** precision; };
  const problem = (n: number | null, t: string) => (t.trim() !== '' && n === null ? 'Enter a number.' : n !== null && min !== undefined && n < min ? `Enter ${show(min)} or more.` : n !== null && max !== undefined && n > max ? `Enter ${show(max)} or less.` : null);
  const take = (t: string) => { const n = read(t); setText(t); g.type(n, problem(n, t)); }, by = (d: number) => { const n = g.number(text) ?? 0, x = Math.min(max ?? Infinity, Math.max(min ?? -Infinity, +(n + d * step).toPrecision(14))); take(show(precision === undefined ? x : +x.toFixed(precision))); };
  useStart(ref, first !== shown); useEffect(() => { if (first !== shown) take(clean(first)); }, []); const now = read(text), bad = problem(now, text);
  return (<>
    <input ref={ref} type="text" inputMode={precision === 0 ? 'numeric' : 'decimal'} role="spinbutton" autoComplete="off" value={text} aria-label={g.nameOf(e.col, 'header')} aria-valuenow={now ?? undefined} aria-valuemin={min} aria-valuemax={max} aria-invalid={!!bad} title={bad ?? undefined} onChange={(x) => take(clean(x.target.value))}
      onKeyDown={(k) => { if (k.key !== 'ArrowUp' && k.key !== 'ArrowDown') return; k.preventDefault(); k.stopPropagation(); by(k.key === 'ArrowUp' ? 1 : -1); }} style={showStepperButtons ? { paddingRight: 24 } : undefined} />
    {showStepperButtons && <span className="xdg-steps" aria-hidden="true">{[1, -1].map((d) => <button key={d} type="button" tabIndex={-1} onPointerDown={(x) => { x.preventDefault(); by(d); }}><Arrow up={d > 0} /></button>)}</span>}
  </>);
}
function SelectEditor({ g, e, params }: Props) {
  const ref = useRef<HTMLSelectElement>(null), values: any[] = params.values ?? [], at = values.findIndex((v) => v === e.start || (v === '' && (e.start === null || e.start === undefined))), label = (v: any) => (v === '' ? '' : g.format(null, e.col, v) ?? String(v ?? ''));
  useStart(ref, false); useEffect(() => { const k = e.eventKey; if (k && k.length === 1) { const i = values.findIndex((v) => label(v).toLowerCase().startsWith(k.toLowerCase())); if (i >= 0) { ref.current!.selectedIndex = i + (at < 0 ? 1 : 0); g.type(values[i]); } } try { ref.current?.showPicker?.(); } catch { /* only right after a click or key */ } }, []);
  return <select ref={ref} defaultValue={at} aria-label={g.nameOf(e.col, 'header')} onChange={(x) => { const i = Number(x.target.value); if (i >= 0) { g.type(values[i]); g.stopEdit(); } }}>{at < 0 && <option value={-1} disabled hidden />}{values.map((v, i) => <option key={i} value={i}>{label(v)}</option>)}</select>;
}
function DateEditor({ g, e, params }: Props) {
  const ref = useRef<HTMLInputElement>(null), dates = e.start instanceof Date || g.leaves.some((n) => g.value(n, e.col) instanceof Date), first = e.eventKey === 'Backspace' || e.eventKey === 'Delete' ? '' : dayOf(e.start), [bad, setBad] = useState(''); useStart(ref, false);
  return <input ref={ref} type="date" defaultValue={first} min={dayOf(params.min) || undefined} max={dayOf(params.max) || '9999-12-31'} aria-label={g.nameOf(e.col, 'header')} aria-invalid={!!bad} title={bad || undefined} onChange={(x) => { const el = x.target, v = el.value, m = el.validity?.valid === false ? el.validationMessage || 'Enter another date.' : ''; setBad(m); g.type(v === '' ? null : dates ? new Date(`${v}T00:00:00`) : v, m || null); }} />;
}
function OwnEditor({ g, e, params }: Props) {
  const [value, setValue] = useState(e.start); return createElement(e.col.def.cellEditor as ComponentType<any>, { ...params, value, initialValue: e.start, onValueChange: (v: any) => { setValue(v); g.type(v); } });
}
/** The editor in a cell, and the keys that end it. */
export function CellEditor({ g, e }: { g: GridCore; e: Editing }) {
  const [params] = useState(() => g.editorParams(e)), box = useRef<HTMLDivElement>(null), props = { g, e, params }, inside = (x: { target: EventTarget }) => box.current?.contains(x.target as Node);
  const key = (k: KeyboardEvent) => {
    if (!inside(k) || k.nativeEvent.isComposing) return; if (e.col.def.suppressKeyboardEvent?.({ ...g.common(), event: k.nativeEvent, editing: true, node: e.node, data: e.node.data, column: e.col, colDef: e.col.def })) return;
    if (k.key === 'Escape') { k.preventDefault(); g.stopEdit(true); } else if (k.key === 'Enter') { if (e.kind === 'largeText' && (k.shiftKey || k.altKey)) return; k.preventDefault(); g.stopEdit(); } else if (k.key === 'Tab') { k.preventDefault(); g.stopEdit(); g.tab(k.shiftKey, true); } k.stopPropagation();
  };
  return <div ref={box} className="xdg-edit" onKeyDown={key} onPointerDown={(x) => x.stopPropagation()} onDoubleClick={(x) => x.stopPropagation()} onCopy={(x) => x.stopPropagation()} onCut={(x) => x.stopPropagation()} onPaste={(x) => x.stopPropagation()}>{e.kind === null ? <OwnEditor {...props} /> : e.kind === 'number' ? <NumberEditor {...props} /> : e.kind === 'select' ? <SelectEditor {...props} /> : e.kind === 'date' ? <DateEditor {...props} /> : <TextEditor {...props} long={e.kind === 'largeText'} />}</div>;
}
