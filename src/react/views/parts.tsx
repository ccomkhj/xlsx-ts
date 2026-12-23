import { useEffect, useMemo, useRef, useState, type CSSProperties, type ReactNode } from 'react';
import { cellRange, type Range } from '../../core/address.js';
import { dateToSerial, serialToParts } from '../../core/dates.js';
import { displayText, editText, fieldAt } from '../../core/display.js';
import { setInput, setValue } from '../../core/edit.js';
import { ensureOptions, isReadOnlyField, linkKey, linkName, linksOf, OPTION_COLORS, partsOf, setLinks, splitMulti } from '../../core/fields.js';
import { CellError } from '../../core/errors.js';
import type { Scalar } from '../../core/formula/values.js';
import type { Attachment, Table, TableColumn, TableView } from '../../core/model.js';
import { fieldIndex, viewRows } from '../../core/sortfilter.js';
import { afterTableEdit, dataRange } from '../../core/tables.js';
import type { Sheet } from '../../core/sheet.js';
import type { Place } from '../../core/workbook.js';
import type { Controller } from '../controller.js';
import { fileBadge } from '../grid/fields.js';
import { Avatar, Calendar, ChoiceList, fieldChoices } from '../Menus.js';
import { Btn, cx, fmtSize, Icon, Popover, useCtl } from '../ui.js';

export interface ViewCtx { c: Controller; s: Sheet; t: Table; v: TableView; rows: number[]; upd: (p: Partial<TableView>) => void }
export function useView(t: Table, v: TableView): ViewCtx {
  const c = useCtl(), s = c.sheet, rows = useMemo(() => viewRows(s, t, v, c.viewSearch), [s, t, v, c.wb.version, c.viewSearch]);
  return { c, s, t, v, rows, upd: (patch) => c.exec('updateView', { table: t.id, view: v.id, patch }) };
}
export const col = (t: Table, key?: string): { f: TableColumn; k: number } | null => { const i = fieldIndex(t, key); return i < 0 ? null : { f: t.columns[i], k: t.ref.c1 + i }; };
/** Fields in the view's order, without the hidden ones. The first field always shows. */
export function shownFields(t: Table, v: TableView, all = false): { f: TableColumn; k: number }[] {
  const list = t.columns.map((f, i) => ({ f, k: t.ref.c1 + i })), first = list.shift()!, ord = v.order ?? []; list.sort((a, b) => { const x = ord.indexOf(a.f.id), y = ord.indexOf(b.f.id); return (x < 0 ? 1e4 : x) - (y < 0 ? 1e4 : y) || a.k - b.k; });
  return [first, ...(all ? list : list.filter((x) => !v.hidden?.includes(x.f.id)))];
}
export const canWrite = (c: Controller, f: TableColumn) => !c.readOnly && !isReadOnlyField(f.type) && !f.formula;
const write = (c: Controller, s: Sheet, r: number, k: number, label: string, fn: () => void) => { const f = fieldAt(s, r, k) ?? s.tableAt(r, k)?.columns[k - s.tableAt(r, k)!.ref.c1]; if (!c.guard([cellRange(r, k)], s)) return false; if (f && !canWrite(c, f)) { c.toast(`"${f.name}" is a computed column.`); return false; } return c.run(() => c.wb.transact(label, () => { fn(); afterTableEdit(s, cellRange(r, k)); })); };
export const setCell = (c: Controller, s: Sheet, r: number, k: number, v: Scalar) => write(c, s, r, k, 'Edit Record', () => setValue(s, r, k, v));
export const typeCell = (c: Controller, s: Sheet, r: number, k: number, text: string) => { const f = s.tableAt(r, k)?.columns[k - s.tableAt(r, k)!.ref.c1]; return write(c, s, r, k, 'Edit Record', () => { if (f?.type) setInput(s, r, k, text); else setInput(s, r, k, text); }); };
export const setNames = (c: Controller, s: Sheet, r: number, k: number, names: string[]) => write(c, s, r, k, 'Edit Record', () => { const f = fieldAt(s, r, k)!; if (f.type === 'link') { setLinks(s, f, r, k, names); return; } const n = /Select$/.test(f.type!) ? ensureOptions(s, f, names) : names; setValue(s, r, k, n.length ? n.join(', ') : null); });
export const setFiles = (c: Controller, s: Sheet, r: number, k: number, files: Attachment[]) => write(c, s, r, k, 'Attachments', () => c.putFiles(s, r, k, files));
export const filesOf = (s: Sheet, r: number, k: number): Attachment[] => s.cell(r, k)?.x?.files ?? [];
/** Only addresses a browser can safely load. */
export const safeUrl = (u: string) => (/^(https?:|blob:|data:)/i.test(u) || /^[/.]/.test(u) ? u : undefined);
export const isImg = (a: Attachment) => a.type.startsWith('image/');
export const optionColor = (f: TableColumn, name: string) => f.options?.options?.find((o) => o.name.toLowerCase() === name.toLowerCase())?.color ?? (name ? OPTION_COLORS[[...name].reduce((n, ch) => n + ch.charCodeAt(0), 0) % OPTION_COLORS.length] : '#dfe3e8');
export const recordName = (s: Sheet, t: Table, r: number) => displayText(s, r, t.ref.c1) || 'Unnamed record';
/** Colour of a record from the view's colour field. */
export const recordColor = (x: ViewCtx, r: number): string | undefined => { const q = col(x.t, x.v.colorBy); if (!q) return; const n = displayText(x.s, r, q.k); return n ? optionColor(q.f, splitMulti(n)[0] ?? n) : undefined; };
export const dateText = (n: number, o: Intl.DateTimeFormatOptions = { month: 'short', day: 'numeric' }) => { const p = serialToParts(Math.floor(n)); return new Date(p.y, p.m - 1, p.d).toLocaleDateString([], o); };
export const todaySerial = () => Math.floor(dateToSerial(new Date()));

export function Thumb({ a, size, onClick }: { a: Attachment; size?: number; onClick?: () => void }) {
  const u = safeUrl(a.thumbnail ?? a.url), b = fileBadge(a), [bad, setBad] = useState(false), body = isImg(a) && u && !bad ? <img src={u} alt="" draggable={false} loading="lazy" onError={() => setBad(true)} /> : <span className="xts-badge" style={{ background: b.color }}>{b.label}</span>, st = size ? { height: size, minWidth: size } : undefined;
  return onClick ? <button type="button" className="xts-thumb" style={st} title={a.name} aria-label={`Open ${a.name}`} onClick={(e) => { e.stopPropagation(); onClick(); }}>{body}</button> : <span className="xts-thumb" style={st} title={a.name}>{body}</span>;
}
export function Stars({ n, max, icon, onPick, size = 15, label }: { label?: string; n: number; max: number; icon?: string; onPick?: (n: number | null) => void; size?: number }) {
  const [hot, setHot] = useState(0), g = { star: 'star', heart: 'heart', flag: 'flag', thumb: 'thumbs-up' }[icon ?? 'star'] as 'star';
  return <span className="xts-stars" role={onPick ? 'group' : 'img'} aria-label={onPick ? label : `${n} of ${max}`} onMouseLeave={() => setHot(0)}>{Array.from({ length: max }, (_, i) => { const on = i < (hot || n), el = <Icon name={g} size={size} style={{ fill: on ? '#e8a200' : 'none', color: on ? '#e8a200' : 'var(--xline2)' }} />; return onPick ? <button key={i} type="button" aria-label={`${label ? label + ': ' : ''}${i + 1} of ${max}`} aria-pressed={i < n} onMouseEnter={() => setHot(i + 1)} onClick={(e) => { e.stopPropagation(); onPick(n === i + 1 ? null : i + 1); }}>{el}</button> : i < n ? <span key={i}>{el}</span> : null; })}</span>;
}
/** Read-only rendering of one field. */
export function FieldValue({ c, s, r, k, f, line = true }: { c: Controller; s: Sheet; r: number; k: number; f: TableColumn; line?: boolean }): ReactNode {
  const v = s.value(r, k), text = displayText(s, r, k), o = f.options ?? {};
  switch (f.type) {
    case 'checkbox': return <Tick on={v === true} label={f.name} onChange={canWrite(c, f) ? (x) => setCell(c, s, r, k, x) : undefined} />;
    case 'rating': return <Stars n={typeof v === 'number' ? v : 0} max={o.max ?? 5} icon={o.ratingIcon} />;
    case 'attachment': { const fs = filesOf(s, r, k); return <span className="xts-files">{fs.map((a, i) => <Thumb key={a.id} a={a} onClick={() => { c.viewer = { files: fs, index: i }; c.notify(); }} />)}</span>; }
    case 'singleSelect': return text ? <span className="xts-chip" style={{ background: optionColor(f, text) }}>{text}</span> : null;
    case 'multiSelect': return <span className="xts-chips">{splitMulti(v).map((n) => <span key={n} className="xts-chip" style={{ background: optionColor(f, n) }}>{n}</span>)}</span>;
    case 'user': return <span className="xts-chips">{splitMulti(v).map((n) => <span key={n} className="xts-person"><Avatar name={n} />{n}</span>)}</span>;
    case 'createdBy': case 'modifiedBy': return text ? <span className="xts-person"><Avatar name={text} />{text}</span> : null;
    case 'link': return <span className="xts-chips">{linksOf(s, f, r, k).map((n, i) => <button key={i} type="button" className="xts-chip xts-linkchip" onClick={(e) => { e.stopPropagation(); openLinked(c, s, r, k, n.name, i); }}>{n.name}</button>)}</span>;
    case 'progress': { const p = Math.max(0, Math.min(1, typeof v === 'number' ? v : 0)); return v === null ? null : <span className="xts-prog"><i><b style={{ width: `${p * 100}%` }} /></i>{Math.round(p * 100)}%</span>; }
    case 'button': return <button type="button" className="xts-button xts-small" onClick={(e) => { e.stopPropagation(); press(c, s, r, k); }}>{o.buttonLabel || f.name}</button>;
    case 'url': case 'email': case 'phone': { if (!text) return null; const h = f.type === 'email' ? 'mailto:' + text : f.type === 'phone' ? 'tel:' + text.replace(/[^\d+]/g, '') : /^https?:\/\//i.test(text) ? text : 'https://' + text; return <a className="xts-a" href={h} target="_blank" rel="noopener noreferrer" onClick={(e) => e.stopPropagation()}>{text}</a>; }
    default: return <span className={line ? undefined : 'xts-wrap'} style={v instanceof CellError ? { color: 'var(--xerr)' } : undefined}>{text}</span>;
  }
}
const at = (c: Controller, s: Sheet, r: number, k: number, fn: () => void) => { const old = c.sheet; if (old !== s) { c.sheet = s; try { fn(); } finally { c.sheet = old; } c.notify(); } else fn(); void r; void k; };
const press = (c: Controller, s: Sheet, r: number, k: number) => at(c, s, r, k, () => c.exec('pressButton', { r, c: k }));
export const openLinked = (c: Controller, s: Sheet, r: number, k: number, name: string, index?: number) => at(c, s, r, k, () => c.exec('openLinked', { r, c: k, name, index }));
/** What a picker shows as chosen: names, or keys of linked records. */
export const chosen = (s: Sheet, f: TableColumn, r: number, k: number): string[] => (f.type === 'link' ? linksOf(s, f, r, k).map((q) => (q.row >= 0 ? linkKey(q.row, q.name) : q.name)) : partsOf(s, f, s.value(r, k)));
export const Tick = ({ on, onChange, label }: { on: boolean; onChange?: (v: boolean) => void; label: string }) => <input type="checkbox" className="xts-tick" aria-label={label} checked={on} disabled={!onChange} onClick={(e) => e.stopPropagation()} onChange={(e) => onChange?.(e.target.checked)} />;

/** Where a field editor reads and writes: a record on the sheet, or a draft in a form. */
export interface Slot { f: TableColumn; value: Scalar; text: string; edit: string; files: Attachment[]; set: (v: Scalar) => void; type: (t: string) => void; names: (n: string[]) => void; putFiles: (f: Attachment[]) => void; /** Chosen options, or keys of linked records. */ parts: string[]; ro?: boolean; show: ReactNode; /** Reserve the place for files that are still being read or uploaded. */ hold: () => (l: Attachment[]) => void }
export const slotOf = (c: Controller, s: Sheet, r: number, k: number, f: TableColumn, at?: Place): Slot => {
  // `at` follows the record: whatever others insert or delete meanwhile, the entry goes to the record it was made for
  const go = (fn: (r: number, k: number) => void) => { if (!at) { fn(r, k); return; } if (at.gone) { c.toast('This record was deleted, so your last entry was not saved.', 'error'); return; } const t = s.tableAt(at.r, at.c), i = t ? t.columns.findIndex((q) => q.id === f.id) : -1; if (t && i >= 0) fn(at.r, t.ref.c1 + i); };
  return { f, value: s.value(r, k), text: displayText(s, r, k), edit: editText(s, r, k), files: filesOf(s, r, k), set: (v) => go((r, k) => setCell(c, s, r, k, v)), type: (t) => go((r, k) => typeCell(c, s, r, k, t)), names: (n) => go((r, k) => setNames(c, s, r, k, n)), putFiles: (l) => go((r, k) => setFiles(c, s, r, k, l)), hold: () => holdFiles(c, s, r, k), parts: chosen(s, f, r, k), ro: !canWrite(c, f), show: <FieldValue c={c} s={s} r={r} k={k} f={f} line={false} /> };
};
/** Add files to a cell once they have arrived, wherever it is by then. */
export const holdFiles = (c: Controller, s: Sheet, r: number, k: number) => { const p = c.wb.place(s, r, k); return (l: Attachment[]) => { p.release(); if (!l.length) return; if (p.gone) c.toast('The record was deleted, so the files were not attached.', 'error'); else setFiles(c, s, p.r, p.c, [...filesOf(s, p.r, p.c), ...l]); }; };

/** Full editor for one field, used by the record dialog and forms. */
export function FieldInput({ c, slot: x, id, invalid }: { c: Controller; slot: Slot; id: string; invalid?: boolean }) {
  const { f } = x, o = f.options ?? {};
  if (x.ro) return <div className="xts-ro" id={id}>{x.show || <span className="xts-hint">Empty</span>}</div>;
  switch (f.type) {
    case 'checkbox': return <input id={id} type="checkbox" className="xts-tick" checked={x.value === true} onChange={(e) => x.set(e.target.checked)} />;
    case 'rating': return <Stars n={typeof x.value === 'number' ? x.value : 0} max={o.max ?? 5} icon={o.ratingIcon} size={21} label={f.name} onPick={x.set} />;
    case 'progress': return <Slide x={x} id={id} />;
    case 'attachment': return <FileDrop c={c} files={x.files} onChange={x.putFiles} hold={x.hold} accept={o.accept} />;
    case 'singleSelect': case 'multiSelect': case 'user': case 'link': return <ChoiceBox c={c} x={x} id={id} invalid={invalid} />;
    case 'date': case 'datetime': return <DateBox x={x} id={id} invalid={invalid} />;
    default: return <DraftText id={id} value={x.edit} area={f.type === 'longText' || x.edit.includes('\n')} type={f.type === 'email' ? 'email' : f.type === 'url' ? 'url' : f.type === 'phone' ? 'tel' : 'text'} label={f.name} invalid={invalid} onCommit={x.type} />;
  }
}
/** Progress slider: one change per drag, not one per step. */
function Slide({ x, id }: { x: Slot; id: string }) {
  const [n, setN] = useState<number | null>(null), cur = useRef<number | null>(null), was = Math.round((typeof x.value === 'number' ? x.value : 0) * 100), now = n ?? was, done = () => { const k = cur.current; cur.current = null; setN(null); if (k !== null && k !== was) x.set(k / 100); }, last = useRef(done); last.current = done; useEffect(() => () => last.current(), []);
  return <span className="xts-line"><input id={id} type="range" min={0} max={100} aria-label={x.f.name} value={now} style={{ flex: 1 }} onChange={(e) => { cur.current = +e.target.value; setN(cur.current); }} onPointerUp={done} onBlur={done} /><span style={{ width: 40, textAlign: 'right' }}>{now}%</span></span>;
}
function DraftText({ value, onCommit, area, label, id, type, invalid }: { value: string; onCommit: (v: string) => void; area: boolean; label: string; id: string; type: string; invalid?: boolean }) {
  const [t, setT] = useState<string | null>(null), cur = useRef<string | null>(null), done = () => { const n = cur.current; cur.current = null; setT(null); if (n !== null && n !== value) onCommit(n); }, last = useRef(done); last.current = done; useEffect(() => () => last.current(), []);
  const p = { id, 'data-draft': t !== null || undefined, 'aria-label': label, 'aria-invalid': invalid || undefined, value: t ?? value, onBlur: done, onChange: (e: any) => { cur.current = e.target.value; setT(e.target.value); } };
  return area ? <textarea {...p} className={cx('xts-input xts-area', invalid && 'xts-invalid')} rows={4} /> : <input {...p} type={type} className={cx('xts-input', invalid && 'xts-invalid')} onKeyDown={(e) => { if (e.key === 'Enter') { done(); } }} />;
}
function ChoiceBox({ c, x, id, invalid }: { c: Controller; x: Slot; id: string; invalid?: boolean }) {
  const ref = useRef<HTMLButtonElement>(null), [open, setOpen] = useState(false), { f } = x, multi = f.type === 'multiSelect' || (f.type === 'link' && f.options?.multiple !== false) || (f.type === 'user' && !!f.options?.multiple), v = x.parts;
  return <><button ref={ref} id={id} type="button" className={cx('xts-input xts-choicebox', invalid && 'xts-invalid')} aria-haspopup="listbox" aria-expanded={open} aria-label={`${f.name}: ${v.map(linkName).join(', ') || 'none'}`} onClick={() => setOpen(true)}><span className="xts-chips xts-grow">{v.map((n) => f.type === 'user' ? <span key={n} className="xts-person"><Avatar name={n} />{n}</span> : <span key={n} className="xts-chip" style={{ background: f.type === 'link' ? undefined : optionColor(f, n) }}>{linkName(n)}</span>)}</span><Icon name="chevron-down" size={13} /></button>{open && <Popover anchor={ref.current} focus width={260} onClose={() => setOpen(false)}><ChoiceList options={fieldChoices(c, f, true)} value={v} multi={multi} create={/Select$/.test(f.type!)} user={f.type === 'user'} chips={f.type !== 'link'} onChange={x.names} onDone={() => { setOpen(false); ref.current?.focus(); }} /></Popover>}</>;
}
function DateBox({ x, id, invalid }: { x: Slot; id: string; invalid?: boolean }) {
  const ref = useRef<HTMLSpanElement>(null), [open, setOpen] = useState(false), n = typeof x.value === 'number' ? x.value : null, time = x.f.type === 'datetime', m = n === null ? 0 : Math.round((n % 1) * 1440);
  return <span ref={ref} className="xts-line"><span className="xts-grow" style={{ position: 'relative' }}><DraftText id={id} value={x.edit} area={false} type="text" label={x.f.name} invalid={invalid} onCommit={x.type} /></span><Btn icon="calendar" title={`Choose ${x.f.name}`} onClick={() => setOpen(!open)} />{open && <Popover anchor={ref.current} onClose={() => setOpen(false)}><Calendar value={n} onPick={(d) => { x.set(d + (n ?? 0) % 1); if (!time) setOpen(false); }} />{time && <div className="xts-pad"><input className="xts-input" type="time" aria-label="Time" value={`${String(Math.floor(m / 60)).padStart(2, '0')}:${String(m % 60).padStart(2, '0')}`} onChange={(e) => { const [a, b] = e.target.value.split(':').map(Number); x.set(Math.floor(n ?? todaySerial()) + ((a || 0) * 60 + (b || 0)) / 1440); }} /></div>}</Popover>}</span>;
}
/** Attachment list with drop target, paste, rename and remove. */
export function FileDrop({ c, files, onChange, hold, accept }: { c: Controller; files: Attachment[]; onChange: (f: Attachment[]) => void; hold: () => (l: Attachment[]) => void; accept?: string }) {
  const [hot, setHot] = useState(false), [busy, setBusy] = useState(0), [mv, setMv] = useState<string | null>(null);
  const add = async (l: File[]) => { if (!l.length) return; setBusy((n) => n + l.length); const put = hold(); put((await c.upload(l)).filter((a) => a !== null)); setBusy((n) => n - l.length); };
  return <div className={cx('xts-drop', hot && 'xts-hot')} onDragOver={(e) => { if (e.dataTransfer.types.includes('Files')) { e.preventDefault(); e.stopPropagation(); setHot(true); } }} onDragLeave={() => setHot(false)} onDrop={(e) => { if (!e.dataTransfer.files.length) return; e.preventDefault(); e.stopPropagation(); setHot(false); void add([...e.dataTransfer.files]); }} onPaste={(e) => { const l = [...e.clipboardData.files]; if (l.length) { e.preventDefault(); e.stopPropagation(); void add(l); } }}>
    {files.map((a, i) => <figure key={a.id} className={cx('xts-file-card', mv === a.id && 'xts-drag')} draggable={files.length > 1} onDragStart={(e) => { setMv(a.id); e.dataTransfer.effectAllowed = 'move'; e.dataTransfer.setData('text/plain', a.name); }} onDragEnd={() => setMv(null)} onDragOver={(e) => { if (mv) { e.preventDefault(); e.stopPropagation(); } }} onDrop={(e) => { if (!mv) return; e.preventDefault(); e.stopPropagation(); const l = files.slice(), from = l.findIndex((q) => q.id === mv); if (from >= 0 && from !== i) { const [q] = l.splice(from, 1); l.splice(i, 0, q); onChange(l); } setMv(null); }}><Thumb a={a} onClick={() => { c.viewer = { files, index: i }; c.notify(); }} /><figcaption title={a.name}><span>{a.name}</span><small>{fmtSize(a.size)}</small></figcaption><Btn icon="x" title={`Remove ${a.name}`} onClick={(e) => { const box = e.currentTarget.closest('.xts-drop'); onChange(files.filter((q) => q !== a)); requestAnimationFrame(() => (box?.querySelector('.xts-addfile') as HTMLElement | null)?.focus()); }} /></figure>)}
    <button type="button" className="xts-addfile" onClick={async () => add(await c.pickFiles(accept))}><Icon name="paperclip" />{busy ? `Adding ${busy} file${busy > 1 ? 's' : ''}…` : 'Attach files'}<small>or drop them here</small></button></div>;
}
/** Summary functions for a field, as shown under grouped grids. */
export const SUMMARIES: [string, string][] = [['none', 'None'], ['filled', 'Filled'], ['empty', 'Empty'], ['unique', 'Unique'], ['percentFilled', 'Percent filled'], ['sum', 'Sum'], ['average', 'Average'], ['median', 'Median'], ['min', 'Minimum'], ['max', 'Maximum'], ['range', 'Range'], ['checked', 'Checked'], ['unchecked', 'Unchecked']];
export function summarize(s: Sheet, rows: number[], k: number, f: TableColumn, fn: string): string {
  if (!fn || fn === 'none' || !rows.length) return ''; const v = rows.map((r) => s.value(r, k)), full = v.filter((x) => x !== null && x !== '' && x !== false), pc = (n: number) => `${Math.round((n / v.length) * 100)}%`, nums = v.filter((x): x is number => typeof x === 'number');
  switch (fn) { case 'filled': return `${full.length} filled`; case 'empty': return `${v.length - full.length} empty`; case 'unique': return `${new Set(full.map(String)).size} unique`; case 'percentFilled': return `${pc(full.length)} filled`; case 'checked': return `${full.length} checked`; case 'unchecked': return `${v.length - full.length} unchecked`; }
  if (!nums.length) return '–'; const so = [...nums].sort((a, b) => a - b), n = fn === 'sum' ? nums.reduce((a, b) => a + b, 0) : fn === 'average' ? nums.reduce((a, b) => a + b, 0) / nums.length : fn === 'min' ? so[0] : fn === 'max' ? so[so.length - 1] : fn === 'range' ? so[so.length - 1] - so[0] : so.length % 2 ? so[(so.length - 1) / 2] : (so[so.length / 2 - 1] + so[so.length / 2]) / 2;
  if (/^date/.test(f.type ?? '')) return fn === 'range' ? `${Math.round(n)} days` : dateText(n, { year: 'numeric', month: 'short', day: 'numeric' }); if (f.type === 'progress') return `${Math.round(n * 100)}%`;
  return formatLike(s, rows, k, +n.toPrecision(12));
}
/** State that outlives a view while it is closed, e.g. a half-filled form. */
const kept = new WeakMap<Controller, Map<string, { v: unknown; subs: Set<() => void> }>>();
export function useKept<T>(c: Controller, key: string, init: () => T): [T, (v: T | ((o: T) => T)) => void] {
  let m = kept.get(c); if (!m) kept.set(c, (m = new Map())); let e = m.get(key); if (!e) m.set(key, (e = { v: init(), subs: new Set() })); const x = e, [, tick] = useState(0);
  useEffect(() => { const f = () => tick((n) => n + 1); x.subs.add(f); return () => { x.subs.delete(f); }; }, [x]);
  return [x.v as T, (n) => { x.v = typeof n === 'function' ? (n as (o: T) => T)(x.v as T) : n; for (const f of x.subs) f(); }];
}
/** After an action moves a card or event, put the focus back on it. */
export function useRefocus(root: React.RefObject<HTMLElement | null>) { const want = useRef<number | null>(null); useEffect(() => { if (want.current === null) return; const el = root.current?.querySelector<HTMLElement>(`[data-r="${want.current}"]`); want.current = null; el?.focus(); }); return (r: number) => { want.current = r; }; }
/** Records in the order a view shows them, groups included. */
export function shownOrder(x: ViewCtx): number[] { const keys = x.v.type === 'grid' ? x.v.groupBy ?? [] : x.v.type === 'timeline' ? (x.v.groupBy ?? []).slice(0, 1) : [], walk = (l: number[], d: number): number[] => (d === keys.length ? l : col(x.t, keys[d].column) ? groupBy(x, l, keys[d].column, keys[d].desc).flatMap((g) => walk(g.rows, d + 1)) : walk(l, d + 1)); return walk(x.rows, 0); }
import { cellFormat } from '../../core/display.js';
import { formatValue } from '../../core/numfmt.js';
const formatLike = (s: Sheet, rows: number[], k: number, n: number) => formatValue(n, cellFormat(s, rows[0], k) ?? (Number.isInteger(n) ? undefined : '#,##0.##'), s.wb.locale).text.trim();
export interface Group { key: string; path: string; label: string; f: TableColumn; k: number; value: Scalar; rows: number[]; depth: number }
/** Records split by the values of a field, options in their defined order, blanks last. */
export function groupBy(x: ViewCtx, rows: number[], key: string, desc?: boolean, depth = 0, path = ''): Group[] {
  const q = col(x.t, key); if (!q) return []; const m = new Map<string, Group>(); for (const r of rows) { const l = displayText(x.s, r, q.k); let g = m.get(l); if (!g) m.set(l, (g = { key: l, path: `${path}/${q.f.id}:${l}`, label: q.f.type === 'checkbox' ? (l === 'TRUE' ? 'Checked' : 'Unchecked') : l || '(Empty)', f: q.f, k: q.k, value: x.s.value(r, q.k), rows: [], depth })); g.rows.push(r); }
  const ord = new Map((q.f.options?.options ?? []).map((o, i) => [o.name, i])), l = [...m.values()].sort((a, b) => { if (!a.key || !b.key) return a.key ? -1 : b.key ? 1 : 0; const i = ord.get(a.key), j = ord.get(b.key), d = i !== undefined || j !== undefined ? (i ?? 1e6) - (j ?? 1e6) : typeof a.value === 'number' && typeof b.value === 'number' ? a.value - b.value : a.key.localeCompare(b.key, undefined, { numeric: true }); return desc ? -d : d; }); return l;
}
/** Only as many children as fit are mounted; more load while scrolling near the end. */
export function useMore(total: number, step = 60): [number, (el: HTMLElement | null) => void] {
  const [n, setN] = useState(step), ob = useRef<IntersectionObserver | null>(null), ref = useRef((el: HTMLElement | null) => { ob.current?.disconnect(); ob.current = null; if (el && typeof IntersectionObserver !== 'undefined') { ob.current = new IntersectionObserver((e) => { if (e.some((q) => q.isIntersecting)) setN((k) => k + step); }, { rootMargin: '300px' }); ob.current.observe(el); } }); return [Math.min(n, total), ref.current];
}
export const newRecord = (x: ViewCtx, values: Record<string, Scalar> = {}, open = false, row?: number) => x.c.exec('addRecord', { table: x.t.id, values, open, row });
export const openRecord = (x: ViewCtx, r: number) => { x.c.exec('expandRecord', { table: x.t.id, row: r }); };
export const recordMenu = (x: ViewCtx, r: number) => [{ label: 'Expand record', icon: 'maximize-2' as const, run: () => openRecord(x, r) }, !x.c.readOnly && { label: 'Duplicate record', icon: 'copy' as const, run: () => x.c.exec('duplicateRecord', { table: x.t.id, row: r }) }, '-' as const, !x.c.readOnly && { label: 'Delete record', icon: 'trash-2' as const, danger: true, run: () => x.c.exec('deleteRecords', { table: x.t.id, rows: [r] }) }];
/** Card for kanban and gallery views. */
export function Card({ x, r, cover, fields, onKey, drag, style }: { x: ViewCtx; r: number; cover: boolean; fields: { f: TableColumn; k: number }[]; onKey?: (e: React.KeyboardEvent) => void; drag?: React.HTMLAttributes<HTMLElement> & { draggable?: boolean }; style?: CSSProperties }) {
  const { c, s, t, v } = x, cv = cover ? col(t, v.cover) : null, img = cv ? filesOf(s, r, cv.k) : [], hero = img.find(isImg) ?? img[0], bar = recordColor(x, r);
  return <article className="xts-kcard" data-r={r} tabIndex={0} aria-label={recordName(s, t, r)} style={style} {...drag} onClick={() => openRecord(x, r)} onContextMenu={(e) => { e.preventDefault(); c.openMenu({ type: 'custom', x: e.clientX, y: e.clientY, items: recordMenu(x, r) }); }} onKeyDown={(e) => { if (e.target !== e.currentTarget) return; if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); openRecord(x, r); } else onKey?.(e); }}>
    {bar && <i className="xts-kbar" style={{ background: bar }} />}{hero && <div className={cx('xts-cover', v.coverFit === 'contain' && 'xts-contain')}><Thumb a={hero} />{img.length > 1 && <small>+{img.length - 1}</small>}</div>}{cover && cv && !hero && v.type === 'gallery' && <div className="xts-cover xts-nocover"><Icon name="image" size={22} /></div>}
    <h3>{recordName(s, t, r)}</h3>{fields.map(({ f, k }) => { const val = s.value(r, k); if (f.type !== 'checkbox' && f.type !== 'button' && (val === null || val === '')) return null; return <div key={f.id} className="xts-kf"><small>{f.name}</small><div><FieldValue c={c} s={s} r={r} k={k} f={f} /></div></div>; })}</article>;
}
export type { Range };
