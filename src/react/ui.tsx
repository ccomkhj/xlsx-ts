import { createContext, useCallback, useContext, useEffect, useLayoutEffect, useRef, useState, useSyncExternalStore, type CSSProperties, type KeyboardEvent as RKey, type ReactNode, type RefObject } from 'react';
import { createPortal } from 'react-dom';
import { rangeName, type Range } from '../core/address.js';
import { THEME, type Palette } from '../core/tables.js';
import type { Skin } from '../core/themes.js';
import { resolveColor } from './grid/colors.js';
import { absRef } from './commands.js';
import type { HostLook } from './grid/embed.js';
import type { Controller } from './controller.js';
import { ICONS, type IconName } from './icons.js';
import { keyLabel } from './keyboard.js';

export interface UiContext { ctl: Controller; dark: boolean; accent: string; skin?: Skin | null; palette?: Palette; portal: HTMLElement | null; /** Look of the page, when only the cells are shown. */ host?: HostLook | null }
export const Ctx = createContext<UiContext>(null as unknown as UiContext);
export const useUi = () => useContext(Ctx);
/** Controller of the surrounding spreadsheet; re-renders on every change. */
export function useCtl(): Controller { const { ctl } = useContext(Ctx); useSyncExternalStore(ctl.subscribe, () => ctl.tick, () => 0); return ctl; }
/** Arrow keys, Home and End move through the rows of a list; Enter or Space presses the row, or does `enter`. */
export const listKeys = (e: { key: string; target: EventTarget; currentTarget: HTMLElement; preventDefault(): void; stopPropagation(): void }, enter?: () => void) => {
  const l = [...e.currentTarget.children].filter((x) => x.hasAttribute('tabindex')) as HTMLElement[], i = l.indexOf(e.target as HTMLElement); if (i < 0) return;
  const to = e.key === 'ArrowDown' ? i + 1 : e.key === 'ArrowUp' ? i - 1 : e.key === 'Home' ? 0 : e.key === 'End' ? l.length - 1 : -2; if (to === -2 && e.key !== 'Enter' && e.key !== ' ') return;
  e.preventDefault(); e.stopPropagation(); if (to === -2) { if (enter && e.key === 'Enter') enter(); else l[i].click(); } else l[Math.max(0, Math.min(l.length - 1, to))].focus();
};
export const cx = (...a: (string | false | null | undefined)[]) => a.filter(Boolean).join(' ');

export const Icon = ({ name, size = 16, className, style }: { name: IconName; size?: number; className?: string; style?: CSSProperties }) => (
  <svg className={cx('xts-icon', className)} style={style} width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={size > 18 ? 1.6 : 1.9} strokeLinecap="round" strokeLinejoin="round" aria-hidden="true" dangerouslySetInnerHTML={{ __html: ICONS[name] }} />
);
const keep = (e: { preventDefault(): void }) => e.preventDefault();
export interface BtnProps { icon?: IconName; label?: ReactNode; title: string; hint?: string; on?: boolean; disabled?: boolean; onClick?: (e: React.MouseEvent<HTMLElement>) => void; onDoubleClick?: () => void; className?: string; caret?: boolean; children?: ReactNode; big?: boolean; expanded?: boolean; innerRef?: RefObject<HTMLButtonElement | null> }
/** Toolbar button. It never takes focus from the grid when clicked. */
export const Btn = ({ icon, label, title, hint, on, disabled, onClick, onDoubleClick, className, caret, children, big, expanded, innerRef }: BtnProps) => (
  <button ref={innerRef} type="button" className={cx('xts-btn', big && 'xts-btn-big', on && 'xts-on', className)} title={hint ? `${title} (${keyLabel(hint)})` : title} aria-label={title} aria-pressed={on === undefined ? undefined : on} aria-expanded={expanded} disabled={disabled} onMouseDown={keep} onClick={onClick} onDoubleClick={onDoubleClick}>
    {icon && <Icon name={icon} size={big ? 22 : 16} />}{label !== undefined && <span>{label}</span>}{children}{caret && <Icon name="chevron-down" size={11} className="xts-caret" />}
  </button>
);

const stop = (e: { stopPropagation(): void }) => e.stopPropagation();
/** React events cross portals; keep them from the component that opened the surface. */
const contain = { onPointerDown: stop, onMouseDown: stop, onClick: stop, onDoubleClick: stop, onKeyDown: stop, onDragOver: stop, onDrop: stop, onCopy: stop, onCut: stop, onPaste: stop };
/** Fixed-position surface that stays on screen, closes on outside press or Escape. */
export function Popover({ x, y, onClose, children, className, right, anchor, focus, width, role = 'dialog', label }: { x?: number; y?: number; anchor?: HTMLElement | null; onClose: () => void; children: ReactNode; className?: string; right?: boolean; focus?: boolean; width?: number; role?: string; label?: string }) {
  const { portal } = useUi(), ref = useRef<HTMLDivElement>(null), [pos, setPos] = useState<{ left: number; top: number; maxHeight: number } | null>(null), close = useRef(onClose); close.current = onClose;
  useLayoutEffect(() => {
    const place = () => {
      const el = ref.current; if (!el) return; const b = anchor?.getBoundingClientRect(), W = window.innerWidth, H = window.innerHeight, w = el.offsetWidth, h = el.scrollHeight + 2, top0 = b ? b.bottom + 3 : y!, x0 = b ? (right ? b.right - w : b.left) : right ? x! - w : x!;
      const above = b ? b.top - 3 : y!, below = H - top0 - 8, up = h > below && above - 8 > below, maxHeight = Math.max(120, up ? above - 8 : below), hh = Math.min(h, maxHeight); let top = up ? above - hh : top0; if (!b && h > below && !up) top = Math.max(8, H - 8 - h);
      const next = { left: Math.max(8, Math.min(W - w - 8, x0)), top, maxHeight: !b && !up ? Math.max(maxHeight, Math.min(h, H - 16)) : maxHeight }; setPos((o) => (o && o.left === next.left && o.top === next.top && o.maxHeight === next.maxHeight ? o : next));
    };
    place(); const ro = new ResizeObserver(place); if (ref.current?.firstElementChild) ro.observe(ref.current.firstElementChild); window.addEventListener('resize', place); return () => { ro.disconnect(); window.removeEventListener('resize', place); };
  }, [x, y, anchor, right]);
  useEffect(() => {
    const down = (e: PointerEvent) => { const t = e.target as Node; if (ref.current?.contains(t) || anchor?.contains(t)) return; const p = (t as Element).closest?.('.xts-pop'); if (p && ref.current && (p.compareDocumentPosition(ref.current) & Node.DOCUMENT_POSITION_PRECEDING)) return; close.current(); };
    const key = (e: KeyboardEvent) => { if (e.key === 'Escape') { const all = document.querySelectorAll('.xts-pop'); if (all[all.length - 1] === ref.current) { e.stopPropagation(); e.preventDefault(); close.current(); } } };
    document.addEventListener('pointerdown', down, true); document.addEventListener('keydown', key, true); return () => { document.removeEventListener('pointerdown', down, true); document.removeEventListener('keydown', key, true); };
  }, [anchor]);
  useEffect(() => { if (focus) ((ref.current?.querySelector('[data-autofocus]') ?? ref.current?.querySelector('input,button,[tabindex]')) as HTMLElement | null)?.focus({ preventScroll: true }); }, []);
  const el = <div ref={ref} role={role} aria-label={label} className={cx('xts-pop', className)} style={{ ...(pos ?? { left: x ?? 0, top: y ?? 0, opacity: 0 }), width }} onContextMenu={keep} {...contain}><div>{children}</div></div>;
  return portal ? createPortal(el, portal) : el;
}
/** Button that opens a popover. */
export function Drop({ children, width, className, popClass, popLabel, right, ...b }: Omit<BtnProps, 'children'> & { children: any; width?: number; popClass?: string; popLabel?: string; right?: boolean }) {
  const [open, setOpen] = useState(false), ref = useRef<HTMLButtonElement>(null), close = useCallback(() => setOpen(false), []);
  return (<><Btn {...b} innerRef={ref} className={cx(className, open && 'xts-open')} caret={b.caret ?? true} expanded={open} onClick={() => setOpen(!open)} />{open && <Popover anchor={ref.current} onClose={close} width={width} className={popClass} label={popLabel ?? b.title} right={right}>{typeof children === 'function' ? children(close) : <div onClick={close}>{children}</div>}</Popover>}</>);
}
/** Default action plus a drop-down of variants. */
export const Split = ({ onClick, children, width, menuTitle, ...b }: Omit<BtnProps, 'children'> & { children: any; width?: number; menuTitle?: string }) => (<span className="xts-split"><Btn {...b} onClick={onClick} /><Drop title={menuTitle ?? `${b.title} options`} className="xts-split-arrow" disabled={b.disabled} width={width}>{children}</Drop></span>);

export type MenuItem = { label: ReactNode; icon?: IconName; swatch?: ReactNode; hint?: string; on?: boolean; danger?: boolean; disabled?: boolean; run?: () => void; sub?: Items; key?: string } | '-' | { title: string } | null | false | undefined;
export type Items = MenuItem[];
/** Vertical menu with keyboard navigation and submenus. */
export function Menu({ items, onDone, focus, label }: { items: Items; onDone: () => void; focus?: boolean; label?: string }) {
  const ref = useRef<HTMLDivElement>(null), [sub, setSub] = useState<{ i: number; el: HTMLElement } | null>(null), timer = useRef(0);
  useEffect(() => { if (focus) (ref.current?.querySelector('[role^=menuitem]:not([aria-disabled=true])') as HTMLElement | null)?.focus({ preventScroll: true }); }, []);
  const list = items.filter((x, i, a) => x && !(x === '-' && (i === 0 || a[i - 1] === '-' || !a.slice(0, i).some((q) => q && q !== '-')))) as Exclude<MenuItem, null | false | undefined>[];
  const key = (e: RKey) => {
    const el = [...(ref.current?.querySelectorAll<HTMLElement>(':scope>[role^=menuitem]:not([aria-disabled=true])') ?? [])], i = el.indexOf(document.activeElement as HTMLElement); let n = -1;
    if (e.key === 'ArrowDown') n = (i + 1) % el.length; else if (e.key === 'ArrowUp') n = (i + el.length - 1) % el.length; else if (e.key === 'Home') n = 0; else if (e.key === 'End') n = el.length - 1; else if (e.key === 'ArrowRight' && i >= 0) { const it = list[+el[i].dataset.i!]; if (typeof it === 'object' && 'sub' in it && it.sub) setSub({ i: +el[i].dataset.i!, el: el[i] }); else return; } else if (e.key === 'ArrowLeft' && focus === undefined) { onDone(); }
    else if (e.key === 'Enter' || e.key === ' ') { el[i]?.click(); } else if (e.key.length === 1) { const q = e.key.toLowerCase(), k = [...el.slice(i + 1), ...el.slice(0, i + 1)].find((x) => x.textContent?.trim().toLowerCase().startsWith(q)); if (k) k.focus(); return; } else return;
    e.preventDefault(); e.stopPropagation(); if (n >= 0) el[n]?.focus();
  };
  return (
    <div ref={ref} className="xts-menu" role="menu" aria-label={label} onKeyDown={key}>
      {list.map((it, i) => it === '-' ? <div key={i} className="xts-menu-sep" role="separator" /> : 'title' in it ? <div key={i} className="xts-menu-title">{it.title}</div> : (
        <div key={it.key ?? i} data-i={i} role={it.on === undefined ? 'menuitem' : 'menuitemcheckbox'} aria-checked={it.on} aria-disabled={it.disabled || undefined} aria-haspopup={it.sub ? 'menu' : undefined} tabIndex={-1} className={cx('xts-menu-item', it.danger && 'xts-danger', sub?.i === i && 'xts-open')} onMouseDown={keep}
          onMouseEnter={(e) => { const el = e.currentTarget; clearTimeout(timer.current); timer.current = window.setTimeout(() => setSub(it.sub ? { i, el } : null), it.sub ? 90 : 160); }}
          onClick={(e) => { e.stopPropagation(); if (it.disabled) return; if (it.sub) { setSub({ i, el: e.currentTarget }); return; } onDone(); it.run?.(); }}>
          <span className="xts-menu-ic">{it.on ? <Icon name="check" size={14} /> : it.swatch ?? (it.icon && <Icon name={it.icon} size={15} />)}</span><span className="xts-menu-label">{it.label}</span>{it.hint && <span className="xts-menu-hint">{keyLabel(it.hint)}</span>}{it.sub && <Icon name="chevron-right" size={13} className="xts-menu-hint" />}
        </div>))}
      {sub && (() => { const it = list[sub.i]; if (typeof it !== 'object' || !('sub' in it) || !it.sub) return null; const b = sub.el.getBoundingClientRect(), flip = b.right + 230 > window.innerWidth; return <Popover x={flip ? b.left + 2 : b.right - 2} right={flip} y={b.top - 5} onClose={() => setSub(null)} role="presentation"><Menu items={it.sub} onDone={onDone} /></Popover>; })()}
    </div>
  );
}
export const DropMenu = ({ items, ...b }: Omit<BtnProps, 'children'> & { items: Items | (() => Items); right?: boolean; width?: number }) => <Drop {...b}>{(close: () => void) => <Menu items={typeof items === 'function' ? items() : items} onDone={close} />}</Drop>;

// ---- form controls -------------------------------------------------------------------------------------------------
/** Text box that commits on Enter or blur. */
export function Commit({ value, onCommit, className, title, list, width, disabled }: { value: string; onCommit: (v: string) => void; className?: string; title: string; list?: string[]; width?: number; disabled?: boolean }) {
  const [t, setT] = useState<string | null>(null), ctl = useUi().ctl, skip = useRef(false);
  return <input className={cx('xts-input', className)} style={{ width }} title={title} aria-label={title} disabled={disabled} value={t ?? value} list={list ? undefined : undefined} onFocus={(e) => { skip.current = false; setT(value); e.target.select(); }} onChange={(e) => setT(e.target.value)}
    onKeyDown={(e) => { if (e.key === 'Enter') { skip.current = true; const v = t ?? value; setT(null); onCommit(v); ctl.focus(); e.preventDefault(); } else if (e.key === 'Escape') { skip.current = true; setT(null); ctl.focus(); } e.stopPropagation(); }} onBlur={() => { if (!skip.current && t !== null && t !== value) onCommit(t); setT(null); }} />;
}
export const Field = ({ label, children, row, hint }: { label: ReactNode; children: ReactNode; row?: boolean; hint?: ReactNode }) => (<label className={cx('xts-field', row && 'xts-field-row')}><span className="xts-field-label">{label}</span>{children}{hint && <span className="xts-hint">{hint}</span>}</label>);
/** A labelled group of several controls. */
export const Fields = ({ label, children }: { label: string; children: ReactNode }) => (<div className="xts-field" role="group" aria-label={label}><span className="xts-field-label" aria-hidden="true">{label}</span>{children}</div>);
export const Check = ({ on, onChange, children, disabled, k }: { on: boolean; onChange: (v: boolean) => void; children: ReactNode; disabled?: boolean; k?: string }) => (<label className={cx('xts-check', disabled && 'xts-disabled')}><input type="checkbox" checked={on} disabled={disabled} onChange={(e) => onChange(e.target.checked)} data-key={k} /><span>{hot(children, k)}</span></label>);
export const Radio = ({ on, onChange, children, name, k }: { on: boolean; onChange: () => void; children: ReactNode; name: string; /** Letter that chooses it while the dialog is open. */ k?: string }) => (<label className="xts-check"><input type="radio" name={name} checked={on} onChange={onChange} data-key={k} /><span>{hot(children, k)}</span></label>);
/** Underline the shortcut letter of a label. */
const hot = (t: ReactNode, k?: string): ReactNode => { const i = k && typeof t === 'string' ? t.toLowerCase().indexOf(k.toLowerCase()) : -1; return i < 0 ? t : <>{(t as string).slice(0, i)}<u>{(t as string)[i]}</u>{(t as string).slice(i + 1)}</>; };
export const Pick = <T extends string | number>({ value, onChange, options, title, width, disabled }: { value: T; onChange: (v: T) => void; options: readonly (readonly [T, string])[]; title: string; width?: number; disabled?: boolean }) => (
  <select className="xts-input xts-select" style={width ? { width, flex: 'none' } : undefined} aria-label={title} title={title} value={String(value)} disabled={disabled} onChange={(e) => { const o = options.find((x) => String(x[0]) === e.target.value); if (o) onChange(o[0]); }} onKeyDown={(e) => { if (e.key !== 'Escape' && e.key !== 'Tab') e.stopPropagation(); }}>{options.map(([v, l]) => <option key={String(v)} value={String(v)}>{l}</option>)}</select>
);
export const Text = ({ value, onChange, title, placeholder, auto, width, type = 'text', onEnter, area, invalid }: { value: string; onChange: (v: string) => void; title: string; placeholder?: string; auto?: boolean; width?: number | string; type?: string; onEnter?: () => void; area?: number; invalid?: boolean }) =>
  area ? <textarea className="xts-input xts-area" rows={area} aria-label={title} placeholder={placeholder} value={value} data-autofocus={auto || undefined} onChange={(e) => onChange(e.target.value)} onKeyDown={(e) => { if (e.key !== 'Escape' && e.key !== 'Tab') e.stopPropagation(); }} />
    : <input className={cx('xts-input', invalid && 'xts-invalid')} style={width ? { width, flex: 'none' } : undefined} type={type} aria-label={title} aria-invalid={invalid || undefined} placeholder={placeholder} value={value} data-autofocus={auto || undefined} onChange={(e) => onChange(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter' && onEnter) { e.preventDefault(); e.stopPropagation(); onEnter(); } }} />;
export const Seg = <T extends string>({ value, onChange, options, label, keys }: { value: T; onChange: (v: T) => void; options: readonly (readonly [T, ReactNode])[]; label: string; keys?: string }) => (<div className="xts-seg" role="radiogroup" aria-label={label}>{options.map(([v, l], i) => <button key={v} type="button" role="radio" aria-checked={v === value} data-key={keys?.[i]} className={cx(v === value && 'xts-on')} onClick={() => onChange(v)}>{hot(l, keys?.[i])}</button>)}</div>);

/** The sheet and selection a dialog was opened for. */
export const useHome = (c: Controller) => useState(() => { const s = c.sheet, sel = c.sel; return { s, ranges: sel.ranges, r: sel.active.r, c: sel.active.c, back() { if (!c.wb.sheets.includes(s)) return; if (c.sheet !== s) c.activate(s); if (c.sel !== sel) { c.sel = sel; c.notify(); } } }; })[0];

/** Modal dialog. Children scroll; the footer stays. */
export function Dialog({ title, onClose, children, footer, width = 420, onOk, ok = 'OK', okDisabled, danger, cancel = 'Cancel', extra, passive }: { title: string; onClose: () => void; children: ReactNode; footer?: ReactNode; width?: number; onOk?: () => void; ok?: string; okDisabled?: boolean; danger?: boolean; cancel?: string | null; extra?: ReactNode; /** Leaves the grid usable, for picking ranges. */ passive?: boolean }) {
  const { portal, ctl } = useUi(), ref = useRef<HTMLDivElement>(null), [off, setOff] = useState({ x: 0, y: 0 }), home = useHome(ctl);
  // the grid stays usable behind a passive dialog: whatever was looked at or picked, it acts on the cells it was opened for
  if (passive) { const o = onOk, x = onClose; onOk = o && (() => { home.back(); o(); }); onClose = () => { home.back(); x(); }; if (ctl.dialog) ctl.dialog.home ??= home.s; }
  useEffect(() => { const el = ref.current?.querySelector('[data-autofocus]') as HTMLInputElement | null ?? ref.current?.querySelector('.xts-dialog-body input:not([type=radio]),.xts-dialog-body input[type=radio]:checked,.xts-dialog-body select,.xts-dialog-body textarea,.xts-primary:not(:disabled)') as HTMLElement | null ?? ref.current; el?.focus({ preventScroll: true }); if (el && 'select' in el && el.tagName === 'INPUT') (el as HTMLInputElement).select(); const late = setTimeout(() => { if (ref.current?.isConnected && !ref.current.contains(document.activeElement) && !(document.activeElement as HTMLElement | null)?.closest('.xts-dialog,.xts-pop')) el?.focus({ preventScroll: true }); }); /* a click elsewhere on the page that opened it takes the focus afterwards */ return () => clearTimeout(late); }, []);
  // Escape also works after focus was lost, e.g. when the focused control became disabled
  const shut = useRef(onClose); shut.current = onClose;
  useEffect(() => { const f = (e: KeyboardEvent) => { if (e.key !== 'Escape' || e.defaultPrevented || document.activeElement !== document.body) return; const all = document.querySelectorAll('.xts-dialog,.xts-viewer'); if (all[all.length - 1] === ref.current) { e.preventDefault(); shut.current(); } }; document.addEventListener('keydown', f); return () => document.removeEventListener('keydown', f); }, []);
  const key = (e: RKey) => {
    e.stopPropagation(); if (e.key === 'Escape') { e.preventDefault(); onClose(); } else if (e.key === 'Enter' && onOk && !okDisabled && !/^(TEXTAREA|BUTTON)$/.test((e.target as HTMLElement).tagName)) { e.preventDefault(); onOk(); }
    else if (e.key.length === 1 && e.key !== ' ' && !e.ctrlKey && !e.metaKey && !/^(text|number|search|)$/.test((e.target as HTMLInputElement).type ?? 'x') && !/^(TEXTAREA|SELECT)$/.test((e.target as HTMLElement).tagName)) { const t = [...ref.current!.querySelectorAll<HTMLElement>('[data-key]')].find((x) => x.dataset.key!.toLowerCase() === e.key.toLowerCase()); if (t) { e.preventDefault(); t.click(); t.focus(); } }
    else if (e.key === 'Tab') { const f = [...ref.current!.querySelectorAll<HTMLElement>('button,input,select,textarea,[tabindex="0"]')].filter((x) => !(x as HTMLInputElement).disabled && x.offsetParent); const a = f[0], z = f[f.length - 1]; if (e.shiftKey && document.activeElement === a) { e.preventDefault(); z?.focus(); } else if (!e.shiftKey && document.activeElement === z) { e.preventDefault(); a?.focus(); } }
  };
  const drag = (e: React.PointerEvent) => { if ((e.target as HTMLElement).closest('button')) return; const s = { x: e.clientX - off.x, y: e.clientY - off.y }, el = e.currentTarget as HTMLElement; el.setPointerCapture(e.pointerId); const mv = (q: PointerEvent) => setOff({ x: q.clientX - s.x, y: Math.max(-window.innerHeight / 3, q.clientY - s.y) }), up = () => { el.removeEventListener('pointermove', mv); el.removeEventListener('pointerup', up); }; el.addEventListener('pointermove', mv); el.addEventListener('pointerup', up); };
  const el = (
    <div className={cx('xts-modal', passive && 'xts-passive')} onMouseDown={(e) => { if (e.target === e.currentTarget) e.preventDefault(); }}>
      <div ref={ref} className="xts-dialog" role="dialog" tabIndex={-1} aria-modal={!passive} aria-label={title} style={{ width, transform: `translate(${off.x}px,${off.y}px)` }} onKeyDown={key}>
        <div className="xts-dialog-head" onPointerDown={drag}><h2>{title}</h2><button type="button" className="xts-btn" aria-label="Close" title="Close" onClick={onClose}><Icon name="x" /></button></div>
        <div className="xts-dialog-body">{children}</div>
        {(footer || onOk) && <div className="xts-dialog-foot">{extra}<span style={{ flex: 1 }} />{footer}{onOk && <>{cancel && <button type="button" className="xts-button" onClick={onClose}>{cancel}</button>}<button type="button" className={cx('xts-button xts-primary', danger && 'xts-danger')} disabled={okDisabled} onClick={onOk}>{ok}</button></>}</div>}
      </div>
    </div>
  );
  return portal ? createPortal(el, portal) : el;
}
/** Reference box: click in the grid while it has focus to fill it. */
export function RangeBox({ value, onChange, title, abs, single, auto }: { value: string; onChange: (v: string) => void; title: string; /** Include the sheet name. */ abs?: boolean; single?: boolean; auto?: boolean }) {
  const { ctl } = useUi(), ref = useRef<HTMLInputElement>(null), cb = useRef(onChange); cb.current = onChange;
  const pick = useCallback((g: Range | null) => { if (g) { const q = single ? { ...g, r2: g.r1, c2: g.c1 } : g; cb.current(abs || (ctl.dialog?.home && ctl.dialog.home !== ctl.sheet) ? absRef(ctl.sheet, q) : rangeName(q, true)); } ref.current?.focus({ preventScroll: true }); }, [abs, single, ctl]);
  const release = useCallback(() => { if (ctl.dialog?.pick === pick) delete ctl.dialog.pick; }, [ctl, pick]);
  useEffect(() => { if (ref.current === document.activeElement && ctl.dialog) ctl.dialog.pick = pick; return release; }, [release, ctl, pick]); // focus can come before the effect, and Strict Mode runs it twice
  return <span className="xts-range"><input ref={ref} className="xts-input" aria-label={title} value={value} data-autofocus={auto || undefined} spellCheck={false} onFocus={() => { if (ctl.dialog) ctl.dialog.pick = pick; }} onChange={(e) => onChange(e.target.value)} /><Icon name="mouse-pointer-click" size={14} /></span>;
}

/** Formula box: clicking cells puts their reference at the caret. */
export function FormulaBox({ value, onChange, title, placeholder, auto }: { value: string; onChange: (v: string) => void; title: string; placeholder?: string; auto?: boolean }) {
  const { ctl } = useUi(), ref = useRef<HTMLInputElement>(null), now = useRef({ value, onChange }); now.current = { value, onChange }; const spot = useRef<{ from: number; to: number } | null>(null), caret = useRef<number | null>(null);
  useLayoutEffect(() => { const k = caret.current; if (k !== null) { caret.current = null; ref.current?.setSelectionRange(k, k); } }, [value]); // before the next key
  const pick = useCallback((g: Range | null) => {
    const el = ref.current; if (!el) return; if (!g) { el.focus({ preventScroll: true }); return; } let v = now.current.value; if (v[0] !== '=') { v = '='; spot.current = { from: 1, to: 1 }; }
    if (!spot.current) { const a = el.selectionStart ?? v.length, b = el.selectionEnd ?? a; spot.current = { from: Math.max(1, a), to: Math.max(1, b) }; }
    const { from, to } = spot.current, t = ctl.dialog?.home && ctl.dialog.home !== ctl.sheet ? absRef(ctl.sheet, g) : rangeName(g, true), n = v.slice(0, from) + t + v.slice(to);
    spot.current = { from, to: from + t.length }; now.current.value = n; caret.current = from + t.length; now.current.onChange(n);
  }, [ctl]);
  useEffect(() => { if (ref.current === document.activeElement && ctl.dialog) ctl.dialog.pick = pick; return () => { if (ctl.dialog?.pick === pick) delete ctl.dialog.pick; }; }, [ctl, pick]);
  return <span className="xts-range"><input ref={ref} className="xts-input" aria-label={title} placeholder={placeholder} value={value} data-autofocus={auto || undefined} spellCheck={false} onFocus={() => { if (ctl.dialog) ctl.dialog.pick = pick; }} onKeyDown={(e) => { if (/^(Arrow|Home|End)/.test(e.key)) spot.current = null; }} onPointerDown={() => { spot.current = null; }} onChange={(e) => { spot.current = null; onChange(e.target.value); }} /><Icon name="mouse-pointer-click" size={14} /></span>;
}

const STD = ['#c00000', '#ff0000', '#ffc000', '#ffff00', '#92d050', '#00b050', '#00b0f0', '#0070c0', '#002060', '#7030a0'];
/** Theme colours with tints, standard colours, recents and a custom picker. */
/** With `live`, theme colours are handed over as such, so that what is coloured with them follows the theme. */
export function Colors({ value, onPick, none = 'No fill', live }: { value?: string; onPick: (c: string | null) => void; none?: string | null; live?: boolean }) {
  const { ctl } = useUi(), th = live ? ctl.palette : ctl.wb.meta.theme ?? ctl.look.skin?.palette, base = (th ?? THEME).slice(0, 10), rows = [0, 0.8, 0.6, 0.4, -0.25, -0.5], recent = RECENT.slice(0, 10);
  const pick = (c: string | null) => { if (c && !STD.includes(c)) { const i = RECENT.indexOf(c); if (i >= 0) RECENT.splice(i, 1); RECENT.unshift(c); } onPick(c); };
  const show = (c: string) => resolveColor(c, th) ?? c, at = value && show(value), sw = (c: string, k: string) => { const h = show(c); return <button key={k} type="button" className={cx('xts-swatch', at === h && 'xts-on')} style={{ background: h }} title={h} aria-label={h} onMouseDown={keep} onClick={() => pick(live ? c : h)} />; };
  const shade = (t: number, i: number) => { const k = i === 0 && t ? -({ 0.8: 0.05, 0.6: 0.15, 0.4: 0.25, '-0.25': 0.35, '-0.5': 0.5 } as any)[t] : i === 1 && t ? ({ 0.8: 0.5, 0.6: 0.35, 0.4: 0.25, '-0.25': 0.15, '-0.5': 0.05 } as any)[t] : t; return `theme:${i}${k ? ':' + k : ''}`; };
  return (
    <div className="xts-colors">
      {none && <button type="button" className="xts-menu-item" onMouseDown={keep} onClick={() => pick(null)}><span className="xts-menu-ic"><Icon name="ban" size={14} /></span>{none}</button>}
      <div className="xts-menu-title">Theme colors</div>{rows.map((t, r) => <div key={r} className="xts-swatches">{base.map((_, i) => sw(shade(t, i), `${r}-${i}`))}</div>)}
      <div className="xts-menu-title">Standard colors</div><div className="xts-swatches">{STD.map((c) => sw(c, c))}</div>
      {recent.length > 0 && <><div className="xts-menu-title">Recent</div><div className="xts-swatches">{recent.map((c) => sw(c, 'r' + c))}</div></>}
      <label className="xts-menu-item xts-custom-color"><span className="xts-menu-ic"><Icon name="pipette" size={14} /></span>More colors…<input type="color" value={at && /^#[0-9a-f]{6}$/i.test(at) ? at : '#1f6feb'} onChange={(e) => { onPick(e.target.value); }} onBlur={(e) => pick(e.target.value)} /></label>
    </div>
  );
}
const RECENT: string[] = [];
export const Tabs = <T extends string>({ value, onChange, tabs }: { value: T; onChange: (t: T) => void; tabs: readonly (readonly [T, string])[] }) => (<div className="xts-tabs" role="tablist">{tabs.map(([k, l]) => <button key={k} type="button" role="tab" aria-selected={k === value} className={cx(k === value && 'xts-on')} onClick={() => onChange(k)}>{l}</button>)}</div>);
export const fmtSize = (n: number) => (n < 1024 ? `${n} B` : n < 1048576 ? `${(n / 1024).toFixed(0)} KB` : `${(n / 1048576).toFixed(1)} MB`);
