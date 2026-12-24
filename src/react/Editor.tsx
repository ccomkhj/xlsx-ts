import { useEffect, useLayoutEffect, useMemo, useRef, useState, type ClipboardEvent, type KeyboardEvent, type RefObject } from 'react';
import { cellRange } from '../core/address.js';
import { listItems, validationAt } from '../core/validation.js';
import { clearDrawClip, hasDrawClip, pasteDrawing } from './commands.js';
import type { Controller } from './controller.js';
import { fnContext, paramsOf, suggest, type Suggestion } from './formulaHelp.js';
import { fontOf, fontPx, lineHeight, measure, useBase } from './grid/text.js';
import { lookAt } from './grid/looks.js';
import { REF_COLORS } from './grid/theme.js';
import { editKey, gridKey } from './keyboard.js';
import { tokenize } from './refs.js';
import { cx, Icon, useCtl } from './ui.js';

/** Coloured copy of the text that sits behind a transparent textarea. */
export function Highlighted({ text, caret }: { text: string; caret: number }) {
  if (text[0] !== '=') return <>{text + '\u200b'}</>;
  const seen: string[] = [], toks = tokenize(text); let match = -1, mate = -1;
  const at = toks.findIndex((t) => t.to === caret && /^[()]$/.test(t.text)); // bracket pair at the caret
  if (at >= 0) { const d = toks[at].text === '(' ? 1 : -1; let n = 0; for (let i = at; i >= 0 && i < toks.length; i += d) { if (toks[i].kind === 'str') continue; if (toks[i].text === '(') n++; else if (toks[i].text === ')') n--; if (n === 0) { match = at; mate = i; break; } } }
  return <>{toks.map((t, i) => { let color: string | undefined; if (t.kind === 'ref' || (t.kind === 'text' && t.text.length > 1)) { const k = t.text.toUpperCase().replace(/\$/g, ''); let j = seen.indexOf(k); if (j < 0) j = seen.push(k) - 1; color = t.kind === 'ref' ? REF_COLORS[j % REF_COLORS.length] : undefined; } return <span key={i} className={cx(t.kind === 'str' && 'xts-tk-str', i === match || i === mate ? 'xts-tk-pair' : '')} style={color ? { color } : undefined}>{t.text}</span>; })}{'\u200b'}</>;
}

/** State shared by the in-cell editor and the formula bar. */
export function useFormulaAssist(c: Controller, active: boolean) {
  const e = c.edit, [pick, setPick] = useState(0), [hidden, setHidden] = useState('');
  const key = e && active ? `${e.text}|${e.caret}` : '';
  const list = useMemo<Suggestion[]>(() => { if (!e || !active || e.point || e.caret !== e.selEnd) return []; if (e.text[0] === '=') return suggest(c.wb, e.sheet, e.r, e.c, e.text, e.caret); return plainSuggest(c, e.text, e.caret); }, [key, c]);
  useEffect(() => setPick(0), [list]);
  const open = list.length > 0 && hidden !== key;
  const accept = (s: Suggestion) => {
    const cur = c.edit!; let text = cur.text.slice(0, s.from) + s.insert + cur.text.slice(s.to), caret = s.from + s.insert.length; if (s.kind === 'fn' && cur.text[s.to] === '(') { text = cur.text.slice(0, s.from) + s.insert.slice(0, -1) + cur.text.slice(s.to); }
    c.updateEdit(text, caret); setHidden(`${text}|${caret}`); c.focus();
  };
  const onKey = (ev: KeyboardEvent): boolean => {
    if (!open) return false; const n = list.length, formula = c.edit?.text[0] === '=';
    if (ev.key === 'ArrowDown' || ev.key === 'ArrowUp') { if (!formula) return false; setPick((pick + (ev.key === 'ArrowDown' ? 1 : n - 1)) % n); return true; }
    if (ev.key === 'Tab' && formula) { accept(list[Math.min(pick, n - 1)]); return true; } if (ev.key === 'Escape') { setHidden(key); return true; }
    return false;
  };
  const sig = e && active ? fnContext(e.text, e.caret) : null;
  return { list: open ? list : [], pick, accept, onKey, sig };
}
/** List validation offers matching items while typing. */
function plainSuggest(c: Controller, text: string, caret: number): Suggestion[] {
  const e = c.edit!; if (!text || caret !== text.length) return []; const v = validationAt(e.sheet, e.r, e.c); if (v?.type !== 'list') return [];
  const q = text.toLowerCase(); return listItems(e.sheet, v, e.r, e.c).filter((x) => x.text.toLowerCase().includes(q) && x.text !== text).slice(0, 12).map((x) => ({ kind: 'name', label: x.text, insert: x.text, from: 0, to: text.length }));
}
/** Excel's AutoComplete: finish the entry from text above in the same column. */
function autoFillText(c: Controller, text: string): string | null {
  const e = c.edit; if (!e || !text || text[0] === '=' || /^[\d\s.+-]/.test(text)) return null; const q = text.toLowerCase(); let hit: string | null = null;
  const scan = (d: 1 | -1) => { for (let r = e.r + d, n = 0; r >= 0 && n < 2000; r += d, n++) { const v = e.sheet.value(r, e.c); if (v === null) return; if (typeof v === 'string' && v.length > text.length && !v.includes('\n') && v.toLowerCase().startsWith(q)) { if (hit !== null && hit.toLowerCase() !== v.toLowerCase()) { hit = ''; return; } hit ??= v; } } };
  scan(-1); if (hit !== '') scan(1); return hit || null;
}

export function Assist({ a, x, y, sig }: { a: ReturnType<typeof useFormulaAssist>; x: number; y: number; sig: boolean }) {
  const ref = useRef<HTMLDivElement>(null); useEffect(() => { ref.current?.querySelector('.xts-on')?.scrollIntoView({ block: 'nearest' }); }, [a.pick]);
  const cur = a.list[a.pick], p = a.sig && paramsOf(a.sig.spec, a.sig.arg);
  if (!a.list.length && !(a.sig && sig)) return null;
  return (
    <div className="xts-assist" style={{ left: x, top: y }} onMouseDown={(e) => e.preventDefault()} data-own-scroll>
      {cur && <div className="xts-sr" aria-live="polite" aria-atomic="true">{`${cur.label}, ${a.pick + 1} of ${a.list.length}${cur.desc ? '. ' + cur.desc : ''}`}</div>}
      {a.list.length > 0 ? <div ref={ref} className="xts-assist-list" role="listbox" aria-label="Suggestions">
        {a.list.map((s, i) => <div key={s.kind + s.label} role="option" aria-selected={i === a.pick} className={cx('xts-assist-item', i === a.pick && 'xts-on')} onClick={() => a.accept(s)}><Icon name={s.kind === 'fn' ? 'square-function' : s.kind === 'table' ? 'table' : s.kind === 'column' ? 'columns-3' : 'tag'} size={14} /><b>{s.label}</b>{i === a.pick && s.desc && <span>{s.desc}</span>}</div>)}
        {cur?.kind === 'fn' && <div className="xts-assist-foot">Tab to insert</div>}
      </div> : a.sig && p && <div className="xts-sig"><div><b>{a.sig.spec.name}</b>({p.names.map((n, i) => <span key={i}>{i > 0 && ', '}<span className={i === p.at ? 'xts-on' : undefined}>{n}</span></span>)})</div><p>{a.sig.spec.desc}</p></div>}
    </div>
  );
}

/** One hidden-until-editing textarea owns keyboard focus for the whole grid, so IME, paste and shortcuts just work. */
export function CellEditor({ box }: { box: RefObject<HTMLDivElement | null> }) {
  const c = useCtl(), ta = useRef<HTMLTextAreaElement>(null), composing = useRef(false), e = c.edit, here = !!e && e.sheet === c.sheet, a = useFormulaAssist(c, !!e && e.where === 'cell'), [, force] = useState(0);
  useEffect(() => { c.input = ta.current; return () => { if (c.input === ta.current) c.input = null; }; }, [c]);
  useLayoutEffect(() => {
    const t = ta.current; if (!t || composing.current) return; const v = e?.text ?? ''; if (t.value !== v) t.value = v;
    if (e && document.activeElement === t && (t.selectionStart !== Math.min(e.caret, e.selEnd) || t.selectionEnd !== Math.max(e.caret, e.selEnd))) t.setSelectionRange(Math.min(e.caret, e.selEnd), Math.max(e.caret, e.selEnd));
  });
  const v = c.view; let style: React.CSSProperties = { left: 0, top: 0, width: 1, height: 1 }, font: React.CSSProperties = {}, px = 0, py = 0;
  if (v) {
    useBase(v.theme); const pad = v.theme.cells?.pad, in2 = pad ? 2 * (pad + 1) : 8;
    const p = e ?? c.sel.active, r = e ? e.r : c.sel.active.r, k = e ? e.c : c.sel.active.c; void p; const m = c.sheet.mergeAt(r, k) ?? cellRange(r, k), b = v.box(m), z = v.zoom;
    if (e && here) {
      const look = lookAt(e.sheet, c.cf(e.sheet), r, k, v.theme), st = look.st, f = fontOf(st, z), lh = lineHeight(st, z), room = v.width - b.x - 18, lines = e.text.split('\n'), tw = Math.max(...lines.map((l) => measure(f, l))) + (in2 + 6) * z;
      const wrap = !!st.wrap || tw > room, w = Math.min(Math.max(room, b.w), wrap && st.wrap ? b.w : Math.max(b.w, tw)), n = wrap ? lines.reduce((q, l) => q + Math.max(1, Math.ceil((measure(f, l) + 2) / Math.max(10, w - in2 * z))), 0) : lines.length, h = Math.min(Math.max(b.h, n * lh + 4), v.end ? 400 : Math.max(60, v.height - b.y - 16));
      style = { left: b.x - 1, top: b.y - 1, width: w + 1, height: h + 1, background: look.bg ?? v.theme.bg, color: look.fg };
      const vp = n * lh + 2 < b.h ? (st.valign === 'top' ? 0 : st.valign === 'middle' ? (b.h - n * lh) / 2 : b.h - n * lh - 2) : 0;
      font = { font: f, fontSize: fontPx(st.size, z), lineHeight: lh + 'px', paddingTop: Math.max(0, vp), ...(pad ? { paddingLeft: (pad + 1) * z, paddingRight: (pad + 1) * z } : null), textAlign: e.text[0] === '=' ? 'left' : st.align === 'center' ? 'center' : st.align === 'right' ? 'right' : 'left', whiteSpace: wrap ? 'pre-wrap' : 'pre' }; px = b.x - 1; py = b.y + h + 2; if (!v.end && py > v.height - 120 && b.y > 200) py = b.y - 4;
    } else style = { left: Math.max(0, Math.min(v.width - 4, b.x)), top: Math.max(0, Math.min(v.height - 4, b.y)), width: 1, height: 1 };
  }
  const sel = () => { const t = ta.current!; return [t.selectionStart, t.selectionEnd] as const; };
  const input = () => {
    const t = ta.current!; let text = t.value;
    const fresh = !c.edit; if (!c.edit) { if (!text) return; if (c.drawing || /^[\r\n]+$/.test(text) /* Enter that confirmed something elsewhere and moved focus here */) { t.value = ''; return; } if (!c.startEdit({ text, mode: 'enter' })) { t.value = ''; return; } }
    const typed = fresh ? 0 : Math.min(c.edit!.caret, c.edit!.selEnd), [s0, s1] = sel(); let end = s1, start = s0, auto: string | undefined;
    if (!composing.current && s0 === text.length && text.length > typed && c.edit!.mode === 'enter') { const full = autoFillText(c, text); if (full) { start = text.length; text = text + full.slice(text.length); end = text.length; auto = full; } }
    c.updateEdit(text, start, end, auto);
  };
  const pasteEv = (ev: ClipboardEvent) => {
    if (c.edit) return; ev.preventDefault(); const d = ev.clipboardData, html = d.getData('text/html'), text = d.getData('text/plain'), files = [...d.files]; if (hasDrawClip() && !html && !text && !files.length) { pasteDrawing(c); return; }
    c.pasteData({ text, html, files }, plain.current); plain.current = false;
  };
  const plain = useRef(false), hiddenCell = !e || !here || e.where === 'bar' && false;
  return (
    <div ref={box} className={cx('xts-editor', hiddenCell && 'xts-idle')} style={style}>
      {!hiddenCell && <div className="xts-editor-back" style={font} aria-hidden="true"><Highlighted text={e!.text} caret={e!.caret} /></div>}
      <textarea ref={ta} style={font} spellCheck={false} autoComplete="off" autoCapitalize="off" autoCorrect="off" aria-label={e ? 'Cell editor' : 'Spreadsheet grid'} aria-describedby="xts-live" aria-roledescription="spreadsheet" data-gramm="false" className={cx(e?.text[0] === '=' && 'xts-formula')}
        onInput={input} onCompositionStart={() => { composing.current = true; if (!c.edit) { ta.current!.value = ''; c.startEdit({ text: '', mode: 'enter' }); } }} onCompositionEnd={() => { composing.current = false; input(); force((n) => n + 1); }}
        onSelect={() => { const cur = c.edit; if (!cur || composing.current || cur.where !== 'cell') return; const [s0, s1] = sel(); if (s0 !== Math.min(cur.caret, cur.selEnd) || s1 !== Math.max(cur.caret, cur.selEnd)) { c.edit = { ...cur, caret: s0, selEnd: s1, point: undefined }; c.notify(); } }}
        onFocus={() => { if (c.edit && c.edit.where === 'bar') { c.edit = { ...c.edit, where: 'cell' }; c.notify(); } c.focused = c.touched = true; c.notify(); }} onBlur={() => { c.focused = false; c.notify(); }}
        onMouseDown={() => { if (c.edit && c.edit.mode === 'enter') { c.edit = { ...c.edit, mode: 'edit' }; } }}
        onKeyDown={(ev) => {
          if (composing.current || ev.nativeEvent.isComposing) return; if (ev.key.toLowerCase() === 'v' && (ev.ctrlKey || ev.metaKey) && !ev.altKey) { plain.current = ev.shiftKey; return; } if (/^(Control|Shift|Alt|Meta)$/.test(ev.key)) return;
          const used = c.edit ? a.onKey(ev) || editKey(c, ev.nativeEvent) : gridKey(c, ev.nativeEvent); if (used) { ev.preventDefault(); ev.stopPropagation(); }
        }}
        onCopy={(ev) => { if (c.edit) return; ev.preventDefault(); if (c.drawing) { c.exec('copy'); return; } clearDrawClip(); const k = c.copy(); if (k) c.writeClipboard(k, ev.clipboardData); }} onCut={(ev) => { if (c.edit) return; ev.preventDefault(); if (c.drawing) { c.exec('copy'); c.exec('clear'); return; } clearDrawClip(); const k = c.copy(true); if (k) c.writeClipboard(k, ev.clipboardData); }} onPaste={pasteEv} />
      {!hiddenCell && e!.where === 'cell' && <div style={{ position: 'absolute', left: -px, top: -(b0(style)) }}><Assist a={a} x={Math.max(0, Math.min(px, (v?.width ?? 0) - 340))} y={py} sig /></div>}
    </div>
  );
}
const b0 = (s: React.CSSProperties) => (s.top as number) ?? 0;
