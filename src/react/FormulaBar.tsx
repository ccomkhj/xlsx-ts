import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { rangeName } from '../core/address.js';
import { Assist, Highlighted, useFormulaAssist } from './Editor.js';
import { editKey } from './keyboard.js';
import { Btn, cx, Icon, Menu, Popover, useCtl } from './ui.js';

export function FormulaBar() {
  const c = useCtl(), ta = useRef<HTMLTextAreaElement>(null), root = useRef<HTMLDivElement>(null), e = c.edit, [tall, setTall] = useState(false), a = useFormulaAssist(c, !!e && e.where === 'bar');
  const locked = c.sheet.style(c.sel.active.r, c.sel.active.c).hiddenFormula && c.sheet.meta.protection, text = e ? e.text : c.drawing || locked ? '' : c.activeText;
  useEffect(() => { c.bar = ta.current; return () => { c.bar = null; }; }, [c]);
  useLayoutEffect(() => { const t = ta.current; if (!t) return; if (t.value !== text) t.value = text; if (e && document.activeElement === t && (t.selectionStart !== Math.min(e.caret, e.selEnd) || t.selectionEnd !== Math.max(e.caret, e.selEnd))) t.setSelectionRange(Math.min(e.caret, e.selEnd), Math.max(e.caret, e.selEnd)); });
  const back = useRef<HTMLDivElement>(null);
  return (
    <div className={cx('xts-fbar', tall && 'xts-tall')} ref={root}>
      <NameBox />
      <span className="xts-fbar-btns">
        <Btn icon="x" title="Cancel" hint="Esc" disabled={!e} onClick={() => c.cancelEdit()} /><Btn icon="check" title="Enter" disabled={!e} onClick={() => { if (c.commit()) c.focus(); }} />
        <Btn title="Insert function" hint="Shift+F3" className="xts-fx" onClick={() => c.openDialog('insertFunction')}><i>fx</i></Btn>
      </span>
      <div className="xts-fbar-text" dir="ltr">
        <div ref={back} className="xts-editor-back" aria-hidden="true"><Highlighted text={text} caret={e ? e.caret : -1} /></div>
        <textarea ref={ta} aria-label="Formula bar" spellCheck={false} rows={1} readOnly={c.readOnly || !!c.drawing} onScroll={(ev) => { if (back.current) back.current.scrollTop = ev.currentTarget.scrollTop; }}
          onFocus={() => { const t = ta.current!, at = t.selectionStart; if (c.edit) { if (c.edit.where !== 'bar') { c.edit = { ...c.edit, where: 'bar', mode: 'edit' }; c.notify(); } } else if (!c.readOnly && !c.startEdit({ mode: 'edit', where: 'bar', caret: at })) t.blur(); }}
          onInput={() => { const t = ta.current!; if (!c.edit && !c.startEdit({ text: t.value, where: 'bar' })) { return; } c.updateEdit(t.value, t.selectionStart, t.selectionEnd); }}
          onSelect={() => { const t = ta.current!, cur = c.edit; if (cur?.where === 'bar' && !cur.point && (t.selectionStart !== Math.min(cur.caret, cur.selEnd) || t.selectionEnd !== Math.max(cur.caret, cur.selEnd))) { c.edit = { ...cur, caret: t.selectionStart, selEnd: t.selectionEnd }; c.notify(); } }}
          onKeyDown={(ev) => { if (ev.nativeEvent.isComposing) return; if (c.edit && (a.onKey(ev) || editKey(c, ev.nativeEvent))) { ev.preventDefault(); ev.stopPropagation(); } }} />
        {e?.where === 'bar' && <Assist a={a} x={0} y={tall ? 78 : 27} sig />}
      </div>
      <Btn icon={tall ? 'chevron-up' : 'chevron-down'} title={tall ? 'Collapse formula bar' : 'Expand formula bar'} onClick={() => setTall(!tall)} />
    </div>
  );
}
function NameBox() {
  const c = useCtl(), [t, setT] = useState<string | null>(null), [open, setOpen] = useState(false), ref = useRef<HTMLDivElement>(null), inp = useRef<HTMLInputElement>(null);
  const go = () => {
    const v = (t ?? '').trim(); setT(null); if (!v) { c.focus(); return; } if (c.drawing) { const n = v; c.updateDrawing(c.drawing, (d) => ({ ...d, name: n }), 'Rename Object'); c.focus(); return; }
    if (c.goTo(v)) { c.focus(); return; }
    if (/^[A-Za-z_\\][\w.\\]*$/.test(v)) { if (c.readOnly) { c.focus(); return; } c.exec('quickName', v); c.focus(); } else { c.toast('The reference or name isn\'t valid.', 'error'); c.focus(); }
  };
  const names = c.wb.meta.names.filter((n) => !n.hidden), tables = c.wb.sheets.flatMap((s) => s.meta.tables.map((x) => x.name));
  return (
    <div className="xts-namebox" ref={ref}>
      <input ref={inp} aria-label="Name box" title="Name box" value={t ?? c.nameBox} onFocus={(e) => { setT(c.nameBox); { const el = e.target; requestAnimationFrame(() => { if (el === document.activeElement) el.select(); }); }; }} onBlur={() => setT(null)} onChange={(e) => setT(e.target.value)} onKeyDown={(e) => { e.stopPropagation(); if (e.key === 'Enter') { e.preventDefault(); go(); } else if (e.key === 'Escape') { setT(null); c.focus(); } }} spellCheck={false} />
      <button type="button" className="xts-btn" aria-label="Names" title="Names and tables" onMouseDown={(e) => e.preventDefault()} onClick={() => setOpen(!open)}><Icon name="chevron-down" size={12} /></button>
      {open && <Popover anchor={ref.current} onClose={() => setOpen(false)} focus width={220}><Menu focus items={names.length + tables.length ? [...names.map((n) => ({ label: n.name, icon: 'tag' as const, run: () => { c.goTo(n.name); c.focus(); } })), ...tables.map((n) => ({ label: n, icon: 'table' as const, run: () => { c.goTo(n); c.focus(); } })), '-', { label: 'Name manager…', hint: 'Ctrl+F3', run: () => c.exec('names') }] : [{ label: `Name ${rangeName(c.range)}…`, icon: 'tag', run: () => c.exec('defineName') }]} onDone={() => setOpen(false)} /></Popover>}
    </div>
  );
}
