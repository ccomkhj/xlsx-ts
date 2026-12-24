import { dataRange } from '../core/tables.js';
import { MAX_COLS, MAX_ROWS } from '../core/address.js';
import * as E from '../core/edit.js';
import { fieldAt } from '../core/display.js';
import type { Controller } from './controller.js';
import { filterAt } from '../core/sortfilter.js';
import { fnContext } from './formulaHelp.js';
import { today, viewOf } from './commands.js';

export const IS_MAC = typeof navigator !== 'undefined' && /Mac|iP(hone|ad)/.test(navigator.platform ?? '');
/** `Ctrl+Shift+L` → `⌘⇧L` on a Mac. */
export const keyLabel = (k: string) => (IS_MAC ? k.replace(/Ctrl\+/g, '⌘').replace(/Shift\+/g, '⇧').replace(/Alt\+/g, '⌥') : k);
const ARROW: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };

/** Keys while the grid is focused and no cell is being edited. Returns true when the key was used. */
export function gridKey(c: Controller, e: KeyboardEvent): boolean {
  const k = e.key, ctrl = e.ctrlKey || e.metaKey, sh = e.shiftKey, alt = e.altKey, v = c.view, s = c.sheet, code = e.code; if (!v) return false;
  const go = (name: string, arg?: any) => { c.exec(name, arg); return true; };
  if (c.drawing && !ctrl && drawingKey(c, k, sh)) return true;
  if (ARROW[k] && !(alt && !sh)) {
    const [dr, dc] = ARROW[k];
    if (alt && sh) { if (k === 'ArrowRight') return go('group'); if (k === 'ArrowLeft') return go('ungroup'); return true; }
    if (c.endMode) { c.endMode = false; c.moveEdge(dr, dc, sh); return true; }
    if (ctrl) c.moveEdge(dr, dc, sh); else c.move(dr, dc, sh); return true;
  }
  if (alt && !ctrl && (k === 'ArrowDown' || k === 'ArrowUp')) { if (k === 'ArrowDown') return go('openList'); return true; }
  const far = sh || c.extend === 'extend'; // F8 makes every move extend the selection
  switch (k) {
    case 'Tab': c.advance(0, sh ? -1 : 1); return true;
    case 'Enter': if (alt) return go('repeat'); if (ctrl) return true; if (c.drawing) { return go('editChart'); } { const f = fieldAt(s, c.sel.active.r, c.sel.active.c); if (f?.type === 'attachment' && c.single && !sh) return go('openCell'); } if (c.ants && !sh && !c.readOnly) { c.paste(); c.clip = null; c.notify(); return true; } c.advance(sh ? -1 : 1, 0); return true;
    case 'Escape': {
      const idle = !c.menu && !c.ants && !c.painter && !c.drawing && !c.traces.length && c.panel?.type !== 'find' && c.extend === 'off' && !c.endMode; // then the key belongs to the page, e.g. a modal around the spreadsheet
      if (c.menu) c.closeMenu(); else if (c.ants) c.clip = null; else if (c.painter) c.painter = null; else if (c.drawing) c.drawing = null; else if (c.traces.length) c.traces = []; else if (c.panel?.type === 'find') c.panel = null; c.extend = 'off'; c.endMode = false; c.notify(); return !idle;
    }
    case 'Delete': if (ctrl) return false; return go('clear');
    case 'Backspace': if (c.drawing) return go('clear'); if (ctrl) { c.reveal(c.sel.active); return true; } if (sh) { c.selectCell(c.sel.active.r, c.sel.active.c); return true; } c.startEdit({ text: '', mode: 'enter' }); return true;
    case 'Home': { const f = s.meta.freeze, r = ctrl ? s.rowGeom.step(f.r - 1, 1) : c.focusCell.r, col = s.colGeom.step(f.c - 1, 1); if (far) c.extendTo(ctrl ? r : c.focusCell.r, col); else c.selectCell(ctrl ? r : c.sel.active.r, col); return true; }
    case 'End': if (ctrl) { const u = s.usedRange(true) ?? { r2: 0, c2: 0 }; if (far) c.extendTo(u.r2, u.c2); else c.selectCell(u.r2, u.c2); return true; } c.endMode = !c.endMode; c.notify(); return true;
    case 'PageDown': case 'PageUp': {
      const d = k === 'PageDown' ? 1 : -1; if (ctrl) { c.nextSheet(d as 1 | -1); return true; } const axis = alt ? 'col' : 'row', n = v.page(axis) * d; const g = axis === 'row' ? s.rowGeom : s.colGeom, before = axis === 'row' ? v.scrollY : v.scrollX, p = far ? c.focusCell : c.sel.active;
      const t = g.step(axis === 'row' ? p.r : p.c, d as 1 | -1, Math.abs(n)), delta = g.offset(t) - g.offset(axis === 'row' ? p.r : p.c); if (axis === 'row') v.scrollBy(0, delta); else v.scrollBy(delta, 0); void before;
      const to = axis === 'row' ? { r: t, c: p.c } : { r: p.r, c: t }; if (far) c.extendTo(to.r, to.c); else c.selectCell(to.r, to.c); return true;
    }
    case 'F2': if (sh) return go(ctrl ? 'comment' : 'note'); if (c.drawing) return go('editChart'); c.startEdit({ mode: 'edit' }); return true;
    case 'F3': return go(sh && ctrl ? 'createNames' : sh ? 'insertFunction' : ctrl ? 'names' : 'pasteName'); case 'F4': if (ctrl) return false; return go('repeat'); case 'F5': if (ctrl || sh) return false; return go('goTo'); case 'F6': if (ctrl || alt) return false; leave(c, sh); return true; case 'F7': return true;
    case 'F8': if (alt) return true; c.adding = false; c.extend = sh ? (c.extend === 'add' ? 'off' : 'add') : c.extend === 'extend' ? 'off' : 'extend'; c.notify(); return true;
    case 'F9': if (sh || !ctrl) return go('calcNow'); return go('calcNow'); case 'F10': if (sh) { menuKey(c); return true; } return false; case 'F11': if (sh) return go('addSheet', 'left'); if (alt || ctrl) return false; return go('insertChart'); case 'F1': if (ctrl) return go('toggleRibbon'); if (alt) return go('insertChart'); return go('shortcuts'); case 'ContextMenu': menuKey(c); return true;
  }
  if (alt && !ctrl) {
    if (code === 'Equal' || k === '=') return go('autoSum'); if (code === 'Semicolon') return go('goToSpecial', 'visible'); if (code === 'Quote') return go('formatCells'); if (IS_MAC) return false; if (sh && code === 'KeyH') return false;
    if (code === 'KeyH' || code === 'KeyN' || code === 'KeyM' || code === 'KeyA' || code === 'KeyW' || code === 'KeyR') { const t = { KeyH: 'Home', KeyN: 'Insert', KeyM: 'Formulas', KeyA: 'Data', KeyR: 'Review', KeyW: 'View' }[code]; return go('ribbonTab', t); }
    return false;
  }
  if (ctrl) {
    if (alt) { if (code === 'KeyV') return go('pasteSpecial'); if (code === 'KeyL') return go('reapplyFilters'); if (code === 'KeyM') return go('comment'); if (code === 'Minus') return go('deleteCells'); if (code === 'Equal') return go('insertCells'); if (code === 'KeyK') return go('insertLink'); if (k === 'PageDown' || k === 'PageUp') return true; return false; }
    if (sh) switch (code) {
      case 'Backquote': return go('numFmt', ''); case 'Digit1': return go('numFmt', '#,##0.00'); case 'Digit2': return go('numFmt', 'h:mm AM/PM'); case 'Digit3': return go('numFmt', 'd-mmm-yy'); case 'Digit4': return go('numFmt', '$#,##0.00_);[Red]($#,##0.00)'); case 'Digit5': return go('numFmt', '0%'); case 'Digit6': return go('numFmt', '0.00E+00');
      case 'Digit7': return go('borders', { kind: 'outer' }); case 'Minus': return go('borders', { kind: 'none' }); case 'Digit8': { const g = s.currentRegion(c.sel.active.r, c.sel.active.c); c.selectRange(g, c.sel.active); return true; } case 'Digit9': return go('unhide', 'row'); case 'Digit0': return go('unhide', 'col');
      case 'Semicolon': return go('insertTime'); case 'Quote': return go('copyAbove', true); case 'Equal': return go('insertCells'); case 'KeyL': return go('toggleFilter'); case 'KeyV': return false; case 'KeyZ': return go('redo'); case 'KeyP': case 'KeyF': return go('formatCells', 'font'); case 'KeyU': return go('toggleFormulaBar'); case 'KeyG': return go('stats'); case 'KeyO': return go('goToSpecial', 'comments'); case 'KeyA': c.selectAll(); return true; case 'KeyK': return go('expandRecord'); case 'KeyE': return go('flashFill');
      case 'BracketLeft': return go('selectPrecedents'); case 'BracketRight': return go('selectDependents'); case 'Space': c.selectAll(); return true; case 'Backslash': return go('goToSpecial', 'colDiff');
    }
    switch (code) {
      case 'Space': { const g = c.range, t = s.tableAt(c.sel.active.r, c.sel.active.c), d = t && dataRange(t); if (E.isFullRows(g)) c.selectAll(); else if (d && g.r1 >= d.r1 && g.r2 <= d.r2 && !(g.r1 === d.r1 && g.r2 === d.r2)) c.selectRange({ r1: d.r1, r2: d.r2, c1: g.c1, c2: g.c2 }, c.sel.active); else if (t && g.r1 >= t.ref.r1 && g.r2 <= t.ref.r2 && !(g.r1 === t.ref.r1 && g.r2 === t.ref.r2)) c.selectRange({ r1: t.ref.r1, r2: t.ref.r2, c1: g.c1, c2: g.c2 }, c.sel.active); else c.selectRange({ r1: 0, r2: MAX_ROWS - 1, c1: g.c1, c2: g.c2 }, c.sel.active); return true; }
      case 'Numpad1': case 'Digit1': return go('formatCells'); case 'Digit2': return go('bold'); case 'Digit3': return go('italic'); case 'Digit4': return go('underline'); case 'Digit5': return go('strike'); case 'Digit6': return true; case 'Digit8': { c.sheet.meta = c.sheet.meta; return go('outline', [...s.rowInfo.values(), ...s.colInfo.values()].some((d) => d.level && d.hidden)); } case 'Digit9': return go('hide', 'row'); case 'Digit0': return go('hide', 'col');
      case 'Minus': case 'NumpadSubtract': return go('deleteCells'); case 'NumpadAdd': return go('insertCells'); case 'Equal': return go('insertCells'); case 'Semicolon': return go('insertDate'); case 'Quote': return go('copyAbove', false); case 'Backquote': return go('showFormulas'); case 'BracketLeft': return go('selectPrecedents'); case 'BracketRight': return go('selectDependents'); case 'Backslash': return go('goToSpecial', 'rowDiff'); case 'Slash': return go('shortcuts'); case 'Period': { const g = c.range, a = c.sel.active, corners = [{ r: g.r1, c: g.c1 }, { r: g.r1, c: g.c2 }, { r: g.r2, c: g.c2 }, { r: g.r2, c: g.c1 }], i = corners.findIndex((p) => p.r === a.r && p.c === a.c); const n = corners[(i + 1) % 4]; c.sel = { ...c.sel, active: n }; c.reveal(n); c.notify(); return true; }
    }
    switch (k.toLowerCase()) {
      case 'a': c.selectAll(); return true; case 'b': return go('bold'); case 'i': return go('italic'); case 'u': return go('underline'); case 'd': return go('fill', 'down'); case 'r': return go('fill', 'right'); case 'e': return go('flashFill'); case 'z': return go(sh ? 'redo' : 'undo'); case 'y': return go('redo'); case 'f': return go('find'); case 'h': return go('replace'); case 'g': return go('goTo'); case 'k': return go('insertLink'); case 't': case 'l': return go('insertTable'); case 's': return go('save'); case 'p': return go('print'); case 'o': return go('openFile'); case 'q': return go('quickAnalysis'); case '*': c.selectRange(s.currentRegion(c.sel.active.r, c.sel.active.c), c.sel.active); return true; case '+': return go('insertCells'); case '-': return go('deleteCells');
    }
    return false;
  }
  if (k === ' ' && sh) { const g = c.range, t = s.tableAt(c.sel.active.r, c.sel.active.c); if (E.isFullCols(g)) c.selectAll(); else if (t && !(g.c1 === t.ref.c1 && g.c2 === t.ref.c2)) c.selectRange({ r1: g.r1, r2: g.r2, c1: t.ref.c1, c2: t.ref.c2 }, c.sel.active); else c.selectRange({ c1: 0, c2: MAX_COLS - 1, r1: g.r1, r2: g.r2 }, c.sel.active); return true; }
  if (k === ' ') { const f = fieldAt(s, c.sel.active.r, c.sel.active.c), x = s.cell(c.sel.active.r, c.sel.active.c)?.x; if (f?.type === 'checkbox' || x?.checkbox) return go('toggleCheck'); if (f?.type === 'attachment') return go('openCell'); }
  if (/^[0-9]$/.test(k)) { const f = fieldAt(s, c.sel.active.r, c.sel.active.c); if (f?.type === 'rating' && +k <= (f.options?.max ?? 5)) return go('setRating', { n: +k || null }); }
  return false;
}
function drawingKey(c: Controller, k: string, sh: boolean): boolean {
  const d = c.sheet.meta.drawings.find((x) => x.id === c.drawing); if (!d) return false;
  const m = ARROW[k]; if (m) { const n = sh ? 10 : 1, s = c.sheet; if (c.readOnly || !c.allowed('objects')) return true; const x = Math.max(0, s.colGeom.offset(d.anchor.c) + d.anchor.dx + m[1] * n), y = Math.max(0, s.rowGeom.offset(d.anchor.r) + d.anchor.dy + m[0] * n), cc = s.colGeom.indexAt(x), r = s.rowGeom.indexAt(y); c.updateDrawing(d.id, (o) => ({ ...o, anchor: { ...o.anchor, c: cc, r, dx: x - s.colGeom.offset(cc), dy: y - s.rowGeom.offset(r) } }), 'Move Object'); return true; }
  if (k === 'Tab') { const l = c.sheet.meta.drawings, i = l.indexOf(d); c.drawing = l[(i + (sh ? l.length - 1 : 1)) % l.length].id; c.notify(); return true; }
  return false;
}
function menuKey(c: Controller) { const v = c.view!, a = c.sel.active, b = v.box({ r1: a.r, c1: a.c, r2: a.r, c2: a.c }), p = v.pointer.client(b.x + Math.min(40, b.w), b.y + b.h); if (filterAt(c.sheet, a.r, a.c) && false) return; c.openMenu({ type: E.isFullCols(c.range) ? 'col' : E.isFullRows(c.range) ? 'row' : 'cell', ...p, r: a.r, c: a.c, focus: true }); }

/** F6 moves the focus out of the cells: to the sheet tabs and on, or with Shift back to the formula bar and ribbon. */
function leave(c: Controller, back: boolean) {
  const g = c.root?.querySelector('.xts-grid'); if (!g) return; const l = [...(g.getRootNode() as Document | ShadowRoot).querySelectorAll<HTMLElement>('a[href],button,input,select,textarea,[tabindex]')].filter((x) => x.tabIndex >= 0 && !(x as HTMLButtonElement).disabled && !g.contains(x) && x.offsetParent && !x.closest('.xts-portal'));
  const side = l.filter((x) => !!(g.compareDocumentPosition(x) & (back ? Node.DOCUMENT_POSITION_PRECEDING : Node.DOCUMENT_POSITION_FOLLOWING))); (back ? side[side.length - 1] : side[0])?.focus();
}
/** Keys while a cell is being edited. Autocomplete keys are handled before this by the editor. */
export function editKey(c: Controller, e: KeyboardEvent): boolean {
  const k = e.key, ctrl = e.ctrlKey || e.metaKey, sh = e.shiftKey, alt = e.altKey, ed = c.edit!; const formula = ed.text[0] === '=';
  const done = (dr: number, dc: number) => { if (c.commit()) c.advance(dr, dc); return true; };
  if (ARROW[k] && !alt) {
    const [dr, dc] = ARROW[k];
    if (formula && (ed.point || (ed.mode === 'enter' && c.canPoint()))) { if (ed.point || c.canPoint()) { c.pointMove(dr, dc, sh, ctrl); return true; } }
    if (ed.mode === 'enter' && ed.where === 'cell' && !(formula && fnContext(ed.text, ed.caret))) { if (!c.commit()) return true; if (ctrl) c.moveEdge(dr, dc, sh); else c.move(dr, dc, sh); return true; }
    return false;
  }
  switch (k) {
    case 'Enter':
      if (alt || (ctrl && sh === false && IS_MAC && e.metaKey && alt)) { insert(c, '\n'); return true; }
      if (ctrl && sh) { c.commit('array'); return true; } if (ctrl) { c.commit('fill'); return true; } return done(sh ? -1 : 1, 0);
    case 'Tab': return done(0, sh ? -1 : 1); case 'Escape': c.cancelEdit(); return true;
    case 'F2': c.edit = { ...ed, mode: ed.mode === 'edit' ? 'enter' : 'edit', point: undefined }; c.notify(); return true;
    case 'F4': c.cycleRef(); return true; case 'F9': evalSelection(c); return true; case 'F3': if (sh) { c.openDialog('insertFunction'); return true; } c.openDialog('pasteName'); return true;
    case 'PageDown': case 'PageUp': if (ctrl && formula) { c.nextSheet(k === 'PageDown' ? 1 : -1); return true; } if (ed.mode === 'enter' && !formula) { if (c.commit()) gridKey(c, e); return true; } return false;
  }
  if (ctrl && (e.code === 'Semicolon')) { const d = new Date(); insert(c, sh ? `${d.getHours() % 12 || 12}:${String(d.getMinutes()).padStart(2, '0')} ${d.getHours() < 12 ? 'AM' : 'PM'}` : today(ed.sheet)); return true; }
  if (ctrl && sh && e.code === 'KeyA' && formula) { const f = fnContext(ed.text, ed.caret); if (f) insert(c, f.spec.sig.replace(/[[\]]/g, '')); return true; }
  return false;
}
export function insert(c: Controller, t: string) { const e = c.edit!, a = Math.min(e.caret, e.selEnd), b = Math.max(e.caret, e.selEnd); c.updateEdit(e.text.slice(0, a) + t + e.text.slice(b), a + t.length); }
/** F9 in the editor replaces the selected part of the formula with its value. */
function evalSelection(c: Controller) {
  const e = c.edit!; if (e.text[0] !== '=') return; const a = Math.min(e.caret, e.selEnd), b = Math.max(e.caret, e.selEnd), all = a === b, part = all ? e.text.slice(1) : e.text.slice(a, b);
  try {
    const v = c.wb.evaluate(part, e.sheet, e.r, e.c) as any, m = v && typeof v === 'object' && 'toMatrix' in v ? v.toMatrix(true) : Array.isArray(v) ? v : [[v]], lit = (x: any) => (x === null ? '0' : typeof x === 'string' ? `"${x.replace(/"/g, '""')}"` : typeof x === 'boolean' ? String(x).toUpperCase() : typeof x === 'object' ? x.code ?? '#VALUE!' : String(x));
    const t = m.length === 1 && m[0].length === 1 ? lit(m[0][0]) : `{${m.slice(0, 200).map((r: any[]) => r.map(lit).join(',')).join(';')}}`; if (all) c.updateEdit('=' + t, t.length + 1); else c.updateEdit(e.text.slice(0, a) + t + e.text.slice(b), a, a + t.length);
  } catch { /* selection is not a complete expression */ }
}
void viewOf;

export const SHORTCUTS: [string, [string, string][]][] = [
  ['Edit', [['Ctrl+Z', 'Undo'], ['Ctrl+Y', 'Redo'], ['Ctrl+C', 'Copy'], ['Ctrl+X', 'Cut'], ['Ctrl+V', 'Paste'], ['Ctrl+Shift+V', 'Paste values'], ['Ctrl+Alt+V', 'Paste special'], ['F2', 'Edit the cell'], ['Enter', 'Confirm and move down'], ['Tab', 'Confirm and move right'], ['Alt+Enter', 'New line in the cell'], ['Ctrl+Enter', 'Fill the selection with the entry'], ['Ctrl+D', 'Fill down'], ['Ctrl+R', 'Fill right'], ['Ctrl+E', 'Flash fill'], ['Delete', 'Clear contents'], ['Ctrl+;', 'Insert date'], ['Ctrl+Shift+:', 'Insert time'], ["Ctrl+'", 'Copy the formula above'], ['F4', 'Repeat the last action']]],
  ['Move and select', [['Ctrl+Arrow', 'Jump to the edge of the data'], ['Shift+Arrow', 'Extend the selection'], ['Ctrl+Shift+Arrow', 'Extend to the edge of the data'], ['Ctrl+Home', 'First cell'], ['Ctrl+End', 'Last used cell'], ['Ctrl+A', 'Select the region, then all'], ['Ctrl+Space', 'Select column'], ['Shift+Space', 'Select row'], ['Ctrl+Shift+*', 'Select current region'], ['Ctrl+G', 'Go to'], ['Ctrl+F', 'Find'], ['Ctrl+H', 'Replace'], ['Ctrl+PageDown', 'Next sheet'], ['Ctrl+PageUp', 'Previous sheet'], ['F8', 'Extend mode'], ['Alt+;', 'Select visible cells']]],
  ['Formulas', [['Alt+=', 'AutoSum'], ['F4', 'Cycle $ references while editing'], ['F9', 'Calculate now, or evaluate the selected part'], ['Shift+F3', 'Insert function'], ['Ctrl+Shift+Enter', 'Enter an array formula'], ['Ctrl+`', 'Show formulas'], ['Ctrl+F3', 'Name manager'], ['Ctrl+[', 'Select precedents'], ['Ctrl+]', 'Select dependents']]],
  ['Format', [['Ctrl+B', 'Bold'], ['Ctrl+I', 'Italic'], ['Ctrl+U', 'Underline'], ['Ctrl+5', 'Strikethrough'], ['Ctrl+1', 'Format cells'], ['Ctrl+Shift+~', 'General format'], ['Ctrl+Shift+!', 'Number format'], ['Ctrl+Shift+$', 'Currency format'], ['Ctrl+Shift+%', 'Percent format'], ['Ctrl+Shift+#', 'Date format'], ['Ctrl+Shift+&', 'Outside border'], ['Ctrl+Shift+_', 'Remove borders']]],
  ['Rows, columns and data', [['Ctrl+Shift+Plus', 'Insert cells, rows or columns'], ['Ctrl+-', 'Delete cells, rows or columns'], ['Ctrl+9', 'Hide rows'], ['Ctrl+0', 'Hide columns'], ['Alt+Shift+Right', 'Group'], ['Alt+Shift+Left', 'Ungroup'], ['Ctrl+L', 'Create table'], ['Ctrl+Shift+L', 'Toggle filter'], ['Alt+Down', 'Open the list or filter'], ['Ctrl+Q', 'Quick analysis'], ['F11', 'Insert chart']]],
  ['Records and comments', [['Ctrl+Shift+K', 'Expand record'], ['Space', 'Toggle checkbox or open files'], ['Ctrl+K', 'Insert link'], ['Shift+F2', 'Note'], ['Ctrl+Alt+M', 'Comment'], ['Ctrl+S', 'Save'], ['Ctrl+P', 'Print']]],
];
