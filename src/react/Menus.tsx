import { useEffect, useMemo, useRef, useState } from 'react';
import { dateToSerial, serialToParts } from '../core/dates.js';
import { cellFormat, displayText, fieldAt } from '../core/display.js';
import { linkKey, linksOf, partsOf } from '../core/fields.js';
import type { ColumnFilter, FilterOp } from '../core/model.js';
import { isDateFormat } from '../core/numfmt.js';
import { parseInput } from '../core/parseInput.js';
import { distinctValues, filterAt, setColumnFilter, sortFiltered } from '../core/sortfilter.js';
import { listItems } from '../core/validation.js';
import { pivotGroup } from '../core/pivot.js';
import { dataRange } from '../core/tables.js';
import { hasDrawClip, pasteDrawing, pivotAt, tableOf } from './commands.js';
import type { Controller, MenuState } from './controller.js';
import { avatarColor, initials } from './grid/fields.js';
import { resolveColor } from './grid/colors.js';
import { recommendCharts } from '../core/chartData.js';
import { cfMenu, CHARTS, sortMenu } from './Ribbon.js';
import { Btn, cx, Icon, Menu, Popover, useCtl, type Items } from './ui.js';

export function Menus({ extra }: { extra?: (m: MenuState, c: Controller) => Items }) {
  const c = useCtl(), m = c.menu; if (!m) return null; const close = () => { c.closeMenu(); c.focus(); }, pop = { x: m.x, y: m.y, onClose: close };
  switch (m.type) {
    case 'cell': case 'row': case 'col': case 'drawing': return <Popover key={m.x + '|' + m.y} {...pop} focus width={244} role="presentation"><Menu focus label="Context menu" items={[...(m.type === 'drawing' ? drawingItems(c) : cellItems(c, m)), ...(extra?.(m, c) ?? [])]} onDone={close} /></Popover>;
    case 'custom': return <Popover key={m.x + '|' + m.y} {...pop} focus width={210} role="presentation"><Menu focus label="Context menu" items={m.items} onDone={close} /></Popover>;
    case 'quick': return <Popover {...pop} focus width={230} label="Quick analysis"><Menu focus label="Quick analysis" items={quickItems(c)} onDone={close} /></Popover>;
    case 'filter': return <Popover key={m.c} {...pop} right={m.right} width={268} label="Filter"><FilterMenu r={m.r} col={m.c} close={close} /></Popover>;
    case 'choices': return <Popover key={`${m.r}|${m.c}`} {...pop} focus width={Math.max(220, m.w)} label="Options"><Choices r={m.r} col={m.c} close={close} /></Popover>;
    case 'date': return <Popover {...pop} width={252} label="Choose a date"><CalendarPick r={m.r} col={m.c} close={close} /></Popover>;
    case 'list': { const cur = displayText(c.sheet, m.r, m.c), items = listItems(c.sheet, m.rule, m.r, m.c); return <Popover {...pop} focus width={Math.max(120, m.w)}><PickList items={items.map((x) => x.text)} cur={cur} onPick={(i) => { close(); c.exec('setCell', { r: m.r, c: m.c, v: items[i].v }); }} /></Popover>; }
    case 'pick': { const items = above(c, m.r, m.c); return items.length ? <Popover {...pop} focus width={Math.max(140, m.w)}><PickList items={items} cur={displayText(c.sheet, m.r, m.c)} onPick={(i) => { close(); c.exec('setCell', { r: m.r, c: m.c, text: items[i] }); }} /></Popover> : null; }
  }
  return null;
}
function above(c: Controller, r: number, k: number): string[] { const s = c.sheet, o = new Set<string>(), g = s.currentRegion(r, k); for (let i = g.r1; i <= Math.min(g.r2, g.r1 + 5000); i++) { const v = s.value(i, k); if (typeof v === 'string' && i !== r && v) o.add(v); } return [...o].sort((a, b) => a.localeCompare(b)).slice(0, 300); }
function PickList({ items, cur, onPick }: { items: string[]; cur: string; onPick: (i: number) => void }) {
  const [q, setQ] = useState(''), list = items.map((t, i) => ({ t, i })).filter((x) => x.t.toLowerCase().includes(q.toLowerCase()));
  return <div>{items.length > 9 && <div className="xts-pad"><input className="xts-input" data-autofocus aria-label="Search" placeholder="Search" value={q} onChange={(e) => setQ(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter' && list[0]) { e.preventDefault(); onPick(list[0].i); } }} /></div>}<div className="xts-scroll" style={{ maxHeight: 280 }}><Menu focus={items.length <= 9} onDone={() => {}} items={list.slice(0, 500).map((x) => ({ label: x.t, on: x.t === cur || undefined, run: () => onPick(x.i) }))} /></div></div>;
}

function cellItems(c: Controller, m: MenuState): Items {
  const x = (n: string, a?: any) => () => c.exec(n, a), ro = c.readOnly, s = c.sheet, row = m.type === 'row', col = m.type === 'col', { r, c: k } = c.sel.active, cell = s.cell(r, k), t = !row && !col ? tableOf(c) : null, f = fieldAt(s, r, k), inBody = t && r >= dataRange(t).r1 && r <= dataRange(t).r2, n = row ? c.range.r2 - c.range.r1 + 1 : c.range.c2 - c.range.c1 + 1;
  const pv = !row && !col && !ro ? pivotAt(c) : undefined, pg = pv && pivotGroup(s, r, k);
  const tcol = t ? t.columns[k - t.ref.c1] : null;
  if (ro) return [{ label: 'Copy', icon: 'copy', hint: 'Ctrl+C', run: x('copy') }, inBody && { label: 'Expand record', icon: 'maximize-2', run: x('expandRecord') }];
  return [
    { label: 'Cut', icon: 'scissors', hint: 'Ctrl+X', run: x('cut') }, { label: 'Copy', icon: 'copy', hint: 'Ctrl+C', run: x('copy') }, { label: 'Paste', icon: 'clipboard-paste', hint: 'Ctrl+V', run: hasDrawClip() && !c.clip ? () => pasteDrawing(c) : x('paste') },
    { label: 'Paste special', icon: 'clipboard-type', sub: [{ label: 'Values', hint: 'Ctrl+Shift+V', run: x('pasteValues') }, { label: 'Formulas', disabled: !c.clip, run: x('pasteAs', { mode: 'formulas' }) }, { label: 'Formatting', disabled: !c.clip, run: x('pasteAs', { mode: 'formats' }) }, { label: 'Transpose', disabled: !c.clip, run: x('pasteAs', { transpose: true }) }, { label: 'Link', disabled: !c.clip, run: x('pasteAs', { mode: 'link' }) }, '-', { label: 'More…', disabled: !c.clip, run: x('pasteSpecial') }] }, '-',
    ...(row || col ? ([
      { label: row ? `Insert ${n > 1 ? n + ' rows' : 'row'} above` : `Insert ${n > 1 ? n + ' columns' : 'column'} left`, icon: 'plus', run: x(row ? 'insertRows' : 'insertCols') }, { label: row ? `Insert ${n > 1 ? n + ' rows' : 'row'} below` : `Insert ${n > 1 ? n + ' columns' : 'column'} right`, run: x(row ? 'insertRows' : 'insertCols', row ? 'below' : 'right') },
      c.ants && { label: c.ants.cut ? 'Insert cut cells' : 'Insert copied cells', run: x('insertCells') }, { label: row ? (n > 1 ? 'Delete rows' : 'Delete row') : n > 1 ? 'Delete columns' : 'Delete column', icon: 'trash-2', run: x(row ? 'deleteRows' : 'deleteCols') }, { label: 'Clear contents', icon: 'eraser', run: x('clear') }, '-',
      { label: row ? 'Row height…' : 'Column width…', run: x('sizeDialog', row ? 'row' : 'col') }, { label: row ? 'AutoFit height' : 'AutoFit width', run: x('autofit', row ? 'row' : 'col') }, { label: 'Hide', icon: 'eye-off', run: x('hide', row ? 'row' : 'col') }, { label: 'Unhide', icon: 'eye', run: x('unhide', row ? 'row' : 'col') }, { label: 'Group', icon: 'group', run: x('group', row ? 'row' : 'col') }, '-',
      col && { label: 'Sort A to Z', icon: 'arrow-down-a-z', run: x('sort', false) }, col && { label: 'Sort Z to A', icon: 'arrow-up-a-z', run: x('sort', true) }, col && '-', { label: row ? 'Freeze up to this row' : 'Freeze up to this column', icon: 'snowflake', run: x('freeze', row ? { ...s.meta.freeze, r: c.range.r2 + 1 } : { ...s.meta.freeze, c: c.range.c2 + 1 }) },
    ] as Items) : ([
      ...(pv ? [{ title: pv.name }, pg && { label: pg.collapsed ? `Expand ${pg.label}` : `Collapse ${pg.label}`, icon: pg.collapsed ? 'unfold-vertical' : 'fold-vertical', run: x('pivotGroup') }, { label: 'Show field list', icon: 'table-properties', run: x('pivotFields') }, { label: 'Insert slicer…', icon: 'filter', run: x('insertSlicer') }, { label: 'Refresh PivotTables', icon: 'refresh-cw', run: x('refresh') }, '-'] as Items : []),
      t && tcol && { title: `${t.name} · ${tcol.name}` }, inBody && { label: 'Expand record', icon: 'maximize-2', hint: 'Ctrl+Shift+K', run: x('expandRecord') }, f?.type === 'attachment' && { label: 'Attach files…', icon: 'paperclip', run: x('attach') },
      t && { label: 'Record', icon: 'rows-3', sub: [{ label: 'Insert above', run: x('addRecord', { row: Math.max(r, dataRange(t).r1) }) }, { label: 'Insert below', run: x('addRecord', { row: Math.min(r, dataRange(t).r2) + 1 }) }, { label: 'Duplicate', disabled: !inBody, run: x('duplicateRecord', { table: t.id, row: r }) }, { label: 'Delete', danger: true, disabled: !inBody, run: x('deleteRecords') }] },
      t && { label: 'Field', icon: 'columns-3', sub: [{ label: 'Edit field…', icon: 'pencil', run: x('editField') }, { label: 'Insert left…', run: x('addField', { at: k - t.ref.c1 }) }, { label: 'Insert right…', run: x('addField', { at: k - t.ref.c1 + 1 }) }, { label: 'Delete field', danger: true, run: x('deleteField') }] },
      !t && c.ants && { label: c.ants.cut ? 'Insert cut cells…' : 'Insert copied cells…', run: x('insertCells') }, !t && !c.ants && { label: 'Insert…', icon: 'plus', hint: 'Ctrl+Shift+Plus', run: x('insertCells') }, !t && { label: 'Delete…', icon: 'trash-2', hint: 'Ctrl+-', run: x('deleteCells') }, { label: 'Clear contents', icon: 'eraser', hint: 'Delete', run: x('clear') }, '-',
      { label: 'Sort', icon: 'arrow-down-a-z', sub: sortMenu(c).slice(0, 3) }, { label: 'Filter', icon: 'filter', sub: [{ label: "By this cell's value", run: x('filterByCell', 'value') }, { label: "By this cell's color", run: x('filterByCell', 'bg') }, { label: "By this cell's font color", run: x('filterByCell', 'font') }, '-', { label: 'Clear filters', run: x('clearFilters') }] }, { label: 'Conditional formatting', icon: 'palette', sub: cfMenu(c) }, '-',
      { label: cell?.x?.thread ? 'Open comments' : 'New comment', icon: 'message-square-plus', hint: 'Ctrl+Alt+M', run: x('comment') }, { label: cell?.x?.note ? 'Edit note' : 'New note', icon: 'sticky-note', hint: 'Shift+F2', run: x('note') }, { label: cell?.x?.link ? 'Edit link…' : 'Link…', icon: 'link', hint: 'Ctrl+K', run: x('insertLink') }, !f && { label: 'Attach files…', icon: 'paperclip', run: x('attach') }, '-',
      !t && { label: 'Define name…', icon: 'tag', run: x('defineName') }, { label: 'Pick from list…', icon: 'list', hint: 'Alt+Down', run: x('openList') },
    ] as Items)), { label: 'Design…', icon: 'palette', run: x('design') }, { label: 'Format cells…', icon: 'settings-2', hint: 'Ctrl+1', run: x('formatCells') },
  ];
}
function quickItems(c: Controller): Items {
  const x = (n: string, a?: any) => () => c.exec(n, a), cf = cfMenu(c).filter((i): i is Exclude<typeof i, string | false | null | undefined> => !!i && typeof i === 'object' && 'label' in i && /^(Highlight|Top|Data|Color|Icon)/.test(String(i.label))), charts = (() => { try { return recommendCharts(c.wb, c.sheet, c.data, 5); } catch { return []; } })();
  return [
    { label: 'Formatting', icon: 'palette', sub: [...cf, '-', { label: 'Clear rules', icon: 'eraser', run: x('clearCf', 'selection') }] },
    { label: 'Charts', icon: 'chart-column', disabled: !charts.length, sub: [...charts.map((s) => { const k = CHARTS.find((q) => q[0] === s.type); return { label: k?.[1] ?? s.type, icon: k?.[2], run: x('addChart', { spec: s, beside: c.data }) }; }), '-', { label: 'More charts…', run: x('recommendedCharts') }] },
    { label: 'Totals', icon: 'sigma', sub: [...([['Sum', 'SUM'], ['Average', 'AVERAGE'], ['Count', 'COUNT'], ['Max', 'MAX'], ['Min', 'MIN']] as const).map(([label, fn]) => ({ label, run: x('autoSum', fn) })), '-', { label: 'Running total', run: x('quickTotal', 'running') }, { label: '% of total', run: x('quickTotal', 'percent') }] },
    { label: 'Tables', icon: 'table', sub: [!tableOf(c) && { label: 'Table', icon: 'table', run: x('insertTable') }, { label: 'PivotTable', icon: 'table-properties', run: x('insertPivot') }, !!tableOf(c) && { label: 'Slicer…', icon: 'filter', run: x('insertSlicer') }] },
    { label: 'Sparklines', icon: 'chart-line', sub: (['line', 'column', 'winLoss'] as const).map((k) => ({ label: { line: 'Line', column: 'Column', winLoss: 'Win/Loss' }[k], run: x('insertSparkline', k) })) },
  ];
}
function drawingItems(c: Controller): Items {
  const d = c.sheet.meta.drawings.find((q) => q.id === c.drawing), x = (n: string, a?: any) => () => c.exec(n, a); if (!d) return []; if (c.readOnly) return [d.kind === 'chart' && { label: 'Save as image', icon: 'download', run: x('chartImage') }];
  return [{ label: 'Cut', icon: 'scissors', run: () => { c.exec('copy'); c.exec('clear'); } }, { label: 'Copy', icon: 'copy', run: x('copy') }, { label: 'Duplicate', icon: 'copy-plus', run: x('duplicateDrawing') }, '-', d.kind === 'chart' && { label: 'Edit chart…', icon: 'chart-column', run: x('editChart') }, d.kind === 'chart' && { label: 'Save as image', icon: 'download', run: x('chartImage') }, d.kind === 'slicer' && { label: 'Slicer settings…', icon: 'filter', run: x('slicerOptions') }, d.kind === 'shape' && { label: 'Format shape…', icon: 'palette', run: () => c.openPanel('shape', { id: d.id }) }, !!d.link && { label: 'Open link', icon: 'external-link', run: x('followLink', { url: d.link }) }, !!d.link && !c.readOnly && { label: 'Remove link', run: () => c.updateDrawing(d.id, (q) => ({ ...q, link: undefined }), 'Remove Link') }, (d.kind === 'image' || d.kind === 'shape') && !c.readOnly && { label: 'Rotate right 90°', run: () => c.updateDrawing(d.id, (q) => ({ ...q, rot: ((q.rot ?? 0) + 90) % 360 || undefined }), 'Rotate') }, d.kind !== 'chart' && { label: 'Alt text…', run: () => c.openDialog('altText', { id: d.id }) }, { label: 'Bring to front', run: x('drawingOrder', true) }, { label: 'Send to back', run: x('drawingOrder', false) }, '-', { label: 'Delete', icon: 'trash-2', danger: true, hint: 'Delete', run: x('clear') }];
}

const OPS: Record<'number' | 'text' | 'date', [FilterOp, string][]> = {
  number: [['eq', 'Equals'], ['ne', 'Does not equal'], ['gt', 'Greater than'], ['gte', 'Greater than or equal'], ['lt', 'Less than'], ['lte', 'Less than or equal'], ['between', 'Between']],
  text: [['eq', 'Equals'], ['ne', 'Does not equal'], ['begins', 'Begins with'], ['ends', 'Ends with'], ['contains', 'Contains'], ['notContains', 'Does not contain']],
  date: [['on', 'Equals'], ['before', 'Before'], ['after', 'After'], ['between', 'Between'], ['today', 'Today'], ['thisWeek', 'This week'], ['thisMonth', 'This month'], ['thisYear', 'This year'], ['withinLast', 'In the last … days'], ['withinNext', 'In the next … days']],
};
function FilterMenu({ r, col, close }: { r: number; col: number; close: () => void }) {
  const c = useCtl(), s = c.sheet, t = filterAt(s, r, col), off = t ? col - t.filter.ref.c1 : 0, cur = t?.filter.cols[off], vals = useMemo(() => (t ? distinctValues(s, t, col) : []), []), [q, setQ] = useState(''), [sel, setSel] = useState<Set<string>>(() => new Set(cur?.values ?? vals.map((v) => v.text)));
  const kind = useMemo(() => { let n = 0, d = 0, x = 0; for (const v of vals) { if (typeof v.v === 'number') n++; else if (typeof v.v === 'string') x++; } const f = t && cellFormat(s, t.body.r1, col); if (f && isDateFormat(f)) d = n; return d && d >= x ? 'date' : n > x ? 'number' : 'text'; }, []), [cond, setCond] = useState<{ op: FilterOp; a: string; b: string } | null>(cur?.conditions?.[0] ? { op: cur.conditions[0].op, a: String(cur.conditions[0].value ?? ''), b: String(cur.conditions[0].value2 ?? '') } : null);
  const colors = useMemo(() => { const bg = new Set<string>(), fg = new Set<string>(); if (t) for (let i = t.body.r1; i <= Math.min(t.body.r2, t.body.r1 + 5000, s.rowCount - 1); i++) { const st = s.style(i, col); if (st.bg) bg.add(st.bg); if (st.color) fg.add(st.color); } return { bg: [...bg].slice(0, 10), fg: [...fg].slice(0, 10) }; }, []);
  if (!t) return null; const shown = vals.filter((v) => (v.text || '(Blanks)').toLowerCase().includes(q.toLowerCase())), allOn = shown.every((v) => sel.has(v.text)), some = shown.some((v) => sel.has(v.text));
  const apply = (f: ColumnFilter | null) => { close(); c.run(() => setColumnFilter(s, t, off, f)); }, num = (x: string): any => { const p = parseInput(x, c.wb.locale); return typeof p.v === 'number' ? p.v : x; };
  const ok = () => {
    if (cond) { const need = !/^(today|this)/.test(cond.op); if (!need || cond.a !== '') { apply({ conditions: [{ op: cond.op, value: kind === 'text' && cond.op !== 'eq' && cond.op !== 'ne' ? cond.a : num(cond.a), ...(cond.op === 'between' ? { value2: num(cond.b) } : {}) }] }); return; } }
    const keep = q ? shown.filter((v) => sel.has(v.text)) : vals.filter((v) => sel.has(v.text)); if (keep.length === vals.length) apply(null); else if (!keep.length) return; else apply({ values: keep.map((v) => v.text) });
  };
  const flip = (k: string[]) => { const n = new Set(sel), on = k.every((x) => n.has(x)); for (const x of k) if (on) n.delete(x); else n.add(x); setSel(n); };
  const sort = (desc: boolean, extra: any = {}) => { close(); if (c.allowed('sort') && c.guard([t.body])) c.run(() => sortFiltered(s, t, col, desc, extra)); }, sw = (k: string) => <i className="xts-cfsw" style={{ background: resolveColor(k, c.palette) }} />, names = kind === 'text' ? ['Sort A to Z', 'Sort Z to A'] : kind === 'date' ? ['Sort oldest to newest', 'Sort newest to oldest'] : ['Sort smallest to largest', 'Sort largest to smallest'];
  return (
    <div className="xts-filter">
      <Menu onDone={() => {}} items={[{ label: names[0], icon: 'arrow-down-a-z', run: () => sort(false) }, { label: names[1], icon: 'arrow-up-a-z', run: () => sort(true) }, (colors.bg.length > 0 || colors.fg.length > 0) && { label: 'Sort by color', icon: 'palette', sub: [...colors.bg.map((k) => ({ label: 'Cell color on top', swatch: sw(k), run: () => sort(false, { by: 'bg', color: k }) })), ...colors.fg.map((k) => ({ label: 'Font color on top', swatch: sw(k), run: () => sort(false, { by: 'font', color: k }) }))] }, '-',
        { label: 'Clear filter', icon: 'filter-x', disabled: !cur, run: () => apply(null) }, (colors.bg.length > 0 || colors.fg.length > 0) && { label: 'Filter by color', icon: 'filter', sub: [...colors.bg.map((k) => ({ label: 'Cell color', swatch: sw(k), run: () => apply({ color: { kind: 'bg', color: k } }) })), ...colors.fg.map((k) => ({ label: 'Font color', swatch: sw(k), run: () => apply({ color: { kind: 'font', color: k } }) })), { label: 'No fill', icon: 'ban', run: () => apply({ color: { kind: 'bg', color: null } }) }] as Items },
        { label: { text: 'Text filters', number: 'Number filters', date: 'Date filters' }[kind], icon: 'sliders-horizontal', on: cond ? true : undefined, sub: [...OPS[kind].map(([op, l]) => ({ label: l + (/^(today|this)/.test(op) ? '' : '…'), run: () => (/^(today|this)/.test(op) ? apply({ conditions: [{ op }] }) : setCond({ op, a: '', b: '' })) })), ...(kind === 'number' ? (['-', { label: 'Top 10', run: () => apply({ top: { n: 10 } }) }, { label: 'Bottom 10', run: () => apply({ top: { n: 10, bottom: true } }) }, { label: 'Above average', run: () => apply({ average: 'above' }) }, { label: 'Below average', run: () => apply({ average: 'below' }) }] as Items) : [])] }]} />
      {cond ? <div className="xts-pad xts-cond"><div className="xts-row"><b>{OPS[kind].find((o) => o[0] === cond.op)?.[1] ?? cond.op}</b><Btn icon="x" title="Remove condition" onClick={() => setCond(null)} /></div><input className="xts-input" autoFocus aria-label="Value" placeholder={kind === 'date' && !/within/.test(cond.op) ? 'm/d/yyyy' : 'Value'} value={cond.a} onChange={(e) => setCond({ ...cond, a: e.target.value })} onKeyDown={(e) => { if (e.key === 'Enter') ok(); }} />{cond.op === 'between' && <input className="xts-input" aria-label="Second value" placeholder="and" value={cond.b} onChange={(e) => setCond({ ...cond, b: e.target.value })} onKeyDown={(e) => { if (e.key === 'Enter') ok(); }} />}</div> : <>
        <div className="xts-pad"><input className="xts-input" autoFocus aria-label="Search values" placeholder="Search" value={q} onChange={(e) => { setQ(e.target.value); if (e.target.value && !q) setSel(new Set(vals.map((v) => v.text))); }} onKeyDown={(e) => { if (e.key === 'Enter') ok(); }} /></div>
        <div className="xts-checks" role="group" aria-label="Values"><label className="xts-check"><input type="checkbox" checked={allOn} ref={(el) => { if (el) el.indeterminate = !allOn && some; }} onChange={() => flip(shown.map((v) => v.text))} /><span>{q ? '(Select all search results)' : '(Select all)'}</span></label>
          {shown.slice(0, 1000).map((v) => <label key={v.text} className="xts-check"><input type="checkbox" checked={sel.has(v.text)} onChange={() => flip([v.text])} /><span>{v.text || '(Blanks)'}</span><small>{v.n}</small></label>)}{shown.length > 1000 && <div className="xts-hint">Showing the first 1,000 of {shown.length.toLocaleString()} values. Search to narrow them down.</div>}</div></>}
      <div className="xts-foot"><button type="button" className="xts-button" onClick={close}>Cancel</button><button type="button" className="xts-button xts-primary" disabled={!cond && !some} onClick={ok}>Apply</button></div>
    </div>
  );
}

/** Option picker for select, collaborator and link fields. */
export function ChoiceList({ options, value, multi, create, onChange, onDone, user, chips = true, start = '' }: { options: { name: string; key?: string; color?: string; sub?: string }[]; value: string[]; multi: boolean; create?: boolean; onChange: (v: string[]) => void; onDone: () => void; user?: boolean; chips?: boolean; start?: string }) {
  const [q, setQ] = useState(start), [at, setAt] = useState(0), list = options.filter((o) => o.name.toLowerCase().includes(q.trim().toLowerCase())).slice(0, 300), exact = options.some((o) => o.name.toLowerCase() === q.trim().toLowerCase()), add = !!create && !!q.trim() && !exact, n = list.length + (add ? 1 : 0), ref = useRef<HTMLDivElement>(null);
  useEffect(() => { ref.current?.querySelector('.xts-hot')?.scrollIntoView({ block: 'nearest' }); }, [at]);
  const has = (x: string) => value.some((v) => v.toLowerCase() === x.toLowerCase()), pick = (x: string) => { if (!multi) { onChange(has(x) ? [] : [x]); onDone(); return; } onChange(has(x) ? value.filter((v) => v.toLowerCase() !== x.toLowerCase()) : [...value, x]); setQ(''); };
  const go = (i: number) => { if (i < list.length) pick(list[i].key ?? list[i].name); else if (add) pick(q.trim().replace(/,/g, ' ')); };
  return (
    <div className="xts-choices" onKeyDown={(e) => { if (e.key === 'ArrowDown') { e.preventDefault(); setAt((at + 1) % Math.max(1, n)); } else if (e.key === 'ArrowUp') { e.preventDefault(); setAt((at + n - 1) % Math.max(1, n)); } else if (e.key === 'Enter') { e.preventDefault(); if (n) go(Math.min(at, n - 1)); } else if (e.key === 'Tab') { e.preventDefault(); onDone(); } else if (e.key === 'Backspace' && !q && value.length) onChange(value.slice(0, -1)); }}>
      <div className="xts-pad"><input className="xts-input" data-autofocus aria-label="Find an option" placeholder={create ? 'Find or create an option' : 'Find'} value={q} onChange={(e) => { setQ(e.target.value); setAt(0); }} /></div>
      <div ref={ref} className="xts-scroll" role="listbox" aria-multiselectable={multi} style={{ maxHeight: 260 }}>
        {list.map((o, i) => <div key={o.key ?? o.name} role="option" aria-selected={has(o.key ?? o.name)} className={cx('xts-choice', i === at && 'xts-hot')} onMouseEnter={() => setAt(i)} onClick={() => pick(o.key ?? o.name)}>{user && <Avatar name={o.name} />}{chips && !user ? <span className="xts-chip" style={{ background: o.color ?? '#dfe3e8' }}>{o.name}</span> : <span>{o.name}</span>}{o.sub && <small>{o.sub}</small>}{has(o.key ?? o.name) && <Icon name="check" size={14} />}</div>)}
        {add && <div role="option" aria-selected={false} className={cx('xts-choice', at === list.length && 'xts-hot')} onMouseEnter={() => setAt(list.length)} onClick={() => go(list.length)}><Icon name="plus" size={14} /> Create <b>{q.trim()}</b></div>}{!n && <div className="xts-hint xts-pad">Nothing found</div>}
      </div>
    </div>
  );
}
export const Avatar = ({ name, size = 20 }: { name: string; size?: number }) => <span className="xts-avatar" style={{ background: avatarColor(name), width: size, height: size, fontSize: size * 0.42 }}>{initials(name)}</span>;
/** Choices offered by a relational or select field. */
/** `keyed`: one entry per linked record, also when names repeat. */
export function fieldChoices(c: Controller, f: { type?: string; options?: any }, keyed = false): { name: string; key?: string; color?: string; sub?: string }[] {
  if (f.type === 'user') return c.wb.meta.users.map((u) => ({ name: u.name, sub: u.email })); if (f.type !== 'link') return f.options?.options ?? [];
  const t = c.wb.tableByName(f.options?.table ?? ''); if (!t) return []; const d = dataRange(t), o: { name: string; key?: string; sub?: string }[] = [], seen = new Set<string>();
  for (let r = d.r1; r <= d.r2 && o.length < 50000; r++) { const n = displayText(t.sheet, r, d.c1); if (n && (keyed || !seen.has(n))) { seen.add(n); o.push({ name: n, key: keyed ? linkKey(r, n) : undefined, sub: d.c2 > d.c1 ? displayText(t.sheet, r, d.c1 + 1) : undefined }); } } return o;
}
function Choices({ r, col, close }: { r: number; col: number; close: () => void }) {
  const c = useCtl(), f = fieldAt(c.sheet, r, col); if (!f) return null; const v = c.sheet.value(r, col), value = f.type === 'link' ? linksOf(c.sheet, f, r, col).map((q) => (q.row >= 0 ? linkKey(q.row, q.name) : q.name)) : partsOf(c.sheet, f, v), multi = f.type === 'multiSelect' || (f.type !== 'singleSelect' && f.options?.multiple !== false && f.type === 'link') || !!f.options?.multiple;
  return <ChoiceList options={fieldChoices(c, f, true)} value={value} multi={multi} create={/Select$/.test(f.type!)} user={f.type === 'user'} chips={f.type !== 'link'} onChange={(names) => c.exec('setChoices', { r, c: col, names })} onDone={close} />;
}
const DAYS = ['Su', 'Mo', 'Tu', 'We', 'Th', 'Fr', 'Sa'], MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
export { MONTHS, DAYS };
export const serialOf = (y: number, m: number, d: number) => dateToSerial(new Date(y, m, d));
/** Month calendar working on date serials. */
export function Calendar({ value, onPick }: { value: number | null; onPick: (serial: number) => void }) {
  const [yt, setYt] = useState<string | null>(null);
  const today = Math.floor(dateToSerial(new Date())), p = serialToParts(Math.floor(value ?? today)), [ym, setYm] = useState({ y: p.y, m: p.m - 1 }), first = serialOf(ym.y, ym.m, 1), dow = new Date(ym.y, ym.m, 1).getDay(), move = (d: number) => setYm((o) => { const k = o.y * 12 + o.m + d; return { y: Math.floor(k / 12), m: ((k % 12) + 12) % 12 }; });
  return <div className="xts-cal"><div className="xts-cal-head"><Btn icon="chevron-left" title="Previous month" onClick={() => move(-1)} /><b>{MONTHS[ym.m]}</b><input className="xts-input" type="number" aria-label="Year" value={yt ?? ym.y} onBlur={() => setYt(null)} onChange={(e) => { const y = +e.target.value; setYt(e.target.value); if (y >= 1900 && y <= 9999) setYm({ ...ym, y }); }} /><Btn icon="chevron-right" title="Next month" onClick={() => move(1)} /></div>
    <div className="xts-cal-grid">{DAYS.map((d) => <span key={d}>{d}</span>)}{Array.from({ length: 42 }, (_, i) => { const n = first - dow + i, q = serialToParts(n), out = q.m - 1 !== ym.m; return <button key={i} type="button" className={cx(out && 'xts-out', n === today && 'xts-today', value !== null && n === Math.floor(value) && 'xts-on')} aria-label={`${MONTHS[q.m - 1]} ${q.d}, ${q.y}`} onClick={() => onPick(n)}>{q.d}</button>; })}</div></div>;
}
function CalendarPick({ r, col, close }: { r: number; col: number; close: () => void }) {
  const c = useCtl(), v = c.sheet.value(r, col), n = typeof v === 'number' ? v : null, f = fieldAt(c.sheet, r, col), time = f?.type === 'datetime', set = (x: number | null) => { const o = c.sheet.style(r, col).nf; c.exec('setCell', { r, c: col, v: x }); if (x !== null && !o && !f?.type) c.exec('numFmt', 'm/d/yyyy'); }, frac = n === null ? 0 : n % 1, hh = Math.floor(frac * 24 + 1e-9), mm = Math.round((frac * 24 - hh) * 60);
  return <div><Calendar value={n} onPick={(d) => { set(d + frac); if (!time) close(); }} />{time && <div className="xts-pad"><input className="xts-input" type="time" aria-label="Time" value={`${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}`} onChange={(e) => { const [a, b] = e.target.value.split(':').map(Number); set(Math.floor(n ?? dateToSerial(new Date())) + ((a || 0) * 60 + (b || 0)) / 1440); }} /></div>}<div className="xts-foot"><button type="button" className="xts-button" onClick={() => { set(null); close(); }}>Clear</button><button type="button" className="xts-button" onClick={() => { set(Math.floor(dateToSerial(new Date())) + frac); close(); }}>Today</button></div></div>;
}
