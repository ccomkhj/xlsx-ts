import type { Col } from './columns.js';
import type { GridCore } from './core.js';
import { csvOf } from './export.js';
import type { RowNode } from './rows.js';
import type { GridApi } from './types.js';

/** Hand a file to the browser's downloads. */
function save(blob: Blob, name: string) { const a = document.createElement('a'), url = URL.createObjectURL(blob); a.href = url; a.download = name; a.style.display = 'none'; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(url), 10000); }
const named = (n: string | undefined, ext: string) => { const t = n ?? 'export'; return t.toLowerCase().endsWith('.' + ext) ? t : `${t}.${ext}`; };

export function makeApi(g: GridCore): GridApi {
  const cols = (l: readonly any[]) => l.map((k) => g.col(k)).filter((c): c is Col => !!c), order = (l: RowNode[], f: (n: any, i: number) => void) => l.forEach(f);
  return {
    getGridOption: (k) => g.options[k], setGridOption: (k, v) => g.setOptions({ [k]: v }), updateGridOptions: (o) => g.setOptions(o), isDestroyed: () => g.dead, destroy: () => g.destroy(),
    getColumn: (k) => g.col(k) ?? null, getColumns: () => [...g.primary], getAllDisplayedColumns: () => [...g.shown], getDisplayedCenterColumns: () => [...g.center], getDisplayNameForColumn: (c, at) => g.nameOf(c as Col, at),
    getColumnState: () => g.state(), applyColumnState: (p) => g.applyState(p), resetColumnState: () => g.resetState(), setColumnsVisible: (l, on) => { g.applyState({ state: cols(l).map((c) => ({ colId: c.id, hide: !on })) }); }, setColumnsPinned: (l, pinned) => { g.applyState({ state: cols(l).map((c) => ({ colId: c.id, pinned })) }); },
    setColumnWidths: (l) => g.resize(l.flatMap(({ key, newWidth }) => { const c = g.col(key); return c ? [[c, newWidth] as [Col, number]] : []; }), 'api'), moveColumns: (l, to) => { const m = cols(l), rest = g.primary.filter((c) => !m.includes(c)); g.move(m, rest[to] ?? null, 'api'); },
    autoSizeColumns: (l) => g.view?.autoSize(cols(l)), autoSizeAllColumns: () => g.view?.autoSize(g.shown.filter((c) => c.kind !== 'select')), sizeColumnsToFit: () => { const l = g.shown.filter((c) => c.kind !== 'select' && !c.def.suppressSizeToFit), fixed = g.shown.filter((c) => !l.includes(c)).reduce((n, c) => n + c.actual, 0), sum = l.reduce((n, c) => n + c.actual, 0), room = g.room - fixed; if (sum && room > 0) g.resize(l.map((c) => [c, Math.floor((c.actual * room) / sum)]), 'api'); }, isPivotMode: () => g.pivoting,
    getRowNode: (id) => g.node(id), getDisplayedRowAtIndex: (i) => g.displayed[i], getDisplayedRowCount: () => g.displayed.length, getPinnedBottomRow: (i) => g.bottom[i],
    forEachNode: (f) => order(g.allNodes(), f), forEachLeafNode: (f) => order(g.leaves, f), forEachNodeAfterFilter: (f) => order(g.sortedNodes(), f), forEachNodeAfterFilterAndSort: (f) => order(g.sortedNodes(), f),
    getCellValue: ({ rowNode, colKey, useFormatter }) => { const c = g.col(colKey); if (!c) return undefined; const v = g.value(rowNode as RowNode, c); return (useFormatter ? g.text(rowNode as RowNode, c, v) : v) as any; },
    getSelectedRows: () => g.selectedNodes().flatMap((n) => (n.data === undefined ? [] : [n.data])), getSelectedNodes: () => g.selectedNodes(), setNodesSelected: ({ nodes, newValue, source }) => g.select(nodes as RowNode[], newValue, source ?? 'api'), selectAll: (m, s) => g.selectAll(true, m, s ?? 'apiSelectAll'), deselectAll: (m, s) => g.selectAll(false, m, s ?? 'apiSelectAll'),
    expandAll: () => g.expandAll(true), collapseAll: () => g.expandAll(false), refreshCells: (p) => g.refresh(p), redrawRows: (p) => g.refresh({ ...p, suppressFlash: true }), refreshHeader: () => { g.epoch++; g.emit(); }, onFilterChanged: () => { g.rebuild(); g.emit(); }, refreshClientSideRowModel: () => { for (const n of g.leaves) n.search = null; g.rebuild(); g.emit(); },
    ensureIndexVisible: (i, at) => g.view?.showRow(i, at), ensureNodeVisible: (n, at) => { if (n.rowIndex !== null && !n.rowPinned) g.view?.showRow(n.rowIndex, at); }, ensureColumnVisible: (k, at) => { const c = g.col(k); if (c && g.at(c) >= 0) g.view?.showColumn(c, at); },
    startEditingCell: ({ rowIndex, colKey, key }) => { const n = g.displayed[rowIndex], c = g.col(colKey); if (n && c) g.startEdit(n, c, key ?? null); }, stopEditing: (cancel) => { g.stopEdit(cancel); }, getEditingCells: () => (g.editing ? [{ rowIndex: g.editing.node.rowIndex ?? 0, rowPinned: g.editing.node.rowPinned, column: g.editing.col }] : []), getCellEditorInstances: () => (g.editing ? [g.editing] : []), undoCellEditing: () => g.undo(), redoCellEditing: () => g.undo(false),
    setFocusedCell: (i, k, pinned) => { const n = pinned === 'bottom' ? g.bottom[i] : pinned === 'top' ? g.top[i] : g.displayed[i], c = g.col(k); if (n && c && g.at(c) >= 0) { g.setFocus(n, c); g.reveal(n, c); g.view?.focus(); } }, getFocusedCell: () => (g.focus ? { rowIndex: g.focus.node.rowIndex ?? 0, rowPinned: g.focus.node.rowPinned, column: g.focus.col } : null), clearFocusedCell: () => g.setFocus(null, null), getCellRanges: () => (g.blocksOn ? g.ranges() : null), clearCellSelection: () => { g.blocks = []; g.emit(); },
    copySelectedRangeToClipboard: (p) => { void navigator.clipboard?.writeText(g.copyText(p?.includeHeaders)); },
    getDataAsExcel: async (p) => { const { excelOf } = await import('./excel.js'); return new Blob([excelOf(g, { ...g.options.defaultExcelExportParams, ...p }) as BlobPart], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }); }, async exportDataAsExcel(p) { const q = { ...g.options.defaultExcelExportParams, ...p }; save(await this.getDataAsExcel(q), named(q.fileName, 'xlsx')); },
    getDataAsCsv: (p) => csvOf(g, { ...g.options.defaultCsvExportParams, ...p }), exportDataAsCsv(p) { const q = { ...g.options.defaultCsvExportParams, ...p }; save(new Blob(['\ufeff' + csvOf(g, q)], { type: 'text/csv;charset=utf-8' }), named(q.fileName, 'csv')); },
  };
}
