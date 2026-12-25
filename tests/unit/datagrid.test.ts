import { describe, expect, it, vi } from 'vitest';
import { GridCore } from '../../src/grid/core.js';
import { readXlsx } from '../../src/core/index.js';
import type { ColDef, GridOptions } from '../../src/grid/types.js';

interface Line { id: string; product: string; size: string; qty: number | null; price: number | null }
const lines = (): Line[] => [{ id: 'a', product: 'Shirt', size: 'S', qty: 10, price: 5 }, { id: 'b', product: 'Coat', size: 'M', qty: 20, price: 7.5 }, { id: 'c', product: 'Shirt', size: 'L', qty: 30, price: null }, { id: 'd', product: 'Coat', size: 'S', qty: null, price: 2 }];
const columns: ColDef<Line>[] = [{ colId: 'product', field: 'product' }, { colId: 'size', field: 'size' }, { colId: 'qty', field: 'qty', editable: true, cellEditor: 'agNumberCellEditor', aggFunc: 'sum' }, { colId: 'price', field: 'price', editable: true, cellEditor: 'agNumberCellEditor', aggFunc: 'avg', valueFormatter: (p) => (p.value == null ? '' : `€${p.value.toFixed(2)}`) }];
const make = (more: GridOptions<Line> = {}) => { const g = new GridCore({ columnDefs: columns, rowData: lines(), getRowId: (p: any) => p.data.id, cellSelection: { handle: { mode: 'fill' } }, locale: 'en-US', ...more } as GridOptions); return { g, api: g.api, ids: () => g.displayed.map((n) => n.id), col: (id: string) => g.displayed.map((n) => g.value(n, g.col(id)!)), at: (r: number, c: string) => g.setFocus(g.displayed[r], g.col(c)!), to: (r: number, c: string) => g.setFocus(g.displayed[r], g.col(c)!, 'extend') }; };

describe('columns', () => {
  it('state goes out and comes back, with order, and hides the rest by default', () => {
    const x = make(); x.api.applyColumnState({ state: [{ colId: 'price', hide: false, sort: 'desc' }, { colId: 'product', hide: false }], applyOrder: true, defaultState: { hide: true, sort: null } });
    expect(x.api.getAllDisplayedColumns().map((c) => c.getColId())).toEqual(['price', 'product']); const saved = x.api.getColumnState(), y = make(); y.api.applyColumnState({ state: saved, applyOrder: true }); expect(y.api.getColumnState()).toEqual(saved);
  });
  it('new definitions with the same settings keep what a person changed', () => {
    const x = make(); x.api.applyColumnState({ state: [{ colId: 'qty', width: 333, sort: 'asc' }] }); x.g.setOptions({ ...x.g.options, columnDefs: columns.map((c) => ({ ...c })) }); expect(x.api.getColumnState().find((c) => c.colId === 'qty')).toMatchObject({ width: 333, sort: 'asc' });
  });
  it('unknown columns are reported, not thrown', () => { expect(make().api.applyColumnState({ state: [{ colId: 'nope', hide: true }] })).toBe(false); });
});

describe('rows', () => {
  it('empty values sort first, ties keep their order', () => { const x = make(); x.g.sortBy(x.g.col('price')!, false); expect(x.ids()).toEqual(['c', 'd', 'a', 'b']); x.g.sortBy(x.g.col('product')!, false); expect(x.ids()).toEqual(['b', 'd', 'a', 'c']); });
  it('groups add up what the search leaves, and a grouped column is searched though it is hidden', () => {
    const x = make({ quickFilterText: 'coat' }); x.api.applyColumnState({ state: [{ colId: 'product', rowGroup: true, hide: true }] }); expect(x.ids()).toEqual(['row-group-product-Coat']); expect(x.col('qty')).toEqual([20]); expect(x.col('price')).toEqual([4.75]);
  });
  it('a group made by key shows the value people know', () => {
    const x = make({ columnDefs: [{ colId: 'product', field: 'product', rowGroup: true, hide: true, keyCreator: (p: any) => p.data.product.length }, ...columns.slice(1)] as any }); const c = x.g.col('ag-Grid-AutoColumn')!; expect(x.g.displayed.map((n) => [n.key, x.g.value(n, c)])).toEqual([['5', 'Shirt'], ['4', 'Coat']]);
  });
  it('open groups stay open when the data changes', () => { const x = make(); x.api.applyColumnState({ state: [{ colId: 'product', rowGroup: true }] }); x.g.displayed[0].setExpanded(true); expect(x.ids()).toHaveLength(4); x.g.setOptions({ ...x.g.options, rowData: lines().map((l) => ({ ...l, qty: 1 })) }); expect(x.ids()).toHaveLength(4); });
});

describe('pivot', () => {
  const pivot = (more = {}) => { const x = make({ pivotMode: true, pivotRowTotals: 'after', suppressAggFuncInHeader: true, columnDefs: [{ ...columns[0], rowGroup: true }, { ...columns[1], pivot: true }, { colId: 'id', field: 'id', pivot: true }, columns[2]] as any, ...more }); return { ...x, heads: () => x.g.shown.map((c) => [...c.groups.map((h) => h.def.headerName), x.g.nameOf(c, 'header')].join('/')) }; };
  it('closed groups show their total, open ones what is inside, and the numbers add up', () => {
    const x = pivot(); expect(x.heads().slice(1)).toEqual(['L/Qty', 'M/Qty', 'S/Qty', 'Total/Qty']); expect(x.g.shown.slice(1).map((c) => x.g.value(x.g.displayed[0], c))).toEqual([30, null, 10, 40]); x.g.togglePivot(['S']); expect(x.heads().slice(3)).toEqual(['S/a/Qty', 'S/d/Qty', 'Total/Qty']);
  });
  it('generated columns are not part of the state the app saves', () => { expect(pivot().api.getColumnState().map((c) => c.colId).filter((c) => !c.startsWith('ag-'))).toEqual(['product', 'size', 'id', 'qty']); });
});

describe('editing', () => {
  it('the host record is left alone and the edit is reported once', () => {
    const rows = lines(), onCellValueChanged = vi.fn(), x = make({ rowData: rows, onCellValueChanged }); x.g.startEdit(x.g.displayed[0], x.g.col('qty')!, null); x.g.type(99); x.g.stopEdit(); expect(rows[0].qty).toBe(10); expect(x.col('qty')[0]).toBe(99); expect(onCellValueChanged).toHaveBeenCalledTimes(1); expect(onCellValueChanged.mock.calls[0][0]).toMatchObject({ oldValue: 10, newValue: 99 });
  });
  it('emptying a cell reports empty, also when the column then shows a fallback', () => {
    const onCellValueChanged = vi.fn(), x = make({ onCellValueChanged, columnDefs: [{ colId: 'price', editable: true, valueGetter: (p: any) => p.data.price ?? 12.5, valueSetter: (p: any) => { p.data.price = p.newValue; return true; } }] }); x.at(0, 'price'); x.g.clear(); expect(onCellValueChanged.mock.calls[0][0]).toMatchObject({ oldValue: 5, newValue: null }); expect(x.col('price')[0]).toBe(12.5);
  });
  it('an invalid value is not kept', () => { const x = make(); x.g.startEdit(x.g.displayed[0], x.g.col('qty')!, null); x.g.type(-5, 'Enter 0 or more.'); expect(x.g.stopEdit()).toBe(false); expect(x.col('qty')[0]).toBe(10); });
  it('undo and redo take a paste as one step', () => { const x = make({ undoRedoCellEditing: true }); x.at(0, 'qty'); x.g.paste('1\n2\n3'); expect(x.col('qty')).toEqual([1, 2, 3, null]); x.g.undo(true); expect(x.col('qty')).toEqual([10, 20, 30, null]); x.g.undo(false); expect(x.col('qty')).toEqual([1, 2, 3, null]); });
});

describe('numbers as people write them', () => {
  it.each([['en-US', '1,234.50', 1234.5], ['en-US', '€12.40', 12.4], ['en-US', '12,7', 12.7], ['en-US', '19%', 0.19], ['en-US', '-3', -3], ['de-DE', '1.234,50 €', 1234.5], ['de-DE', '€ 8,70', 8.7], ['de-DE', '1.234,50', 1234.5], ['de-DE', '12.7', 12.7], ['de-CH', '1’234.50', 1234.5], ['en-US', 'abc', null], ['en-US', '1.2.3', null], ['en-US', '', null]])('%s %s', (locale, text, n) => { expect(make({ locale }).g.number(text)).toBe(n); });
});

describe('copy, paste and fill', () => {
  it('what is copied can be pasted back', () => { const x = make(); x.at(0, 'qty'); x.to(1, 'price'); const text = x.g.copyText(); expect(text).toBe('10\t€5.00\r\n20\t€7.50'); x.at(2, 'qty'); x.g.paste(text); expect(x.col('qty')).toEqual([10, 20, 10, 20]); expect(x.col('price')).toEqual([5, 7.5, 5, 7.5]); });
  it('text pasted into numbers and cells that are not editable are left alone', () => { const x = make(); x.at(0, 'size'); x.g.paste('XL\tmany\t3'); expect(x.g.displayed[0].data).toEqual({ ...lines()[0], price: 3 }); });
  it('one value fills the block; more than fits stops at the end', () => { const x = make(); x.at(0, 'qty'); x.to(2, 'qty'); x.g.paste('7'); expect(x.col('qty')).toEqual([7, 7, 7, null]); x.at(3, 'price'); x.g.paste('1\n2\n3\n4'); expect(x.col('price')).toEqual([5, 7.5, null, 1]); });
  it('a series goes on, a single number repeats', () => { const x = make(); x.at(0, 'qty'); x.to(1, 'qty'); x.g.fill({ r: 3, c: x.g.at('qty') }); expect(x.col('qty')).toEqual([10, 20, 30, 40]); x.at(0, 'price'); x.g.fill({ r: 3, c: x.g.at('price') }); expect(x.col('price')).toEqual([5, 5, 5, 5]); });
});

describe('selection', () => {
  const rowSelection = { mode: 'multiRow', selectAll: 'filtered', groupSelects: 'descendants' } as const;
  it('all means all that match the search, and stays when the search goes', () => { const x = make({ rowSelection, quickFilterText: 'coat' }); x.g.selectAll(true, 'filtered', 'uiSelectAllFiltered'); expect(x.g.allSelected).toBe(true); x.api.setGridOption('quickFilterText', ''); expect(x.g.allSelected).toBeUndefined(); expect(x.api.getSelectedRows().map((r: Line) => r.id)).toEqual(['b', 'd']); });
  it('survives new data and lets go of rows that left', () => { const onSelectionChanged = vi.fn(), x = make({ rowSelection, onSelectionChanged }); x.g.select([x.g.displayed[0], x.g.displayed[1]], true, 'api'); onSelectionChanged.mockClear(); x.g.setOptions({ ...x.g.options, rowData: lines().slice(1) }); expect(x.api.getSelectedRows().map((r: Line) => r.id)).toEqual(['b']); expect(onSelectionChanged).toHaveBeenCalledTimes(1); });
});

describe('export', () => {
  it('Excel gets numbers with their formats, below the headers', async () => {
    const x = make({ excelStyles: [{ id: 'money', numberFormat: { format: '0.00' } }], columnDefs: [columns[0], { ...columns[3], cellClass: 'money' }] as any }), wb = readXlsx(new Uint8Array(await (await x.api.getDataAsExcel()).arrayBuffer())), s = wb.sheets[0]; expect([s.value(0, 0), s.value(0, 1), s.value(1, 0), s.value(1, 1)]).toEqual(['Product', 'Price', 'Shirt', 5]);
  });
  it('CSV quotes what needs it', () => { const x = make({ rowData: [{ ...lines()[0], product: 'A "big", shirt' }] }); expect(x.api.getDataAsCsv()).toContain('"A ""big"", shirt"'); });
});

describe('numbers as people write them', () => {
  const read = (locale: string, l: string[]) => { const { g } = make({ locale }); return l.map((t) => g.number(t)); };
  it('one mark follows the locale, two marks speak for themselves', () => {
    expect(read('de-DE', ['1.234', '1.500 €', '1.234.567', '12.50', '0.125', '1.234,50', '1,234.50'])).toEqual([1234, 1500, 1234567, 12.5, 0.125, 1234.5, 1234.5]);
    expect(read('en-US', ['1,234', '1.234', '0,125', '12,50', '1.234,50', '1,234.50', '€12.40', '19%', '-5'])).toEqual([1234, 1.234, 0.125, 12.5, 1234.5, 1234.5, 12.4, 0.19, -5]);
  });
  it('what is no number stays none', () => { expect(read('en-US', ['1,23,4', '12 pcs', 'abc', '', '1.2.3'])).toEqual([null, null, null, null, null]); });
});

describe('copy and paste inside the grid keep the values', () => {
  const trip = (def: ColDef, a: unknown, b: unknown, locale = 'en-US') => { const x = make({ locale, columnDefs: [{ colId: 'v', field: 'v', editable: true, ...def }] as any, rowData: [{ id: 'a', v: a }, { id: 'b', v: b }] as any }); x.at(0, 'v'); const text = x.g.copyText(); x.at(1, 'v'); x.g.paste(text); return x.col('v')[1]; };
  it('whatever the cell shows', () => {
    expect(trip({ valueFormatter: (p) => `${p.value}%` }, 5, 1)).toBe(5); expect(trip({ valueFormatter: (p) => p.value.toLocaleString('en-US') }, 1234, 1, 'de-DE')).toBe(1234); expect(trip({ valueFormatter: (p) => `${p.value} pcs` }, 5, 1)).toBe(5);
    expect(trip({ cellEditor: 'agSelectCellEditor', cellEditorParams: { values: ['open', 'done'] }, valueFormatter: (p) => String(p.value).toUpperCase() }, 'done', 'open')).toBe('done'); const day = new Date(2026, 4, 1); expect(trip({}, day, new Date(0))).toEqual(day); expect(trip({}, null, 'x')).toBeNull();
  });
  it('a list takes only what is in it, by value or by label', () => {
    const x = make({ columnDefs: [{ colId: 'size', field: 'size', editable: true, cellEditor: 'agSelectCellEditor', cellEditorParams: { values: ['S', 'M'] }, valueFormatter: (p: any) => (p.value === 'M' ? 'Medium' : p.value) }] as any }); x.at(0, 'size'); x.g.paste('Medium'); x.at(1, 'size'); x.g.paste('Huge'); expect(x.col('size').slice(0, 2)).toEqual(['M', 'M']);
  });
  it('a quote that never ends is text', () => { const x = make({ columnDefs: columns.map((c) => ({ ...c, editable: true })) }); x.at(0, 'product'); x.g.paste('Pipe 5"\nBolt'); expect(x.col('product').slice(0, 2)).toEqual(['Pipe 5"', 'Bolt']); });
});

describe('what the review found', () => {
  it('a number typed or pasted into an empty cell is a number', () => { const x = make({ columnDefs: [{ colId: 'price', field: 'price', editable: true }] as any }); x.at(2, 'price'); expect(x.g.editorKind(x.g.displayed[2], x.g.col('price')!)).toBe('number'); x.g.paste('7'); expect(x.col('price')[2]).toBe(7); });
  it('options set through the API stay when others change', () => { const x = make(); x.api.setGridOption('pinnedBottomRowData', [{ id: 'z' }]); x.g.setOptions({ quickFilterText: 'coat' }); expect(x.api.getPinnedBottomRow(0)).toBeTruthy(); expect(x.ids()).toEqual(['b', 'd']); });
  it('settings written inline do not sort and group again', () => { const onModelUpdated = vi.fn(), x = make({ onModelUpdated, defaultColDef: { sortable: true } }); onModelUpdated.mockClear(); x.g.setOptions({ defaultColDef: { sortable: true }, columnDefs: columns.map((c) => ({ ...c })) }); expect(onModelUpdated).not.toHaveBeenCalled(); });
  it('an invalid date groups and exports as blank, a date as its local day', () => {
    const x = make({ columnDefs: [{ colId: 'd', field: 'd', rowGroup: true }] as any, rowData: [{ id: 'a', d: new Date('nope') }] as any }); expect(x.g.displayed).toHaveLength(1);
    expect(make({ columnDefs: [{ colId: 'd', field: 'd' }] as any, rowData: [{ id: 'a', d: new Date(2026, 4, 1) }, { id: 'b', d: new Date('nope') }] as any }).api.getDataAsCsv()!.split('\r\n')).toEqual(['D', '2026-05-01', '""']);
  });
  it('totals are not filled over records, and fill does not go through a parser', () => {
    const x = make(); x.api.applyColumnState({ state: [{ colId: 'product', rowGroup: true }] }); x.g.expandAll(true); const was = x.col('qty'); x.at(0, 'qty'); x.g.fill({ r: 2, c: x.g.at('qty') }); expect(x.col('qty')).toEqual(was);
    const y = make({ columnDefs: [{ colId: 'qty', field: 'qty', editable: true, valueParser: (p: any) => Number(p.newValue.replace(',', '.')) }] as any }); y.at(0, 'qty'); y.g.fill({ r: 1, c: 0 }); expect(y.col('qty').slice(0, 2)).toEqual([10, 10]);
  });
  it('pivot keys with a dash stay apart', () => {
    const x = make({ pivotMode: true, columnDefs: [{ colId: 'a', field: 'a', pivot: true }, { colId: 'b', field: 'b', pivot: true }, { colId: 'q', field: 'q', aggFunc: 'sum' }] as any, rowData: [{ id: '1', a: 'x-y', b: 'z', q: 1 }, { id: '2', a: 'x', b: 'y-z', q: 100 }] as any, pivotDefaultExpanded: -1 }); const cols = x.g.shown.filter((c) => c.pivotKeys.length === 2);
    expect(new Set(cols.map((c) => c.id)).size).toBe(2); expect(cols.map((c) => x.g.value(x.g.displayed[0], c)).sort()).toEqual([1, 100]);
  });
  it("a cell that shows other rows is drawn again when its value changed, the rest is not", () => { const x = make({ columnDefs: [{ colId: "qty", field: "qty", editable: true }, { colId: "share", valueGetter: (p: any) => { let s = 0; p.api.forEachLeafNode((n: any) => { s += n.data.qty ?? 0; }); return s; } }] as any }), [a, b] = x.g.displayed, share = x.g.col("share")!, qty = x.g.col("qty")!; b.drawn.set(share, x.g.value(b, share)); a.drawn.set(qty, a.data.qty); const was = [x.g.versionOf(b)]; x.g.setOptions({ quickFilterText: "" }); expect(x.g.versionOf(b)).toBe(was[0]); x.g.write(a, qty, 99, "edit"); expect(x.g.versionOf(b)).toBeGreaterThan(was[0]); });
  it('letting go of all also lets go of groups', () => { const x = make({ rowSelection: { mode: 'multiRow', groupSelects: 'self' } as any }); x.api.applyColumnState({ state: [{ colId: 'product', rowGroup: true }] }); x.g.select([x.g.displayed[0]], true, 'api'); x.api.deselectAll(); expect(x.api.getSelectedNodes()).toHaveLength(0); });
  it('handlers wait until the grid is started', () => { const onModelUpdated = vi.fn(), g = new GridCore({ columnDefs: columns, rowData: lines(), onModelUpdated } as any, false); expect(onModelUpdated).not.toHaveBeenCalled(); g.start(); expect(onModelUpdated).toHaveBeenCalledTimes(1); });
});

it('a pivot with thousands of columns adds up quickly', () => {
  const rows = Array.from({ length: 50000 }, (_, i) => ({ id: `r${i}`, g: `G${i % 100}`, p: `P${(i * 7919) % 5000}`, q: 1 })), t0 = performance.now(), x = make({ pivotMode: true, columnDefs: [{ colId: 'g', field: 'g', rowGroup: true }, { colId: 'p', field: 'p', pivot: true }, { colId: 'q', field: 'q', aggFunc: 'sum' }] as any, rowData: rows as any });
  expect(x.g.displayed).toHaveLength(100); expect(performance.now() - t0).toBeLessThan(4000);
});

it('50,000 rows are sorted, grouped and searched without long waits', () => {
  const rows = Array.from({ length: 50000 }, (_, i) => ({ id: `r${i}`, product: `P${i % 500}`, size: 'S', qty: (i * 7919) % 1000, price: i % 97 })), t0 = performance.now(), x = make({ rowData: rows }); x.g.sortBy(x.g.col('qty')!, false); x.api.applyColumnState({ state: [{ colId: 'product', rowGroup: true }] }); x.api.setGridOption('quickFilterText', 'p42'); expect(x.g.displayed.length).toBe(11); expect(performance.now() - t0).toBeLessThan(1500);
});
