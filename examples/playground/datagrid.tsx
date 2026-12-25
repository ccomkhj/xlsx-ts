// The DOM data grid with the lines of a purchase order. Used by hand and by e2e/datagrid.spec.ts, which picks a case in the query.
import { StrictMode, Suspense, use, useMemo, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { DataGrid, type CellValueChangedEvent, type ColDef, type ColGroupDef, type GridApi, type GridTheme } from '../../src/grid.js';

interface Line { id: string; product: string; supplier: string; size: string; ordered: number | null; price: number | null; eta: string | null; status: string; note: string | null }
const q = new URLSearchParams(location.search), has = (k: string) => q.has(k), count = Number(q.get('n') ?? 40);
const PRODUCTS = ['Linen shirt', 'Wool coat', 'Denim jacket', 'Silk scarf', 'Rain boots'], SUPPLIERS = ['Aster', 'Birch', 'Cedar'], SIZES = ['S', 'M', 'L', 'XL'], STATUS = ['open', 'confirmed', 'shipped'];
const lines: Line[] = Array.from({ length: count }, (_, i) => ({ id: `l${i}`, product: PRODUCTS[i % 5], supplier: SUPPLIERS[i % 3], size: SIZES[i % 4], ordered: i % 7 === 6 ? null : (i * 13) % 90 + 10, price: +(((i * 37) % 400) / 10 + 5).toFixed(2), eta: `2026-0${(i % 9) + 1}-15`, status: STATUS[i % 3], note: i % 4 ? null : `Line ${i}` }));
const money = new Intl.NumberFormat('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const theme: GridTheme = has('plain') ? {} : { fontSize: 12, headerFontSize: 11, headerFontWeight: 600, wrapperBorder: true };

const columns: (ColDef<Line> | ColGroupDef<Line>)[] = [
  { colId: 'product', field: 'product', headerName: 'Product', pinned: 'left', rowGroup: has('group') || has('pivot'), hide: has('group') || has('pivot'), enableRowGroup: true },
  { colId: 'supplier', field: 'supplier', headerName: 'Supplier', enableRowGroup: true, pivot: has('pivot') },
  { colId: 'size', field: 'size', headerName: 'Size', width: 90, comparator: (a, b) => SIZES.indexOf(a) - SIZES.indexOf(b) },
  { headerName: 'Order', groupId: 'order', children: [
    { colId: 'ordered', field: 'ordered', headerName: 'Ordered', type: 'rightAligned', editable: true, cellEditor: 'agNumberCellEditor', cellEditorParams: { min: 0, precision: 0, showStepperButtons: true }, aggFunc: 'sum', width: 120, enableCellChangeFlash: true, headerTooltip: 'Units ordered from the supplier' },
    { colId: 'price', field: 'price', headerName: 'Price', type: 'rightAligned', editable: true, cellEditor: 'agNumberCellEditor', cellEditorParams: { min: 0, precision: 2 }, valueFormatter: (p) => (p.value == null ? '' : `€${money.format(p.value)}`), width: 110 },
  ] },
  { colId: 'total', headerName: 'Total', type: 'rightAligned', valueGetter: (p) => (p.data ? (p.data.ordered ?? 0) * (p.data.price ?? 0) : undefined), aggFunc: 'sum', valueFormatter: (p) => (p.value == null ? '' : `€${money.format(p.value)}`), width: 130 },
  { colId: 'eta', field: 'eta', headerName: 'ETA', editable: true, cellEditor: 'agDateStringCellEditor', cellEditorParams: { min: '2026-01-01' }, width: 130 },
  { colId: 'status', field: 'status', headerName: 'Status', editable: (p) => p.data?.status !== 'shipped', cellEditor: 'agSelectCellEditor', cellEditorParams: { values: STATUS }, valueFormatter: (p) => (p.value ? p.value[0].toUpperCase() + p.value.slice(1) : ''), width: 130 },
  { colId: 'note', field: 'note', headerName: 'Note', editable: true, width: 160, tooltipField: 'note' },
  { colId: 'action', headerName: '', width: 100, sortable: false, cellRenderer: (p: { data?: Line }) => (p.data ? <button type="button" onClick={() => ((window as any).opened = p.data!.id)}>Open</button> : null) },
];
if (has('wide')) for (let i = 0; i < 60; i++) columns.push({ colId: `x${i}`, headerName: `Extra ${i}`, valueGetter: (p) => p.node?.rowIndex != null ? i : i, width: 100 });

function App() {
  const [rows, setRows] = useState(has('empty') ? [] : lines), [filter, setFilter] = useState(''), [cols] = useState(columns), log = useMemo<unknown[]>(() => ((window as any).log = []), []);
  const changed = (e: CellValueChangedEvent<Line>) => { log.push([e.node.id, e.column.getColId(), e.oldValue, e.newValue]); if (has('store')) setRows((l) => l.map((r) => (r.id === e.node.id ? { ...e.data } : r))); };
  (window as any).setRows = setRows;
  return (
    <div style={{ padding: 16 }}>
      <input aria-label="Search" value={filter} onChange={(e) => setFilter(e.target.value)} style={{ marginBottom: 8 }} /> <button type="button">Outside</button>
      <div style={has('auto') ? undefined : { height: Number(q.get('h') ?? 560) }}>
        <DataGrid<Line> aria-label="Order lines" theme={theme} columnDefs={cols} rowData={rows} getRowId={(p) => p.data.id} defaultColDef={{ sortable: true, resizable: true }} domLayout={has('auto') ? 'autoHeight' : 'normal'}
          rowSelection={{ mode: 'multiRow', selectAll: 'filtered', groupSelects: 'descendants', enableClickSelection: false }} cellSelection={{ handle: { mode: 'fill' } }} undoRedoCellEditing quickFilterText={filter} grandTotalRow={has('total') || has('pivot') ? 'bottom' : undefined}
          pivotMode={has('pivot')} groupDefaultExpanded={has('closed') ? 0 : -1} autoSizeStrategy={has('fit') ? { type: 'fitCellContents' } : undefined} getRowStyle={(p) => (p.data?.status === 'shipped' ? { color: 'rgb(120, 120, 120)' } : undefined)}
          onGridReady={(e: { api: GridApi<Line> }) => { (window as any).api = e.api; }} onCellValueChanged={changed} />
      </div>
    </div>
  );
}
/** A neighbour that can make the page wait, which hides the grid and brings it back. */
let arrived: () => void = () => {}; const wait = new Promise<void>((r) => { arrived = r; }); (window as any).arrive = arrived;
function Neighbour({ late }: { late: boolean }) { if (late) use(wait); return null; }
function Waiting() { const [late, setLate] = useState(false); (window as any).suspend = () => setLate(true); return <Suspense fallback="Waiting"><App /><Neighbour late={late} /></Suspense>; }
createRoot(document.getElementById('root')!).render(has('suspense') ? <Waiting /> : has('strict') ? <StrictMode><App /></StrictMode> : <App />);
