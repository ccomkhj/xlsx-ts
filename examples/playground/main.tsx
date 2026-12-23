import { createRoot } from 'react-dom/client';
import { StrictMode, useMemo, useState } from 'react';
import { FIELD_TYPES, Spreadsheet, Workbook, type SpreadsheetRef } from './api';
import * as api from './api';
import { demo } from './demo';

const q = new URLSearchParams(location.search);
function App() {
  const wb = useMemo(() => (q.has('empty') ? new Workbook() : demo()), []);
  return <Spreadsheet ref={(r: SpreadsheetRef | null) => { (window as any).sheet = r; }} defaultValue={wb as any} user="Sam Rivera" theme={(q.get('theme') as any) ?? 'light'} chrome={(q.get('chrome') as any) ?? 'full'} readOnly={q.has('readonly')} fileName="Demo" autoFocus />;
}
interface Item { id: number; name: string; price: number; qty: number; due: string; done: boolean }
function Bound() {
  const [rows, setRows] = useState<Item[]>(() => Array.from({ length: 20 }, (_, i) => ({ id: i + 1, name: `Item ${i + 1}`, price: 10 + i, qty: i % 5, due: '2026-03-0' + ((i % 9) + 1), done: i % 3 === 0 }))); (window as any).rows = rows; (window as any).setRows = setRows;
  return <div style={{ height: '100%', display: 'grid', gridTemplateRows: '1fr 160px' }}><Spreadsheet<Item> ref={(r: SpreadsheetRef | null) => { (window as any).sheet = r; }} rows={rows} columns={[{ field: 'id', header: 'ID', width: 50, readOnly: q.has('rules') }, { field: 'name', header: 'Name', width: 140 }, { field: 'price', header: 'Price', type: 'currency', options: { symbol: '$' }, validate: q.has('rules') ? (v) => (typeof v === 'number' && v > 0 ? null : 'Enter a positive price.') : undefined }, { field: 'qty', header: 'Qty' }, { field: 'total', header: 'Total', formula: '[@Price]*[@Qty]', format: '#,##0.00' }, { field: 'due', header: 'Due', type: 'date' }, { field: 'done', header: 'Done', type: 'checkbox' }]} onRowsChange={(r, ch) => { (window as any).lastChange = ch; setRows(r); }} chrome="compact" /><pre style={{ margin: 0, overflow: 'auto', fontSize: 11 }}>{JSON.stringify(rows.slice(0, 6))}</pre></div>;
}
(window as any).api = api;
(window as any).fieldLabel = (t: string) => FIELD_TYPES.find((f) => f.type === t)?.label;
createRoot(document.getElementById('root')!).render(<StrictMode>{q.has('rows') ? <Bound /> : <App />}</StrictMode>);
