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
/** Inside a modal dialog that a transform centres, as component libraries do. */
function InDialog() {
  const wb = useMemo(() => new Workbook(), []);
  return <dialog ref={(d) => { if (d && !d.open) d.showModal(); }} style={{ width: 960, height: 600, position: 'fixed', margin: 0, left: '50%', top: '50%', transform: 'translate(-50%,-50%)', overflow: 'hidden' }}><Spreadsheet ref={(r: SpreadsheetRef | null) => { (window as any).sheet = r; }} defaultValue={wb as any} height={560} /></dialog>;
}
/** Two people in one page, joined by an in-memory host with some delay. */
function Pair() {
  const [pair] = useState(() => { const host = new api.CollabHost(demo()); return ['Sam Rivera', 'Priya Nair'].map((name) => { let c!: api.Collab; const link = host.connect((m) => setTimeout(() => c.receive(m), 40)); c = new api.Collab(new Workbook(), { name, send: (m) => setTimeout(() => link.receive(m), 40) }); c.open(); return c; }); }); (window as any).pair = pair;
  return <div style={{ display: 'grid', gridTemplateRows: '1fr 1fr', height: '100%', gap: 6 }}>{pair.map((c, i) => <Spreadsheet key={i} collab={c} user={c.peer.name} chrome={i ? 'compact' : 'full'} ref={(r: SpreadsheetRef | null) => { (window as any)['sheet' + (i || '')] = r; }} />)}</div>;
}
/** Only the cells, as a part of a page with a look of its own. `setProps` replaces the props. */
function InPage() {
  const [{ key, ...p }, setP] = useState<any>({}), [data] = useState([['Item', 'Qty', 'Price'], ['Desk', 2, 200], ['Chair', 4, 90], ['Total', null, '=SUM(C2:C3)']]); (window as any).setProps = setP;
  return <div id="page" style={{ height: '100%', overflow: 'auto', background: 'rgb(250, 246, 240)', color: 'rgb(40, 30, 20)', font: '15px Georgia, serif' }}><div style={{ width: 700, margin: '60px auto 900px' }}><Spreadsheet key={key} chrome="cells" defaultValue={data as any} {...p} ref={(r: SpreadsheetRef | null) => { (window as any).sheet = r; }} /><button id="after">After</button></div></div>;
}
/** Two views of one store in memory. `fail` makes it answer with that error. */
function Kept() {
  const [o] = useState(() => { const w = window as any, m: ReturnType<typeof api.memoryStore> = (w.mem ??= api.memoryStore()); w.fail = null; const bad = () => { if (w.fail) throw Object.assign(new Error(w.fail.text), w.fail); }; return { load: (r?: string) => { bad(); return m.load(r); }, save: (d: api.StoreChange) => { bad(); return m.save!(d); }, subscribe: m.subscribe, key: 'x' } as api.Store; });
  const [p, setP] = useState<any>({}); (window as any).setProps = setP; return <div style={{ display: 'grid', gridTemplateRows: '1fr 1fr', height: '100%', gap: 6 }}>{[0, 1].map((i) => <div key={i} style={{ minHeight: 0, overflow: 'auto' }}><Spreadsheet store={{ ...o }} chrome={i ? 'cells' : 'compact'} defaultValue={[['Item', 'Qty'], ['Desk', 2], ['Total', '=SUM(B2:B2)']]} {...p} ref={(r: SpreadsheetRef | null) => { (window as any)['sheet' + (i || '')] = r; }} /></div>)}</div>;
}
/** For tests: `setProps` replaces the props. */
function Lab() { const [p, setP] = useState<any>({}); (window as any).setProps = setP; return p.two ? <>{[0, 1].map((i) => (p.two > i ? <div key={i} style={{ height: '50%' }}><Spreadsheet {...p} two={undefined} /></div> : null))}</> : <Spreadsheet {...p} ref={(r: SpreadsheetRef | null) => { (window as any).sheet = r; }} />; }
(window as any).api = api;
(window as any).fieldLabel = (t: string) => FIELD_TYPES.find((f) => f.type === t)?.label;
createRoot(document.getElementById('root')!).render(<StrictMode>{q.has('dialog') ? <InDialog /> : q.has('lab') ? <Lab /> : q.has('store') ? <Kept /> : q.has('cells') ? <InPage /> : q.has('pair') ? <Pair /> : q.has('rows') ? <Bound /> : <App />}</StrictMode>);
