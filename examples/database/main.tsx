import { StrictMode, useEffect, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { httpStore, Spreadsheet, type CellInput, type SpreadsheetRef } from '../../src/index';

const budget: CellInput[][] = [['Item', 'Qty', 'Unit price', 'Total'], ['Desks', 6, 240, '=B2*C2'], ['Chairs', 8, 95, '=B3*C3'], ['Lamps', 6, 38.5, '=B4*C4'], ['Whiteboard', 1, 180, '=B5*C5'], ['Total', null, null, '=SUM(D2:D5)']];
const rota: CellInput[][] = [['Day', 'Opens', 'Closes'], ['Monday', 'Ana', 'Jonas'], ['Tuesday', 'Jonas', 'Mei'], ['Wednesday', 'Mei', 'Ana'], ['Thursday', 'Ana', 'Mei'], ['Friday', 'Jonas', 'Ana']];
const SQL = ["update sheet_cells set value = '12' where address = 'B3'", "update sheet_cells set value = round(number * 1.1, 2)\n  where address like 'C%' and type = 'number' and formula is null", 'select address, number from sheet_values where number > 500'];
interface Row { address: string; type: string; value: string | null; formula: string | null; rev: number }
/** Ask again every second, to show what is stored. */
function useLive<T>(url: string, start: T): T { const [v, set] = useState(start); useEffect(() => { let on = true; const f = () => fetch(url).then((r) => r.json()).then((x) => { if (on) set((o) => (JSON.stringify(o) === JSON.stringify(x) ? o : x)); }, () => {}); f(); const t = setInterval(f, 1000); return () => { on = false; clearInterval(t); }; }, [url]); return v; }
function Cells({ id, data, title }: { id: string; data: CellInput[][]; title: string }) {
  const [state, setState] = useState(''); return <section><h2>{title}<span className="state" role="status">{{ saved: 'Saved', saving: 'Saving…', offline: 'Trying again…', refused: 'Not saved' }[state]}</span></h2>
    <Spreadsheet ref={(r: SpreadsheetRef | null) => { (window as any).sheet = r; }} chrome="cells" store={httpStore(`/api/sheets/${id}`, { poll: 1000 })} defaultValue={data} onStoreStatus={(s) => setState(s.status)} /></section>;
}
function Database() {
  const rows = useLive<Row[]>('/api/rows', []), last = Math.max(0, ...rows.map((r) => r.rev)), [out, setOut] = useState('');
  const run = (i: number) => fetch('/api/query', { method: 'POST', headers: { 'content-type': 'application/json' }, body: String(i) }).then((r) => r.json()).then((r) => setOut(JSON.stringify(r)));
  return <><div className="two"><Cells id="budget" data={budget} title="The cells in your app" />
    <section><h2>The same cells in the database</h2><div className="rows"><table><thead><tr>{['address', 'type', 'value', 'formula', 'rev'].map((h) => <th key={h}>{h}</th>)}</tr></thead><tbody>{rows.map((r) => <tr key={r.address} className={r.rev === last && last > 1 ? 'new' : undefined}><td>{r.address}</td><td>{r.type}</td><td>{r.value}</td><td>{r.formula}</td><td>{r.rev}</td></tr>)}</tbody></table></div></section></div>
    <section className="sql"><h2>Change or read them with SQL</h2>{SQL.map((q, i) => <div key={q}><button onClick={() => run(i)}>Run</button><code>{q}</code></div>)}{out && <p role="status"><code>{out}</code></p>}</section></>;
}
function Git() {
  const f = useLive('/api/file', { text: '', diff: '' }), lines = f.diff.split('\n').filter((l) => /^[+-](?![+-]{2})/.test(l));
  return <div className="two"><Cells id="rota" data={rota} title="The cells in your app" /><section><h2>data/rota.sheet</h2><pre>{f.text}</pre><h2>git diff</h2><pre>{lines.length ? lines.map((l, i) => <span key={i} className={l[0] === '+' ? 'add' : 'del'}>{l}</span>) : 'Nothing changed since the last commit.'}</pre></section></div>;
}
function App() {
  const [git, setGit] = useState(location.hash === '#git');
  return <main><h1>Every cell is a row in a database</h1><p>Type on the left and watch the right. Open the page twice to see edits arrive.</p><nav>{[false, true].map((g) => <button key={String(g)} aria-pressed={git === g} onClick={() => setGit(g)}>{g ? 'Text file in Git' : 'SQLite'}</button>)}</nav>{git ? <Git /> : <Database />}</main>;
}
createRoot(document.getElementById('root')!).render(<StrictMode><App /></StrictMode>);
