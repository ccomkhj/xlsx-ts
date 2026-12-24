import { StrictMode, useRef, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { decorate, parseRange, setStyle, Spreadsheet, toJSON, Workbook, type Attachment, type CellInput, type Column, type Decoration, type SpreadsheetRef, type Style, type ThemeName } from '../../src/index';

/** A small document: values, and a format per range. In a real app this is the JSON from your database. */
const sheet = (data: CellInput[][], styles: Record<string, Partial<Style>>) => { const wb = new Workbook(), s = wb.sheets[0]; wb.setRange(s, 0, 0, data); for (const [at, st] of Object.entries(styles)) setStyle(s, [parseRange(at)!], st); return toJSON(wb); };
const quote = sheet([['Item', 'Qty', 'Unit cost', 'Markup', 'Price'], ['Oak counter, 3.2 m', 1, 1840, 0.35, '=B2*C2*(1+D2)'], ['Wall panelling, per m²', 24, 62, 0.4, '=B3*C3*(1+D3)'], ['Banquette seating', 2, 710, 0.3, '=B4*C4*(1+D4)'], ['Brass rail and brackets', 6, 48, 0.5, '=B5*C5*(1+D5)'], ['Fitting, days', 5, 280, 0.25, '=B6*C6*(1+D6)']],
  { 'A1:E1': { bold: true }, 'B1:E1': { align: 'right' }, 'C2:C6': { nf: '£#,##0.00' }, 'D2:D6': { nf: '0%' }, 'E2:E6': { nf: '£#,##0.00' } });
const plan = sheet([['Stage', 'Due', 'Share'], ['Deposit', 'On order', 0.4], ['Delivery', '16 February', 0.4], ['Completion', '6 March', '=1-SUM(C2:C3)']], { 'A1:C1': { bold: true }, 'C1': { align: 'right' }, 'C2:C4': { nf: '0%' } });
const money = (n: number) => n.toLocaleString('en-GB', { style: 'currency', currency: 'GBP' });
/** Cells inside an app: the figures beside them are the app's own, and follow what is typed. */
function Quote({ accent }: { accent: string }) {
  const items = useRef<SpreadsheetRef>(null), [sum, setSum] = useState({ net: 0, cost: 0 });
  const read = () => { const s = items.current?.sheet; if (!s) return; let net = 0, cost = 0; for (let r = 1; r < s.rowCount; r++) { const q = s.value(r, 1), c = s.value(r, 2), t = s.value(r, 4); if (typeof t === 'number' && typeof q === 'number') { net += t; if (typeof c === 'number') cost += q * c; } } setSum({ net, cost }); };
  const vat = sum.net * 0.2, margin = sum.net ? 1 - sum.cost / sum.net : 0;
  return (
    <main>
      <header className="page"><div><h1>Harbour Café refit</h1><p>Quote 1042 for Priya Nair, valid until 30 January</p></div><button>Preview</button><button className="main">Send quote</button></header>
      <div className="stack">
        <section><h2>Items</h2><p>Type, paste or drag to change a line. Formulas work too.</p>
          <div className="cells"><Spreadsheet ref={(r: SpreadsheetRef | null) => { items.current = r; (window as any).sheet = r; }} chrome="cells" accent={accent} onChange={read}
            onReady={read} defaultValue={quote} /></div></section>
        <section><h2>Payment plan</h2><p>Shares of the total</p>
          <div className="cells"><Spreadsheet ref={(r: SpreadsheetRef | null) => { (window as any).sheet1 = r; }} chrome="cells" accent={accent} defaultValue={plan} /></div></section>
      </div>
      <aside><h2>Summary</h2><dl><div><dt>Net</dt><dd>{money(sum.net)}</dd></div><div><dt>VAT 20%</dt><dd>{money(vat)}</dd></div><div className="total"><dt>Total</dt><dd>{money(sum.net + vat)}</dd></div></dl><div><div className="bar"><i style={{ width: `${Math.max(0, Math.min(1, margin)) * 100}%` }} /></div><p style={{ color: 'var(--soft)', marginTop: 6 }}>Margin {(margin * 100).toFixed(1)}%</p></div></aside>
    </main>
  );
}
interface Order { id: number; material: string; supplier: string; status: string; photos: Attachment[]; needed: string; cost: number; rating: number; arrived: boolean }
const photo = (name: string, a: string, b: string): Attachment => ({ id: name, name: name + '.svg', type: 'image/svg+xml', size: 900, width: 80, height: 60, url: 'data:image/svg+xml,' + encodeURIComponent(`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 80 60"><path fill="${a}" d="M0 0h80v60H0z"/><path fill="none" stroke="${b}" stroke-width="3" d="M0 12c25-9 45 8 80-1M0 27c30-11 50 9 80 0M0 42c20-7 55 10 80 0M0 55c30-6 50 5 80-1"/></svg>`) });
const option = (name: string, color: string) => ({ id: name, name, color });
const columns: Column<Order>[] = [
  { field: 'material', header: 'Material', width: 170 },
  { field: 'supplier', header: 'Supplier', width: 130 },
  { field: 'status', header: 'Status', type: 'singleSelect', width: 120, options: { options: [option('Ordered', '#cfe2ff'), option('In transit', '#ffe5b4'), option('Delivered', '#d1f0d9'), option('Late', '#ffd6d6')] } },
  { field: 'photos', header: 'Photos', type: 'attachment', width: 110 },
  { field: 'needed', header: 'Needed', type: 'date', width: 120 },
  { field: 'cost', header: 'Cost', type: 'currency', options: { symbol: '£' }, width: 110 },
  { field: 'rating', header: 'Quality', type: 'rating', options: { max: 5 }, width: 120 },
  { field: 'arrived', header: 'Checked', type: 'checkbox', width: 90 },
];
const orders: Order[] = [
  { id: 1, material: 'Oak boards, 40 mm', supplier: 'Fenwick Timber', status: 'Delivered', photos: [photo('Oak', '#c89b62', '#a87a44'), photo('Oak end grain', '#b98a52', '#8f6534')], needed: '2027-01-11', cost: 1280, rating: 5, arrived: true },
  { id: 2, material: 'Walnut veneer', supplier: 'Fenwick Timber', status: 'In transit', photos: [photo('Walnut', '#6d4a34', '#4f3323')], needed: '2027-01-14', cost: 640, rating: 4, arrived: false },
  { id: 3, material: 'Brass rail, 25 mm', supplier: 'Alder Metalwork', status: 'Late', photos: [photo('Brass', '#c9a645', '#e3c876')], needed: '2027-01-08', cost: 288, rating: 3, arrived: false },
  { id: 4, material: 'Seat foam and fabric', supplier: 'Mori Upholstery', status: 'Ordered', photos: [photo('Fabric', '#4d6f73', '#6d9196')], needed: '2027-01-22', cost: 905, rating: 0, arrived: false },
  { id: 5, material: 'Hard-wax oil, 5 l', supplier: 'Pine & Co', status: 'Delivered', photos: [], needed: '2027-01-11', cost: 172, rating: 4, arrived: true },
];
/** The app's own records: what is typed comes back as records. */
function Orders({ accent }: { accent: string }) {
  const [rows, setRows] = useState(orders), late = rows.filter((r) => r.status === 'Late'), open = rows.filter((r) => r.status !== 'Delivered').reduce((n, r) => n + (r.cost || 0), 0);
  return (
    <main className="wide">
      <header className="page"><div><h1>Orders for Harbour Café</h1><p>{rows.length} orders, {money(open)} still to arrive{late.length > 0 && `, ${late.length} late`}</p></div><button className="main" onClick={() => setRows([...rows, { id: Math.max(0, ...rows.map((r) => r.id)) + 1, material: 'New material', supplier: '', status: 'Ordered', photos: [], needed: '2027-01-25', cost: 0, rating: 0, arrived: false }])}>New order</button></header>
      <section><div className="cells flush"><Spreadsheet<Order> ref={(r: SpreadsheetRef | null) => { (window as any).sheet = r; }} chrome="cells" accent={accent} rows={rows} columns={columns} getRowId={(r) => r.id} onRowsChange={setRows} /></div></section>
    </main>
  );
}
/** One component, six looks: each sheet has a theme, and its cells are decorated in the colours of that theme. */
const sheets: { title: string; theme: ThemeName; how: Decoration; color?: number; data: CellInput[][]; nf: string; at: string }[] = [
  { title: 'Kitchen costs', theme: 'ledger', how: 'banner', at: 'B2:D6', nf: '#,##0', data: [['Cost', 'Oct', 'Nov', 'Dec'], ['Produce', 1240, 1310, 1525], ['Dairy', 480, 455, 610], ['Dry goods', 365, 390, 420], ['Fish', 720, 645, 980], ['Total', '=SUM(B2:B5)', '=SUM(C2:C5)', '=SUM(D2:D5)']] },
  { title: 'Night bakery', theme: 'midnight', how: 'stripes', at: 'B2:D6', nf: '0', data: [['Dough', 'Loaves', 'Hours', 'Oven'], ['Country rye', 48, 14, 2], ['Baguette', 120, 9, 1], ['Focaccia', 24, 18, 3], ['Brioche', 60, 12, 2], ['Total', '=SUM(B2:B5)', '=SUM(C2:C5)', '']] },
  { title: 'Wine list', theme: 'manuscript', how: 'report', at: 'B2:D6', nf: '0.00', data: [['Wine', 'Glass', 'Bottle', 'Magnum'], ['Riesling, Mosel', 7.5, 34, 72], ['Gamay, Beaujolais', 6.8, 31, 66], ['Nebbiolo, Langhe', 9.2, 46, 95], ['Assyrtiko, Santorini', 8.9, 44, 91], ['Average', '=AVERAGE(B2:B5)', '=AVERAGE(C2:C5)', '=AVERAGE(D2:D5)']] },
  { title: 'Weekend staff', theme: 'blossom', how: 'tiles', at: 'B2:D6', nf: '0.0', data: [['Name', 'Sat', 'Sun', 'Hours'], ['Mia', 6, 4, '=B2+C2'], ['Jonas', 8, 0, '=B3+C3'], ['Ada', 4, 8, '=B4+C4'], ['Tomás', 5, 5, '=B5+C5'], ['Total', '=SUM(B2:B5)', '=SUM(C2:C5)', '=SUM(D2:D5)']] },
  { title: 'Counter, cut list', theme: 'blueprint', how: 'boxed', at: 'B2:D6', nf: '0', data: [['Part', 'Length', 'Width', 'Pieces'], ['Top', 3200, 640, 1], ['Side', 900, 600, 2], ['Shelf', 1540, 560, 4], ['Rail', 1540, 90, 6], ['Total', '', '', '=SUM(D2:D5)']] },
  { title: 'Lemonade stand', theme: 'citrus', how: 'headline', at: 'B2:D6', nf: '#,##0', data: [['Day', 'Cups', 'Price', 'Sales'], ['Friday', 84, 3, '=B2*C2'], ['Saturday', 162, 3, '=B3*C3'], ['Sunday', 138, 3, '=B4*C4'], ['Monday', 51, 2, '=B5*C5'], ['Total', '=SUM(B2:B5)', '', '=SUM(D2:D5)']] },
];
const decorated = sheets.map((x) => { const wb = new Workbook(), s = wb.sheets[0]; wb.setRange(s, 0, 0, x.data); setStyle(s, [parseRange(x.at)!], { nf: x.nf }); decorate(s, parseRange('A1:D6')!, x.how, { color: x.color }); return toJSON(wb); });
function Themes() {
  const refs = useRef<(SpreadsheetRef | null)[]>([]);
  return (
    <main className="wide">
      <header className="page"><div><h1>Sheets</h1><p>Each sheet has its own theme. Choose Design to change it.</p></div></header>
      <div className="gallery">{sheets.map((x, i) => <section key={x.title}><header><h2>{x.title}</h2><button onClick={() => refs.current[i]?.exec('design')}>Design</button></header>
        <Spreadsheet ref={(r: SpreadsheetRef | null) => { refs.current[i] = r; ((window as any).sheets ??= [])[i] = r; }} chrome="cells" theme={x.theme} defaultValue={decorated[i]} /></section>)}</div>
    </main>
  );
}
function App() {
  const [page, setPage] = useState(/^#(orders|themes)$/.test(location.hash) ? location.hash.slice(1) : 'quote'), [dark, setDark] = useState(false), accent = dark ? '#5cc3a5' : '#1f6f5c';
  const link = (id: string, label: string) => <a href={'#' + id} aria-current={page === id ? 'page' : undefined} onClick={() => setPage(id)}>{label}</a>;
  return <>
    <nav className="top"><b>Joinery Desk</b>{link('quote', 'Quote')}{link('orders', 'Orders')}{link('themes', 'Sheets')}<button onClick={() => { document.documentElement.classList.toggle('dark', !dark); setDark(!dark); }}>{dark ? 'Light' : 'Dark'}</button></nav>
    {page === 'themes' ? <Themes /> : page === 'orders' ? <Orders accent={accent} /> : <Quote accent={accent} />}
  </>;
}
createRoot(document.getElementById('root')!).render(<StrictMode><App /></StrictMode>);
