import { Workbook, addCf, createTable, dataRange, mergeCells, parseRange, recommendChart, savePivot, setBorders, setStyle, uid, type Attachment, type Range, type Sheet } from './api';

const G = (a: string): Range => parseRange(a)!;
const svg = (t: string, a: string, b: string) => `data:image/svg+xml;utf8,${encodeURIComponent(`<svg xmlns="http://www.w3.org/2000/svg" width="320" height="200"><defs><linearGradient id="g" x2="1" y2="1"><stop stop-color="${a}"/><stop offset="1" stop-color="${b}"/></linearGradient></defs><rect width="320" height="200" fill="url(#g)"/><text x="20" y="180" font-family="Arial" font-size="26" fill="#fff">${t}</text></svg>`)}`;
const img = (n: string, a: string, b: string): Attachment => ({ id: uid(), name: n + '.svg', type: 'image/svg+xml', size: 1840, url: svg(n, a, b), width: 320, height: 200 });
const doc = (n: string, type: string): Attachment => ({ id: uid(), name: n, type, size: 48213, url: 'data:text/plain,Sample' });

export function demo(): Workbook {
  const wb = new Workbook(); wb.user = 'Sam Rivera';
  wb.load(() => {
    wb.setWb('users', [{ id: 'u1', name: 'Sam Rivera' }, { id: 'u2', name: 'Alex Chen' }, { id: 'u3', name: 'Priya Nair' }]);
    const s = wb.sheets[0]; wb.renameSheet(s, 'Budget'); budget(wb, s); projects(wb, wb.addSheet('Projects')); sales(wb, wb.addSheet('Sales')); arrays(wb, wb.addSheet('Dynamic arrays'));
  });
  wb.recalc(true); wb.undoStack.length = 0; return wb;
}
function budget(wb: Workbook, s: Sheet) {
  const m = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun'];
  const rows: any[][] = [['2026 operating budget'], [], ['Category', ...m, 'Total', 'Trend', 'Share']];
  const d: [string, number[]][] = [['Payroll', [42000, 42000, 43500, 43500, 45200, 45200]], ['Rent', [8200, 8200, 8200, 8200, 8200, 8200]], ['Marketing', [6400, 7200, 9100, 5200, 11800, 8700]], ['Software', [2100, 2100, 2350, 2350, 2350, 2600]], ['Travel', [900, 1850, 3200, 400, 2750, 4100]], ['Supplies', [640, 480, 720, 610, 530, 690]]];
  d.forEach(([n, v], i) => rows.push([n, ...v, `=SUM(B${i + 4}:G${i + 4})`, undefined, `=H${i + 4}/$H$10`]));
  rows.push(['Total', ...'BCDEFG'.split('').map((c) => `=SUM(${c}4:${c}9)`), '=SUM(H4:H9)', undefined, '=SUM(J4:J9)'], [], ['Average month', '=AVERAGE(B10:G10)'], ['Highest month', '=INDEX(B3:G3,XMATCH(MAX(B10:G10),B10:G10))'], ['Over 60k?', '=IF(MAX(B10:G10)>60000,"Yes","No")']);
  wb.setRange(s, 0, 0, rows);
  mergeCells(s, [G('A1:J1')], 'all'); setStyle(s, [G('A1')], { size: 18, bold: true, color: '#0f5a3f' });
  setStyle(s, [G('A3:J3')], { bold: true, color: '#ffffff', bg: '#117a55' }); setStyle(s, [G('B3:J3')], { align: 'right' }); setStyle(s, [G('B4:H10'), G('B12')], { nf: '#,##0' }); setStyle(s, [G('J4:J10')], { nf: '0.0%' }); setStyle(s, [G('A10:J10')], { bold: true }); setBorders(s, [G('A10:J10')], 'top', { style: 'thin' }); setBorders(s, [G('A10:J10')], 'doubleBottom');
  wb.putDim(s, 'col', 0, { size: 120 }); wb.putDim(s, 'col', 8, { size: 96 }); wb.setMeta(s, 'freeze', { r: 3, c: 1 });
  wb.setMeta(s, 'sparklines', Array.from({ length: 6 }, (_, i) => ({ id: uid(), r: 3 + i, c: 8, data: `Budget!B${4 + i}:G${4 + i}`, type: 'line' as const, high: true })));
  wb.setMeta(s, 'cf', [{ id: uid(), ranges: [G('B4:G9')], type: 'scale', points: [{ type: 'min', color: '#ffffff' }, { type: 'max', color: '#f4b183' }] }, { id: uid(), ranges: [G('J4:J9')], type: 'bar', color: '#5b9bd5' }] as any); void addCf;
  wb.setMeta(s, 'drawings', [{ id: uid(), kind: 'chart', name: 'Spend by month', anchor: { r: 15, c: 0, dx: 8, dy: 4, w: 620, h: 300 }, chart: { ...recommendChart(wb, s, G('A3:G9'), { type: 'columnStacked' }), title: 'Spend by month' } }]);
  wb.putCell(s, 5, 6, { ...s.cell(5, 6)!, x: { note: 'Includes the June launch event.' } }); wb.putCell(s, 7, 6, { ...s.cell(7, 6)!, x: { thread: { entries: [{ id: uid(), author: 'Alex Chen', text: 'Why did travel jump in June?', at: '2026-06-28T09:12:00Z' }, { id: uid(), author: 'Priya Nair', text: 'Two site visits. It drops again in July.', at: '2026-06-28T10:03:00Z' }] } } });
}
function projects(wb: Workbook, s: Sheet) {
  const st = ['Planned', 'In progress', 'Review', 'Done'], who = ['Sam Rivera', 'Alex Chen', 'Priya Nair'], names = ['Website refresh', 'Mobile onboarding', 'Pricing study', 'Data migration', 'Spring campaign', 'Partner portal', 'Security audit', 'Help center', 'Usage reports', 'Checkout tests', 'Brand photos', 'API v2'];
  const rows: any[][] = [['Project', 'Status', 'Owner', 'Files', 'Start', 'Due', 'Budget', 'Progress', 'Priority', 'Tags', 'Approved', 'Days']];
  names.forEach((n, i) => rows.push([n, st[i % 4], who[i % 3], null, 46300 + i * 6, 46300 + i * 6 + 14 + (i % 5) * 4, 4000 + i * 1850, [0.05, 0.4, 0.8, 1][i % 4], (i % 5) + 1, ['Web', 'Mobile, UX', 'Research', 'Infra', 'Marketing'][i % 5], i % 4 === 3, null]));
  wb.setRange(s, 0, 0, rows); const opt = (l: string[], c: string[]) => l.map((name, i) => ({ id: uid(), name, color: c[i % c.length] }));
  const t = createTable(s, { r1: 0, c1: 0, r2: names.length, c2: 11 }, { header: true, name: 'Projects', fields: { Status: { type: 'singleSelect', options: { options: opt(st, ['#dfe3e8', '#cfe2ff', '#ffe5b4', '#d1f0d9']) } }, Owner: { type: 'user' }, Files: { type: 'attachment' }, Start: { type: 'date' }, Due: { type: 'date' }, Budget: { type: 'currency', options: { symbol: '$', precision: 0 } }, Progress: { type: 'progress' }, Priority: { type: 'rating', options: { max: 5 } }, Tags: { type: 'multiSelect', options: { options: opt(['Web', 'Mobile', 'UX', 'Research', 'Infra', 'Marketing'], ['#e6d9fb', '#c9f0ef', '#ffd9ec', '#fff3b0', '#ece6d6', '#ffd6d6']) } }, Approved: { type: 'checkbox' } } });
  const pics = [img('Homepage', '#117a55', '#7ed0a8'), img('Welcome screen', '#3b5bdb', '#9db4ff'), img('Survey results', '#c2410c', '#fdba74'), img('Schema', '#475569', '#94a3b8')];
  const put = (r: number, f: Attachment[]) => wb.putCell(s, r, 3, { v: f.map((x) => x.name).join(', '), s: s.styleId(r, 3), x: { files: f } }); put(1, [pics[0], doc('Brief.pdf', 'application/pdf')]); put(2, [pics[1]]); put(3, [pics[2], doc('Prices.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')]); put(4, [pics[3]]); put(6, [doc('Contract.docx', 'application/msword')]);
  const d = dataRange(t); for (let r = d.r1; r <= d.r2; r++) wb.putCell(s, r, 11, { v: null, s: 0, f: wb.compile('[@Due]-[@Start]', r, 11) }); const T = s.meta.tables[0], id = (n: string) => T.columns.find((c) => c.name === n)!.id;
  wb.setMeta(s, 'tables', [{ ...T, columns: T.columns.map((c) => (c.name === 'Days' ? { ...c, formula: '[@Due]-[@Start]' } : c)), views: [{ id: 'v1', name: 'Grouped by owner', type: 'grid', groupBy: [{ column: id('Owner') }] }, { id: 'v2', name: 'Board', type: 'kanban', stackBy: id('Status'), cover: id('Files'), hidden: ['Start', 'Budget', 'Priority', 'Approved', 'Days', 'Progress'].map(id) }, { id: 'v3', name: 'Gallery', type: 'gallery', cover: id('Files'), hidden: ['Start', 'Priority', 'Approved', 'Days', 'Tags'].map(id) }, { id: 'v4', name: 'Calendar', type: 'calendar', dateColumn: id('Due') }, { id: 'v5', name: 'Timeline', type: 'timeline', dateColumn: id('Start'), endColumn: id('Due') }, { id: 'v6', name: 'Request form', type: 'form', form: { title: 'New project request', description: 'Tell us what you need.' } }] }]);
  [150, 104, 118, 130, 96, 96, 82, 110, 100, 130, 92, 66].forEach((w, c) => wb.putDim(s, 'col', c, { size: w })); wb.setMeta(s, 'freeze', { r: 1, c: 1 }); for (let r = 1; r <= names.length; r++) wb.putDim(s, 'row', r, { size: 30, fixed: true });
}
function sales(wb: Workbook, s: Sheet) {
  const reg = ['North', 'South', 'East', 'West'], pr = ['Chair', 'Desk', 'Lamp', 'Shelf'], rows: any[][] = [['Date', 'Region', 'Product', 'Units', 'Price', 'Revenue']]; let x = 7; const rnd = () => (x = (x * 16807) % 2147483647) / 2147483647;
  for (let i = 0; i < 400; i++) { const p = Math.floor(rnd() * 4); rows.push([46023 + Math.floor(i * 0.9), reg[Math.floor(rnd() * 4)], pr[p], 1 + Math.floor(rnd() * 24), [79, 240, 35, 120][p], `=D${i + 2}*E${i + 2}`]); }
  wb.setRange(s, 0, 0, rows); setStyle(s, [G('A2:A401')], { nf: 'm/d/yyyy' }); setStyle(s, [G('E2:F401')], { nf: '#,##0' }); createTable(s, G('A1:F401'), { header: true, name: 'Sales' }); wb.putDim(s, 'col', 0, { size: 84 });
  savePivot(wb, s, { id: uid(), name: 'PivotTable1', source: 'Sales', r: 1, c: 7, rows: [{ field: 'Region' }], cols: [{ field: 'Product' }], values: [{ field: 'Revenue', agg: 'sum', nf: '#,##0' }], filters: [], grandRows: true, grandCols: true });
}
function arrays(wb: Workbook, s: Sheet) {
  wb.setRange(s, 0, 0, [['Top regions by revenue', null, null, 'Multiplication table'], ['=SORTBY(UNIQUE(Sales[Region]),SUMIFS(Sales[Revenue],Sales[Region],UNIQUE(Sales[Region])),-1)', '=SUMIFS(Sales[Revenue],Sales[Region],A2#)', null, '=MAKEARRAY(8,8,LAMBDA(r,c,r*c))']]);
  setStyle(s, [G('A1'), G('D1')], { bold: true }); setStyle(s, [G('B2:B9')], { nf: '#,##0' }); wb.putDim(s, 'col', 0, { size: 150 });
}
