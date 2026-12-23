import { parseCell, parseRange, type Range } from '../../src/core/address.js';
import type { CellExtra, ChartSpec, ChartType, Drawing, SheetMeta, Validation, CfRule, CfRuleBody } from '../../src/core/model.js';
import type { Sheet } from '../../src/core/sheet.js';
import type { Style, StylePatch } from '../../src/core/style.js';
import { Workbook } from '../../src/core/workbook.js';

export const R = (a: string): Range => parseRange(a)!;
/** Red 2x2 PNG. */
export const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAEElEQVR4nGP4z8AARAwQCgAf7gP9i18U1AAAAABJRU5ErkJggg==';
export const SVG = `data:image/svg+xml;base64,${btoa('<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20"><circle cx="10" cy="10" r="9" fill="green"/></svg>')}`;
type V = string | number | boolean | null;
/** Write a cell: value or `=formula`, optional style and extras. */
export function put(wb: Workbook, s: Sheet, a: string, v: V, style?: Style, x?: CellExtra) {
  const p = parseCell(a)!;
  wb.transact('put', () => {
    const st = style ? wb.styles.intern(style) : s.cell(p.r, p.c)?.s ?? 0;
    if (typeof v === 'string' && v[0] === '=') wb.putCell(s, p.r, p.c, { v: null, f: wb.compile(v.slice(1), p.r, p.c), s: st, x });
    else wb.putCell(s, p.r, p.c, { v, s: st, x });
  });
}
export function table(wb: Workbook, s: Sheet, a: string, rows: V[][]) { const p = parseCell(a)!; wb.transact('t', () => rows.forEach((row, i) => row.forEach((v, j) => { const r = p.r + i, c = p.c + j; if (v === null) return; if (typeof v === 'string' && v[0] === '=') wb.putCell(s, r, c, { v: null, f: wb.compile(v.slice(1), r, c), s: 0 }); else wb.putCell(s, r, c, { v, s: 0 }); }))); }
export const meta = <K extends keyof SheetMeta>(wb: Workbook, s: Sheet, k: K, v: SheetMeta[K]) => wb.transact('m', () => wb.setMeta(s, k, v));

const red: StylePatch = { color: '#9c0006', bg: '#ffc7ce' };
export const CF_BODIES: [CfRuleBody, StylePatch?][] = [
  [{ type: 'cell', op: 'gt', f1: '50' }, red], [{ type: 'cell', op: 'between', f1: '10', f2: '$B$2' }, { bold: true, bb: { style: 'thin', color: '#ff0000' } }], [{ type: 'cell', op: 'eq', f1: '"x"' }, red],
  [{ type: 'text', op: 'contains', text: 'a "q" <b>' }, red], [{ type: 'text', op: 'notContains', text: 'z' }, red], [{ type: 'text', op: 'begins', text: 'p' }, red], [{ type: 'text', op: 'ends', text: 'q' }, red],
  ...(['yesterday', 'today', 'tomorrow', 'last7Days', 'lastWeek', 'thisWeek', 'nextWeek', 'lastMonth', 'thisMonth', 'nextMonth'] as const).map((period): [CfRuleBody, StylePatch] => [{ type: 'date', period }, red]),
  ...(['blank', 'notBlank', 'error', 'notError', 'duplicate', 'unique'] as const).map((type): [CfRuleBody, StylePatch] => [{ type }, red]),
  [{ type: 'top', n: 3 }, red], [{ type: 'top', n: 10, percent: true, bottom: true }, red],
  [{ type: 'average', op: 'above' }, red], [{ type: 'average', op: 'belowEq' }, red], [{ type: 'average', op: 'above', stdDev: 2 }, red],
  [{ type: 'formula', formula: 'AND($A1>1,MOD(ROW(),2)=0)' }, { italic: true, nf: '0.000' }],
  [{ type: 'scale', points: [{ type: 'min', color: '#f8696b' }, { type: 'max', color: '#63be7b' }] }],
  [{ type: 'scale', points: [{ type: 'num', value: 1, color: '#f8696b' }, { type: 'percentile', value: 50, color: '#ffeb84' }, { type: 'formula', value: '$B$3', color: '#63be7b' }] }],
  [{ type: 'bar', color: '#638ec6' }], [{ type: 'bar', color: '#ff555a', min: { type: 'num', value: 0 }, max: { type: 'percent', value: 90 }, gradient: false, showValue: false, negativeColor: '#00ff00' }],
  [{ type: 'icons', set: '3TrafficLights1' }], [{ type: 'icons', set: '5Arrows', reverse: true, showValue: false }], [{ type: 'icons', set: '4Rating', points: [0, 20, 40, 70].map((value, i) => ({ type: 'num' as const, value, ...(i === 2 ? { gte: false } : {}) })) }], [{ type: 'icons', set: '3Stars' }], [{ type: 'icons', set: '5Boxes' }],
];
export const DVS: Omit<Validation, 'id' | 'ranges'>[] = [
  { type: 'list', f1: '"Yes,No,May be"', dropdown: true, allowBlank: true, showError: true, errorStyle: 'warning', errorTitle: 'Oops', error: 'Pick <one> & only one', showPrompt: true, promptTitle: 'Choice', prompt: 'Line 1\nLine 2' },
  { type: 'list', f1: "'Other Sheet'!$A$1:$A$4", dropdown: false }, { type: 'whole', op: 'between', f1: '1', f2: '10', showError: true }, { type: 'decimal', op: 'gte', f1: 'B2*2' },
  { type: 'date', op: 'gt', f1: '45000' }, { type: 'time', op: 'lt', f1: '0.5' }, { type: 'length', op: 'lte', f1: '20' }, { type: 'custom', f1: 'ISNUMBER(A1)' }, { type: 'any', showPrompt: true, prompt: 'hello' },
];
export const CHART_TYPES: ChartType[] = ['column', 'columnStacked', 'column100', 'bar', 'barStacked', 'bar100', 'line', 'lineStacked', 'lineSmooth', 'area', 'areaStacked', 'area100', 'pie', 'doughnut', 'scatter', 'scatterLine', 'bubble', 'radar', 'radarFilled', 'combo', 'waterfall', 'funnel', 'treemap', 'histogram', 'boxplot', 'candlestick', 'heatmap', 'gauge'];
export function chartSpec(type: ChartType): ChartSpec {
  const cats = 'Charts!$A$2:$A$6', S = (c: string) => ({ name: `Charts!$${c}$1`, values: `Charts!$${c}$2:$${c}$6`, categories: cats });
  const many = !['pie', 'doughnut', 'gauge', 'funnel', 'treemap', 'waterfall', 'histogram'].includes(type), xy = type === 'scatter' || type === 'scatterLine' || type === 'bubble';
  const series: ChartSpec['series'] = many ? [{ ...S('B'), color: '#4472c4' }, S('C')] : [S('B')];
  if (type === 'candlestick') series.push(S('D'), S('E'));
  if (xy) for (const x of series) x.categories = 'Charts!$D$2:$D$6';
  if (type === 'bubble') for (const x of series) x.sizes = 'Charts!$E$2:$E$6';
  if (type === 'combo') { series[0].type = 'column'; series[1].type = 'line'; series[1].secondary = true; }
  if (type === 'line' || type === 'scatter') { series[0].trendline = 'linear'; series[1].trendline = 'movingAverage'; series[0].marker = true; }
  return { type, series, title: `A ${type} & <chart>`, legend: 'bottom', ...(many ? { xAxis: { title: 'Month' }, yAxis: { title: 'Value', min: 0, gridlines: true, format: '#,##0' } } : { labels: true }) };
}

/** A workbook touching every feature the file layer handles. */
export function richBook(): Workbook {
  const wb = new Workbook(), s = wb.sheets[0];
  wb.renameSheet(s, 'Data');
  const other = wb.addSheet('Other Sheet'), fmt = wb.addSheet('Formats'), rules = wb.addSheet('Rules'), ch = wb.addSheet('Charts'), db = wb.addSheet('Base'), hid = wb.addSheet("It's <hidden>");
  // values and formulas
  table(wb, s, 'A1', [['Name', 'Qty', 'Price', 'Total'], ['Apple', 3, 1.25, '=B2*C2'], ['Pear', 12, 0.5, '=B3*C3'], ['Fig & <co>', 7, 2, '=B4*C4'], ['Sum', '=SUM(B2:B4)', null, '=SUM(D2:D4)']]);
  put(wb, s, 'F1', true); put(wb, s, 'F2', false); put(wb, s, 'F3', '=1/0'); put(wb, s, 'F4', '=NA()'); put(wb, s, 'F5', 45000.5, { nf: 'yyyy-mm-dd hh:mm' }); put(wb, s, 'F6', '  spaced  text '); put(wb, s, 'F7', 'line1\nline2', { wrap: true });
  put(wb, s, 'F8', 'ünï 😀 _x0041_ \u0001'); put(wb, s, 'F9', 1e-300); put(wb, s, 'F10', 0.1 + 0.2); put(wb, s, 'F11', '00123'); put(wb, s, 'F12', '="a"&"<b>"&"c"');
  put(wb, s, 'F13', 'Rich text here', undefined, { rich: [{ text: 'Rich ', style: { bold: true, color: '#ff0000' } }, { text: 'text', style: { italic: true, size: 14, font: 'Arial', underline: true } }, { text: ' here' }] });
  // dynamic arrays and functions that need prefixes
  put(wb, s, 'H1', '=SEQUENCE(4,2)'); put(wb, s, 'K1', '=SORT(FILTER(A2:B4,B2:B4>4),2,-1)'); put(wb, s, 'N1', '=SUM(H1#)'); put(wb, s, 'N2', '=LET(x,5,y,x*2,x+y)'); put(wb, s, 'N3', '=LAMBDA(a,b,a+b)(1,2)'); put(wb, s, 'N4', '=XLOOKUP("Pear",A2:A4,B2:B4)'); put(wb, s, 'N5', '=IFS(B2>5,"hi",TRUE,"lo")'); put(wb, s, 'N6', '=TEXTJOIN(",",TRUE,A2:A4)'); put(wb, s, 'N7', '=@A2:A4'); put(wb, s, 'N8', "=SUM('Other Sheet'!A1:A4)"); put(wb, s, 'N9', '=Rate*100'); put(wb, s, 'N10', '=STDEV.S(B2:B4)'); put(wb, s, 'N11', '=MAP(B2:B4,LAMBDA(v,v*2))');
  { const p = parseCell('P1')!; wb.transact('cse', () => wb.putCell(s, p.r, p.c, { v: null, s: 0, f: wb.compile('B2:B4*2', p.r, p.c).withCse({ rows: 3, cols: 1 }) })); }
  table(wb, other, 'A1', [[1], [2], [3], [4]]);
  // extras
  put(wb, s, 'A8', 'Site', { color: '#0563c1', underline: true }, { link: { url: 'https://example.com/a?b=1&c=%C3%BC%20x#frag', tip: 'Go "there"' } }); put(wb, s, 'A9', 'Jump', undefined, { link: { url: "#'Other Sheet'!A1" } }); put(wb, s, 'A10', 'Mail', undefined, { link: { url: 'mailto:a@b.co?subject=Hi' } });
  put(wb, s, 'A11', 'noted', undefined, { note: 'A note\nwith <two> lines' });
  put(wb, s, 'A12', 'talk', undefined, { thread: { entries: [{ id: '{6A2C1F0E-0000-4000-8000-000000000001}', author: 'Ann', text: 'First & best', at: '2024-03-01T10:00:00.000Z' }, { id: '{6A2C1F0E-0000-4000-8000-000000000002}', author: 'Bob', text: 'Reply', at: '2024-03-02T11:30:00.000Z' }], resolved: true } });
  put(wb, s, 'A13', true, undefined, { checkbox: true }); put(wb, s, 'A14', false, undefined, { checkbox: true });
  put(wb, s, 'A15', null, undefined, { files: [{ id: 'f1', name: 'red.png', type: 'image/png', size: 73, url: PNG, width: 2, height: 2 }, { id: 'f2', name: 'b.pdf', type: 'application/pdf', size: 9, url: 'https://example.com/b.pdf' }] });
  meta(wb, s, 'freeze', { r: 1, c: 1 }); meta(wb, s, 'tabColor', '#ff8800'); meta(wb, s, 'zoom', 1.25); meta(wb, s, 'merges', [R('B8:D9'), R('H8:I8')]);
  put(wb, s, 'B8', 'merged', { align: 'center', valign: 'middle', bg: '#ddebf7' });
  wb.transact('dims', () => { wb.putDim(s, 'col', 0, { size: 140 }); wb.putDim(s, 'col', 6, { hidden: true }); wb.putDim(s, 'col', 5, { size: 180, s: wb.styles.intern({ bg: '#fff2cc' }) }); wb.putDim(s, 'col', 20, { level: 1 }); wb.putDim(s, 'col', 21, { level: 2, hidden: true }); wb.putDim(s, 'col', 22, { collapsed: true }); wb.putDim(s, 'row', 0, { size: 32, fixed: true, s: wb.styles.intern({ bold: true }) }); wb.putDim(s, 'row', 30, { level: 1, hidden: true }); wb.putDim(s, 'row', 31, { collapsed: true }); });
  meta(wb, s, 'print', { orientation: 'landscape', paper: 9, area: R('A1:P20'), titleRows: [0, 0], titleCols: [0, 1], fitWidth: 1, fitHeight: 0, gridlines: true, headings: true, margins: { l: 0.5, r: 0.5, t: 1, b: 1 }, header: '&CTitle && Co', footer: '&LPage &P of &N', breaks: [10, 15] });
  meta(wb, s, 'sparklines', [{ id: 's1', r: 1, c: 4, data: 'Data!B2:D2', type: 'line', color: '#ff0000', markers: true, high: true }, { id: 's2', r: 2, c: 4, data: 'Data!B3:D3', type: 'column' }, { id: 's3', r: 3, c: 4, data: 'Data!B4:D4', type: 'winLoss', negative: true, negativeColor: '#00aa00' }]);
  // formats
  const b = { style: 'thin' as const, color: '#000000' };
  const styles: Style[] = [{ bold: true }, { italic: true }, { underline: true }, { underline: 'double' }, { strike: true }, { color: '#ff0000' }, { color: 'theme:4:0.4' }, { font: 'Times New Roman', size: 16 }, { vertAlign: 'super' }, { vertAlign: 'sub' }, { bg: '#ffff00' }, { bg: 'theme:5:0.6' }, { pattern: 'darkUp', patternColor: '#ff0000', bg: '#ffffcc' }, { pattern: 'gray125' },
    { align: 'left' }, { align: 'center' }, { align: 'right', indent: 2 }, { align: 'fill' }, { align: 'justify' }, { align: 'centerContinuous' }, { align: 'distributed' }, { valign: 'top' }, { valign: 'middle' }, { valign: 'bottom' }, { wrap: true }, { shrink: true }, { rotate: 45 }, { rotate: -30 }, { rotate: 90 }, { rotate: 255 }, { bt: b, br: { style: 'double' }, bb: { style: 'mediumDashDot', color: '#00b050' }, bl: { style: 'slantDashDot', color: '#0070c0' } }, { dd: b }, { du: { style: 'thick', color: '#ff0000' } }, { locked: false }, { hiddenFormula: true }, { locked: false, hiddenFormula: true },
    { nf: '0.00' }, { nf: '#,##0.00_);[Red]($#,##0.00)' }, { nf: '0.0%' }, { nf: 'yyyy"年"m"月"' }, { nf: '[$€-407] #,##0' }, { nf: '@' }, { nf: '# ?/?' }, { nf: '0.00E+00' }, { nf: 'm/d/yyyy' }, { nf: '[h]:mm:ss' }];
  styles.forEach((st, i) => { put(wb, fmt, `A${i + 1}`, JSON.stringify(st)); put(wb, fmt, `B${i + 1}`, i % 3 ? 1234.5 + i : 'Sample', st); });
  wb.transact('w', () => { wb.putDim(fmt, 'col', 0, { size: 420 }); wb.putDim(fmt, 'col', 1, { size: 120 }); }); meta(wb, fmt, 'gridlines', false); meta(wb, fmt, 'headings', false); meta(wb, fmt, 'defaultRowHeight', 24); meta(wb, fmt, 'defaultColWidth', 90);
  // conditional formats and validation
  for (let c = 0; c < CF_BODIES.length; c++) for (let r = 0; r < 6; r++) wb.transact('x', () => wb.putCell(rules, r, c, { v: [5, 20, 80, -10, 45, 60][r], s: 0 }));
  meta(wb, rules, 'cf', CF_BODIES.map(([body, style], c): CfRule => ({ ...body, id: 'cf' + c, ranges: [{ r1: 0, r2: 5, c1: c, c2: c }], ...(style ? { style } : {}), ...(c === 1 ? { stop: true } : {}) })));
  meta(wb, rules, 'dv', DVS.map((d, i): Validation => ({ ...d, id: 'dv' + i, ranges: i ? [{ r1: 10, r2: 14, c1: i, c2: i }] : [R('A11:A15'), R('A20:A21')] })));
  meta(wb, rules, 'protection', { allow: { selectLocked: true, selectUnlocked: true, formatCells: true, sort: true } });
  // charts, pictures, shapes
  table(wb, ch, 'A1', [['Month', 'North', 'South', 'X', 'Size'], ['Jan', 10, 14, 1, 3], ['Feb', 18, 9, 2, 6], ['Mar', 7, 22, 3.5, 2], ['Apr', 25, 17, 5, 8], ['May', 16, 12, 6, 5]]);
  meta(wb, ch, 'drawings', [...CHART_TYPES.map((t, i): Drawing => ({ id: 'c' + i, kind: 'chart', name: t, anchor: { r: 8 + 15 * Math.floor(i / 4), c: (i % 4) * 7, dx: 4, dy: 4, w: 420, h: 280 }, chart: chartSpec(t) })),
    { id: 'i1', kind: 'image', src: PNG, name: 'Red', alt: 'A red <square>', anchor: { r: 0, c: 7, dx: 5, dy: 5, w: 60, h: 60 } }, { id: 'i2', kind: 'image', src: SVG, name: 'Vector', anchor: { r: 0, c: 9, dx: 0, dy: 0, w: 60, h: 60 } }, { id: 'i3', kind: 'image', src: PNG, name: 'Again', anchor: { r: 0, c: 10, dx: 0, dy: 0, w: 30, h: 30 } },
    ...(['rect', 'roundRect', 'ellipse', 'line', 'arrow', 'text'] as const).map((shape, i): Drawing => ({ id: 'h' + i, kind: 'shape', shape, anchor: { r: 1, c: 12 + i * 2, dx: 0, dy: 0, w: 110, h: 70 }, ...(shape === 'line' || shape === 'arrow' ? { stroke: '#c00000', strokeWidth: 2 } : { text: `${shape}\nLine <2>`, fill: '#ddebf7', stroke: '#2f5597', style: { bold: true, color: '#1f3864', align: 'center' as const } }) }))]);
  // Airtable-like table, plus an ordinary one
  table(wb, db, 'A1', [['Task', 'Done', 'Cost', 'Tags', 'Files', 'Double'], ['Write', true, 12.5, 'a, b', null, '=[@Cost]*2'], ['Test', false, 20, 'b', null, '=[@Cost]*2'], ['Ship', null, 8, null, null, '=[@Cost]*2'], ['Total', null, '=SUBTOTAL(109,Tasks[Cost])', null, null, '=SUBTOTAL(101,Tasks[Double])']]);
  put(wb, db, 'E2', null, undefined, { files: [{ id: 'f3', name: 'spec.txt', type: 'text/plain', size: 5, url: 'data:text/plain;base64,aGVsbG8=' }] });
  meta(wb, db, 'tables', [{ id: 't1', name: 'Tasks', ref: R('A1:F5'), header: true, totals: true, style: 'TableStyleMedium9', banded: true, firstCol: true, filter: { ref: R('A1:F5'), cols: {} }, columns: [
    { id: 'k1', name: 'Task', type: 'text', totalLabel: 'Total', total: 'none' }, { id: 'k2', name: 'Done', type: 'checkbox' }, { id: 'k3', name: 'Cost', type: 'currency', options: { symbol: '$', precision: 2 }, total: 'sum' },
    { id: 'k4', name: 'Tags', type: 'multiSelect', options: { options: [{ id: 'o1', name: 'a', color: '#ff0000' }, { id: 'o2', name: 'b' }] }, description: 'labels' }, { id: 'k5', name: 'Files', type: 'attachment' }, { id: 'k6', name: 'Double', type: 'formula', formula: '[@Cost]*2', total: 'average' }],
    views: [{ id: 'v1', name: 'Board', type: 'kanban', stackBy: 'k4', filter: { join: 'and', items: [{ column: 'k3', cond: { op: 'gt', value: 5 } }] } }] }]);
  table(wb, db, 'A10', [['City', 'Pop'], ['Oslo', 7], ['Rome', 28], ['Bonn', 3]]);
  meta(wb, db, 'filter', { ref: R('A10:B13'), cols: { 0: { values: ['Oslo', 'Rome'] }, 1: { conditions: [{ op: 'gt', value: 5 }, { op: 'lt', value: 100 }], join: 'and' } }, sort: [{ col: 1, desc: true }] });
  wb.transact('f', () => wb.putDim(db, 'row', 12, { filtered: true }));
  meta(wb, db, 'pivots', [{ id: 'p1', name: 'Pivot1', source: 'Tasks', r: 20, c: 0, rows: [{ field: 'Task' }], cols: [], values: [{ field: 'Cost', agg: 'sum' }], filters: [] }]);
  put(wb, hid, 'A1', "='It''s <hidden>'!B1+Local"); put(wb, hid, 'B1', 4); meta(wb, hid, 'hidden', 'very');
  wb.transact('names', () => {
    wb.setWb('names', [{ name: 'Rate', ref: '0.25', comment: 'a rate' }, { name: 'Prices', ref: 'Data!$C$2:$C$4' }, { name: 'Local', ref: '7', scope: hid.id }, { name: 'AddTax', ref: 'LAMBDA(x,x*1.2)' }]);
    wb.setWb('props', { title: 'Rich & full', author: 'Tester', created: '2024-01-02T03:04:05.000Z', modified: '2024-02-02T03:04:05.000Z' });
    wb.setWb('users', [{ id: 'u1', name: 'Ann' }]); wb.setWb('calc', { mode: 'auto', iterate: true, maxIterations: 50, maxChange: 0.01 });
  });
  put(wb, s, 'O1', '=AddTax(10)');
  return wb;
}
