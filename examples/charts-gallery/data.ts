import { colName } from '../../src/core/address.js';
import { resolveChart, type ResolvedChart } from '../../src/core/chartData.js';
import { ymdToSerial } from '../../src/core/dates.js';
import type { ChartSeries, ChartSpec, ChartType } from '../../src/core/model.js';
import { Workbook } from '../../src/core/workbook.js';

type V = string | number | null;
let seed = 11;
const rnd = () => ((seed = (Math.imul(seed, 48271) >>> 0) % 2147483647) / 2147483647);
const gauss = () => Math.sqrt(-2 * Math.log(rnd() + 1e-12)) * Math.cos(6.2832 * rnd());
const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const day = (i: number) => ymdToSerial(2024, 1, 1 + i);

/** First column = categories, the rest = series; evaluated through a real workbook. */
export function sheetChart(type: ChartType, head: string[], rows: V[][], nf: Record<number, string>, opts: Partial<ChartSpec> & { per?: (Partial<ChartSeries> | undefined)[]; labelCols?: number } = {}): { spec: ChartSpec; chart: ResolvedChart } {
  const wb = new Workbook(), s = wb.sheets[0], { per, labelCols = 1, ...rest } = opts, R = rows.length + 1;
  wb.load(() => [head, ...rows].forEach((r, i) => r.forEach((v, j) => { if (v !== null) wb.putCell(s, i, j, { v, s: i && nf[j] ? wb.styles.patch(0, { nf: nf[j] }) : 0 }); })));
  const ref = (a: number, b = a) => `Sheet1!$${colName(a)}$2:$${colName(b)}$${R}`;
  const spec: ChartSpec = { type, series: head.slice(labelCols).map((_, i) => ({ name: `Sheet1!$${colName(i + labelCols)}$1`, categories: ref(0, labelCols - 1), values: ref(i + labelCols), ...per?.[i] })), ...rest };
  return { spec, chart: resolveChart(wb, s, spec) };
}
const quarters = [['Q1', 420, 310, 180], ['Q2', 480, 335, 210], ['Q3', 455, 390, 260], ['Q4', 560, 410, 330]];
const regions = ['Quarter', 'Americas', 'EMEA', 'Asia Pacific'];
const money = { 1: '$#,##0', 2: '$#,##0', 3: '$#,##0' };
const monthly = months.map((_, i) => [ymdToSerial(2024, i + 1, 1), 42000 + i * 2600 + Math.round(gauss() * 3000), 31000 + i * 1200 + Math.round(gauss() * 2500), 18000 + i * 2900 + Math.round(gauss() * 1500)]);
const channels = ['Month', 'Direct', 'Partners', 'Online store'];
const walk = (n: number, a = 100, v = 1) => { let x = a; return Array.from({ length: n }, () => (x = Math.max(1, x + gauss() * v))); };
const stock = (() => { let c = 182; return Array.from({ length: 60 }, (_, i) => { const o = c + gauss(), n = o + gauss() * 2.6 + 0.15, h = Math.max(o, n) + Math.abs(gauss()) * 1.4, l = Math.min(o, n) - Math.abs(gauss()) * 1.4; c = n; return [day(Math.floor(i / 5) * 7 + (i % 5)), Math.round(2e6 + rnd() * 6e6), o, h, l, n].map((x) => Math.round((x as number) * 100) / 100); }); })();
const countries: V[][] = [['United States', 28.8], ['China', 18.5], ['Germany', 4.7], ['Japan', 4.1], ['India', 3.9], ['United Kingdom', 3.6], ['France', 3.2], ['Italy', 2.4], ['Brazil', 2.2], ['Canada', 2.2]];
const share: V[][] = [['Chrome', 65.2], ['Safari', 18.6], ['Edge', 5.3], ['Firefox', 2.8], ['Samsung Internet', 2.3], ['Opera', 2.1], ['Other', 3.7]];

export const examples: Record<string, () => { spec: ChartSpec; chart: ResolvedChart }> = {
  column: () => sheetChart('column', regions, quarters, money, { title: 'Revenue by region', subtitle: '2024, thousands of US dollars' }),
  columnOne: () => sheetChart('column', ['Month', 'Orders'], months.map((m, i) => [m, 820 + i * 35 + Math.round(gauss() * 90)]), {}, { title: 'Orders', labels: true }),
  columnNegative: () => sheetChart('column', ['Month', 'Net change'], months.map((m) => [m, Math.round(gauss() * 5200)]), { 1: '#,##0' }, { title: 'Net cash change', labels: true, yAxis: { title: 'US dollars' } }),
  columnStacked: () => sheetChart('columnStacked', channels, monthly, { 0: 'mmm yyyy', ...money }, { title: 'Sales by channel' }),
  columnStackedLabels: () => sheetChart('columnStacked', regions, quarters, money, { title: 'Stack with labels', labels: true, legend: 'right' }),
  column100: () => sheetChart('column100', regions, quarters, money, { title: 'Regional mix', labels: true, legend: 'bottom' }),
  columnLevels: () => sheetChart('column', ['Year', 'Quarter', 'Sales'], [['2023', 'Q1', 31], [null, 'Q2', 34], [null, 'Q3', 29], [null, 'Q4', 42], ['2024', 'Q1', 37], [null, 'Q2', 41], [null, 'Q3', 44], [null, 'Q4', 52]], {}, { title: 'Two-level categories', labelCols: 2 }),
  columnLong: () => sheetChart('column', ['Department', 'Headcount'], [['Customer Success and Support', 84], ['Engineering', 212], ['Finance & Accounting', 31], ['Human Resources', 27], ['Information Technology', 46], ['Legal', 12], ['Marketing Communications', 58], ['Operations', 73], ['Product Management', 39], ['Research and Development', 95], ['Sales Development', 121]], {}, { title: 'Headcount by department' }),
  columnMany: () => sheetChart('column', ['Day', 'Visits'], walk(366, 900, 40).map((v, i) => [day(i), Math.round(v)]), { 0: 'm/d/yyyy' }, { title: 'Daily visits' }),
  bar: () => sheetChart('bar', ['Country', 'GDP'], countries, { 1: '$0.0"T"' }, { title: 'Largest economies', subtitle: 'Nominal GDP, 2024', labels: true }),
  barGrouped: () => sheetChart('bar', regions, quarters, money, { title: 'Grouped bars', xAxis: { title: 'Quarter' }, yAxis: { title: 'Revenue' } }),
  barStacked: () => sheetChart('barStacked', ['Answer', 'Disagree', 'Neutral', 'Agree'], [['The product is easy to learn', -18, 22, 60], ['I would recommend it to a colleague', -9, 25, 66], ['Support answers quickly', -31, 28, 41]], {}, { title: 'Survey responses', labels: true }),
  bar100: () => sheetChart('bar100', regions, quarters, money, { title: 'Share of revenue' }),
  line: () => sheetChart('line', channels, monthly, { 0: 'mmm yyyy', ...money }, { title: 'Sales by channel', subtitle: 'Monthly, 2024' }),
  lineLabels: () => sheetChart('line', regions, quarters, money, { title: 'Labelled lines', labels: true, per: [{ marker: true }, { marker: true }, { marker: true }] }),
  lineGaps: () => sheetChart('line', ['Month', 'Sensor A', 'Sensor B'], months.map((m, i) => [m, [3, 4, 8].includes(i) ? null : 20 + Math.round(gauss() * 4), i === 6 ? 31 : [5, 7].includes(i) ? null : 27 + Math.round(gauss() * 3)]), {}, { title: 'Gaps stay gaps' }),
  lineSmooth: () => sheetChart('lineSmooth', ['Hour', 'Temperature'], Array.from({ length: 24 }, (_, i) => [45000 + i / 24, 14 + 7 * Math.sin((i - 8) / 3.8) + gauss() * 0.4]), { 0: 'h:mm', 1: '0.0"°"' }, { title: 'Temperature today' }),
  lineStacked: () => sheetChart('lineStacked', channels, monthly, { 0: 'mmm yyyy', ...money }, { title: 'Stacked lines' }),
  lineBig: () => sheetChart('line', ['Date', 'Fund', 'Benchmark'], (() => { const a = walk(5000, 100, 1.2), b = walk(5000, 100, 0.8); return a.map((v, i) => [ymdToSerial(2011, 1, 1 + i), v, b[i]]); })(), { 0: 'yyyy-mm-dd', 1: '0.00', 2: '0.00' }, { title: '5,000 daily points' }),
  lineTrend: () => sheetChart('line', ['Month', 'Signups'], months.map((m, i) => [m, Math.round(120 * 1.13 ** i + gauss() * 25)]), {}, { title: 'Signups with trend', per: [{ trendline: 'exponential' }] }),
  lineLog: () => sheetChart('line', ['Year', 'Cases'], Array.from({ length: 14 }, (_, i) => [2010 + i, Math.round(12 * 2.4 ** i)]), {}, { title: 'Log scale', yAxis: { log: true } }),
  area: () => sheetChart('area', ['Date', 'Active users'], walk(180, 5200, 160).map((v, i) => [day(i), Math.round(v)]), { 0: 'm/d/yyyy', 1: '#,##0' }, { title: 'Active users' }),
  areaStacked: () => sheetChart('areaStacked', channels, monthly, { 0: 'mmm yyyy', ...money }, { title: 'Sales by channel' }),
  area100: () => sheetChart('area100', channels, monthly, { 0: 'mmm yyyy', ...money }, { title: 'Channel mix' }),
  combo: () => sheetChart('combo', ['Quarter', 'Revenue', 'Margin'], [['Q1 23', 5200, 0.21], ['Q2 23', 6100, 0.23], ['Q3 23', 5800, 0.19], ['Q4 23', 7400, 0.27], ['Q1 24', 6900, 0.26], ['Q2 24', 8100, 0.31]], { 1: '$#,##0', 2: '0%' }, { title: 'Revenue and margin', per: [{ type: 'column' }, { type: 'line', secondary: true }], yAxis: { title: 'Revenue ($K)' }, y2Axis: { title: 'Margin' } }),
  pie: () => sheetChart('pie', ['Browser', 'Share'], share, {}, { title: 'Browser share' }),
  pieLabels: () => sheetChart('pie', ['Browser', 'Share'], share, {}, { title: 'Browser share', labels: true }),
  doughnut: () => sheetChart('doughnut', ['Plan', 'Revenue'], [['Enterprise', 412000], ['Business', 238000], ['Team', 121000], ['Starter', 47000]], { 1: '$#,##0' }, { title: 'Revenue by plan' }),
  doughnutRings: () => sheetChart('doughnut', ['Plan', '2023', '2024'], [['Enterprise', 312, 412], ['Business', 268, 238], ['Team', 101, 121], ['Starter', 67, 47]], {}, { title: 'Two rings', doughnutHole: 0.45, legend: 'bottom' }),
  scatter: () => sheetChart('scatter', ['Height', 'Women', 'Men'], Array.from({ length: 120 }, (_, i) => { const h = i % 2 ? 176 + gauss() * 7 : 163 + gauss() * 6; return [Math.round(h), i % 2 ? null : Math.round(h * 0.75 - 60 + gauss() * 6), i % 2 ? Math.round(h * 0.9 - 80 + gauss() * 7) : null]; }), {}, { title: 'Height and weight', xAxis: { title: 'Height (cm)' }, yAxis: { title: 'Weight (kg)' }, per: [undefined, { trendline: 'linear' }] }),
  scatterLine: () => sheetChart('scatterLine', ['x', 'Lissajous'], Array.from({ length: 80 }, (_, i) => [Math.sin((3 * i * 6.2832) / 79), Math.sin((2 * i * 6.2832) / 79)]), {}, { title: 'Parametric curve', per: [{ smooth: true, marker: false }] }),
  scatterBig: () => sheetChart('scatter', ['x', 'Samples'], Array.from({ length: 6000 }, () => { const a = gauss(); return [a, a * 0.6 + gauss() * 0.7]; }), {}, { title: '6,000 points' }),
  bubble: () => { const r = sheetChart('bubble', ['GDP per head', 'Life expectancy', 'Population'], [[12.6, 77, 1412], [76, 77, 333], [2.4, 70, 1417], [48.4, 81, 84], [9.7, 73, 215], [34, 84, 125], [2.2, 53, 219], [4.8, 71, 276], [46, 81, 67], [55, 83, 39]], {}, { title: 'Wealth and health', xAxis: { title: 'GDP per head ($K)' }, yAxis: { title: 'Life expectancy' } }); const spec = { ...r.spec, series: [{ ...r.spec.series[0], sizes: r.spec.series[1].values }] }; return { spec, chart: { ...r.chart, series: [{ ...r.chart.series[0], sizes: r.chart.series[1].values }] } }; },
  radar: () => sheetChart('radar', ['Skill', 'Ada', 'Grace'], [['Communication', 8, 6], ['Technical depth', 9, 10], ['Leadership', 6, 9], ['Planning', 7, 8], ['Creativity', 9, 6], ['Domain knowledge', 5, 9]], {}, { title: 'Skill profile' }),
  radarFilled: () => sheetChart('radarFilled', ['Axis', 'Product', 'Market'], [['Price', 4, 3], ['Quality', 5, 4], ['Service', 3, 4], ['Range', 4, 2], ['Speed', 2, 4]], {}, { title: 'Against the market' }),
  waterfall: () => sheetChart('waterfall', ['Item', 'Amount'], [['Opening balance', 1200], ['Product sales', 860], ['Services', 340], ['Refunds', -140], ['Salaries', -720], ['Marketing', -210], ['Closing balance', 1330]], { 1: '$#,##0' }, { title: 'Cash bridge' }),
  funnel: () => sheetChart('funnel', ['Stage', 'People'], [['Visited', 12480], ['Signed up', 5230], ['Activated', 3110], ['Subscribed', 1240], ['Renewed', 890]], { 1: '#,##0' }, { title: 'Conversion' }),
  treemap: () => sheetChart('treemap', ['Country', 'GDP'], [...countries, ['Spain', 1.7], ['Mexico', 1.8], ['Australia', 1.8], ['South Korea', 1.9]], { 1: '$0.0"T"' }, { title: 'World economy' }),
  treemapLevels: () => sheetChart('treemap', ['Group', 'Item', 'Value'], [['Fruit', 'Apples', 40], [null, 'Bananas', 31], [null, 'Cherries', 12], ['Vegetables', 'Potatoes', 35], [null, 'Carrots', 18], [null, 'Leeks', 9], [null, 'Kale', 5], ['Bakery', 'Bread', 27], [null, 'Croissants', 14], ['Dairy', 'Milk', 19], [null, 'Cheese', 16]], {}, { title: 'Grocery sales', labelCols: 2 }),
  histogram: () => sheetChart('histogram', ['', 'Response time'], Array.from({ length: 600 }, () => ['', Math.exp(5 + gauss() * 0.35)]), {}, { title: 'Response time', yAxis: { title: 'Requests' }, xAxis: { title: 'Milliseconds' } }),
  boxplot: () => sheetChart('boxplot', ['Team', 'Before', 'After'], ['North', 'South', 'East', 'West'].flatMap((t, k) => Array.from({ length: 40 }, () => [t, 52 + k * 4 + gauss() * 9, 61 + k * 2 + gauss() * 6])), { 1: '0.0', 2: '0.0' }, { title: 'Scores by team' }),
  candlestick: () => sheetChart('candlestick', ['Date', 'Volume', 'Open', 'High', 'Low', 'Close'], stock, { 0: 'm/d/yyyy', 1: '#,##0', 2: '$0.00', 3: '$0.00', 4: '$0.00', 5: '$0.00' }, { title: 'Share price' }),
  heatmap: () => sheetChart('heatmap', ['Hour', ...months.slice(0, 7)], ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'].map((d, i) => [d, ...Array.from({ length: 7 }, (_, j) => Math.max(0, Math.round(40 + 25 * Math.sin(i + j / 2) + gauss() * 12)))]), {}, { title: 'Tickets by weekday' }),
  heatmapDiverging: () => sheetChart('heatmap', ['Factor', 'Value', 'Size', 'Momentum', 'Quality', 'Volatility'], Array.from({ length: 5 }, (_, i) => [['Value', 'Size', 'Momentum', 'Quality', 'Volatility'][i], ...Array.from({ length: 5 }, (_, j) => (i === j ? 1 : Math.round(100 * Math.cos((i + 1) * (j + 1) * 0.9)) / 100))]), {}, { title: 'Correlation' }),
  gauge: () => sheetChart('gauge', ['KPI', 'Target reached'], [['Target reached', 0.724]], { 1: '0.0%' }, { title: 'Annual target' }),
  empty: () => sheetChart('column', ['A', 'B'], [['x', null], ['y', null]], {}, { title: 'Nothing yet' }),
};
