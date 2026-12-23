import { csvToSheet, sheetToCsv } from '../core/io/csv.js';
import { fromJSON, toJSON } from '../core/io/json.js';
import { readXlsx } from '../core/io/xlsxRead.js';
import { writeXlsx } from '../core/io/xlsxWrite.js';
import { resolveChart } from '../core/chartData.js';
import { cellRange, rangeName, subtractRange } from '../core/address.js';
import { invalidCells } from '../core/validation.js';
import { importWorkbook } from '../core/sheets.js';
import { Workbook } from '../core/workbook.js';
import { chartToPng } from './charts/ChartView.js';
import { COMMANDS, KEEP_EDIT, type Controller } from './controller.js';
import { printSheet } from './print.js';

export function download(data: BlobPart, name: string, type: string) {
  const u = URL.createObjectURL(new Blob([data], { type })), a = document.createElement('a'); a.href = u; a.download = name; a.style.display = 'none'; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 30000);
}
const base = (c: Controller) => (c.fileName || c.wb.meta.props?.title || 'Workbook').replace(/[\\/:*?"<>|]+/g, ' ').trim() || 'Workbook';
export const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
/** Parse a file into a new workbook. */
export async function openWorkbook(f: File | Blob, name = (f as File).name ?? ''): Promise<Workbook> {
  if (/\.json$/i.test(name)) return fromJSON(JSON.parse(await f.text())); const b = new Uint8Array(await f.arrayBuffer());
  if (b[0] === 0x50 && b[1] === 0x4b) return readXlsx(b); if (b[0] === 0xd0 && b[1] === 0xcf) return readXlsx(b);
  const wb = new Workbook(), s = wb.sheets[0], text = decode(b); csvToSheet(wb, s, text); wb.undoStack.length = 0; const n = name.replace(/\.\w+$/, '').replace(/[\\/?*[\]:]/g, ' ').slice(0, 31).trim(); if (n) wb.load(() => wb.renameSheet(s, n)); return wb;
}
function decode(b: Uint8Array): string { if (b[0] === 0xff && b[1] === 0xfe) return new TextDecoder('utf-16le').decode(b); if (b[0] === 0xfe && b[1] === 0xff) return new TextDecoder('utf-16be').decode(b); try { return new TextDecoder('utf-8', { fatal: true }).decode(b); } catch { return new TextDecoder('windows-1252').decode(b); } }
export function importSheets(c: Controller, from: Workbook) { c.run(() => { const s = importWorkbook(c.wb, from).find((x) => !x.meta.hidden); if (s) c.activate(s); }); }
Object.assign(COMMANDS, {
  toggleRibbon: (c) => { c.ribbonOpen = !c.ribbonOpen; c.notify(); }, toggleFormulaBar: (c) => { c.ui = { ...c.ui, bar: !c.ui.bar }; c.notify(); },
  ribbonTab: (c, t: string) => { c.ui = { ...c.ui, tab: t }; c.ribbonOpen = true; c.notify(); },
  openFile: async (c, o: { add?: boolean; file?: File } = {}) => {
    if (c.readOnly) return; const f = o.file ?? (await c.pickFiles('.xlsx,.xlsm,.csv,.tsv,.txt,.json', false))[0]; if (!f) return;
    try { const wb = await openWorkbook(f); if (o.add) importSheets(c, wb); else if (c.options.onOpen) { c.options.onOpen(wb, f.name); } } catch (e) { c.toast(e instanceof Error ? e.message : 'The file could not be opened.', 'error'); }
  },
  exportXlsx: (c) => c.run(() => { c.wb.meta.active = c.sheet.id; download(writeXlsx(c.wb) as BlobPart, `${base(c)}.xlsx`, XLSX_TYPE); }),
  exportCsv: (c) => c.run(() => download('\ufeff' + sheetToCsv(c.sheet, c.options.csv), `${c.sheet.name}.csv`, 'text/csv;charset=utf-8')), exportJson: (c) => c.run(() => download(JSON.stringify(toJSON(c.wb)), `${base(c)}.json`, 'application/json')),
  print: (c) => printSheet(c), save: (c) => (c.options.onSave ? c.options.onSave() : c.exec('exportXlsx')),
  chartImage: async (c) => { const d = c.sheet.meta.drawings.find((x) => x.id === c.drawing); if (d?.kind !== 'chart') return; try { download(await chartToPng(resolveChart(c.wb, c.sheet, d.chart), d.chart, d.anchor.w, d.anchor.h, { scale: 2 }), `${d.name ?? 'Chart'}.png`, 'image/png'); } catch { c.toast('The chart image could not be created.', 'error'); } },
  quickName: (c, name: string) => c.run(() => { c.wb.setWb('names', [...c.wb.meta.names, { name, ref: `${c.sheet.name.match(/^\w+$/) ? c.sheet.name : `'${c.sheet.name.replace(/'/g, "''")}'`}!${rangeName(c.range, true)}` }]); }),
  addCf: (c, rule: any) => { if (c.allowed('formatCells')) c.run(() => c.wb.transact('Conditional Formatting', () => { const g = c.sel.ranges; c.wb.setMeta(c.sheet, 'cf', [{ ...rule, id: rule.id ?? Math.random().toString(36).slice(2), ranges: g }, ...c.sheet.meta.cf]); })); },
  clearCf: (c, what: 'selection' | 'sheet') => { if (!c.allowed('formatCells')) return; c.run(() => c.wb.transact('Clear Rules', () => c.wb.setMeta(c.sheet, 'cf', what === 'sheet' ? [] : c.sheet.meta.cf.map((r) => ({ ...r, ranges: r.ranges.flatMap((g) => c.sel.ranges.reduce((a, s) => a.flatMap((x) => subtractRange(x, s)), [g])) })).filter((r) => r.ranges.length)))); },
  circleInvalid: (c) => { const l = invalidCells(c.sheet); if (l.length) { c.selectRanges(l.map((p) => cellRange(p.r, p.c))); c.toast(`${l.length} cell${l.length > 1 ? 's' : ''} don't match the validation rules.`); } else c.toast('All cells match the validation rules.', 'success'); },
} as typeof COMMANDS);
for (const k of ['toggleRibbon', 'ribbonTab', 'exportXlsx']) KEEP_EDIT.add(k); KEEP_EDIT.delete('exportXlsx');
