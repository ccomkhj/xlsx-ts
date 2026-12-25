import { dateToSerial } from '../core/dates.js';
import { writeXlsx } from '../core/io/xlsxWrite.js';
import { Workbook } from '../core/workbook.js';
import { classesOf } from './look.js';
import { cellOf, headerRuns, parts } from './export.js';
import type { GridCore } from './core.js';
import type { ExcelExportParams } from './types.js';

/** An Excel file with typed values: numbers stay numbers, dates stay dates, and text is never read as a formula. */
export function excelOf(g: GridCore, p: ExcelExportParams): Uint8Array {
  const { cols, top, body, bottom } = parts(g, p), wb = new Workbook({ empty: true }), styles = new Map((g.options.excelStyles ?? []).map((s) => [s.id, s.numberFormat?.format]));
  wb.load(() => {
    const s = wb.loadSheet((p.sheetName ?? 'Sheet1').replace(/[\\/?*[\]:]/g, ' ').slice(0, 31) || 'Sheet1'), bold = wb.styles.intern({ bold: true }), merges: { r1: number; c1: number; r2: number; c2: number }[] = []; let r = 0; const wide = cols.map((c) => g.nameOf(c, 'csv').length + 2);
    if (!p.skipColumnGroupHeaders && !p.skipColumnHeaders) { const depth = Math.max(0, ...cols.map((c) => c.groups.length)); for (let l = 0; l < depth; l++, r++) { let k = 0; for (const run of headerRuns(cols, l)) { if (run.group) { wb.putCell(s, r, k, { v: run.group.def.headerName ?? '', s: bold }); if (run.cols.length > 1) merges.push({ r1: r, c1: k, r2: r, c2: k + run.cols.length - 1 }); } k += run.cols.length; } } }
    if (!p.skipColumnHeaders) { cols.forEach((c, k) => wb.putCell(s, r, k, { v: g.nameOf(c, 'csv'), s: bold })); r++; }
    for (const n of [...top, ...body, ...bottom]) {
      const strong = n.group || n.footer || n.rowPinned; cols.forEach((c, k) => {
        const v = cellOf(g, n, c, p, 'excel'); if (v === null || v === undefined || v === '') return; const nf = classesOf(g, n, c, g.value(n, c)).map((x) => styles.get(x)).find(Boolean), date = v instanceof Date; let out: string | number | boolean;
        if (date) { if (Number.isNaN(v.getTime())) return; out = dateToSerial(v); } else if (typeof v === 'bigint') out = Number.isSafeInteger(Number(v)) ? Number(v) : String(v); else if (typeof v === 'number') { if (!Number.isFinite(v)) return; out = v; } else out = typeof v === 'boolean' ? v : typeof v === 'object' ? g.text(n, c, v) : String(v).slice(0, 32767);
        wb.putCell(s, r, k, { v: out, s: nf || date || strong ? wb.styles.intern({ ...(nf || date ? { nf: nf ?? 'yyyy-mm-dd' } : null), ...(strong ? { bold: true } : null) }) : 0 }); wide[k] = Math.max(wide[k], Math.min(60, (date ? 10 : String(out).length) + 2));
      }); const level = n.group || n.rowPinned ? n.level : n.parent?.group && n.parent !== g.root ? n.level : 0; if (level > 0) wb.putDim(s, 'row', r, { level: Math.min(7, level) }); r++;
    }
    wide.forEach((w, k) => wb.putDim(s, 'col', k, { size: Math.min(420, w * 7 + 5) })); if (merges.length) wb.setMeta(s, 'merges', merges);
  }); return writeXlsx(wb);
}
