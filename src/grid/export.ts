import { toCsv } from '../core/io/csv.js';
import type { Col, HeaderGroup } from './columns.js';
import type { GridCore } from './core.js';
import type { RowNode } from './rows.js';
import type { CsvExportParams, ExportParams } from './types.js';

/** Columns and rows of an export: every row that passes the filter in its order, also those in closed groups. */
export function parts(g: GridCore, p: ExportParams) {
  const cols = (p.columnKeys?.map((k) => g.col(k)) ?? g.shown).filter((c): c is Col => !!c && c.kind !== 'select'); let body: RowNode[] = g.pivoting ? (g.groupCols.length ? g.sortedNodes().filter((n) => n.group) : g.displayed) : g.sortedNodes();
  if (p.skipRowGroups) body = body.filter((n) => !n.group); if (p.onlySelected) body = body.filter((n) => n.isSelected()); const total = g.options.grandTotalRow && g.kept.length && !body.includes(g.root) && !p.onlySelected ? [g.root] : [];
  return { cols, top: g.top, body: g.options.grandTotalRow === 'top' ? [...total, ...body] : [...body, ...total], bottom: p.skipPinnedBottom ? [] : g.bottom };
}
export const cellOf = (g: GridCore, n: RowNode, c: Col, p: ExportParams, type: 'csv' | 'excel') => { const v = g.value(n, c), f = p.processCellCallback; return f ? f({ ...g.common(), value: v, node: n, column: c, type, formatValue: (x) => g.text(n, c, x), parseValue: (x) => x }) : v; };

const two = (n: number) => String(n).padStart(2, '0');
/** A date as people here read it, with the time when it has one. */
const localDate = (d: Date) => { if (Number.isNaN(d.getTime())) return ''; const day = `${d.getFullYear()}-${two(d.getMonth() + 1)}-${two(d.getDate())}`, s = d.getSeconds(); return d.getHours() || d.getMinutes() || s ? `${day} ${two(d.getHours())}:${two(d.getMinutes())}:${two(s)}` : day; };
export function csvOf(g: GridCore, p: CsvExportParams): string {
  const { cols, top, body, bottom } = parts(g, p), show = (n: RowNode, c: Col) => { const v = cellOf(g, n, c, p, 'csv'); return v === null || v === undefined ? '' : typeof v === 'number' || typeof v === 'boolean' ? v : v instanceof Date ? localDate(v) : String(typeof v === 'object' ? g.text(n, c, v) : v); };
  return toCsv([...(p.skipColumnHeaders ? [] : [cols.map((c) => g.nameOf(c, 'csv'))]), ...[...top, ...body, ...bottom].map((n) => cols.map((c) => show(n, c)))], { delimiter: p.columnSeparator ?? ',', escapeFormulas: p.escapeFormulas !== false });
}
/** Runs of neighbouring columns under the same header group, for one level. */
export function headerRuns(cols: Col[], level: number): { group: HeaderGroup | null; cols: Col[] }[] {
  const out: { group: HeaderGroup | null; path: string; cols: Col[] }[] = []; for (const c of cols) { const g = c.groups[level] ?? null, path = g ? c.groups.slice(0, level + 1).map((x) => x.id).join('\u0001') : '', last = out[out.length - 1]; if (last && last.path === path) last.cols.push(c); else out.push({ group: g, path, cols: [c] }); } return out;
}
