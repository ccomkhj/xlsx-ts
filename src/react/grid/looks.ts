import type { CfEngine, CfResult } from '../../core/cf.js';
import { fieldAt } from '../../core/display.js';
import type { Table, TableColumn } from '../../core/model.js';
import type { Sheet } from '../../core/sheet.js';
import type { Style } from '../../core/style.js';
import { dataRange, tableColors, type Palette, type TableColors } from '../../core/tables.js';
import { ink, resolveColor } from './colors.js';
import type { GridTheme } from './theme.js';

export interface Look { st: Style; bg?: string; fg: string; cf: CfResult | null; field: TableColumn | null; table: Table | null; part: 'header' | 'total' | 'body' | null; tc?: TableColors; hasColor: boolean }
const colorCache = new Map<string, TableColors>();
const colorsOf = (style: string | undefined, theme?: Palette) => { const k = (style ?? '') + (theme ? theme.join() + (theme.paper ?? '') + (theme.ink ?? '') + (theme.head ? theme.head.bg + theme.head.ink + theme.band : '') : ''); let x = colorCache.get(k); if (!x) colorCache.set(k, (x = tableColors(style, theme))); return x; };
const bands = new WeakMap<Table, { v: number; at: Int32Array; r0: number }>();
/** Band parity counted over visible rows, so filtering keeps the stripes even. */
function band(s: Sheet, t: Table, r: number): number {
  const d = dataRange(t);
  if (!t.filter || !Object.keys(t.filter.cols).length) return (r - d.r1) & 1;
  let b = bands.get(t);
  if (!b || b.v !== s.wb.version) { const at = new Int32Array(d.r2 - d.r1 + 1); let n = 0; for (let i = d.r1; i <= d.r2; i++) { at[i - d.r1] = n; if (!s.isRowHidden(i)) n++; } b = { v: s.wb.version, at, r0: d.r1 }; bands.set(t, b); }
  return b.at[r - d.r1] & 1;
}
/** Effective look of a cell: table style, then cell format, then conditional formats. */
const TYPED = new WeakMap<Table, boolean>(), typed = (t: Table) => { let b = TYPED.get(t); if (b === undefined) TYPED.set(t, (b = t.columns.some((c) => c.type))); return b; };
export function lookAt(s: Sheet, cfe: CfEngine, r: number, c: number, t: GridTheme): Look {
  const theme: Palette | undefined = t.palette ?? s.wb.meta.theme, paper = !!theme?.paper;
  let st = s.style(r, c), bg = resolveColor(st.bg, theme), color = resolveColor(st.color, theme, true), table: Table | null = null, part: Look['part'] = null, tc: TableColors | undefined;
  if (s.meta.tables.length && (table = s.tableAt(r, c))) {
    const plain = t.cells && !paper && (!table.style || table.style === 'TableStyleMedium2'); // the style nobody chose: the page's own colours suit better
    tc = plain ? { headerBg: t.cells!.headBg, headerFg: t.cells!.headFg } : colorsOf(table.style, theme);
    part = table.header && r === table.ref.r1 ? 'header' : table.totals && r === table.ref.r2 ? 'total' : 'body';
    if (part === 'header') { bg ??= tc.headerBg; color ??= tc.headerFg; if (!st.bold && table.style) st = { ...st, bold: true }; }
    else if (part === 'total') { bg ??= tc.totalBg; color ??= tc.totalBg ? tc.headerFg : tc.fg; if (!st.bold && table.style) st = { ...st, bold: true }; }
    else {
      const odd = band(s, table, r) === 1;
      if (table.banded !== false) bg ??= odd ? tc.band2 : t.dark && !paper && tc.band1 && !tc.fg ? undefined : tc.band1; else bg ??= tc.band2;
      if (table.bandedCols && ((c - table.ref.c1) & 1) === 0) bg ??= tc.band1;
      color ??= tc.fg;
      if (!st.valign && typed(table)) st = { ...st, valign: 'middle' }; // chips and text share a line
      if ((table.firstCol && c === table.ref.c1) || (table.lastCol && c === table.ref.c2)) st = { ...st, bold: true };
    }
    if (plain && part === 'total') color = resolveColor(st.color, theme);
    if (t.dark && !paper && part === 'body' && st.bg === undefined && bg && tc.fg !== '#ffffff') bg = undefined;
  }
  if (t.cells && !st.valign) st = { ...st, valign: 'middle' };
  const cf = cfe.at(r, c);
  if (cf?.style) { const { bg: b, color: k, ...rest } = cf.style; if (b) bg = resolveColor(b, theme); if (k) color = resolveColor(k, theme, true); if (Object.keys(rest).length) st = { ...st, ...(rest as Style) }; }
  return { st, bg, fg: ink(color, bg, t), cf, field: part === 'body' ? fieldAt(s, r, c) : null, table, part, tc, hasColor: color !== undefined };
}
