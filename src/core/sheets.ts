import { uniqueTableName } from './tables.js';
import { Formula } from './formula/formula.js';
import type { Sheet } from './sheet.js';
import { uid, type Workbook } from './workbook.js';

/** Copy a sheet with its formulas, formats, tables and objects. */
export function duplicateSheet(s: Sheet, index = s.wb.sheets.indexOf(s) + 1): Sheet {
  const wb = s.wb; let out!: Sheet;
  wb.transact('Copy Sheet', () => {
    const n = (out = wb.addSheet(wb.uniqueSheetName(s.name), index)), m = s.meta;
    for (const [i, d] of s.rowInfo) wb.putDim(n, 'row', i, d);
    for (const [i, d] of s.colInfo) wb.putDim(n, 'col', i, d);
    // tables first, so structured references in copied formulas resolve; the copies get new names
    const renamed = new Map<string, string>();
    const tables = m.tables.map((t) => { const name = uniqueTableName(n, t.name.replace(/\d+$/, '') || 'Table'); renamed.set(t.name.toLowerCase(), name); const k = { ...t, id: uid(), name }; wb.setMeta(n, 'tables', [...n.meta.tables, k]); return k; });
    void tables;
    const prefix = new RegExp(`(^|[^\\w.'!])(${[...renamed.keys()].map((k) => k.replace(/[.\\]/g, '\\$&')).join('|') || '(?!)'})(?=\\[|\\b)`, 'gi'), own = s.name;
    s.each({ r1: 0, c1: 0, r2: s.rowCount - 1, c2: s.colCount - 1 }, (x, r, c) => {
      if (x.p) { if (x.s || x.x) wb.putCell(n, r, c, { v: null, s: x.s, x: x.x }); return; }
      if (!x.f) { wb.putCell(n, r, c, { v: x.v, s: x.s, x: x.x }); return; }
      const t = wb.formulaText(s, r, c)!, u = renamed.size ? t.replace(prefix, (_, a, k) => a + renamed.get(k.toLowerCase())) : t;
      let f = u === t && !x.f.ops.some((o) => 'sheet' in o && o.sheet === s.id) ? x.f : wb.compile(u.slice(1), r, c);
      if (x.f.cse && !f.cse) f = new Formula(f.src, f.ops, f.ast, f.volatile, x.f.cse);
      wb.putCell(n, r, c, { v: x.v, s: x.s, x: x.x, f });
    });
    void own;
    for (const k of ['merges', 'freeze', 'cf', 'dv', 'filter', 'sparklines', 'drawings', 'pivots', 'tabColor', 'protection', 'gridlines', 'headings', 'showZeros', 'showFormulas', 'defaultRowHeight', 'defaultColWidth', 'summaryBelow', 'summaryRight', 'print'] as const) {
      const v = m[k] as any; if (v === undefined) continue;
      wb.setMeta(n, k, Array.isArray(v) && k !== 'merges' ? v.map((q: any) => ({ ...q, id: uid() })) : v);
    }
    n.meta = { ...n.meta, zoom: m.zoom };
  });
  return out;
}
export function visibleSheets(wb: Workbook) { return wb.sheets.filter((s) => !s.meta.hidden); }
