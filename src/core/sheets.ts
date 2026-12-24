import type { Operand } from './formula/ast.js';
import { mapTexts, renameTable, uniqueTableName } from './tables.js';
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
    const newId = new Map<string, string>(); const tables = m.tables.map((t) => { const name = uniqueTableName(n, t.name.replace(/\d+$/, '') || 'Table'); renamed.set(t.name.toLowerCase(), name); const k = { ...t, id: uid(), name }; newId.set(t.id, k.id); wb.setMeta(n, 'tables', [...n.meta.tables, k]); return k; });
    void tables;
    // whatever names the sheet or one of its tables means the copy from here on
    const table = (name: string) => renamed.get(name.trim().toLowerCase()), own = (o: Operand) => (o.t === 'ref' || o.t === 'name') && o.sheet === s.id && !(o.t === 'ref' && o.sheet2 !== undefined);
    const follow = (f: Formula) => f.mapOps((o) => (o.t === 'sref' ? (table(o.table) ? { ...o, table: table(o.table)! } : o) : own(o) ? { ...o, sheet: n.id } : o));
    // names of the sheet come along, and names of the workbook for its cells get a copy of their own, as in Excel
    const names = wb.meta.names.flatMap((x) => { if (x.scope !== undefined && x.scope !== s.id) return []; let ref = x.ref; try { const f = wb.compile(x.ref, 0, 0), g = follow(f); if (g !== f) ref = g.text({ r: 0, c: 0, sheetName: wb.sheetNameOf }); else if (x.scope === undefined) return []; } catch { if (x.scope === undefined) return []; } return x.scope === undefined && wb.meta.names.some((y) => y.scope === s.id && y.name.toLowerCase() === x.name.toLowerCase()) ? [] : [{ ...x, scope: n.id, ref }]; });
    if (names.length) wb.setWb('names', [...wb.meta.names, ...names]);
    s.each({ r1: 0, c1: 0, r2: s.rowCount - 1, c2: s.colCount - 1 }, (x, r, c) => {
      if (x.p) { if (x.s || x.x) wb.putCell(n, r, c, { v: null, s: x.s, x: x.x }); return; }
      if (!x.f) { wb.putCell(n, r, c, { v: x.v, s: x.s, x: x.x }); return; }
      wb.putCell(n, r, c, { v: x.v, s: x.s, x: x.x, f: follow(x.f) });
    });
    for (const k of ['merges', 'freeze', 'cf', 'dv', 'filter', 'sparklines', 'drawings', 'pivots', 'tabColor', 'protection', 'gridlines', 'headings', 'showZeros', 'showFormulas', 'defaultRowHeight', 'defaultColWidth', 'summaryBelow', 'summaryRight', 'print'] as const) {
      const v = m[k] as any; if (v === undefined) continue;
      wb.setMeta(n, k, Array.isArray(v) && k !== 'merges' ? v.map((q: any) => { const id = uid(); if (k === 'pivots') newId.set(q.id, id); return { ...q, id }; }) : v);
    }
    if (n.meta.drawings.some((d) => d.kind === 'slicer')) wb.setMeta(n, 'drawings', n.meta.drawings.map((d) => (d.kind === 'slicer' ? { ...d, slicer: { ...d.slicer, table: d.slicer.table && (newId.get(d.slicer.table) ?? d.slicer.table), pivots: d.slicer.pivots?.map((p) => newId.get(p) ?? p) } } : d)));
    if (n.meta.pivots.some((p) => table(p.source))) wb.setMeta(n, 'pivots', n.meta.pivots.map((p) => (table(p.source) ? { ...p, source: table(p.source)! } : p)));
    if (n.meta.tables.some((t) => t.columns.some((q) => q.options?.table && table(q.options.table)))) wb.setMeta(n, 'tables', n.meta.tables.map((t) => ({ ...t, columns: t.columns.map((q) => (q.options?.table && table(q.options.table) ? { ...q, options: { ...q.options, table: table(q.options.table)! } } : q)) })));
    mapTexts(wb, follow, [n]);
    n.meta = { ...n.meta, zoom: m.zoom };
  });
  return out;
}
export function visibleSheets(wb: Workbook) { return wb.sheets.filter((s) => !s.meta.hidden); }

/** Append every sheet of another workbook. Clashing sheet and table names get a number; formulas follow. `from` is modified. */
export function importWorkbook(wb: Workbook, from: Workbook): Sheet[] {
  const out: Sheet[] = [];
  from.load(() => {
    for (const s of from.sheets) { let n = s.name; for (let i = 2; wb.sheet(n) || from.sheets.some((x) => x !== s && x.name.toLowerCase() === n.toLowerCase()); i++) n = `${s.name.slice(0, 26)} (${i})`; if (n !== s.name) from.renameSheet(s, n); }
    for (const s of from.sheets) for (const t of s.meta.tables) if (wb.tableByName(t.name)) { let n = '', b = t.name.replace(/\d+$/, '') || 'Table'; for (let i = 1; !n || wb.tableByName(n) || from.tableByName(n); i++) n = b + i; renameTable(s, t.id, n); }
  });
  wb.transact('Import', () => {
    const ids = new Map<number, number>(), styles = new Map<number, number>(), st = (i: number) => { let n = styles.get(i); if (n === undefined) styles.set(i, (n = i ? wb.styles.intern(from.styles.get(i)) : 0)); return n; };
    const sheets = from.sheets.map((s) => { const n = wb.addSheet(s.name); ids.set(s.id, n.id); out.push(n); wb.setMeta(n, 'tables', s.meta.tables); return [s, n] as const; });
    const names = from.meta.names.filter((n) => !wb.meta.names.some((m) => m.name.toLowerCase() === n.name.toLowerCase() && (m.scope ?? -1) === (n.scope === undefined ? -1 : ids.get(n.scope)))).map((n) => ({ ...n, scope: n.scope === undefined ? undefined : ids.get(n.scope) }));
    if (names.length) wb.setWb('names', [...wb.meta.names, ...names]);
    const users = from.meta.users.filter((u) => !wb.meta.users.some((x) => x.id === u.id || x.name === u.name)); if (users.length) wb.setWb('users', [...wb.meta.users, ...users]);
    for (const [s, n] of sheets) {
      for (const axis of ['row', 'col'] as const) for (const [i, d] of axis === 'row' ? s.rowInfo : s.colInfo) wb.putDim(n, axis, i, d.s ? { ...d, s: st(d.s) } : d);
      for (const k of ['merges', 'freeze', 'cf', 'dv', 'filter', 'sparklines', 'drawings', 'pivots', 'tabColor', 'hidden', 'protection', 'gridlines', 'headings', 'showZeros', 'showFormulas', 'defaultRowHeight', 'defaultColWidth', 'summaryBelow', 'summaryRight', 'print'] as const) if (s.meta[k] !== undefined) wb.setMeta(n, k, s.meta[k] as any);
      n.meta = { ...n.meta, zoom: s.meta.zoom };
      s.each({ r1: 0, c1: 0, r2: s.rowCount - 1, c2: s.colCount - 1 }, (x, r, c) => {
        if (x.p) { if (x.s || x.x) wb.putCell(n, r, c, { v: null, s: st(x.s), x: x.x }); return; }
        let f: Formula | undefined; if (x.f) { const t = from.formulaText(s, r, c)!; try { f = wb.compile(t.replace(/^\{?=/, '').replace(/\}$/, (q) => (x.f!.cse ? '' : q)), r, c); if (x.f.cse) f = new Formula(f.src, f.ops, f.ast, f.volatile, x.f.cse); } catch { f = undefined; } }
        wb.putCell(n, r, c, { v: x.v, s: st(x.s), x: x.x, f });
      });
    }
  });
  return out;
}
