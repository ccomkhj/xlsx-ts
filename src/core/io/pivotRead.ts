import { parseRange, rangeName } from '../address.js';
import type { Pivot, PivotAgg, PivotField, PivotValue } from '../model.js';
import { computePivot, pivotFields, type PivotFieldInfo } from '../pivot.js';
import { quoteSheet } from '../address.js';
import { dateToSerial } from '../dates.js';
import type { Sheet } from '../sheet.js';
import { uid } from '../workbook.js';
import { decodeX, type XNode } from './xml.js';

const AGG: Record<string, PivotAgg> = { sum: 'sum', count: 'count', average: 'average', max: 'max', min: 'min', product: 'product', countNums: 'countNums', stdDev: 'stdDev', stdDevp: 'stdDevP', var: 'var', varp: 'varP' };
const AS: Record<string, PivotValue['showAs']> = { normal: undefined, percentOfTotal: 'percentOfGrand', percentOfRow: 'percentOfRow', percentOfCol: 'percentOfCol', runTotal: 'runningTotal', difference: 'difference' };
const UNITS = new Set(['years', 'quarters', 'months', 'days']);

/**
 * Turn the PivotTable of another program into a live one. Returns null when it uses something that cannot be reproduced;
 * its cells are then plain values, which is better than a table that changes its numbers on the first refresh.
 */
export function readPivot(def: XNode, cache: XNode, sheet: Sheet, format: (id: number) => string | undefined): Pivot | null {
  const wb = sheet.wb, cs = cache.c('cacheSource'), ws = cs?.c('worksheetSource'), loc = parseRange(def.c('location')?.a('ref') ?? '');
  if (!loc || !ws || (cs!.a('type') ?? 'worksheet') !== 'worksheet' || ws.ans('id') || cache.find('calculatedItem') || def.c('filters')?.kids.length || def.bool('dataOnRows')) return null;
  const on = wb.sheet(ws.a('sheet') ?? '') ?? sheet, area = parseRange(ws.a('ref') ?? ''), source = ws.a('name') ? decodeX(ws.a('name')!) : area ? `${quoteSheet(on.name)}!${rangeName(area, true)}` : '';
  if (!source) return null;
  const info = pivotFields(wb, source, sheet), cf = cache.c('cacheFields')?.all('cacheField') ?? [], pf = def.c('pivotFields')?.all('pivotField') ?? [];
  const nameOf = (i: number) => decodeX(cf[i]?.a('name') ?? ''), find = (n: string): PivotFieldInfo | undefined => info.find((x) => x.name.toLowerCase() === n.trim().toLowerCase());
  const calcs = cf.filter((f) => f.a('formula') && !f.bool('databaseField', true)).map((f) => ({ name: decodeX(f.a('name') ?? ''), formula: '=' + decodeX(f.a('formula')!) }));
  /** Label of a stored item as the field list shows it. */
  const label = (f: PivotFieldInfo, x: XNode | undefined): string | undefined => {
    if (!x) return undefined; const v = x.a('v') ?? '';
    if (x.name === 'm') return '(blank)';
    const want = x.name === 'n' ? +v : x.name === 'b' ? v === '1' || v === 'true' : x.name === 'd' ? dateToSerial(new Date(v.replace(/Z?$/, ''))) : decodeX(v);
    return f.items.find((i) => (typeof want === 'string' ? (typeof i.value === 'string' && i.value.toLowerCase() === want.toLowerCase()) || i.label.toLowerCase() === want.toLowerCase() : typeof want === 'number' ? typeof i.value === 'number' && Math.abs(i.value - want) < 1e-6 : i.value === want))?.label;
  };
  const items = (i: number) => pf[i]?.c('items')?.all('item').filter((x) => (x.a('t') ?? 'data') === 'data') ?? [], shared = (i: number) => cf[i]?.c('sharedItems')?.kids ?? [];
  const slices: { field: string; values: string[] }[] = [], values = def.c('dataFields')?.all('dataField') ?? [];
  /** Labels left when some items are switched off; null when all are on, undefined when that cannot be told. */
  const chosen = (i: number, f: PivotFieldInfo): string[] | null | undefined => {
    const off = items(i).filter((x) => x.bool('h')); if (!off.length) return null;
    const out = new Set<string>(); for (const x of off) { const s = shared(i)[x.num('x') ?? -1]; if (!s) return undefined; const l = label(f, s); if (l !== undefined) out.add(l.toLowerCase()); }
    return f.items.map((x) => x.label).filter((l) => !out.has(l.toLowerCase()));
  };
  const axis = (n: XNode | undefined): PivotField[] | null => {
    const out: PivotField[] = [];
    for (const x of n?.all('field') ?? []) {
      const i = x.num('x') ?? -1; if (i === -2) { if (n!.name === 'rowFields' && values.length > 1) return null; continue; }
      const g = cf[i]?.c('fieldGroup'), rp = g?.c('rangePr'), at = pf[i]; if (!at || (g && !rp && (g.c('discretePr') || g.num('base') !== undefined && g.num('base') !== i))) return null;
      const f = find(nameOf(rp ? g!.num('base') ?? i : i)); if (!f) return null; const p: PivotField = { field: f.name };
      if (rp) {
        const by = rp.a('groupBy') ?? 'range';
        if (UNITS.has(by)) p.group = by as 'years'; else if (by === 'range' && !rp.a('startDate')) p.group = { step: rp.num('groupInterval') ?? 1, ...(rp.num('startNum') !== undefined ? { start: rp.num('startNum') } : {}) }; else return null;
        if (items(i).some((q) => q.bool('h'))) return null;
      } else { const l = chosen(i, f); if (l === undefined) return null; if (l) slices.push({ field: f.name, values: l }); }
      const by = at.at('autoSortScope', 'pivotArea', 'references', 'reference', 'x')?.num('v'), desc = at.a('sortType') === 'descending';
      if (by !== undefined && at.a('sortType')) p.sort = { by, ...(desc ? { desc } : {}) }; else if (desc) p.sort = 'desc';
      if (!at.bool('defaultSubtotal', true)) p.subtotal = false;
      const names = rp ? g!.c('groupItems')?.kids.map((k) => decodeX(k.a('v') ?? '')) : undefined;
      const shut = items(i).filter((q) => !q.bool('sd', true)).map((q) => (names ? names[q.num('x') ?? -1] : label(f, shared(i)[q.num('x') ?? -1]))).filter((l): l is string => !!l); if (shut.length) p.collapsed = shut;
      out.push(p);
    }
    return out;
  };
  const rows = axis(def.c('rowFields')), cols = axis(def.c('colFields')); if (!rows || !cols) return null;
  const filters: Pivot['filters'] = [];
  for (const x of def.c('pageFields')?.all('pageField') ?? []) {
    const i = x.num('fld') ?? -1, f = cf[i]?.c('fieldGroup') ? undefined : find(nameOf(i)); if (!f) return null;
    const one = x.num('item'); let v: string[] | null | undefined;
    if (one !== undefined) { const l = label(f, shared(i)[items(i)[one]?.num('x') ?? -1]); v = l === undefined ? undefined : [l]; } else v = chosen(i, f);
    if (v === undefined) return null; filters.push({ field: f.name, values: v });
  }
  if (filters.length > 1 && ((def.num('pageWrap') ?? 0) > 0 || def.bool('pageOverThenDown'))) return null;
  const vals: PivotValue[] = [];
  for (const d of values) {
    const i = d.num('fld') ?? -1, calc = calcs.find((x) => x.name === nameOf(i)), f = calc ? calc.name : find(nameOf(i))?.name, agg = AGG[d.a('subtotal') ?? 'sum'], ext = d.find('dataField')?.a('pivotShowAs'), as = ext === 'rankDescending' ? 'rank' : ext ? null : d.a('showDataAs') ?? 'normal';
    if (!f || !agg || as === null || !(as in AS || as === 'rank') || (as === 'difference' && d.num('baseItem') !== 1048828)) return null;
    const v: PivotValue = { field: f, agg }, name = decodeX(d.a('name') ?? '').trim(), nf = format(d.num('numFmtId') ?? 0), show = as === 'rank' ? 'rank' : AS[as]; if (nf) v.nf = nf; if (show) v.showAs = show; { const b = show && !show.startsWith('percent') ? find(nameOf(d.num('baseField') ?? -1))?.name : undefined; if (b) v.base = b; } if (name) v.name = name; vals.push(v);
  }
  const r = filters.length ? loc.r1 - filters.length - 1 : loc.r1; if (r < 0) return null;
  const names = new Set(wb.sheets.flatMap((s) => s.meta.pivots.map((p) => p.name))); let name = decodeX(def.a('name') ?? '') || 'PivotTable1'; for (let i = 2; names.has(name); i++) name = `${decodeX(def.a('name') ?? 'PivotTable')}_${i}`;
  const flat = (def.c('rowFields')?.all('field') ?? []).some((x) => { const q = pf[x.num('x') ?? -1]; return q && (!q.bool('outline', true) || !q.bool('compact', true)); });
  const p: Pivot = { id: uid(), name, source, r, c: loc.c1, rows, cols, values: vals, filters, layout: flat ? 'tabular' : 'compact', grandRows: def.bool('colGrandTotals', true), grandCols: def.bool('rowGrandTotals', true), extent: { r1: r, c1: loc.c1, r2: loc.r2, c2: Math.max(loc.c2, loc.c1 + +(filters.length > 0)) } };
  if (slices.length) p.slices = slices; if (calcs.length) p.calcs = calcs;
  computePivot(wb, p, sheet); // throws when something is off
  return p;
}
