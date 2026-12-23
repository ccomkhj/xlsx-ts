import { describe, expect, it } from 'vitest';
import { Workbook } from '../../src/core/workbook.js';
import { autoSum, clearContents, deleteAxis, fillInput, insertAxis, mergeCells, moveRange, setInput, setStyle } from '../../src/core/edit.js';
import { clipFromHtml, clipToHtml, copy, paste, pasteText, type Clip } from '../../src/core/clipboard.js';
import { autoFill, fillDir } from '../../src/core/fill.js';
import { parseRange, rangeName } from '../../src/core/address.js';
import { setColumnFilter, toggleSheetFilter, filterAt } from '../../src/core/sortfilter.js';
import { createTable, deleteColumn, removeTable } from '../../src/core/tables.js';
import { insertSubtotals } from '../../src/core/tools.js';
import { Collab, CollabHost } from '../../src/core/collab.js';

const R = (t: string) => parseRange(t)!;
const book = (rows: (string | null)[][]) => { const wb = new Workbook(), s = wb.addSheet('Data'); rows.forEach((x, r) => x.forEach((v, c) => { if (v !== null) setInput(s, r, c, v); })); return { wb, s }; };
const f = (s: any, a: string) => { const g = R(a); return s.wb.formulaText(s, g.r1, g.c1) ?? s.value(g.r1, g.c1); };
const v = (s: any, a: string) => { const g = R(a); return s.value(g.r1, g.c1); };
const col = (s: any, a: string) => { const g = R(a), o: any[] = []; for (let r = g.r1; r <= g.r2; r++) o.push(s.value(r, g.c1)); return o; };
const shown = (s: any, a: number, b: number) => { const o: number[] = []; for (let r = a; r <= b; r++) if (!s.isRowHidden(r)) o.push(r + 1); return o; };
/** A host with two clients; `go` delivers all messages. */
const net = (init: (wb: Workbook) => void) => {
  const h = new Workbook(); init(h); const host = new CollabHost(h), q: (() => void)[] = [], cl: Workbook[] = [];
  for (const i of [0, 1]) { const wb = new Workbook(); let c: Collab; const link = host.connect((m: string) => q.push(() => c.receive(m))); c = new Collab(wb, { name: 'P' + i, send: (m: string) => { q.push(() => link.receive(m)); } }); cl.push(wb); c.open(); }
  const go = () => { while (q.length) q.shift()!(); }; go(); return { h, a: cl[0], b: cl[1], go };
};

describe('shared workbooks', () => {
  it('formatting the results of an array formula leaves the array alone', () => {
    for (const cse of [false, true]) for (const a of ['A2', 'A1:A3']) {
      const k = net((wb) => { const s = wb.sheets[0]; if (cse) fillInput(s, [R('A1:A3')], { r: 0, c: 0 }, '=SEQUENCE(3)', { cse: true }); else setInput(s, 0, 0, '=SEQUENCE(3)'); });
      setStyle(k.a.sheets[0], [R(a)], { bold: true }); k.b.sheets[0].set('C2', 5); k.go();
      for (const wb of [k.h, k.a, k.b]) { expect(col(wb.sheets[0], 'A1:A3')).toEqual([1, 2, 3]); expect(wb.sheets[0].cell(1, 0)?.p).toBeTruthy(); expect(wb.sheets[0].style(1, 0).bold).toBe(true); }
    }
  });
  it('undoing the removal of the first column or the header gives everyone the whole table back', () => {
    for (const [axis, i] of [['col', 0], ['col', 1], ['col', 2], ['row', 0], ['row', 2]] as const) for (const wait of [true, false]) {
      const k = net((wb) => { const s = wb.sheets[0]; s.setValues('A1', [['Name', 'Qty', 'Price'], ['a', 1, 2], ['b', 3, 4]]); createTable(s, R('A1:C3'), { header: true, name: 'Orders' }); s.set('E9', '=SUM(Orders[Qty])'); });
      deleteAxis(k.a.sheets[0], axis, [[i, i]]); if (wait) k.go(); k.a.undo(); k.go();
      for (const wb of [k.h, k.a, k.b]) { const t = wb.sheets[0].meta.tables[0]; expect([axis, i, rangeName(t.ref), t.header, t.columns.map((c) => c.name).join()]).toEqual([axis, i, 'A1:C3', true, 'Name,Qty,Price']); expect(wb.sheets[0].get('E9')).toBe(4); }
    }
  });
});

describe('AutoSum keeps what is there', () => {
  it('puts the total in the first empty cell', () => {
    const { s } = book([['1'], ['2'], ['3'], ['100'], ['200']]); autoSum(s, R('A1:A3'));
    expect(col(s, 'A4:A6')).toEqual([100, 200, 6]); expect(f(s, 'A6')).toBe('=SUM(A1:A3)');
    const { s: t } = book([['1', '2', 'x']]); autoSum(t, R('A1:B1')); expect(v(t, 'C1')).toBe('x'); expect(f(t, 'D1')).toBe('=SUM(A1:B1)');
  });
  it('leaves an array below alone', () => { const { s } = book([['1'], ['2']]); fillInput(s, [R('A3:A4')], { r: 2, c: 0 }, '={7;8}', { cse: true }); autoSum(s, R('A1:A2')); expect(col(s, 'A1:A5')).toEqual([1, 2, 7, 8, 3]); });
  it('adds up only the rows a filter shows', () => {
    const { s } = book([['A', 'B'], ['1', '1'], ['2', '2'], ['3', '3']]); toggleSheetFilter(s, R('A1:B4')); setColumnFilter(s, filterAt(s, 0, 0)!, 0, { values: ['1'] });
    autoSum(s, R('A5:B5')); expect([f(s, 'A5'), v(s, 'A5'), v(s, 'B5')]).toEqual(['=SUBTOTAL(9,A2:A4)', 1, 1]);
  });
});

it('undoing a sheet rename keeps defined names working', () => {
  const { wb, s } = book([['1'], ['2']]); wb.setWb('names', [{ name: 'Sales', ref: 'Data!$A$1:$A$2' }] as any); s.set('C1', '=SUM(Sales)'); expect(s.get('C1')).toBe(3);
  wb.renameSheet(s, 'Other'); expect(s.get('C1')).toBe(3); wb.undo(); expect(s.get('C1')).toBe(3); s.set('A1', 5); expect(s.get('C1')).toBe(7); wb.undo(); wb.redo(); wb.undo(); wb.redo(); expect(s.get('C1')).toBe(7);
});

describe('tables', () => {
  const make = () => { const { wb, s } = book([['Note', 'Qty', 'Price', 'Total'], ['a', '2', '3', null], ['b', '4', '5', null]]); const t = createTable(s, R('A1:D3'), { header: true, name: 'Orders' }); setInput(s, 1, 3, '=[@Qty]*[@Price]'); s.set('F1', '=SUM(Orders[Qty])').set('F2', '=SUM(B2:C2)').set('F3', '=SUM(A2:B2)'); return { wb, s, t }; };
  it('a column goes alone when the sheet has other data in it', () => {
    const { wb, s, t } = make(); s.set('A8', 'below'); setColumnFilter(s, filterAt(s, 0, 1)!, 1, { values: ['2'] }); deleteColumn(s, t.id, t.columns[0].id);
    const n = s.meta.tables[0]; expect(n.columns.map((c) => c.name)).toEqual(['Qty', 'Price', 'Total']); expect([v(s, 'A1'), v(s, 'B1'), v(s, 'C1'), v(s, 'D1')]).toEqual(['Qty', 'Price', 'Total', null]);
    expect([v(s, 'C2'), v(s, 'C3')]).toEqual([6, 20]); expect(s.get('F1')).toBe(6); expect(s.get('F2')).toBe(5); expect(f(s, 'F3')).toBe('=SUM(A2:A2)'); expect(s.get('A8')).toBe('below'); expect(Object.keys(n.filter!.cols)).toEqual(['0']);
    wb.undo(); expect(s.meta.tables[0].columns.length).toBe(4); expect(v(s, 'D3')).toBe(20);
  });
  it('a filter stays on its column when another one is deleted', () => { const { s } = make(); setColumnFilter(s, filterAt(s, 0, 1)!, 1, { values: ['2'] }); deleteAxis(s, 'col', [[0, 0]]); expect(Object.keys(s.meta.tables[0].filter!.cols)).toEqual(['0']); expect(shown(s, 0, 2)).toEqual([1, 2]); });
  it('columns pasted as text beside a table join it once', () => {
    const { s } = book([['N', 'Q'], ['a', '1'], ['b', '2']]); createTable(s, R('A1:B3'), { header: true }); pasteText(s, R('C1'), [['Price', 'Cost'], ['3', '4'], ['5', '6']]);
    const t = s.meta.tables[0]; expect(rangeName(t.ref)).toBe('A1:D3'); expect(t.columns.map((c) => c.name)).toEqual(['N', 'Q', 'Price', 'Cost']); expect([v(s, 'C1'), v(s, 'D1'), v(s, 'D3')]).toEqual(['Price', 'Cost', 6]);
  });
  it('one moved onto another replaces it; overlapping in part is refused', () => {
    const { s } = book([['A', 'B', null, null, 'C', 'D'], ['1', '2', null, null, '3', '4']]); createTable(s, R('A1:B2'), { header: true, name: 'One' }); createTable(s, R('E1:F2'), { header: true, name: 'Two' });
    expect(() => moveRange(s, R('A1:B2'), s, 1, 4)).toThrow('overlap'); moveRange(s, R('A1:B2'), s, 0, 4); expect(s.meta.tables.map((t) => t.name + rangeName(t.ref))).toEqual(['OneE1:F2']);
    s.wb.undo(); expect(s.meta.tables.length).toBe(2);
  });
});

describe('rows come back when their filter goes', () => {
  const list = [['A', 'B'], ['1', 'x'], ['2', 'y'], ['3', 'x']];
  const table = () => { const { wb, s } = book(list), t = createTable(s, R('A1:B4'), { header: true }); setColumnFilter(s, filterAt(s, 0, 0)!, 0, { values: ['1'] }); expect(shown(s, 0, 3)).toEqual([1, 2]); return { wb, s, t }; };
  it('with the filter buttons, Convert to range and a move', () => {
    let k = table(); toggleSheetFilter(k.s, R('A1')); expect(shown(k.s, 0, 3)).toEqual([1, 2, 3, 4]); k.wb.undo(); expect(shown(k.s, 0, 3)).toEqual([1, 2]);
    k = table(); removeTable(k.s, k.t.id); expect(shown(k.s, 0, 3)).toEqual([1, 2, 3, 4]);
    k = table(); moveRange(k.s, R('A1:B4'), k.s, 9, 0); expect(shown(k.s, 0, 12)).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11]);
    k = table(); const o = k.wb.addSheet('O'); moveRange(k.s, R('A1:B4'), o, 0, 0); expect(shown(k.s, 0, 3)).toEqual([1, 2, 3, 4]); expect(shown(o, 0, 3)).toEqual([1, 2]);
  });
  it('with the filtered column of a sheet filter', () => {
    const { s } = book(list); toggleSheetFilter(s, R('A1:B4')); setColumnFilter(s, filterAt(s, 0, 0)!, 0, { values: ['1', '2'] }); setColumnFilter(s, filterAt(s, 0, 1)!, 1, { values: ['x'] }); expect(shown(s, 0, 3)).toEqual([1, 2]);
    deleteAxis(s, 'col', [[0, 0]]); expect(shown(s, 0, 3)).toEqual([1, 2, 4]); deleteAxis(s, 'col', [[0, 0]]); expect(shown(s, 0, 3)).toEqual([1, 2, 3, 4]);
  });
});

it('copied arrays paste the same from the system clipboard', () => {
  for (const cse of [true, false]) {
    const { wb, s } = book([['1'], ['2'], ['3']]); if (cse) fillInput(s, [R('B1:B3')], { r: 0, c: 1 }, '=$A$1:$A$3*2', { cse: true }); else setInput(s, 0, 1, '=$A$1:$A$3*2');
    const c = clipFromHtml(clipToHtml(copy(s, [R('B1:B3')])), wb, s) as Clip; paste(s, R('D10'), c); expect(col(s, 'D10:D12')).toEqual([2, 4, 6]); expect(!!s.cell(9, 3)!.f!.cse).toBe(cse);
  }
});

it('nothing is filled in behind merged cells', () => {
  const { s } = book([]); mergeCells(s, [R('A1:B2')]); fillInput(s, [R('A1:C3')], { r: 0, c: 0 }, '1'); s.set('E1', '=SUM(A1:C3)'); expect(s.get('E1')).toBe(6);
  const { s: t } = book([['1', '2']]); mergeCells(t, [R('A2:B3')]); fillDir(t, R('A1:B4'), 'down'); expect([v(t, 'A2'), v(t, 'B2'), v(t, 'A3'), v(t, 'B4')]).toEqual([1, null, null, 2]);
  const { s: u } = book([['5']]); mergeCells(u, [R('A2:A3')]); autoFill(u, R('A1'), R('A1:A4'), 'copy'); expect(col(u, 'A1:A4')).toEqual([5, 5, null, 5]);
});

it('print areas, repeated lines and page breaks move with their cells', () => {
  const { wb, s } = book([['1'], ['2'], ['3'], ['4']]); const p = { area: R('A1:A4'), titleRows: [1, 1] as [number, number], titleCols: [0, 0] as [number, number], breaks: [3], scale: 80 }; wb.setMeta(s, 'print', p);
  insertAxis(s, 'row', 0, 2); expect(s.meta.print).toEqual({ ...p, area: R('A3:A6'), titleRows: [3, 3], breaks: [5] }); insertAxis(s, 'col', 0, 1); expect(s.meta.print).toMatchObject({ area: R('B3:B6'), titleCols: [1, 1] });
  deleteAxis(s, 'row', [[3, 3]]); expect(s.meta.print!.titleRows).toBeUndefined(); expect(s.meta.print!.breaks).toEqual([4]); wb.undo(); wb.undo(); wb.undo(); expect(s.meta.print).toEqual(p);
});

describe('moving cells within a sheet', () => {
  it('takes their part of the rules along', () => {
    const { wb, s } = book([['1'], ['2'], ['3'], ['4']]); wb.setMeta(s, 'cf', [{ id: 'k', ranges: [R('A1:A4')], type: 'expression', formula: 'A1>1', style: { bold: true } }] as any); wb.setMeta(s, 'dv', [{ id: 'd', ranges: [R('A1:A4')], type: 'whole', op: 'gt', f1: '0' }] as any);
    moveRange(s, R('A2:A3'), s, 5, 2);
    expect(s.meta.cf.flatMap((k) => k.ranges.map((g) => rangeName(g)))).toEqual(['A1', 'A4', 'C6:C7']); expect((s.meta.cf[1] as any).formula).toBe('C6>1'); expect(new Set(s.meta.cf.map((k) => k.id)).size).toBe(2);
    expect(s.meta.dv.flatMap((k) => k.ranges.map((g) => rangeName(g)))).toEqual(['A1', 'A4', 'C6:C7']); wb.undo(); expect(s.meta.cf.length).toBe(1);
  });
  it('a total still covers a cell moved further down', () => {
    const { s } = book([['1'], ['2'], ['3'], ['4']]); s.set('C1', '=SUM(A1:A4)').set('C2', '=SUM(A2:A3)'); moveRange(s, R('A4'), s, 5, 0); expect([f(s, 'C1'), s.get('C1'), f(s, 'C2')]).toEqual(['=SUM(A1:A6)', 10, '=SUM(A2:A3)']);
    moveRange(s, R('A6'), s, 5, 4); expect(f(s, 'C1')).toBe('=SUM(A1:A6)');
  });
  it('arrays are not merged', () => { const { s } = book([]); fillInput(s, [R('A1:A2')], { r: 0, c: 0 }, '={1;2}', { cse: true }); expect(() => mergeCells(s, [R('A1:A2')])).toThrow('merged'); });
});

describe('found by random edits', () => {
  it('an array entered over spilled results keeps its place, and the other one comes back later', () => {
    const { wb, s } = book([]); s.set('A1', '=SEQUENCE(3)').set('D1', '=SUM(A1:A3)'); fillInput(s, [R('A3:A4')], { r: 2, c: 0 }, '={7;8}', { cse: true });
    expect([String(v(s, 'A1')), v(s, 'A2'), v(s, 'A3'), v(s, 'A4')]).toEqual(['#SPILL!', null, 7, 8]); clearContents(s, [R('A3:A4')]); expect(col(s, 'A1:A4')).toEqual([1, 2, 3, null]); expect(s.get('D1')).toBe(6); wb.undo(); expect(col(s, 'A2:A4')).toEqual([null, 7, 8]);
  });
  it('a table keeps the names in its header when those cells are cut, sorted or cleared by a tool', () => {
    const { s } = book([['A', 'B'], ['1', '2']]); createTable(s, R('A1:B2'), { header: true }); moveRange(s, R('B1:B2'), s, 5, 5); expect([v(s, 'B1'), v(s, 'F6'), s.meta.tables[0].columns[1].name]).toEqual(['B', 'B', 'B']);
  });
  it('Subtotals keep what is below the list, and leave tables and arrays alone', () => {
    const { s } = book([['K', 'N'], ['a', '1'], ['b', '2'], ['keep', '9']]); insertSubtotals(s, R('A1:B3'), 0, 9, [1]); expect(col(s, 'A1:A7')).toEqual(['K', 'a', 'a Total', 'b', 'b Total', 'Grand Total', 'keep']); expect(v(s, 'B6')).toBe(3);
    const { s: t } = book([['K', 'N'], ['a', null], ['b', null]]); fillInput(t, [R('B2:B3')], { r: 1, c: 1 }, '={1;2}', { cse: true }); expect(() => insertSubtotals(t, R('A1:B3'), 0, 9, [1])).toThrow('array');
  });
  it('arrays are filled whole or not at all', () => {
    const { s } = book([['1', '10']]); fillInput(s, [R('A2:A3')], { r: 1, c: 0 }, '={1;2}', { cse: true }); expect(() => autoFill(s, R('A2:A3'), R('A2:A4'))).toThrow('room'); autoFill(s, R('A2:A3'), R('A2:A5')); expect(col(s, 'A2:A5')).toEqual([1, 2, 1, 2]); expect(s.cell(3, 0)!.f!.cse).toBeTruthy();
  });
  it('an array is not entered into a table', () => { const { s } = book([['A'], ['1'], ['2']]); createTable(s, R('A1:A3'), { header: true }); expect(() => fillInput(s, [R('A2:A3')], { r: 1, c: 0 }, '={1;2}', { cse: true })).toThrow('table'); });
});
