import { describe, expect, it } from 'vitest';
import * as X from '../../src/core/index.js';
import { bindRows } from '../../src/react/binding.js';
import { copyCells, pasteField } from '../../src/core/clipboard.js';
import { parseInput } from '../../src/core/parseInput.js';

const R = (t: string) => X.parseRange(t)!;
const val = (s: any, a: string) => { const g = R(a), q = s.value(g.r1, g.c1); return q && q.code ? q.code : q; };
const fx = (s: any, a: string) => { const g = R(a); return s.wb.formulaText(s, g.r1, g.c1); };
const type = (s: any, a: string, t: string) => { const g = R(a); X.setInput(s, g.r1, g.c1, t); };
const sheetOf = (wb: any, name: string, rows: any[][], table?: string) => { const s = wb.addSheet(name); s.setValues('A1', rows); const t = table ? X.createTable(s, { r1: 0, c1: 0, r2: rows.length - 1, c2: rows[0].length - 1 }, { header: true, name: table }) : null; return { s, id: t?.id as string }; };

describe('calculated columns that use cells outside the table', () => {
  const mk = () => { const wb = new X.Workbook(), b = sheetOf(wb, 'Budget', [['Item', 'Plan'], ['a', 10], ['b', 20], ['c', 30], ['d', 40], ['e', 50], ['f', 60], ['g', 70]]).s, { s, id } = sheetOf(wb, 'Act', [['Item', 'Actual', 'Diff'], ['a', 1, null], ['b', 2, null], ['c', 3, null], ['d', 4, null]], 'T_1'); type(s, 'C2', '=B2-Budget!B2'); return { wb, s, b, id }; };
  it.each([[2, 2], [2, 1], [3, 5]])('survive inserting rows inside the table', (at, n) => { const { s } = mk(); X.insertAxis(s, 'row', at, n); expect(s.meta.tables[0].columns[2].formula).toBe('B2-Budget!B2'); expect(fx(s, 'C3')).toContain('Budget!B3'); type(s, `A${6 + n}`, 'new'); expect(fx(s, `C${6 + n}`)).toBe(`=B${6 + n}-Budget!B${6 + n}`); });
  it('survive moving only the cells of the table', () => { const wb = new X.Workbook(), { s } = sheetOf(wb, 'S', [['A', 'B', 'C'], [1, 2, null], [3, 4, null]], 'T_1'); type(s, 'C2', '=B2*H2'); X.moveRange(s, R('A1:C3'), s, 1, 0); expect(s.meta.tables[0].columns[2].formula).toBe('B3*H2'); });
  it('follow other tables and columns that get a new name, also in rules, charts and names', () => {
    const wb = new X.Workbook(), p = sheetOf(wb, 'P', [['Code', 'Price'], ['a', 5], ['b', 7]], 'Prices'), o = sheetOf(wb, 'O', [['Code', 'Qty', 'Sum'], ['a', 2, null], ['b', 3, null]], 'Orders'); type(o.s, 'C2', '=[@Qty]*XLOOKUP([@Code],Prices[Code],Prices[Price])');
    wb.transact('n', () => { wb.setWb('names', [{ name: 'Top', ref: 'MAX(Prices[Price])' }]); wb.setMeta(o.s, 'cf', [{ id: 'k', type: 'formula', ranges: [R('B2:B3')], formula: 'B2>MAX(Prices[Price])' } as any]); wb.setMeta(o.s, 'pivots', [{ id: 'p', name: 'P', source: 'Prices', r: 20, c: 5, rows: [], cols: [], values: [], filters: [] } as any]); });
    type(p.s, 'B1', 'Unit price'); X.renameTable(p.s, p.id, 'List'); const r = X.addRecord(o.s, o.id, { Code: 'b', Qty: 10 }); expect(o.s.value(r, 2)).toBe(70);
    expect(wb.meta.names[0].ref).toBe('MAX(List[Unit price])'); expect((o.s.meta.cf[0] as any).formula).toBe('B2>MAX(List[Unit price])'); expect(o.s.meta.pivots[0].source).toBe('List');
    X.removeTable(p.s, p.id); expect(o.s.meta.pivots[0].source).toBe("'P'!A1:B3"); expect(wb.meta.names[0].ref).toBe('MAX(P!$B$2:$B$3)'); const q = X.addRecord(o.s, o.id, { Code: 'a', Qty: 10 }); expect(o.s.value(q, 2)).toBe(50);
  });
});

describe('links keep pointing at their record', () => {
  const crm = (names: string[], to = 0) => { const wb = new X.Workbook(), c = sheetOf(wb, 'C', [['Name', 'City'], ...names.map((n, i) => [n, 'city' + i])], 'Companies'), d = sheetOf(wb, 'D', [['Deal', 'Who', 'City'], ['d1', null, null]], 'Deals'); const cols = () => d.s.meta.tables[0].columns; X.setColumnType(d.s, d.id, cols()[1].id, 'link', { table: 'Companies' }); X.setColumnType(d.s, d.id, cols()[2].id, 'lookup', { linkColumn: 'Who', targetColumn: 'City' }); X.setLinks(d.s, cols()[1], 1, 1, [X.linkKey(to + 1, names[to])]); return { wb, s: c.s, id: c.id, deal: () => [d.s.value(1, 1), d.s.value(1, 2)] }; };
  const copy = (s: any, a: string, b: string, o = {}) => X.paste(s, R(b), X.copy(s, [R(a)]), o);
  it.each<[string, (s: any) => void]>([['paste', (s) => copy(s, 'F1', 'A2')], ['paste values', (s) => copy(s, 'F1', 'A2', { mode: 'values' })], ['Ctrl+Enter', (s) => X.fillInput(s, [R('A2')], { r: 1, c: 0 }, 'Zeta')], ['setValues', (s) => s.setValues('A2', [['Zeta']])], ['grid view', (s) => pasteField(s, 1, 0, copyCells(s, [0], [5]).cells[0][0])]])('after %s over its name', (_, go) => { const k = crm(['Acme', 'Bolt']); type(k.s, 'F1', 'Zeta'); go(k.s); expect(k.deal()).toEqual(['Zeta', 'city0']); k.wb.undo(); expect(k.deal()).toEqual(['Acme', 'city0']); });
  it('among records of the same name', () => { const k = crm(['Acme', 'Acme'], 1); type(k.s, 'F1', 'Acme'); type(k.s, 'F2', 'Acme'); copy(k.s, 'F1:F2', 'A2'); expect(k.deal()).toEqual(['Acme', 'city1']); X.autoFill(k.s, R('A2'), R('A2:A3'), 'copy'); expect(k.deal()).toEqual(['Acme', 'city1']); });
  it('when names are exchanged', () => { const k = crm(['Acme', 'Bolt']); type(k.s, 'F1', 'Bolt'); type(k.s, 'F2', 'Acme'); copy(k.s, 'F1:F2', 'A2'); expect(k.deal()).toEqual(['Bolt', 'city0']); });
  it('and go when its row is deleted', () => { const k = crm(['Acme', 'Bolt']); X.deleteAxis(k.s, 'row', [[1, 1]]); expect(k.deal()[0]).toBe(null); k.wb.undo(); expect(k.deal()).toEqual(['Acme', 'city0']); });
});

describe('rules follow their cells', () => {
  it('to another sheet, from the middle of their range', () => { const wb = new X.Workbook(), { s } = sheetOf(wb, 'S', [[1, 2], [3, 4], [5, 6]]), t = wb.addSheet('T'); wb.setMeta && wb.transact('c', () => wb.setMeta(s, 'cf', [{ id: 'k', type: 'cell', op: 'gt', f1: 'B1', ranges: [R('A1:A3')] } as any])); X.paste(t, R('C4'), X.copy(s, [R('A2:A3')])); expect((t.meta.cf[0] as any).f1).toBe('D4'); expect(t.meta.cf[0].ranges).toEqual([R('C4:C5')]); });
  it('when filled', () => {
    const wb = new X.Workbook(), { s } = sheetOf(wb, 'S', [[1], [2]]); wb.transact('c', () => { wb.setMeta(s, 'dv', [{ id: 'd', type: 'list', f1: '"a,b"', ranges: [R('H1')] } as any]); wb.setMeta(s, 'cf', [{ id: 'k', type: 'formula', formula: 'H1=1', ranges: [R('H1')] } as any]); });
    X.fillDir(s, R('H1:H3'), 'down'); expect(s.meta.dv[0].ranges).toEqual([R('H1:H3')]); expect(s.meta.cf[0].ranges).toEqual([R('H1:H3')]); wb.undo(); expect(s.meta.dv[0].ranges).toEqual([R('H1')]);
    X.autoFill(s, R('H1:H2'), R('H1:H7')); expect(s.meta.dv[0].ranges.map((g: any) => X.rangeName(g))).toEqual(['H1', 'H3', 'H5', 'H7']);
  });
});

describe('a table that grows takes along', () => {
  const mk = () => { const wb = new X.Workbook(), { s, id } = sheetOf(wb, 'S', [['N', 'V'], ['a', 100], ['b', 200], ['c', 300]], 'T_1'); type(s, 'E1', '=SUM(B2:B4)'); type(s, 'E2', '=SUM(B2:B3)'); type(s, 'E3', '=SUM($B$1:$B$4)'); wb.transact('c', () => { wb.setWb('names', [{ name: 'All', ref: 'S!$B$2:$B$4' }]); wb.setMeta(s, 'dv', [{ id: 'd', type: 'list', f1: '"a,b"', ranges: [R('A2:A4')] } as any]); wb.setMeta(s, 'cf', [{ id: 'k', type: 'cell', op: 'gt', f1: '1', ranges: [R('B2:B4')] } as any]); wb.setMeta(s, 'drawings', [{ id: 'c', kind: 'chart', anchor: { r: 9, c: 9, x: 0, y: 0 }, w: 9, h: 9, chart: { type: 'column', series: [{ values: 'S!$B$2:$B$4' }] } } as any]); }); return { wb, s, id }; };
  it.each<[string, (k: ReturnType<typeof mk>) => void]>([['typing below', (k) => type(k.s, 'B5', '500')], ['adding a record', (k) => { X.addRecord(k.s, k.id, { V: 500 }); }], ['pasting below', (k) => X.pasteText(k.s, R('A5'), [['e', '500']])], ['with a total row', (k) => { X.setTotalsRow(k.s, k.id, true); X.addRecord(k.s, k.id, { V: 500 }); }], ['resizing', (k) => { k.wb.transact('x', () => k.wb.putCell(k.s, 4, 1, { v: 500, s: 0 })); X.resizeTable(k.s, k.id, R('A1:B5')); }]])('formulas, names, charts and rules: %s', (_, go) => {
    const k = mk(); go(k); expect([val(k.s, 'E1'), val(k.s, 'E2'), val(k.s, 'E3')]).toEqual([1100, 300, 1100]); expect(k.wb.meta.names[0].ref).toBe('S!$B$2:$B$5'); expect(k.s.meta.dv[0].ranges).toEqual([R('A2:A5')]); expect(k.s.meta.cf[0].ranges).toEqual([R('B2:B5')]); expect((k.s.meta.drawings[0] as any).chart.series[0].values).toBe('S!$B$2:$B$5');
    while (k.wb.canUndo && val(k.s, 'E1') !== 600) k.wb.undo(); expect(k.s.meta.dv[0].ranges).toEqual([R('A2:A4')]);
  });
  it('but not running totals in its last record', () => { const wb = new X.Workbook(), { s } = sheetOf(wb, 'S', [['V', 'Sum'], [1, null], [2, null]], 'T_1'); type(s, 'B2', '=SUM(A$2:A2)'); type(s, 'A4', '3'); expect(['B2', 'B3', 'B4'].map((a) => val(s, a))).toEqual([1, 3, 6]); expect(fx(s, 'B3')).toBe('=SUM(A$2:A3)'); });
});

describe('typing in other languages', () => {
  it.each([['pt-BR', 'R$ 5,00', 5], ['cs-CZ', '500 Kč', 500], ['pl-PL', '5,50 zł', 5.5], ['sv-SE', '5 kr', 5], ['hu-HU', '500 Ft', 500], ['de-CH', 'CHF 5', 5], ['ja-JP', '￥500', 500], ['en-IN', '12,34,567', 1234567], ['en-US', '$1,234.50', 1234.5], ['de-DE', '5 €', 5]])('%s %s', (id, t, n) => { const l = X.getLocale(id), p = parseInput(t, l); expect(p.v).toBe(n); if (p.nf) expect(() => X.formatValue(n, p.nf!, l).text).not.toThrow(); });
  it('formats with several letters show those letters', () => { const l = X.getLocale('pl-PL'), p = parseInput('5,50 zł', l); expect(X.formatValue(5.5, p.nf!, l).text.replace(/\s/g, ' ')).toBe('5,50 zł'); const b = X.getLocale('pt-BR'); expect(X.formatValue(5, parseInput('R$ 5,00', b).nf!, b).text.replace(/\s/g, ' ')).toBe('R$ 5,00'); });
  it.each([['cs-CZ', '31. 12. 2026'], ['de-DE', '31.12.2026'], ['hu-HU', '2026. 12. 31.'], ['ko-KR', '2026. 12. 31.']])('date %s %s', (id, t) => { expect(parseInput(t, X.getLocale(id)).v).toBe(46387); });
  it('a day without its year', () => { const y = new Date().getFullYear(); expect(parseInput('31.12.', X.getLocale('de-DE')).v).toBe(X.dateToSerial(new Date(y, 11, 31))); expect(parseInput('3.5', X.EN).v).toBe(3.5); });
});

describe('an array that goes', () => {
  it('leaves no formatted cells behind in a formatted column', () => { const wb = new X.Workbook(), s = wb.sheets[0]; X.setStyle(s, [{ r1: 0, r2: X.MAX_ROWS - 1, c1: 1, c2: 1 }], { bold: true }); type(s, 'B2', '=SEQUENCE(4)'); X.setStyle(s, [R('B3')], { italic: true }); type(s, 'B2', ''); expect([3, 4].map((r) => s.cell(r, 1))).toEqual([undefined, undefined]); expect(s.style(2, 1)).toMatchObject({ bold: true, italic: true }); expect(s.style(3, 1).bold).toBe(true); for (let i = 0; i < 4; i++) wb.undo(); expect([2, 3, 4].map((r) => !!s.style(r, 1).bold)).toEqual([false, false, false]); });
});

describe('formats inside an array', () => {
  it('cleared in a formatted column, they stay cleared', () => { const wb = new X.Workbook(), s = wb.sheets[0]; type(s, 'B2', '=SEQUENCE(4)'); X.setStyle(s, [{ r1: 0, r2: X.MAX_ROWS - 1, c1: 1, c2: 1 }], { bold: true }); X.clearFormats(s, [R('B3:B4')]); const b = () => [2, 3, 4].map((r) => !!s.style(r, 1).bold); expect(b()).toEqual([false, false, true]); wb.addSheet('T'); wb.invalidateAll(); expect(b()).toEqual([false, false, true]); X.deleteAxis(s, 'row', [[1, 4]]); wb.undo(); expect(b()).toEqual([false, false, true]); expect([1, 2, 3, 4].map((r) => s.value(r, 1))).toEqual([1, 2, 3, 4]); });
});

describe('large tables', () => {
  it('grow without reading all their formulas again', () => {
    const wb = new X.Workbook(), N = 40000, { s, id } = sheetOf(wb, 'S', [['N', 'Q', 'T'], ...Array.from({ length: N }, (_, i) => ['n' + i, i, null])], 'Big'); type(s, 'C2', '=[@Q]*2'); type(s, 'F1', '=SUM(Big[T])'); const t0 = performance.now(), was = val(s, 'F1');
    for (let i = 0; i < 10; i++) { type(s, `A${N + 2 + 2 * i}`, 'x'); X.addRecord(s, id, { Q: 5 }); } expect(performance.now() - t0).toBeLessThan(2500); expect(val(s, 'F1')).toBe(was + 100); expect(fx(s, `C${N + 21}`)).toBe('=[@Q]*2'); for (let i = 0; i < 20; i++) wb.undo(); expect(val(s, 'F1')).toBe(was);
  });
  it('a new table never reaches into another one', () => { const wb = new X.Workbook(), { s } = sheetOf(wb, 'S', [['a', 'b']]); X.createTable(s, R('A2:B4'), { header: true }); expect(() => X.createTable(s, R('A1:B1'), { header: true })).toThrow(/overlap/); });
});

describe('bound rows', () => {
  const bind = (rows: any[], more: any = {}) => { const wb = new X.Workbook(), log: any[] = [], p: any = { rows, columns: [{ field: 'id' }, { field: 'n' }, { field: 'twice', formula: '[@n]*2' }], getRowId: (r: any) => r.id, onRowsChange: (n: any[], c: any) => { log.push(c); p.rows = n; }, ...more }, b = bindRows(wb, () => p), s = wb.sheets[0]; return { wb, s, p, b, log, t: () => s.meta.tables[0], give: (r: any[]) => { p.rows = r; b.sync(); } }; };
  const L = (n: number) => Array.from({ length: n }, (_, i) => ({ id: i + 1, n: i + 1, note: 'k' + i }));
  it('deleting the last records removes them, and undo brings them back', () => { const x = bind(L(2)); X.deleteRecords(x.s, x.t().id, [1, 2]); expect(x.p.rows).toEqual([]); expect(x.log[0].removed.map((r: any) => r.id)).toEqual([1, 2]); expect(x.log[0].updated).toEqual([]); x.b.sync(); x.wb.undo(); expect(x.p.rows.map((r: any) => [r.id, r.note])).toEqual([[1, 'k0'], [2, 'k1']]); });
  it('only the edited record is reported, whatever is calculated', () => { const x = bind(L(50)); X.setInput(x.s, 3, 1, '9'); expect(x.log[0].updated).toEqual([{ id: 3, n: 9, note: 'k2', twice: 18 }]); expect(x.log[0].added).toEqual([]); });
  it('undo takes back a new record that got its id from the host, and redo keeps the id', () => {
    const x = bind(L(2)); X.setInput(x.s, 3, 1, '7'); expect(x.p.rows[2].id ?? null).toBe(null); x.give(x.p.rows.map((r: any) => (r.id ? r : { ...r, id: 100 }))); expect(x.s.value(3, 0)).toBe(100);
    x.wb.undo(); expect(x.p.rows.map((r: any) => r.id)).toEqual([1, 2]); expect(x.s.value(3, 0)).toBe(null); expect(x.t().ref.r2).toBe(2); x.b.sync(); x.wb.redo(); expect(x.p.rows.map((r: any) => r.id)).toEqual([1, 2, 100]);
  });
  it('undo and redo follow records that the host sorts', () => {
    const x = bind(L(3)); X.setInput(x.s, 1, 1, '50'); x.give([...x.p.rows].sort((a: any, b: any) => a.n - b.n)); expect([1, 2, 3].map((r) => x.s.value(r, 0))).toEqual([2, 3, 1]); expect(x.s.value(3, 2)).toBe(100);
    x.wb.undo(); expect(x.p.rows.find((r: any) => r.id === 1).n).toBe(1); x.give([...x.p.rows].sort((a: any, b: any) => a.n - b.n)); expect([1, 2, 3].map((r) => x.s.value(r, 0))).toEqual([1, 2, 3]); x.wb.redo(); expect(x.p.rows.find((r: any) => r.id === 1).n).toBe(50);
  });
  it('several refused edits are all taken back', async () => { const rows = L(3), x = bind(rows, { onRowsChange: () => false }); X.setInput(x.s, 1, 1, '70'); X.setInput(x.s, 2, 1, '80'); await Promise.resolve(); await Promise.resolve(); expect([1, 2, 3].map((r) => x.s.value(r, 1))).toEqual([1, 2, 3]); expect(x.wb.canUndo).toBe(false); });
  it('a copy leaves out the id and what can\'t be edited', () => { const x = bind(L(2), { columns: [{ field: 'id' }, { field: 'n' }, { field: 'note', readOnly: true }] }); expect(x.b.unique()).toEqual([x.t().columns[0].id, x.t().columns[2].id]); });
});
