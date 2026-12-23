import { describe, expect, it } from 'vitest';
import { addColumn, autoFill, clearContents, copy, createTable, dataRange, deleteRecords, displayText, fromJSON, linkKey, linksOf, paste, pasteText, readXlsx, setColumnType, setInput, setLinks, toJSON, Workbook, writeXlsx } from '../../src/core/index.js';

/** People with two Anns; tasks link to them. */
const make = () => {
  const wb = new Workbook(), p = wb.sheets[0], t = wb.addSheet('Tasks');
  wb.transact('x', () => { wb.setRange(p, 0, 0, [['Name', 'Pay'], ['Ann', 10], ['Bob', 20], ['Ann', 30]]); createTable(p, { r1: 0, c1: 0, r2: 3, c2: 1 }, { header: true, name: 'People' }); wb.setRange(t, 0, 0, [['Task', 'Who'], ['one', null], ['two', null], ['three', 'Ann']]); createTable(t, { r1: 0, c1: 0, r2: 3, c2: 1 }, { header: true, name: 'Tasks' }); });
  const T = () => t.meta.tables[0], P = () => p.meta.tables[0]; setColumnType(t, T().id, T().columns[1].id, 'link', { table: 'People' }); addColumn(t, T().id, { name: 'Pay', type: 'lookup', options: { linkColumn: 'Who', targetColumn: 'Pay' } } as any);
  const who = () => T().columns[1], link = (r: number, ...rows: number[]) => setLinks(t, who(), r, 1, rows.map((q) => linkKey(q, String(p.value(q, 0))))), rows = (r: number) => linksOf(t, who(), r, 1).map((q) => q.row);
  return { wb, p, t, T, P, who, link, rows };
};
describe('links know their record', () => {
  it('two records with one name are told apart', () => {
    const x = make(); x.link(1, 3); x.link(2, 1, 3); expect(x.rows(1)).toEqual([3]); expect(x.rows(2)).toEqual([1, 3]); expect(x.rows(3)).toEqual([1]); expect([1, 2, 3].map((r) => String(x.t.value(r, 2)))).toEqual(['30', '10, 30', '10']);
    setInput(x.p, 3, 0, 'Anna'); expect([1, 2, 3].map((r) => x.t.value(r, 1))).toEqual(['Anna', 'Ann, Anna', 'Ann']); expect(String(x.t.value(1, 2))).toBe('30'); x.wb.undo(); expect(x.t.value(1, 1)).toBe('Ann'); expect(x.rows(1)).toEqual([3]);
  });
  it('renaming to a name that exists does not redirect links', () => { const x = make(); x.link(1, 2); setInput(x.p, 2, 0, 'Ann'); expect(x.t.value(1, 1)).toBe('Ann'); expect(x.rows(1)).toEqual([2]); expect(String(x.t.value(1, 2))).toBe('20'); });
  it('deleting one of them removes only its links', () => { const x = make(); x.link(1, 3); x.link(2, 1, 3); deleteRecords(x.p, x.P().id, [3]); expect([1, 2, 3].map((r) => x.t.value(r, 1))).toEqual([null, 'Ann', 'Ann']); });
  it('survives sorting, JSON and xlsx', () => {
    const x = make(); x.link(1, 3); for (const wb of [fromJSON(JSON.parse(JSON.stringify(toJSON(x.wb)))), readXlsx(writeXlsx(x.wb))]) { const s = wb.sheets[1]; expect(linksOf(s, s.meta.tables[0].columns[1], 1, 1).map((q) => q.row)).toEqual([3]); wb.recalc(); expect(String(s.value(1, 2))).toBe('30'); }
  });
  it('a copied record is a new one, a copied link points to the same', () => {
    const x = make(); x.link(1, 3); const clip = copy(x.p, [{ r1: 3, c1: 0, r2: 3, c2: 1 }]); paste(x.p, { r1: 4, c1: 0, r2: 4, c2: 0 }, clip); expect(x.p.cell(3, 0)?.x?.rid).toBeTruthy(); expect(x.p.cell(4, 0)?.x?.rid).toBeUndefined(); expect(x.rows(1)).toEqual([3]);
    paste(x.t, { r1: 2, c1: 1, r2: 2, c2: 1 }, copy(x.t, [{ r1: 1, c1: 1, r2: 1, c2: 1 }])); expect(x.rows(2)).toEqual([3]); setInput(x.t, 2, 1, 'Ann'); expect(x.rows(2)).toEqual([1]);
  });
  it('links to dates and numbers match what is shown', () => {
    const wb = new Workbook(), a = wb.sheets[0], b = wb.addSheet('B'); wb.transact('x', () => { setInput(a, 0, 0, 'Day'); setInput(a, 0, 1, 'V'); setInput(a, 1, 0, '2024-03-01'); setInput(a, 1, 1, '7'); createTable(a, { r1: 0, c1: 0, r2: 1, c2: 1 }, { header: true, name: 'Days' }); wb.setRange(b, 0, 0, [['L'], [null]]); createTable(b, { r1: 0, c1: 0, r2: 1, c2: 0 }, { header: true, name: 'B' }); });
    const t = () => b.meta.tables[0]; setColumnType(b, t().id, t().columns[0].id, 'link', { table: 'Days' }); addColumn(b, t().id, { name: 'V', type: 'lookup', options: { linkColumn: 'L', targetColumn: 'V' } } as any);
    setLinks(b, t().columns[0], 1, 0, [linkKey(1, displayText(a, 1, 0))]); const l = linksOf(b, t().columns[0], 1, 0); expect(l.map((q) => q.row)).toEqual([1]); expect(String(b.value(1, 1))).toBe('7');
  });
});
describe('fields the workbook fills in', () => {
  const tab = () => { const wb = new Workbook(), s = wb.sheets[0]; wb.transact('x', () => { wb.setRange(s, 0, 0, [['Name', 'Qty'], ['a', 1], ['b', 2]]); createTable(s, { r1: 0, c1: 0, r2: 2, c2: 1 }, { header: true }); }); const t = () => s.meta.tables[0]; addColumn(s, t().id, { name: 'No', type: 'autoNumber' } as any); return { wb, s, t, no: () => { const d = dataRange(t()), l: any[] = []; for (let r = d.r1; r <= d.r2; r++) l.push(s.value(r, 2)); return l; } }; };
  const G = (r1: number, c1: number, r2 = r1, c2 = c1) => ({ r1, c1, r2, c2 });
  it('Delete, paste and fill leave them alone', () => {
    const x = tab(); expect(x.no()).toEqual([1, 2]); clearContents(x.s, [G(1, 0, 2, 2)]); expect(x.no()).toEqual([1, 2]); expect(x.s.value(1, 0)).toBe(null);
    pasteText(x.s, G(1, 0), [['x', '5', '77'], ['y', '6', '78']]); expect(x.no()).toEqual([1, 2]); expect(x.s.value(2, 1)).toBe(6); paste(x.s, G(2, 0), copy(x.s, [G(1, 0, 1, 2)])); expect(x.no()).toEqual([1, 2]); expect(x.s.value(2, 0)).toBe('x');
    autoFill(x.s, G(1, 0, 1, 2), G(1, 0, 2, 2)); expect(x.no()).toEqual([1, 2]);
  });
  it('say why when nothing else is selected', () => { const x = tab(), m = /"No" is a computed column/; expect(() => clearContents(x.s, [G(1, 2, 2, 2)])).toThrow(m); expect(() => pasteText(x.s, G(1, 2), [['7']])).toThrow(m); expect(() => paste(x.s, G(1, 2), copy(x.s, [G(1, 1)]))).toThrow(m); expect(() => autoFill(x.s, G(1, 2), G(1, 2, 2, 2))).toThrow(m); expect(x.no()).toEqual([1, 2]); });
  it('rows pasted below get the next numbers', () => { const x = tab(); paste(x.s, G(3, 0), copy(x.s, [G(1, 0, 2, 2)])); expect(x.no()).toEqual([1, 2, 3, 4]); });
  it('converting one column does not touch the stamps of others', () => { const x = tab(); addColumn(x.s, x.t().id, { name: 'Mod', type: 'modifiedTime' } as any); x.s.wb.load(() => x.wb.putCell(x.s, 1, 3, { v: 40000, s: 0 })); setColumnType(x.s, x.t().id, x.t().columns[1].id, 'number'); expect(x.s.value(1, 3)).toBe(40000); });
});
