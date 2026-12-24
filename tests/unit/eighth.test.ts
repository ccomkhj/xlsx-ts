import { strFromU8, unzipSync, zipSync, strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';
import * as X from '../../src/core/index.js';
import { bindRows } from '../../src/react/binding.js';

const R = (t: string) => X.parseRange(t)!;
const val = (s: any, a: string) => { const g = R(a), q = s.value(g.r1, g.c1); return q && q.code ? q.code : q; };
const fx = (s: any, a: string) => { const g = R(a); return s.wb.formulaText(s, g.r1, g.c1); };
const type = (s: any, a: string, t: string) => { const g = R(a); X.setInput(s, g.r1, g.c1, t); };
const fresh = (rows: any[][] = []) => { const wb = new X.Workbook(), s = wb.sheets[0]; if (rows.length) s.setValues('A1', rows); return { wb, s }; };
const part = (wb: any, name = 'xl/worksheets/sheet1.xml') => strFromU8(unzipSync(X.writeXlsx(wb))[name]);
const edited = (wb: any, fn: (x: string) => string) => { const z = unzipSync(X.writeXlsx(wb)), k = 'xl/worksheets/sheet1.xml', now = fn(strFromU8(z[k])); expect(now).not.toBe(strFromU8(z[k])); return X.readXlsx(zipSync({ ...z, [k]: strToU8(now) })).sheets[0]; };

describe('opening a file', () => {
  it('keeps formulas on whole columns and rows, wherever they stand', () => {
    const { wb, s } = fresh([[1, 2, 3], [4, 5, 6]]), l: Record<string, string> = { F1: '=SUM(A:A)', G2: '=SUM(A:A)', H5: '=SUM(A:A)', F2: '=SUM(1:1)', F3: '=SUM(1:1)', G4: '=VLOOKUP(4,A:C,2,FALSE)', J6: '=VLOOKUP(4,A:C,2,FALSE)', G6: '=SUM($A:B)', H7: '=SUM($A:B)', G8: '=SUM(A1:B2)', H9: '=SUM(A1:B2)', G10: '=SUM(A1:INDEX(B:B,2))', H11: '=SUM(A1:INDEX(B:B,2))' }; for (const k in l) type(s, k, l[k]);
    const b = X.readXlsx(X.writeXlsx(wb)); b.recalc(true); for (const k in l) { expect(fx(b.sheets[0], k), k).toBe(l[k]); expect(val(b.sheets[0], k), k).toBe(val(s, k)); }
  });
  it('validation rules reject in Excel as they do here, and stay off when turned off', () => {
    const { wb, s } = fresh([[1]]); wb.setMeta(s, 'dv', [{ id: 'a', type: 'whole', op: 'between', f1: '1', f2: '10', ranges: [R('A1')] }, { id: 'b', type: 'whole', op: 'gt', f1: '1', ranges: [R('B1')], showError: false, showPrompt: false }] as any);
    const l = part(wb).match(/<dataValidation [^>]*>/g)!; expect(l[0]).toMatch(/showInputMessage="1".*showErrorMessage="1"/); expect(l[1]).not.toMatch(/show(Error|Input)Message/); const d = X.readXlsx(X.writeXlsx(wb)).sheets[0].meta.dv; expect(d.map((v) => [v.showError !== false, v.showPrompt !== false])).toEqual([[true, true], [false, false]]);
  });
  it('panes frozen while scrolled keep the lines that were frozen', () => { const { wb, s } = fresh([[1]]); wb.setMeta(s, 'freeze', { r: 2, c: 0 }); const g = (top: string) => edited(wb, (x) => x.replace('<sheetView ', `<sheetView topLeftCell="${top}" `)).meta.freeze; expect(g('A5')).toEqual({ r: 6, c: 0 }); expect(g('A1')).toEqual({ r: 2, c: 0 }); expect(g('A900')).toEqual({ r: 2, c: 0 }); });
});

describe('calculation', () => {
  it('a circle in a branch that is not taken is none, in any order of typing', () => {
    for (const order of [['A2', 'A3'], ['A3', 'A2']]) { const { wb, s } = fresh([[1]]), f: any = { A2: '=IF(A1=1,10,A3/5)', A3: '=A2*5' }; for (const k of order) type(s, k, f[k]); expect([val(s, 'A2'), val(s, 'A3')]).toEqual([10, 50]); wb.recalc(true); expect([val(s, 'A2'), val(s, 'A3')]).toEqual([10, 50]); type(s, 'A1', '2'); expect([val(s, 'A2'), val(s, 'A3')]).toEqual(['#CIRC!', '#CIRC!']); type(s, 'A1', '1'); expect(val(s, 'A3')).toBe(50); }
  });
  it('long real circles end', () => { const { wb, s } = fresh(); wb.transact('x', () => { for (let i = 1; i <= 5000; i++) type(s, `A${i}`, `=A${i === 5000 ? 1 : i + 1}+1`); }); expect(val(s, 'A1')).toBe('#CIRC!'); expect(val(s, 'A2500')).toBe('#CIRC!'); type(s, 'A5000', '1'); expect(val(s, 'A1')).toBe(5000); });
  it('an array gives way at once when a merge or table covers part of it', () => {
    const { wb, s } = fresh(); type(s, 'A1', '=SEQUENCE(5)'); X.mergeCells(s, [R('A5:B6')]); expect([val(s, 'A1'), val(s, 'A3')]).toEqual(['#SPILL!', null]); wb.undo(); expect([val(s, 'A1'), val(s, 'A5')]).toEqual([1, 5]);
    X.createTable(s, R('A4:B6'), { header: true }); expect(val(s, 'A1')).toBe('#SPILL!'); wb.undo(); expect(val(s, 'A5')).toBe(5);
  });
});

describe('names', () => {
  it('formulas, rules and charts follow a new name', () => {
    const { wb, s } = fresh([[1], [2]]); wb.setWb('names', [{ name: 'Qtys', ref: 'Sheet1!$A$1:$A$2' }, { name: 'Dbl', ref: 'LAMBDA(x,x*2)' }, { name: 'Total', ref: 'SUM(Qtys)' }]); type(s, 'C1', '=SUM(qtys)&"Qtys"'); type(s, 'C2', '=Dbl(4)+Total'); wb.setMeta(s, 'dv', [{ id: 'v', type: 'list', f1: 'Qtys', ranges: [R('E1')] }] as any);
    X.updateName(wb, wb.meta.names[0], { ...wb.meta.names[0], name: 'Amounts' }); X.updateName(wb, wb.meta.names[1], { ...wb.meta.names[1], name: 'Twice' }); expect(fx(s, 'C1')).toBe('=SUM(Amounts)&"Qtys"'); expect(fx(s, 'C2')).toBe('=TWICE(4)+Total'); expect([val(s, 'C1'), val(s, 'C2')]).toEqual(['3Qtys', 11]); expect(wb.meta.names[2].ref).toBe('SUM(Amounts)'); expect(s.meta.dv[0].f1).toBe('Amounts');
    wb.undo(); wb.undo(); expect([fx(s, 'C2'), val(s, 'C1')]).toEqual(['=DBL(4)+Total', '3Qtys']);
  });
  it('a sheet name of the same spelling is left alone', () => { const { wb, s } = fresh([[1], [2]]), t = wb.addSheet('T'); wb.setWb('names', [{ name: 'K', ref: 'Sheet1!$A$1' }, { name: 'K', ref: 'Sheet1!$A$2', scope: t.id }]); type(s, 'C1', '=K'); type(t, 'C1', '=K'); X.updateName(wb, wb.meta.names[0], { ...wb.meta.names[0], name: 'M' }); expect([fx(s, 'C1'), val(s, 'C1'), fx(t, 'C1'), val(t, 'C1')]).toEqual(['=M', 1, '=K', 2]); });
});

describe('lists', () => {
  it('removing duplicates in a filtered list shows what the filter lets through', () => { const { s } = fresh([['K', 'N'], ['x', 1], ['x', 1], ['y', 2], ['x', 3], ['y', 4], ['x', 5]]); X.toggleSheetFilter(s, R('A1:B7')); X.setColumnFilter(s, X.filterAt(s, 0, 0)!, 0, { values: ['x'] } as any); X.removeDuplicates(s, R('A1:B7'), [0, 1], true); const l = [1, 2, 3, 4, 5].map((r) => [s.value(r, 0), !!s.rowInfo.get(r)?.filtered]); expect(l).toEqual([['x', false], ['y', true], ['x', false], ['y', true], ['x', false]]); });
  it('the sorted column is remembered when columns come and go', () => { const { s } = fresh([['K', 'N'], ['x', 2], ['y', 1]]); X.toggleSheetFilter(s, R('A1:B3')); X.sortFiltered(s, X.filterAt(s, 0, 1)!, 1, false); X.insertAxis(s, 'col', 1, 1); expect(s.meta.filter!.sort).toMatchObject([{ col: 2 }]); X.deleteAxis(s, 'col', [[2, 2]]); expect(s.meta.filter?.sort).toBe(undefined); });
  it.each([['*', 'X', 'abc', 'X'], ['b*', 'X', 'abc', 'aX'], ['b', '$&', 'abc', 'a$&c'], ['?', 'X', 'abc', 'XXX'], ['~*', 'X', 'a*c', 'aXc']])('replace %s by %s', (q, rep, was, now) => { const { wb, s } = fresh([[was]]); X.replaceIn(X.findAll(wb, s, q), q, rep); expect(val(s, 'A1')).toBe(now); });
});

describe('bound rows', () => {
  it('undoing a new record takes its row away although others came below it', () => {
    const wb = new X.Workbook(), log: any[] = [], p: any = { rows: [{ id: 1, n: 1 }, { id: 2, n: 2 }], columns: [{ field: 'id' }, { field: 'n' }, { field: 'twice', formula: '[@n]*2' }], getRowId: (r: any) => r.id, onRowsChange: (n: any[], c: any) => { log.push(c); p.rows = n; } }, b = bindRows(wb, () => p), s = wb.sheets[0], ids = () => { const d = X.dataRange(s.meta.tables[0]); return Array.from({ length: d.r2 - d.r1 + 1 }, (_, i) => [s.value(d.r1 + i, 1), s.value(d.r1 + i, 2)]); };
    type(s, 'B4', '7'); b.sync(); p.rows = [...p.rows, { id: 9, n: 9 }]; b.sync(); expect(ids()).toEqual([[1, 2], [2, 4], [7, 14], [9, 18]]); wb.undo(); expect(ids()).toEqual([[1, 2], [2, 4], [9, 18]]); expect(p.rows.map((r: any) => r.n)).toEqual([1, 2, 9]); expect(log.at(-1).removed).toHaveLength(1); b.sync(); wb.redo(); expect(ids()).toEqual([[1, 2], [2, 4], [7, 14], [9, 18]]); expect(p.rows.map((r: any) => r.n)).toEqual([1, 2, 7, 9]);
  });
});
