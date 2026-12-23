import { describe, expect, it } from 'vitest';
import { addColumn, addRecord, createTable, deleteRecords, displayText, editText, getTable, setColumnType, setInput, setViews, viewRows, Workbook, type Table } from '../../src/core/index';

const make = (rows: any[][], fields: any = {}) => { const w = new Workbook(), s = w.sheets[0]; let t!: Table; w.transact('t', () => { w.setRange(s, 0, 0, rows); t = createTable(s, { r1: 0, c1: 0, r2: rows.length - 1, c2: rows[0].length - 1 }, { header: true, name: 'T', fields }); }); return { w, s, id: t.id }; };
const opt = (...n: string[]) => ({ type: 'singleSelect', options: { options: n.map((name, i) => ({ id: 'o' + i, name, color: '#fff' })) } });
const col = (s: any, id: string, n: string) => getTable(s, id)!.columns.find((c) => c.name === n)!;
describe('typed fields', () => {
  it('store text that looks like a formula or a number as it is', () => {
    const { s } = make([['A', 'N'], ['x', null], ['y', null]], { N: { type: 'longText' } });
    for (const v of ['-tbd', '=A1', '+1 (555) 010-9999', '- a\n- b', '02134', "'quoted"]) { setInput(s, 1, 1, v); expect(s.value(1, 1)).toBe(v); expect(editText(s, 1, 1)).toBe(v); setInput(s, 1, 1, editText(s, 1, 1)); expect(s.value(1, 1)).toBe(v); }
    expect(s.value(2, 1)).toBe(null);
  });
  it('refuse values of the wrong kind', () => {
    const { s } = make([['A', 'N', 'D'], ['x', 1, null]], { N: { type: 'currency' }, D: { type: 'date' } });
    expect(() => setInput(s, 1, 1, 'abc')).toThrow('"N" needs a number.'); expect(() => setInput(s, 1, 2, 'next week')).toThrow('needs a date'); expect(s.value(1, 1)).toBe(1); setInput(s, 1, 1, '$1,200'); expect(s.value(1, 1)).toBe(1200);
  });
  it('follow option renames and removals, in cells and view filters', () => {
    const { w, s, id } = make([['A', 'S'], ['x', 'Done'], ['y', 'Next'], ['z', 'Old']], { S: opt('Done', 'Next', 'Old') }), c = col(s, id, 'S');
    setViews(s, id, [{ id: 'v', name: 'V', type: 'grid', filter: { join: 'and', items: [{ column: c.id, cond: { op: 'isAnyOf', values: ['Done'] } }] } }]);
    setColumnType(s, id, c.id, 'singleSelect', { options: [{ ...c.options!.options![0], name: 'Next' }, { ...c.options!.options![1], name: 'Done' }] });
    expect([1, 2, 3].map((r) => s.value(r, 1))).toEqual(['Next', 'Done', null]); expect(viewRows(s, getTable(s, id)!, getTable(s, id)!.views![0])).toEqual([1]); w.undo(); expect(s.value(1, 1)).toBe('Done');
  });
  it('convert between types by what the cell shows', () => {
    const { s, id } = make([['A', 'D', 'P', 'U', 'T'], ['x', 46314, 0.4, 0.0625, '3/14/2026'], ['y', null, null, null, '2026-03-15']], { D: { type: 'date' }, P: { type: 'progress' }, U: { type: 'duration' } });
    for (const n of ['D', 'P', 'U']) setColumnType(s, id, col(s, id, n).id, 'text'); expect([1, 2, 3].map((c) => s.value(1, c))).toEqual(['Oct 19, 2026', '40%', '1:30']);
    setColumnType(s, id, col(s, id, 'T').id, 'date'); expect([s.value(1, 4), s.value(2, 4)]).toEqual([46095, 46096]);
  });
  it('fill typed defaults, unless a value is given', () => {
    const { s, id } = make([['A'], ['x']]); addColumn(s, id, { name: 'N', type: 'number', options: { defaultValue: '5' } }); addColumn(s, id, { name: 'D', type: 'date', options: { defaultValue: '3/14/2026' } });
    const r = addRecord(s, id, { A: 'y' }), q = addRecord(s, id, { A: 'z', N: null }); expect([s.value(r, 1), s.value(r, 2), s.value(q, 1)]).toEqual([5, 46095, null]);
  });
});
describe('linked records', () => {
  const link = () => {
    const w = new Workbook(), a = w.sheets[0], b = w.addSheet(); let t!: Table; w.setRange(b, 0, 0, [['Name', 'Born', 'Pay'], ['Bob, Jr', 46301, 10], ['Ann', 46302, 20]]); createTable(b, { r1: 0, c1: 0, r2: 2, c2: 2 }, { header: true, name: 'People', fields: { Born: { type: 'date' }, Pay: { type: 'currency' } } });
    w.setRange(a, 0, 0, [['Task', 'Who'], ['x', 'Bob, Jr, Ann'], ['y', 'Ann']]); t = createTable(a, { r1: 0, c1: 0, r2: 2, c2: 1 }, { header: true, name: 'Tasks', fields: { Who: { type: 'link', options: { table: 'People' } } } }); return { w, a, b, id: t.id };
  };
  it('count names that contain commas once and keep the linked type', () => {
    const { a, id } = link(); addColumn(a, id, { name: 'N', type: 'count', options: { linkColumn: 'Who' } }); addColumn(a, id, { name: 'L', type: 'lookup', options: { linkColumn: 'Who', targetColumn: 'Pay' } }); addColumn(a, id, { name: 'B', type: 'rollup', options: { linkColumn: 'Who', targetColumn: 'Born', rollup: 'MAX' } });
    expect([a.value(1, 2), a.value(2, 2)]).toEqual([2, 1]); expect([displayText(a, 1, 3), displayText(a, 2, 3), displayText(a, 1, 4)]).toEqual(['$10.00, $20.00', '$20.00', 'Oct 7, 2026']);
  });
  it('drop links to deleted records', () => { const { a, b } = link(); deleteRecords(b, b.meta.tables[0].id, [2]); expect([a.value(1, 1), a.value(2, 1)]).toEqual(['Bob, Jr', null]); });
});
