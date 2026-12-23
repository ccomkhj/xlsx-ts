import { expect, get, open, select, test, type } from './helpers';

const S = (p: any, fn: string, a?: any) => p.evaluate(([f, x]: any) => new Function('s', 'c', 'x', 'return ' + f)((window as any).sheet, (window as any).sheet.controller, x), [fn, a]);

test('Ctrl+D carries a dropdown and its highlight rule', async ({ page: p }) => {
  await open(p); await S(p, "s.workbook.transact('r', () => { s.workbook.setMeta(s.sheet, 'dv', [{ id: 'd', type: 'list', f1: '\"a,b\"', ranges: [{ r1: 0, r2: 0, c1: 7, c2: 7 }] }]); })"); await select(p, 'H1'); await type(p, 'a'); await select(p, 'H1:H3'); await p.keyboard.press('Control+d'); expect(await get(p, 'H3')).toBe('a'); expect(await S(p, 's.sheet.meta.dv[0].ranges')).toEqual([{ r1: 0, r2: 2, c1: 7, c2: 7 }]);
});
test('a chart and a total grow with their table', async ({ page: p }) => {
  await open(p); await S(p, "s.sheet.setValues('A1', [['Item', 'Cost'], ['a', 100], ['b', 200], ['c', 300]])"); await S(p, "s.exec('createTable', { range: { r1: 0, c1: 0, r2: 3, c2: 1 }, header: true })"); await S(p, "s.set('E1', '=SUM(B2:B4)')"); await select(p, 'A5'); await type(p, 'd', 'Tab'); await type(p, '400'); expect(await get(p, 'E1')).toBe(1000); await p.keyboard.press('Control+z'); expect(await get(p, 'E1')).toBe(600);
});
test('bound rows: duplicate gives a record without an id, deleting everything removes everything', async ({ page: p }) => {
  await open(p, 'lab'); await p.evaluate(() => { const w = window as any; w.log = []; const cols = [{ field: 'id', readOnly: true }, { field: 'name' }]; const give = (rows: any[]) => w.setProps({ rows, columns: cols, getRowId: (r: any) => r.id, onRowsChange: (n: any[], c: any) => { w.log.push(JSON.parse(JSON.stringify(c))); w.rows = n; give(n); } }); give([{ id: 1, name: 'A' }, { id: 2, name: 'B' }]); });
  await p.waitForFunction(() => (window as any).sheet?.sheet?.value(1, 1) === 'A'); const id = await S(p, 's.sheet.meta.tables[0].id'); await S(p, "s.exec('duplicateRecord', { table: x, row: 1 })", id); expect(await p.evaluate(() => (window as any).rows.map((r: any) => [r.id ?? null, r.name]))).toEqual([[1, 'A'], [null, 'A'], [2, 'B']]);
  await p.waitForTimeout(50); await S(p, "s.exec('deleteRecords', { table: x, rows: [1, 2, 3] })", id); expect(await p.evaluate(() => (window as any).rows)).toEqual([]); expect(await p.evaluate(() => (window as any).log.at(-1).removed.length)).toBe(3);
});
test('the locale prop decides how numbers and dates are typed', async ({ page: p }) => {
  await open(p, 'lab'); await p.evaluate(() => (window as any).setProps({ defaultValue: [[1]], locale: 'de-DE' })); await p.waitForFunction(() => (window as any).sheet?.workbook?.locale.id === 'de-DE'); await select(p, 'B1'); await type(p, '1.234,5 €'); expect(await get(p, 'B1')).toBe(1234.5); await select(p, 'B2'); await type(p, '31.12.2026'); expect(await get(p, 'B2')).toBe(46387);
});
