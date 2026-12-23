import { expect, open, select, test } from './helpers';

const S = (p: any, fn: string, a?: any) => p.evaluate(([f, x]: any) => new Function('s', 'c', 'x', 'return ' + f)((window as any).sheet, (window as any).sheet.controller, x), [fn, a]);
const put = (p: any, rows: any[][]) => S(p, "s.sheet.setValues('A1', x)", rows);
const col = (p: any, k: number, n: number) => S(p, 'Array.from({ length: x[1] }, (_, r) => { const v = s.sheet.value(r, x[0]); return v && v.code ? v.code : v; })', [k, n]);

test('F4 changes whole rows and spilled ranges', async ({ page: p }) => {
  await open(p); await select(p, 'C1'); await p.keyboard.type('=SUM(3:4)'); await p.keyboard.press('F2'); await p.keyboard.press('ArrowLeft'); const t = () => S(p, 'c.edit.text');
  await p.keyboard.press('F4'); expect(await t()).toBe('=SUM($3:$4)'); await p.keyboard.press('F4'); expect(await t()).toBe('=SUM(3:4)'); await p.keyboard.press('Escape'); await p.keyboard.press('Escape');
  await p.keyboard.type('=A1#'); await p.keyboard.press('F4'); expect(await t()).toBe('=$A$1#'); await p.keyboard.press('F4'); expect(await t()).toBe('=A$1#'); await p.keyboard.press('Escape');
});
test('Alt+= leaves the cells under the selection alone', async ({ page: p }) => {
  await open(p); await put(p, [[1], [2], [3], [100], [200]]); await select(p, 'A1:A3'); await p.keyboard.press('Alt+='); expect(await col(p, 0, 6)).toEqual([1, 2, 3, 100, 200, 6]);
});
test('the filter shortcut shows all rows of a table again', async ({ page: p }) => {
  await open(p); await put(p, [['A', 'B'], [1, 'x'], [2, 'y'], [3, 'x']]); await select(p, 'A1:B4'); await S(p, "s.exec('createTable', { range: { r1: 0, c1: 0, r2: 3, c2: 1 }, header: true })");
  await select(p, 'A2'); await S(p, "s.exec('filterByCell')"); const hid = () => S(p, '[0, 1, 2, 3].filter((r) => s.sheet.isRowHidden(r))'); expect(await hid()).toEqual([2, 3]); await p.keyboard.press('Control+Shift+L'); expect(await hid()).toEqual([]);
});
test('an array copied with Ctrl+C is still an array after Escape', async ({ page: p }) => {
  await open(p); await put(p, [[1], [2], [3]]); await select(p, 'B1:B3'); await p.keyboard.type('=$A$1:$A$3*2'); await p.keyboard.press('Control+Shift+Enter'); await select(p, 'B1:B3'); await p.keyboard.press('Control+c'); await p.keyboard.press('Escape');
  await select(p, 'D10'); await p.keyboard.press('Control+v'); await expect.poll(() => S(p, '[9, 10, 11].map((r) => s.sheet.value(r, 3))')).toEqual([2, 4, 6]);
});
