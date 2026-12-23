import { at, click, drag, expect, formula, get, open, rng, select, sel, set, test, text, type } from './helpers';

const cmd = (p: any, n: string, a?: any) => p.evaluate(([x, y]: any) => (window as any).sheet.exec(x, y), [n, a]);
const ev = (p: any, f: string) => p.evaluate(`(()=>{const s=window.sheet,c=s.controller;return ${f}})()`);
const col = async (p: any, c: string, n: number) => { const o = []; for (let i = 1; i <= n; i++) o.push(await get(p, c + i)); return o; };
const key = (p: any, ...k: string[]) => k.reduce((a, x) => a.then(() => p.keyboard.press(x)), Promise.resolve());
const header = async (p: any, c: string) => { const q = await at(p, c + '1'), y = await ev(p, 'c.view.pointer.client(0,c.view.y0-6).y'); return { x: q.x, y }; };
const row = async (p: any, r: number) => { const q = await at(p, 'A' + r), x = await ev(p, 'c.view.pointer.client(c.view.x0-12,0).x'); return { x, y: q.y }; };
const filter = async (p: any) => { await set(p, 'A1', [['Name', 'N'], ['a', 1], ['b', 2], ['c', 3], ['d', 4]]); await click(p, 'A1'); await key(p, 'Control+Shift+l'); await p.evaluate(() => { const s = (window as any).sheet, m = s.sheet.meta; void m; }); await click(p, 'A2'); await cmd(p, 'filterByCell', 'value'); };

test('typing down a selected column moves on', async ({ page: p }) => {
  await open(p); const h = await header(p, 'B'); await p.mouse.click(h.x, h.y); await type(p, '1'); await type(p, '2'); await type(p, '3'); expect(await col(p, 'B', 3)).toEqual([1, 2, 3]);
});
test('sorting one column asks to keep rows together', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [['Name', 'Age'], ['Zoe', 30], ['Al', 40], ['Moe', 20]]); const h = await header(p, 'B'); await p.mouse.click(h.x, h.y); await cmd(p, 'sort', false); await expect(p.getByRole('dialog', { name: 'Sort' })).toBeVisible(); await key(p, 'Enter');
  expect(await col(p, 'A', 4)).toEqual(['Name', 'Moe', 'Zoe', 'Al']); expect(await col(p, 'B', 4)).toEqual(['Age', 20, 30, 40]);
});
test('insert copied and cut rows and cells', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [['a', 1], ['b', 2], ['c', 3], ['d', 4]]); let h = await row(p, 1); await p.mouse.click(h.x, h.y); await key(p, 'Control+c'); h = await row(p, 3); await p.mouse.click(h.x, h.y); await key(p, 'Control+Shift+Equal'); expect(await col(p, 'A', 5)).toEqual(['a', 'b', 'a', 'c', 'd']);
  await p.mouse.click(h.x, h.y); await key(p, 'Control+x'); h = await row(p, 1); await p.mouse.click(h.x, h.y); await key(p, 'Control+Shift+Equal'); expect(await col(p, 'A', 6)).toEqual(['a', 'a', 'b', 'c', 'd', null]);
  await select(p, 'B4'); await key(p, 'Control+c'); await click(p, 'B1'); await key(p, 'Control+Shift+Equal'); await expect(p.getByRole('dialog', { name: 'Insert copied cells' })).toBeVisible(); await key(p, 'Enter'); expect(await col(p, 'B', 6)).toEqual([3, 1, 1, 2, 3, 4]); expect(await get(p, 'A6')).toBeNull();
});
test('editing cancels a pending cut, and a cut pastes once', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [['x'], ['y']]); await click(p, 'A1'); await key(p, 'Control+x'); await click(p, 'C1'); await type(p, 'z'); expect(await ev(p, 'c.clip')).toBeNull(); expect(await get(p, 'A1')).toBe('x');
  await click(p, 'A2'); await key(p, 'Control+x'); await click(p, 'D1'); await key(p, 'Control+v'); await click(p, 'D3'); await key(p, 'Control+v'); expect([await get(p, 'D1'), await get(p, 'D3'), await get(p, 'A2')]).toEqual(['y', null, null]);
});
test('F4 repeats on the new selection, and only the last action', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [[1], [2], [3], [4], [5]]); await click(p, 'A1'); await key(p, 'Delete'); await click(p, 'A3'); await key(p, 'F4'); expect(await col(p, 'A', 5)).toEqual([null, 2, null, 4, 5]);
  const h = await row(p, 2); await p.mouse.click(h.x, h.y); await key(p, 'Control+-'); const k = await row(p, 3); await p.mouse.click(k.x, k.y); await key(p, 'Control+y'); expect(await col(p, 'A', 4)).toEqual([null, null, 5, null]);
  await click(p, 'C1'); await type(p, 'hi'); await click(p, 'C4'); await key(p, 'Control+y'); expect([await get(p, 'C4'), await get(p, 'A3')]).toEqual(['hi', 5]);
});
test('replace stays inside the selection and works on formulas', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [['x1'], ['x1'], ['x1'], ['=LEN(A1)']]); await select(p, 'A1:A2'); await key(p, 'Control+h'); await p.getByPlaceholder('Find', { exact: true }).fill('x1'); await p.getByPlaceholder('Replace with').fill('y'); await p.getByRole('button', { name: 'Replace all' }).click(); expect(await col(p, 'A', 3)).toEqual(['y', 'y', 'x1']);
  await click(p, 'E9'); await p.getByPlaceholder('Find', { exact: true }).fill('LEN'); await p.getByPlaceholder('Replace with').fill('UPPER'); await p.getByRole('button', { name: 'Replace all' }).click(); expect(await formula(p, 'A4')).toBe('=UPPER(A1)');
});
test('freezing far down is refused, frozen rows never fill the window', async ({ page: p }) => {
  await open(p); await click(p, 'A1'); await cmd(p, 'goTo'); await key(p, 'Escape'); await select(p, 'A500'); await ev(p, 'c.reveal({r:499,c:0})'); await cmd(p, 'freeze', 'panes'); expect(await ev(p, 's.sheet.meta.freeze.r')).toBe(0); await expect(p.locator('.xts-toast')).toContainText("don't fit"); await p.getByRole('button', { name: 'Freeze top row' }).click(); expect(await ev(p, 's.sheet.meta.freeze.r')).toBe(1);
  await ev(p, "s.workbook.setMeta(s.sheet,'freeze',{r:400,c:0})"); await p.waitForTimeout(50); await p.mouse.move(400, 400); await p.mouse.wheel(0, 3000); await p.waitForTimeout(80); expect(await ev(p, 'c.view.rowAt(c.view.y0+5)')).toBeGreaterThan(50);
});
test('format painter covers the whole drag', async ({ page: p }) => {
  await open(p); await set(p, 'A1', 'x'); await click(p, 'A1'); await key(p, 'Control+b'); await cmd(p, 'painter'); await drag(p, 'C2', 'D4'); expect(await ev(p, "['C2','D3','D4'].map((a,i)=>!!s.sheet.style([1,2,3][i],[2,3,3][i]).bold)")).toEqual([true, true, true]); await click(p, 'F1'); expect(await ev(p, '!!s.sheet.style(0,5).bold')).toBe(false);
});
test('AutoComplete keeps up with typing and the existing spelling', async ({ page: p }) => {
  await open(p); await set(p, 'A1', 'Apple'); await click(p, 'A2'); for (const [ch, want] of [['a', 'apple'], ['p', 'apple'], ['p', 'apple']]) { await p.keyboard.type(ch); expect(await ev(p, 'c.edit.text')).toBe(want); } await key(p, 'Backspace'); expect(await ev(p, 'c.edit.text')).toBe('app'); await p.keyboard.type('l'); await key(p, 'Enter'); expect(await get(p, 'A2')).toBe('Apple');
  await type(p, 'apex'); expect(await get(p, 'A3')).toBe('apex');
});
test('Enter pastes and ends copy mode', async ({ page: p }) => {
  await open(p); await set(p, 'A1', 7); await click(p, 'A1'); await key(p, 'Control+c'); await click(p, 'C1'); await key(p, 'Enter'); expect(await get(p, 'C1')).toBe(7); expect(await ev(p, 'c.clip')).toBeNull(); await key(p, 'Enter'); expect(await sel(p)).toBe('C2');
});
test('clicking replaces a selected reference', async ({ page: p }) => {
  await open(p); await click(p, 'D1'); await p.keyboard.type('=A1+B1'); await key(p, 'F2', 'Home', 'ArrowRight', 'Shift+ArrowRight', 'Shift+ArrowRight'); await click(p, 'C3'); expect(await ev(p, 'c.edit.text')).toBe('=C3+B1'); await key(p, 'Enter'); expect(await formula(p, 'D1')).toBe('=C3+B1');
  await click(p, 'D2'); await p.keyboard.type('=A1'); await click(p, 'B2'); await key(p, 'Enter'); expect(await formula(p, 'D2')).toBe('=B2');
});
test('typed numbers and dates widen a column that has no set width', async ({ page: p }) => {
  await open(p); await ev(p, "s.workbook.setMeta(s.sheet,'defaultColWidth',40)"); await click(p, 'B1'); await type(p, '12/31/2024'); expect(await ev(p, 's.sheet.colGeom.size(1)')).toBeGreaterThan(60); await key(p, 'Control+z'); expect([await get(p, 'B1'), await ev(p, 's.sheet.colInfo.get(1)?.size ?? null')]).toEqual([null, null]);
  await cmd(p, 'setSize', { axis: 'col', size: 30 }); await type(p, '12/31/2024'); expect(await ev(p, 's.sheet.colGeom.size(1)')).toBe(30);
});
test('Ctrl+Plus and Ctrl+Minus add and remove table rows', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [['A', 'B', null, 'out'], [1, 2, null, 'p'], [3, 4, null, 'q']]); await cmd(p, 'createTable', { range: { r1: 0, c1: 0, r2: 2, c2: 1 }, header: true }); await click(p, 'B3'); await key(p, 'Control+Shift+Equal'); expect(await col(p, 'A', 4)).toEqual(['A', 1, null, 3]); expect(await get(p, 'D3')).toBe('q'); await click(p, 'A2'); await key(p, 'Control+-'); expect(await col(p, 'A', 3)).toEqual(['A', null, 3]);
});
test('drag to fill: Ctrl swaps copy and series, right button asks', async ({ page: p }) => {
  await open(p); await set(p, 'A1', 5); await click(p, 'B1'); await type(p, '1/1/2024'); const pull = async (a: string, b: string, button: 'left' | 'right' = 'left') => { await click(p, a); const x = await at(p, a, 1, 1), y = await at(p, b); await p.mouse.move(x.x - 1, x.y - 1); await p.mouse.down({ button }); await p.mouse.move(y.x, y.y, { steps: 5 }); await p.mouse.up({ button }); };
  await p.keyboard.down('Control'); await p.keyboard.up('Control'); for (const [a, b] of [['A1', 'A3'], ['B1', 'B3']]) { await click(p, a); const x = await at(p, a, 1, 1), y = await at(p, b); await p.mouse.move(x.x - 1, x.y - 1); await p.mouse.down(); await p.mouse.move(y.x, y.y, { steps: 4 }); await p.keyboard.down('Control'); await p.mouse.move(y.x, y.y + 1); await p.mouse.up(); await p.keyboard.up('Control'); }
  expect(await col(p, 'A', 3)).toEqual([5, 6, 7]); expect(await text(p, 'B3')).toBe('1/1/2024'); await key(p, 'Escape'); await click(p, 'C1'); await type(p, '1/31/2024'); await pull('C1', 'C3', 'right'); await p.getByRole('menuitem', { name: 'Fill months' }).click(); expect([await text(p, 'C2'), await text(p, 'C3')]).toEqual(['2/29/2024', '3/31/2024']);
});
test('right-drag a border to copy values; Shift-drag inserts', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [['a'], ['b'], ['c'], ['=A1&"!"']]); const edge = async (a: string, b: string, button: 'left' | 'right', shift = false, dy = 0.5) => { await click(p, a); const x = await at(p, a, 0.3, 0), y = await at(p, b, 0.3, dy); await p.mouse.move(x.x, x.y); await p.mouse.down({ button }); if (shift) await p.keyboard.down('Shift'); await p.mouse.move(y.x, y.y, { steps: 5 }); await p.mouse.up({ button }); if (shift) await p.keyboard.up('Shift'); };
  await edge('A4', 'C4', 'right'); await p.getByRole('menuitem', { name: 'Copy here as values only' }).click(); expect([await get(p, 'C4'), await formula(p, 'C4')]).toEqual(['a!', null]);
  await edge('A3', 'A1', 'left', true, 0.1); expect(await col(p, 'A', 4)).toEqual(['c', 'a', 'b', 'a!']); expect(await formula(p, 'A4')).toBe('=A2&"!"');
});
test('F8 extends with clicks and Home', async ({ page: p }) => {
  await open(p); await click(p, 'C2'); await key(p, 'F8'); await click(p, 'D5'); expect(await rng(p)).toEqual([1, 2, 4, 3]); await key(p, 'Home'); expect((await rng(p))[1]).toBe(0); await key(p, 'Escape'); await click(p, 'A1'); expect(await rng(p)).toEqual([0, 0, 0, 0]);
});
test('small things: merged cells in the way, copy above, SUBTOTAL, totals row, several areas', async ({ page: p }) => {
  await open(p); await select(p, 'A3:C3'); await cmd(p, 'merge', 'all'); await click(p, 'C1'); await key(p, 'ArrowDown', 'ArrowDown', 'ArrowDown'); expect(await sel(p)).toBe('C4');
  await click(p, 'E1'); await type(p, '3/4/2024'); await key(p, "Control+'", 'Enter'); expect(await text(p, 'E2')).toBe('3/4/2024');
  await set(p, 'G1', 9); await click(p, 'G1'); await key(p, 'Control+c'); await select(p, 'G3'); await ev(p, 'c.selectRange({r1:4,c1:6,r2:5,c2:6},undefined,true)'); await key(p, 'Control+v'); expect(await col(p, 'G', 6)).toEqual([9, null, 9, null, 9, 9]);
});
test('AutoSum under a filtered list and functions in the totals row', async ({ page: p }) => {
  await open(p); await filter(p); await click(p, 'B6'); await key(p, 'Alt+='); expect(await ev(p, 'c.edit.text')).toBe('=SUBTOTAL(9,B2:B5)'); await key(p, 'Escape');
  await set(p, 'E1', [['A', 'B'], [1, 2], [3, 4]]); await cmd(p, 'createTable', { range: { r1: 0, c1: 4, r2: 2, c2: 5 }, header: true }); await cmd(p, 'clearFilters'); await cmd(p, 'totalsRow'); await click(p, 'E4'); await key(p, 'Alt+ArrowDown'); await p.getByRole('menuitem', { name: 'Average' }).or(p.getByRole('menuitemcheckbox', { name: 'Average' })).first().click(); expect(await get(p, 'E4')).toBe(2);
});
test('deleting rows in a filtered list keeps the hidden ones', async ({ page: p }) => {
  await open(p); await filter(p); await ev(p, 'c.selectRange({r1:1,r2:4,c1:0,c2:16383})'); await key(p, 'Control+-'); await cmd(p, 'clearFilters'); expect(await col(p, 'A', 5)).toEqual(['Name', 'b', 'c', 'd', null]);
});
test('quick analysis, recommended charts and filter by cell', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [['Month', 'Sales'], ['Jan', 10], ['Feb', 30], ['Mar', 60]]); await click(p, 'B2'); await key(p, 'Control+q'); await p.getByRole('menuitem', { name: 'Totals' }).hover(); await p.getByRole('menuitem', { name: 'Running total' }).click(); expect(await col(p, 'C', 4)).toEqual(['Running total', 10, 40, 100]);
  await key(p, 'Control+z'); await click(p, 'B2'); await cmd(p, 'recommendedCharts'); const d = p.getByRole('dialog', { name: 'Recommended charts' }); expect(await d.getByRole('option').count()).toBeGreaterThan(4); await d.getByRole('option').nth(1).click(); await d.getByRole('button', { name: 'Insert' }).click(); await expect(p.locator('.xts-drawing')).toHaveCount(1); await key(p, 'Delete');
  await click(p, 'A3'); await cmd(p, 'filterByCell', 'value'); expect(await ev(p, '[1,2,3].map((r)=>s.sheet.isRowHidden(r))')).toEqual([true, false, true]);
});
test('IMAGE draws its picture, and asks before loading one from another site', async ({ page: p }) => {
  const svg = `data:image/svg+xml,${encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" width="40" height="40"><rect width="40" height="40" fill="#ff0000"/></svg>')}`, asked: string[] = [];
  await p.route('https://pictures.example/**', (r) => { asked.push(r.request().url()); return r.fulfill({ contentType: 'image/svg+xml', body: decodeURIComponent(svg.split(',')[1]) }); });
  await open(p); const px = (a: string) => p.evaluate((a) => { const c = (window as any).sheet.controller, v = c.view, cv = v.base ?? document.querySelector('canvas'), q = { A1: [0, 0], B1: [0, 1], C1: [0, 2] }[a]!, k = cv.width / cv.clientWidth; return [...cv.getContext('2d').getImageData((v.colX(q[1]) + v.colW(q[1]) / 2) * k, (v.rowY(q[0]) + v.rowH(q[0]) / 2) * k, 1, 1).data].slice(0, 3); }, a);
  await set(p, 'A1', [[`=IMAGE("${svg}")`, '=IMAGE("https://pictures.example/a.svg?"&A5)']]); await expect.poll(() => px('A1')).toEqual([255, 0, 0]); await p.waitForTimeout(150); expect(asked).toEqual([]);
  await click(p, 'B1'); await expect.poll(() => asked.length).toBe(1);
  await click(p, 'C1'); await p.keyboard.type('=IMAGE("https://pictures.example/b.svg",,1)'); await key(p, 'Enter'); await expect.poll(() => asked.length).toBe(2); await p.waitForTimeout(200); if (process.env.SHOT) await p.screenshot({ path: process.env.SHOT, clip: { x: 0, y: 160, width: 500, height: 200 } });
});
test('slicers filter tables and PivotTables; calculated fields', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [['Region', 'Item', 'Sales', 'Cost'], ['North', 'Pen', 100, 60], ['South', 'Cup', 200, 90], ['North', 'Cup', 300, 200], ['South', 'Pen', 400, 100]]); await p.evaluate(() => { const s = (window as any).sheet; s.select('A1:D5'); s.exec('insertTable'); }); await key(p, 'Enter');
  await click(p, 'B3'); await cmd(p, 'insertSlicer'); const d = p.getByRole('dialog'); await d.getByRole('checkbox', { name: 'Region' }).click(); await d.getByRole('button', { name: 'Insert' }).click(); const it = (t: string) => p.locator('.xts-slicer-item', { hasText: t }), hid = () => ev(p, '[1,2,3,4].map((r)=>s.sheet.isRowHidden(r))');
  await it('South').click(); expect(await hid()).toEqual([true, false, true, false]); await it('North').click({ modifiers: ['Control'] }); expect(await hid()).toEqual([false, false, false, false]); await it('North').click(); await p.getByRole('button', { name: 'Clear filter on Region' }).click(); expect(await hid()).toEqual([false, false, false, false]);
  await click(p, 'A1'); await cmd(p, 'insertPivot'); await key(p, 'Enter'); const side = p.locator('.xts-side'); await side.getByRole('checkbox', { name: 'Region' }).click(); await side.getByRole('button', { name: 'Calculated field' }).click();
  await d.getByRole('textbox', { name: 'Name' }).fill('Margin'); await d.getByRole('textbox', { name: 'Formula' }).fill('=(Sales-Price)/Sales'); await d.getByRole('button', { name: 'OK' }).click(); await expect(d.getByText('There is no field called “Price”.')).toBeVisible(); await d.getByRole('textbox', { name: 'Formula' }).fill('=(Sales-Cost)/Sales'); await d.getByRole('button', { name: 'OK' }).click(); expect(await col(p, 'B', 6)).toEqual([null, null, 'Sum of Margin', 0.35, 410 / 600, 0.55]);
  await side.getByRole('button', { name: 'Slicer' }).click(); await d.getByRole('checkbox', { name: 'Item' }).click(); await d.getByRole('button', { name: 'Insert' }).click(); await it('Pen').click(); expect(await get(p, 'B6')).toBe(0.68); await key(p, 'Control+z'); expect(await get(p, 'B6')).toBe(0.55);
});
