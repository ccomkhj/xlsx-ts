import { at, click, drag, expect, formula, get, open, rng, sel, select, set, test, text, type } from './helpers';

test('typing, moving and formulas', async ({ page: p }) => {
  await open(p); await click(p, 'A1'); await type(p, '10'); await type(p, '20'); await type(p, '=A1+A2'); expect(await get(p, 'A3')).toBe(30); expect(await sel(p)).toBe('A4');
  await type(p, 'a', 'Tab'); await type(p, 'b', 'Tab'); await type(p, 'c'); expect(await sel(p)).toBe('A5'); // Enter returns to the start column
  await click(p, 'A1'); await type(p, '15'); expect(await get(p, 'A3')).toBe(35);
  await p.keyboard.press('Control+z'); expect(await get(p, 'A3')).toBe(30); await p.keyboard.press('Control+y'); expect(await get(p, 'A3')).toBe(35);
});
test('implied formats', async ({ page: p }) => {
  await open(p); await click(p, 'B2'); for (const t of ['50%', '$1,234.50', '3/14/2026', '1:30 PM', "'007", 'true']) await type(p, t);
  expect(await get(p, 'B2')).toBe(0.5); expect(await text(p, 'B3')).toBe('$1,234.50'); expect(await text(p, 'B4')).toBe('3/14/2026'); expect(await text(p, 'B5')).toBe('1:30 PM'); expect(await get(p, 'B6')).toBe('007'); expect(await get(p, 'B7')).toBe(true);
});
test('point mode with keyboard and mouse', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [[1, 2], [3, 4], [5, 6]]); await click(p, 'D1'); await p.keyboard.type('=SUM('); await drag(p, 'A1', 'B3'); await type(p, ')'); expect(await formula(p, 'D1')).toBe('=SUM(A1:B3)'); expect(await get(p, 'D1')).toBe(21);
  await p.keyboard.type('='); await p.keyboard.press('ArrowLeft'); await p.keyboard.press('ArrowLeft'); await p.keyboard.type('*'); await p.keyboard.press('ArrowUp'); await p.keyboard.press('F4'); await p.keyboard.press('Enter'); expect(await formula(p, 'D2')).toBe('=B2*$D$1'); expect(await get(p, 'D2')).toBe(84);
});
test('editing in place, F2, escape and Alt+Enter', async ({ page: p }) => {
  await open(p); await click(p, 'A1'); await type(p, 'hello'); await click(p, 'A1'); await p.keyboard.press('F2'); await p.keyboard.type(' world'); await p.keyboard.press('Enter'); expect(await get(p, 'A1')).toBe('hello world');
  await click(p, 'A1'); await p.keyboard.type('x'); await p.keyboard.press('Escape'); expect(await get(p, 'A1')).toBe('hello world');
  await click(p, 'A1', { clickCount: 2 }); await p.keyboard.press('End'); await p.keyboard.press('Alt+Enter'); await p.keyboard.type('two'); await p.keyboard.press('Enter'); expect(await get(p, 'A1')).toBe('hello world\ntwo');
});
test('copy, cut and paste adjust references', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [[1, '=A1*2'], [2, null], [3, null]]); await select(p, 'B1'); await p.keyboard.press('Control+c'); await select(p, 'B2:B3'); await p.keyboard.press('Control+v'); expect(await formula(p, 'B3')).toBe('=A3*2'); expect(await get(p, 'B3')).toBe(6);
  await select(p, 'A1'); await p.keyboard.press('Control+x'); await select(p, 'D5'); await p.keyboard.press('Control+v'); expect(await formula(p, 'B1')).toBe('=D5*2'); expect(await get(p, 'A1')).toBeNull(); expect(await get(p, 'B1')).toBe(2);
  await p.keyboard.press('Control+z'); expect(await get(p, 'A1')).toBe(1); expect(await formula(p, 'B1')).toBe('=A1*2');
});
test('paste text from another application', async ({ page: p }) => {
  await open(p); await select(p, 'B2'); await p.evaluate(() => navigator.clipboard.writeText('Name\tQty\nChair\t4\n"Two\nlines"\t5')); await p.keyboard.press('Control+v'); await expect.poll(() => get(p, 'C3')).toBe(4); expect(await get(p, 'B4')).toBe('Two\nlines'); expect(await rng(p)).toEqual([1, 1, 3, 2]);
});
test('paste an HTML table with formats', async ({ page: p }) => {
  await open(p); await select(p, 'A1'); await p.evaluate(() => navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob(['<table><tr><td style="font-weight:700;background:#ffff00">Total</td><td>12.5</td></tr></table>'], { type: 'text/html' }), 'text/plain': new Blob(['Total\t12.5'], { type: 'text/plain' }) })])); await p.keyboard.press('Control+v'); await expect.poll(() => get(p, 'B1')).toBe(12.5);
  expect(await p.evaluate(() => { const s = (window as any).sheet.sheet.style(0, 0); return [s.bold, s.bg]; })).toEqual([true, '#ffff00']);
});
test('the system clipboard gets text other programs can read', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [['a', 1], ['b', 2]]); await select(p, 'A1:B2'); await p.keyboard.press('Control+c'); expect((await p.evaluate(() => navigator.clipboard.readText())).replace(/\r/g, '').trim()).toBe('a\t1\nb\t2');
});
test('fill handle continues series, double-click fills down', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [['Jan', 1], [null, 3]]); await select(p, 'A1'); await drag(p, 'A1', 'A6', [1, 1]); expect(await get(p, 'A6')).toBe('Jun');
  await select(p, 'B1:B2'); await drag(p, 'B2', 'B6', [1, 1]); expect(await get(p, 'B6')).toBe(11);
  await set(p, 'C1', '=B1*10'); await select(p, 'C1'); const q = await at(p, 'C1', 1, 1); await p.mouse.dblclick(q.x, q.y); expect(await get(p, 'C6')).toBe(110);
});
test('move a range by its border', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [[1], [2]]); await set(p, 'C1', '=A1'); await select(p, 'A1:A2'); await drag(p, 'A1', 'E4', [0.4, 0]); expect(await get(p, 'E4')).toBe(1); expect(await formula(p, 'C1')).toBe('=E4');
});
test('selection with shift, ctrl and headers', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [[1, 2, 3], [4, 5, 6], [7, 8, 9]]); await click(p, 'A1'); await p.keyboard.press('Control+Shift+ArrowRight'); await p.keyboard.press('Control+Shift+ArrowDown'); expect(await rng(p)).toEqual([0, 0, 2, 2]); await expect(p.locator('.xts-status')).toContainText('45');
  await click(p, 'E1'); await p.keyboard.down('Control'); await click(p, 'E3'); await p.keyboard.up('Control'); expect(await p.evaluate(() => (window as any).sheet.controller.sel.ranges.length)).toBe(2);
  const h = await at(p, 'B1'); await p.mouse.click(h.x, h.y - 21); expect((await rng(p)).slice(0, 2)).toEqual([0, 1]); expect((await rng(p))[2]).toBeGreaterThan(1e6);
});
test('insert and delete rows from the context menu', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [[1], [2], [3], ['=SUM(A1:A3)']]); const h = await at(p, 'A2'); await p.mouse.click(14, h.y, { button: 'right' }); await p.getByRole('menuitem', { name: /^Insert/ }).first().click(); expect(await formula(p, 'A5')).toBe('=SUM(A1:A4)');
  await p.keyboard.press('Control+-'); expect(await formula(p, 'A4')).toBe('=SUM(A1:A3)'); expect(await get(p, 'A4')).toBe(6);
});
test('formula autocomplete and argument hints', async ({ page: p }) => {
  await open(p); await click(p, 'A1'); await p.keyboard.type('=xlo'); await expect(p.locator('.xts-assist')).toContainText('XLOOKUP'); await p.keyboard.press('Tab'); await expect(p.locator('.xts-assist')).toContainText('lookup_value'); await p.keyboard.press('Escape'); await p.keyboard.press('Escape'); expect(await get(p, 'A1')).toBeNull();
});
test('a broken formula explains what is wrong', async ({ page: p }) => {
  await open(p); await click(p, 'A1'); await type(p, '=1+*2'); await expect(p.getByRole('dialog')).toContainText('problem with this formula'); await p.getByRole('button', { name: 'Fix formula' }).click(); await p.keyboard.press('Control+a'); await type(p, '=1+2'); expect(await get(p, 'A1')).toBe(3);
});
test('dynamic arrays spill and report blocked cells', async ({ page: p }) => {
  await open(p); await click(p, 'A1'); await type(p, '=SEQUENCE(3,2)'); expect(await get(p, 'B3')).toBe(6); await click(p, 'B2'); await type(p, 'x'); expect(await text(p, 'A1')).toBe('#SPILL!'); await p.keyboard.press('Control+z'); expect(await get(p, 'B3')).toBe(6);
});
test('number format, bold and fill shortcuts', async ({ page: p }) => {
  await open(p); await set(p, 'A1', 1234.5); await select(p, 'A1'); await p.keyboard.press('Control+Shift+Digit4'); expect(await text(p, 'A1')).toContain('$1,234.50'); await p.keyboard.press('Control+b'); expect(await p.evaluate(() => (window as any).sheet.sheet.style(0, 0).bold)).toBe(true);
});
test('sheets can be added, renamed and switched', async ({ page: p }) => {
  await open(p); await p.getByRole('button', { name: /New sheet|Add sheet/i }).first().click(); await expect(p.locator('.xts-sheet')).toHaveCount(2); await p.locator('.xts-sheet').nth(1).dblclick(); await p.keyboard.press('Control+a'); await p.keyboard.type('Plan'); await p.keyboard.press('Enter'); await expect(p.locator('.xts-sheet').nth(1)).toHaveText('Plan'); await p.keyboard.type('5'); await p.keyboard.press('Enter'); await p.keyboard.press('Control+PageUp'); await p.keyboard.type('=Plan!A1*2'); await p.keyboard.press('Enter'); expect(await get(p, 'A1')).toBe(10);
});
test('filter from the header button', async ({ page: p }) => {
  await open(p, ''); await p.click('.xts-sheet:has-text("Sales")'); await click(p, 'B5'); const q = await at(p, 'B1', 1, 0.5); await p.mouse.click(q.x - 9, q.y); await expect(p.locator('.xts-pop')).toBeVisible(); await p.getByLabel('(Select all)').click(); await p.locator('.xts-pop .xts-check', { hasText: 'North' }).click(); await p.getByRole('button', { name: 'Apply' }).click(); await expect(p.locator('.xts-status')).toContainText(/of 400/);
});
test('undo survives sheet deletion', async ({ page: p }) => {
  await open(p, ''); const n = await p.locator('.xts-sheet').count(); await p.locator('.xts-sheet', { hasText: 'Sales' }).click({ button: 'right' }); await p.getByRole('menuitem', { name: /^Delete/ }).click(); const d = p.getByRole('dialog'); if (await d.count()) await d.getByRole('button', { name: 'Delete' }).click(); await expect(p.locator('.xts-sheet')).toHaveCount(n - 1); await p.keyboard.press('Control+z'); await expect(p.locator('.xts-sheet')).toHaveCount(n);
});
