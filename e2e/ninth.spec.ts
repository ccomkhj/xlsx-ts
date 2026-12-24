import { expect, get, open, select, test } from './helpers';

const S = (p: any, fn: string, a?: any) => p.evaluate(([f, x]: any) => new Function('s', 'c', 'x', 'return ' + f)((window as any).sheet, (window as any).sheet.controller, x), [fn, a]);
const onTop = (l: any) => l.evaluate((el: Element) => { const r = el.getBoundingClientRect(), e = document.elementFromPoint(r.left + r.width / 2, r.top + 12); return !!e && el.contains(e); });

test('subtotals from the dialog include the first row, replace old ones and can be removed', async ({ page: p }) => {
  await open(p); await S(p, "s.sheet.setValues('A1', [['Reg', 'Amt'], ['E', 100], ['N', 1], ['N', 2]])"); const col = () => S(p, '[...Array(8)].map((_, i) => s.sheet.text("A" + (i + 1)) + s.sheet.text("B" + (i + 1)))');
  const run = async (b: string, fn?: string) => { await select(p, 'A1'); await S(p, "s.exec('subtotal')"); const d = p.getByRole('dialog', { name: 'Subtotal' }); if (fn) await d.getByLabel('Function').selectOption({ label: fn }); await d.getByRole('button', { name: b, exact: true }).click(); };
  await run('OK'); expect(await col()).toEqual(['RegAmt', 'E100', 'E Total100', 'N1', 'N2', 'N Total3', 'Grand Total103', '']); await run('OK', 'Max'); expect(await col()).toEqual(['RegAmt', 'E100', 'E Max100', 'N1', 'N2', 'N Max2', 'Grand Max100', '']); await run('Remove all'); expect(await col()).toEqual(['RegAmt', 'E100', 'N1', 'N2', '', '', '', '']);
});
test('menus and dialogs work inside a modal with a transform; Escape first ends what is open in the sheet', async ({ page: p }) => {
  await open(p, 'dialog'); const g = (await p.locator('.xts-grid').boundingBox())!, isOpen = () => p.evaluate(() => (document.querySelector('dialog') as HTMLDialogElement).open);
  await p.mouse.click(g.x + 90, g.y + 60); await p.keyboard.type('hello'); await p.keyboard.press('Escape'); expect(await isOpen()).toBe(true);
  await p.mouse.click(g.x + 90, g.y + 60, { button: 'right' }); const m = p.getByRole('menu').first(); await expect(m).toBeVisible(); expect(await onTop(m)).toBe(true); const b = (await m.boundingBox())!; expect(Math.abs(b.x - (g.x + 90))).toBeLessThan(3); await p.keyboard.press('Escape'); await expect(m).toHaveCount(0); expect(await isOpen()).toBe(true);
  await p.keyboard.press('Control+1'); const d = p.getByRole('dialog', { name: 'Format cells' }); await expect(d).toBeVisible(); expect(await onTop(d)).toBe(true); await d.getByRole('button', { name: 'Cancel' }).click(); await expect(d).toHaveCount(0); await p.mouse.click(g.x + 90, g.y + 60); await p.keyboard.press('Escape'); expect(await isOpen()).toBe(false);
});
test('menus are drawn above a fullscreen element', async ({ page: p }) => {
  await open(p, 'lab'); await p.evaluate(() => document.querySelector('.xts-app')!.parentElement!.requestFullscreen()); await p.waitForFunction(() => !!document.fullscreenElement); await p.waitForTimeout(200);
  const g = (await p.locator('.xts-grid').first().boundingBox())!; await p.mouse.click(g.x + 90, g.y + 60, { button: 'right' }); const m = p.getByRole('menu').first(); await expect(m).toBeVisible(); expect(await onTop(m)).toBe(true); await p.keyboard.press('Escape'); await p.evaluate(() => document.exitFullscreen()); await p.waitForFunction(() => !document.fullscreenElement);
  await p.waitForTimeout(200); await p.mouse.click(300, 400, { button: 'right' }); await expect(p.getByRole('menu').first()).toBeVisible();
});
test('goal seek on a curve leaves no errors behind', async ({ page: p }) => {
  await open(p); await S(p, "s.set('B1', 1)"); await S(p, "s.set('B2', '=B1^3-B1')"); await select(p, 'B2'); await S(p, "c.openDialog('goalSeek')"); await p.getByLabel('To value').fill('100'); await p.getByLabel('By changing cell').fill('B1'); await p.getByRole('button', { name: 'Solve' }).click(); await expect(p.getByRole('dialog')).toContainText('Found a solution'); expect(await get(p, 'B2')).toBeCloseTo(100, 3);
});
test('a linked picture opens its place on a click, not after a drag', async ({ page: p }) => {
  await open(p); await S(p, "s.workbook.setMeta(s.sheet, 'drawings', [{ id: 'a', kind: 'shape', shape: 'rect', fill: '#ff0000', rot: 20, link: '#Sheet1!D9', anchor: { r: 3, c: 5, dx: 0, dy: 0, w: 160, h: 80 } }])"); const d = p.locator('.xts-drawing'), b = (await d.boundingBox())!, at = () => S(p, 'c.nameBox');
  await p.mouse.move(b.x + 50, b.y + 40); await p.mouse.down(); await p.mouse.move(b.x + 90, b.y + 60, { steps: 4 }); await p.mouse.up(); expect(await at()).not.toBe('D9'); await d.click(); await expect.poll(at).toBe('D9');
});
test('a combo chart can stack its columns, a trendline takes an order', async ({ page: p }) => {
  await open(p); await S(p, "s.sheet.setValues('A1', [['M', 'A', 'B', 'C'], ['x', 1, 2, 3], ['y', 4, 5, 6], ['z', 2, 3, 9]])"); await select(p, 'A1:D4'); await S(p, "s.exec('insertChart', 'combo')"); const id = await S(p, 's.sheet.meta.drawings[0].id'); await S(p, "s.exec('editChart', x)", id);
  await p.getByLabel('Combo columns').selectOption('stacked'); expect(await S(p, 's.sheet.meta.drawings[0].chart.stack')).toBe('stacked'); await p.locator('.xts-det summary').first().click(); await p.getByLabel('Trendline', { exact: true }).first().selectOption('polynomial'); await p.getByLabel('Trendline size').fill('3'); await p.keyboard.press('Enter'); expect(await S(p, 's.sheet.meta.drawings[0].chart.series[0].trendN')).toBe(3);
});
