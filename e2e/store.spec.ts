import { click, expect, get, open, set, test } from './helpers';

const other = (p: any, a: string) => p.evaluate((x: string) => (window as any).sheet1.get(x), a), stored = (p: any, a: string) => p.evaluate((x: string) => { const m = /([A-Z])(\d+)/.exec(x)!; return (window as any).mem.cells.get(`1:${+m[2] - 1}:${m[1].charCodeAt(0) - 65}`)?.value; }, a);
const start = async (p: any) => { await open(p, 'store'); await p.waitForFunction(() => (window as any).sheet1?.controller?.view); await expect.poll(() => p.evaluate(() => (window as any).mem.cells.size)).toBe(6); };

test('what is typed is saved cell by cell and shows up in the other view, and undo is saved too', async ({ page: p }) => {
  await start(p); await click(p, 'B2'); await p.keyboard.type('5'); await p.keyboard.press('Enter'); await expect(p.locator('.xts-saved')).toHaveText(/^Saved/); await expect.poll(() => other(p, 'B3')).toBe(5); expect(await stored(p, 'B2')).toBe(5); expect(await stored(p, 'B3')).toBe(5);
  await p.keyboard.press('Control+z'); await expect.poll(() => other(p, 'B3')).toBe(2); expect(await stored(p, 'B3')).toBe(2); await p.keyboard.press('Control+s'); await expect(p.locator('.xts-toast')).toHaveText('Saved.');
});
test('a change that arrives while typing leaves the editor alone', async ({ page: p }) => {
  await start(p); await click(p, 'A2'); await p.keyboard.type('Stand'); await p.evaluate(() => (window as any).sheet1.set('B2', 9)); await expect.poll(() => get(p, 'B3')).toBe(9); await p.keyboard.type('ing desk'); await p.keyboard.press('Enter'); expect(await get(p, 'A2')).toBe('Standing desk'); await expect.poll(() => other(p, 'A2')).toBe('Standing desk'); expect(await get(p, 'B2')).toBe(9);
});
test('without a connection editing goes on and is saved later; a refusal is explained and can be tried again', async ({ page: p }) => {
  await start(p); await p.evaluate(() => { (window as any).fail = { text: 'down' }; }); await set(p, 'B2', 7); await expect(p.locator('.xts-saved')).toContainText('trying again'); expect(await stored(p, 'B2')).toBe(2); await p.evaluate(() => { (window as any).fail = null; }); await expect.poll(() => stored(p, 'B2')).toBe(7); await expect(p.locator('.xts-saved')).toHaveText(/^Saved/);
  await p.evaluate(() => { (window as any).fail = { text: 'Your role is viewer.', refused: true }; }); await set(p, 'B2', 8); await expect(p.locator('.xts-toast').filter({ hasText: 'Your role is viewer.' })).toBeVisible(); await p.evaluate(() => { (window as any).fail = null; }); await p.getByRole('button', { name: 'Try again' }).click(); await expect.poll(() => stored(p, 'B2')).toBe(8);
});
test('new props keep the session, and the cells take the roomy layout without saving it', async ({ page: p }) => {
  await start(p); await p.evaluate(() => { (window as any).w = (window as any).sheet.workbook; (window as any).setProps({ accent: '#aa3300' }); }); await p.waitForTimeout(200); expect(await p.evaluate(() => (window as any).w === (window as any).sheet.workbook)).toBe(true);
  expect(await p.evaluate(() => { const s = (window as any).sheet1.sheet; return s.rowGeom.size(1); })).toBeGreaterThanOrEqual(30); await p.evaluate(() => (window as any).sheet1.workbook.transact('x', () => (window as any).sheet1.workbook.addSheet('Two'))); await expect.poll(() => p.evaluate(() => (window as any).sheet.workbook.sheets.length)).toBe(2); expect(await p.evaluate(() => [...(window as any).mem.parts.keys()].some((k: string) => /default/.test(k)))).toBe(false);
});
test('a store that cannot be opened says so and can be tried again', async ({ page: p }) => {
  await p.addInitScript(() => { let v: any = { text: 'No route.' }; Object.defineProperty(window, 'fail', { get: () => v, set: (x) => { if (x !== null || (window as any).go) v = x; } }); }); await p.goto('/?store'); await expect(p.getByRole('alert').first()).toContainText('No route'); await p.evaluate(() => { (window as any).go = true; (window as any).fail = null; }); await p.getByRole('button', { name: 'Try again' }).first().click(); await expect.poll(() => get(p, 'A2')).toBe('Desk');
});
test('two views that fill an empty store at once both get the roomy layout', async ({ page: p }) => {
  await start(p); await p.evaluate(() => (window as any).setProps({ chrome: 'cells' })); await p.waitForTimeout(300); await set(p, 'B2', 3); await expect.poll(() => other(p, 'B2')).toBe(3);
  expect(await p.evaluate(() => (window as any).sheet1.sheet.rowGeom.size(1))).toBeGreaterThanOrEqual(30);
});
