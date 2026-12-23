import { expect, get, open, test, type } from './helpers';

const go = async (p: any, v: string) => { await open(p, ''); await p.click('.xts-sheet:has-text("Projects")'); await p.click(`.xts-vtab:has-text("${v}")`); };
test('small containers still show cells', async ({ page: p }) => {
  await open(p, 'lab'); const cells = (w: number, h: any) => p.evaluate(async ([w, h]) => { (window as any).setProps({ width: w, height: h }); await new Promise((r) => setTimeout(r, 250)); const v = (window as any).sheet.controller.view; return v.height - v.y0; }, [w, h]);
  expect(await cells(300, 200)).toBeGreaterThan(90); expect(await cells(600, 260)).toBeGreaterThan(130); expect(await cells(900, 400)).toBeGreaterThan(180); expect(await cells(900, 'auto')).toBeGreaterThan(200); expect(await cells(900, 700)).toBeGreaterThan(400); await expect(p.locator('.xts-ribbon-body')).toBeVisible();
});
test('a damaged file is reported inside the component', async ({ page: p }) => {
  await open(p, 'lab'); await p.evaluate(() => { const w = window as any; w.bad = []; w.setProps({ two: 1 }); w.setProps({ two: 1, defaultValue: new Uint8Array([80, 75, 3, 4, 9, 9, 9]), onError: (m: string) => w.bad.push(m) }); });
  await expect(p.getByRole('alert')).toContainText('could not be opened'); expect(await p.evaluate(() => (window as any).bad.length)).toBeGreaterThan(0); await p.getByRole('button', { name: 'Start with an empty workbook' }).click(); await expect(p.locator('.xts-grid')).toBeVisible();
});
test('F6 leaves the cells, Tab does not', async ({ page: p }) => {
  await open(p, 'lab'); await p.evaluate(() => (window as any).sheet.focus()); await p.keyboard.press('Tab'); expect(await p.evaluate(() => !!document.activeElement!.closest('.xts-grid'))).toBe(true); await p.keyboard.press('F6'); expect(await p.evaluate(() => !!document.activeElement!.closest('.xts-tabbar'))).toBe(true);
  await p.evaluate(() => (window as any).sheet.focus()); await p.keyboard.press('Shift+F6'); expect(await p.evaluate(() => !!document.activeElement!.closest('.xts-fbar'))).toBe(true);
});
test('filters: codes with zeros and percentages', async ({ page: p }) => {
  await go(p, 'Grouped by owner'); await p.evaluate(() => { const w = window as any, s = w.sheet, t = s.sheet.meta.tables[0]; w.api.addColumn(s.sheet, t.id, { name: 'Code', type: 'text' }); w.api.addColumn(s.sheet, t.id, { name: 'Share', type: 'percent' }); const u = s.sheet.meta.tables[0], c = u.ref.c2; w.api.setInput(s.sheet, 3, c - 1, '0012345'); w.api.setInput(s.sheet, 4, c - 1, '12345'); w.api.setInput(s.sheet, 5, c, '60%'); });
  const f = p.getByRole('button', { name: /^Filter records/ }), pop = p.getByRole('dialog', { name: 'Filters' }), foot = p.locator('.xts-rg-foot'); await f.click(); await pop.getByRole('button', { name: 'Add condition' }).click(); await pop.getByLabel('Field').selectOption({ label: 'Code' }); await pop.getByLabel('Condition', { exact: true }).selectOption('eq'); await pop.getByLabel('Value').fill('0012345'); await expect(foot).toContainText('1 record');
  await pop.getByLabel('Field').selectOption({ label: 'Share' }); await pop.getByLabel('Value').fill('60'); await expect(foot).toContainText('1 record'); await p.keyboard.press('Escape'); await expect(p.getByRole('button', { name: 'Filter records, 1 active' })).toBeVisible(); await f.click(); await expect(pop.getByLabel('Value')).toHaveValue('60%');
});
test('changing nothing in the field dialog changes nothing', async ({ page: p }) => {
  await open(p, 'lab'); await p.evaluate(() => { const w = window as any, s = w.sheet; s.set('A1', [['Name', 'Qty'], ['a', '5']]); w.api.createTable(s.sheet, { r1: 0, c1: 0, r2: 1, c2: 1 }, { header: true }); const t = s.sheet.meta.tables[0]; s.controller.dialog = { type: 'field', table: t.id, col: t.columns[1].id }; s.controller.notify(); });
  const d = p.getByRole('dialog'); await expect(d).toContainText('Automatic'); await d.getByLabel('Description').fill('How many'); await d.getByRole('button', { name: 'Save' }).click(); expect(await get(p, 'B2')).toBe(5); expect(await p.evaluate(() => { const c = (window as any).sheet.sheet.meta.tables[0].columns[1]; return [c.type ?? null, c.description]; })).toEqual([null, 'How many']);
});
test('strict content security policy', async ({ browser }) => {
  const x = await browser.newContext({ viewport: { width: 1000, height: 600 } }), p = await x.newPage(), html = await (await fetch('http://127.0.0.1:5199/?lab')).text(); void html;
  await p.route(/\?lab$/, async (r) => { const res = await r.fetch(); await r.fulfill({ response: res, headers: { ...res.headers(), 'content-security-policy': "style-src 'self'" } }); });
  await p.goto('http://127.0.0.1:5199/?lab'); await p.waitForFunction(() => (window as any).sheet?.controller?.view); const h = () => p.evaluate(() => (window as any).sheet.controller.view.height); await p.waitForTimeout(300); const a = await h(); await p.waitForTimeout(600); expect(await h()).toBe(a); expect(a).toBeLessThan(5000); await x.close();
});
test('right-to-left page: calendar, timeline and sheet', async ({ page: p }) => {
  await go(p, 'Calendar'); await p.evaluate(() => { document.documentElement.dir = 'rtl'; }); const over = () => p.evaluate(() => { const ev = [...document.querySelectorAll<HTMLElement>('.xts-ev')].find((e) => /Help center/.test(e.textContent!))!, b = ev.getBoundingClientRect(), day = [...document.querySelectorAll<HTMLElement>('.xts-cv-day')].find((d) => d.textContent === '8')!.getBoundingClientRect(); return b.right <= day.right + 1 && b.left >= day.left - 1; }); expect(await over()).toBe(true);
  const before = await get(p, 'F9') as number; await p.locator('.xts-ev', { hasText: 'Help center' }).dragTo(p.locator('.xts-cv-day', { hasText: /^10$/ })); expect(await get(p, 'F9')).toBe(before + 2);
  await p.click('.xts-vtab:has-text("Sheet")'); expect(await p.evaluate(() => { const g = document.querySelector('.xts-grid')!.getBoundingClientRect(), t = document.querySelector('.xts-hz>div')!.getBoundingClientRect(); return t.left - g.left < 300; })).toBe(true); await type(p, 'ok'); await p.evaluate(() => { document.documentElement.dir = ''; });
});
test('timeline on a touch screen: swipe scrolls, press and hold moves', async ({ browser }) => {
  const x = await browser.newContext({ viewport: { width: 900, height: 700 }, hasTouch: true }), p = await x.newPage(); await p.goto('http://127.0.0.1:5199/?'); await p.waitForFunction(() => (window as any).sheet?.controller?.view); await p.click('.xts-sheet:has-text("Projects")'); await p.click('.xts-vtab:has-text("Timeline")');
  const bar = p.locator('.xts-tl-bar', { hasText: 'Brand photos' }); await bar.scrollIntoViewIfNeeded(); const b = (await bar.boundingBox())!, cdp = await x.newCDPSession(p), X = b.x + 50, Y = b.y + 10, s = await get(p, 'E12') as number;
  const touch = async (type: string, at: number) => cdp.send('Input.dispatchTouchEvent', { type: type as any, touchPoints: type === 'touchEnd' ? [] : [{ x: at, y: Y }] }); await touch('touchStart', X); for (let i = 1; i < 8; i++) await touch('touchMove', X + i * 10); await touch('touchEnd', 0); expect(await get(p, 'E12')).toBe(s);
  const c = (await bar.boundingBox())!, X2 = c.x + 50; await touch('touchStart', X2); await p.waitForTimeout(500); for (let i = 1; i < 8; i++) await touch('touchMove', X2 + i * 10); await touch('touchEnd', 0); expect(await get(p, 'E12')).toBeGreaterThan(s); await x.close();
});
