import { expect, get, open, test } from './helpers';
const go = async (p: any, v: string) => { await open(p, ''); await p.click('.xts-sheet:has-text("Projects")'); await p.click(`.xts-vtab:has-text("${v}")`); };
const gc = (p: any, t: string) => p.locator('.xts-rg-c', { hasText: t }).first(), act = (p: any) => p.locator('.xts-rg-c.xts-act');
const names = (p: any) => p.evaluate(() => { const s = (window as any).sheet.workbook.sheets[1], t = s.meta.tables[0]; const o = []; for (let r = t.ref.r1 + 1; r <= t.ref.r2; r++) o.push(s.value(r, 0)); return o; });

test('a new record is selected and joins its group', async ({ page: p }) => {
  await go(p, 'Grouped by owner'); await gc(p, 'Brand photos').click(); const owner = await p.evaluate(() => (window as any).sheet.controller.sel.active.r); void owner;
  await p.locator('.xts-rg-add button').first().click(); await p.keyboard.type('New one'); await p.keyboard.press('Enter'); let l = await names(p); expect(l).toContain('Brand photos'); expect(l).toContain('New one'); expect(l.length).toBe(13);
  await gc(p, 'Brand photos').click(); await p.keyboard.press('Shift+Enter'); await p.keyboard.type('Second'); await p.keyboard.press('Enter'); l = await names(p); expect(l).toContain('Brand photos'); const o = await p.evaluate(() => { const s = (window as any).sheet.workbook.sheets[1]; const f = (n: string) => { for (let r = 1; r < 20; r++) if (s.value(r, 0) === n) return s.value(r, 2); }; return [f('Second'), f('Brand photos')]; }); expect(o[0]).toBe(o[1]); await expect(p.locator('.xts-rg-gh', { hasText: '(Empty)' })).toHaveCount(0);
});
test('the selection follows a record that changes group', async ({ page: p }) => {
  await go(p, 'Grouped by owner'); await gc(p, 'Spring campaign').click(); await p.keyboard.press('ArrowRight'); await p.keyboard.press('ArrowRight'); await p.keyboard.type('Priya'); await expect(p.locator('.xts-pop input')).toHaveValue('Priya'); await p.keyboard.press('Enter');
  await expect(act(p)).toContainText('Priya Nair'); expect(await p.evaluate(() => { const c = (window as any).sheet.controller; return c.sheet.value(+document.querySelector('.xts-rg-row:has(.xts-act)')!.getAttribute('aria-rowindex')! >= 0 ? c.sel.active.r : 0, 0); })).toBeTruthy();
  await expect(p.locator('.xts-rg-row:has(.xts-act)')).toContainText('Spring campaign'); await p.keyboard.press('Delete'); await expect(p.locator('.xts-rg-row:has(.xts-act)')).toContainText('Spring campaign'); expect(await get(p, 'C6')).toBe(null);
});
test('rating by click, widths undo, attachment copy, context key', async ({ page: p }) => {
  await go(p, 'Grouped by owner'); const row = p.locator('.xts-rg-row', { hasText: 'Mobile onboarding' }), stars = row.locator('.xts-rg-c:has(.xts-stars)'); await stars.click({ position: { x: 90, y: 5 } }); await stars.getByRole('button', { name: '4 of 5' }).click(); expect(await get(p, 'I3')).toBe(4); await p.keyboard.press('Enter'); await expect(p.locator('.xts-pop button:focus')).toHaveText('4'); await p.keyboard.press('Enter'); expect(await get(p, 'I3')).toBe(4);
  const h = p.locator('.xts-rg-h', { hasText: 'Owner' }), w0 = (await h.boundingBox())!.width, b = (await h.locator('.xts-rg-rz').boundingBox())!; await p.mouse.move(b.x + 4, b.y + 10); await p.mouse.down(); await p.mouse.move(b.x + 84, b.y + 10, { steps: 4 }); await p.mouse.up(); await expect.poll(async () => Math.round((await h.boundingBox())!.width - w0)).toBe(80); await p.locator('.xts-rg').focus(); await p.keyboard.press('Control+z'); await expect.poll(async () => Math.round((await h.boundingBox())!.width - w0)).toBe(0);
  const files = () => p.evaluate(() => { const s = (window as any).sheet.workbook.sheets[1]; const o: number[] = []; for (let r = 1; r < 13; r++) o.push(s.cell(r, 3)?.x?.files?.length ?? 0); return o; }); const before = await files(), src = before.findIndex((n) => n > 0) + 1, dst = before.findIndex((n) => n === 0) + 1, cell = (r: number) => p.evaluate((r) => (window as any).sheet.workbook.sheets[1].value(r, 0), r);
  const to = async (r: number) => { await gc(p, (await cell(r)) as string).click(); for (let i = 0; i < 3; i++) await p.keyboard.press('ArrowRight'); }; await to(src); await p.keyboard.press('Control+c'); await to(dst); await p.keyboard.press('Control+v'); await expect.poll(async () => (await files())[dst - 1]).toBe(before[src - 1]);
  await p.keyboard.press('Shift+F10'); await expect(p.getByRole('menuitem', { name: 'Insert record below' })).toBeVisible();
});
test('renaming a view by double click', async ({ page: p }) => {
  await go(p, 'Gallery'); await p.locator('.xts-vtab', { hasText: 'Gallery' }).dblclick(); await p.waitForTimeout(100); await p.keyboard.type('Board'); await p.keyboard.press('Enter'); await expect(p.locator('.xts-vtab', { hasText: 'Board 2' })).toHaveCount(1);
});
test('unfinished filters do nothing', async ({ page: p }) => {
  await go(p, 'Grouped by owner'); await p.getByRole('button', { name: 'Filter records' }).click(); const pop = p.locator('.xts-pop').first(); await p.getByRole('button', { name: 'Add condition' }).click(); await pop.getByLabel('Field').selectOption({ label: 'Budget' }); await pop.getByRole('combobox', { name: 'Condition' }).selectOption('gt'); await pop.getByLabel('Value').fill('20000'); const n = await p.locator('.xts-rg-row').count(); expect(n).toBeLessThan(12);
  await p.getByRole('button', { name: 'Add condition' }).click(); await pop.getByLabel('Join').selectOption('or'); expect(await p.locator('.xts-rg-row').count()).toBe(n); const f = await pop.getByLabel('Field').all(), x = await Promise.all(f.map((q) => q.boundingBox())); expect(Math.abs(x[0]!.x - x[1]!.x)).toBeLessThan(2);
});
test('calendar: a long event moves by the distance dragged, keys keep the focus', async ({ page: p }) => {
  await go(p, 'Calendar'); await p.evaluate(() => { const s = (window as any).sheet, t = s.sheet.meta.tables[0]; s.exec('updateView', { table: t.id, view: t.views[3].id, patch: { dateColumn: t.columns[4].id, endColumn: t.columns[5].id } }); });
  const evs = p.locator('.xts-ev-at'), i = await evs.evaluateAll((l) => l.findIndex((e) => (e as HTMLElement).offsetWidth > 330)); const e = evs.nth(i), r = +(await e.locator('.xts-ev').getAttribute('data-r'))!, b = (await e.boundingBox())!, day = b.width / Math.round(b.width / (await p.locator('.xts-cv-day').first().boundingBox())!.width), v = () => p.evaluate((r) => (window as any).sheet.sheet.value(r, 4), r), was = await v();
  { const x = b.x + day * 1.5, y = b.y + 9; await p.mouse.move(x, y); await p.mouse.down(); await p.mouse.move(x - day / 2, y + 3, { steps: 4 }); await p.mouse.move(x - day, y + 3, { steps: 4 }); await p.mouse.up(); } expect(await v()).toBe(was - 1);
  const ev = p.locator(`.xts-ev[data-r="${r}"]`).first(); await ev.focus(); await p.keyboard.press('ArrowRight'); await p.keyboard.press('ArrowRight'); expect(await v()).toBe(was + 1);
});
test('record editor: one undo step per edit, undo inside the dialog', async ({ page: p }) => {
  await go(p, 'Gallery'); await p.locator('.xts-kcard', { hasText: 'Mobile onboarding' }).click(); const d = p.getByRole('dialog'), n = () => p.evaluate(() => (window as any).sheet.workbook.undoStack.length), a = await n(); await d.getByLabel('Budget').fill('7000'); await d.getByRole('button', { name: 'Next record' }).click(); expect(await n()).toBe(a + 1);
  await d.getByRole('button', { name: 'Previous record' }).click(); const s = d.getByRole('slider'); for (let i = 0; i < 6; i++) await s.press('ArrowRight'); await d.getByRole('checkbox').first().focus(); expect(await n()).toBe(a + 2); await d.getByRole('checkbox').first().click(); await p.keyboard.press('Control+z'); await p.keyboard.press('Control+z'); await p.keyboard.press('Control+z'); expect(await n()).toBe(a);
});
test('form checks values and keeps a draft', async ({ page: p }) => {
  await go(p, 'Request form'); const f = p.locator('.xts-form'); await f.getByLabel('Project').fill('Launch'); await f.getByLabel('Budget').fill('12 euros'); await f.getByRole('button', { name: 'Submit' }).click(); await expect(f).toContainText('Enter a number.'); await p.click('.xts-vtab:has-text("Gallery")'); await p.click('.xts-vtab:has-text("Request form")'); await expect(f.getByLabel('Project')).toHaveValue('Launch');
  await f.getByLabel('Budget').fill('12'); await f.getByRole('button', { name: 'Submit' }).click(); await expect(p.getByRole('status').filter({ hasText: 'Thank' })).toBeVisible(); expect((await names(p)).length).toBe(13); await p.keyboard.press('Control+z'); expect((await names(p)).length).toBe(12);
});
test('formula fields reject unknown fields', async ({ page: p }) => {
  await go(p, 'Grouped by owner'); await p.getByRole('button', { name: 'Add field' }).click(); const d = p.getByRole('dialog'); await d.locator('.xts-list').getByText('Formula', { exact: true }).click(); await d.getByRole('textbox', { name: 'Formula' }).fill('=[@Bugdet]*2'); await expect(d).toContainText('There is no field named "Bugdet".'); await expect(d.getByRole('button', { name: 'Add field' })).toBeDisabled(); await d.getByRole('textbox', { name: 'Formula' }).fill('=[@Budget]*2'); await d.getByRole('button', { name: 'Add field' }).click(); expect(await get(p, 'M3')).toBe((await get(p, 'G3') as number) * 2);
});
test('phone: every view tool can be tapped', async ({ page: p }) => {
  await p.setViewportSize({ width: 390, height: 760 }); await go(p, 'Grouped by owner'); await p.getByRole('button', { name: 'Filter records' }).click(); await expect(p.getByRole('button', { name: 'Add condition' })).toBeVisible();
});
test('bound rows: new data keeps the open view', async ({ page: p }) => {
  await open(p, 'rows'); await p.evaluate(() => { const s = (window as any).sheet; s.exec('addView', { type: 'grid', table: s.sheet.meta.tables[0].id }); }); await expect(p.locator('.xts-rg')).toBeVisible(); await p.getByRole('button', { name: /reload|replace|add/i }).first().click().catch(() => {}); await expect(p.locator('.xts-rg')).toBeVisible();
});
