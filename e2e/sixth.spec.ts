import { expect, get, open, set, test } from './helpers';

const S = (p: any, fn: string, a?: any) => p.evaluate(([f, x]: any) => new Function('s', 'c', 'x', 'return ' + f)((window as any).sheet, (window as any).sheet.controller, x), [fn, a]);
const go = async (p: any, v: string) => { await open(p, ''); await p.click('.xts-sheet:has-text("Projects")'); await p.click(`.xts-vtab:has-text("${v}")`); };
const row = (p: any, t: string) => p.locator('.xts-rg-row', { hasText: t }), money = (p: any, t: string) => row(p, t).locator('.xts-rg-c', { hasText: '$' });

test('a grid view copies full values: keyboard, menu, cut, and as text for other programs', async ({ page: p }) => {
  await go(p, 'Grouped by owner'); await set(p, 'G3', 1234.567); await money(p, 'Mobile onboarding').click(); await p.keyboard.press('Control+c'); await expect.poll(() => p.evaluate(() => navigator.clipboard.readText())).toBe('$1,235');
  await money(p, 'Pricing study').click(); await p.keyboard.press('Control+v'); await expect.poll(() => get(p, 'G4')).toBe(1234.567);
  await money(p, 'Mobile onboarding').click({ button: 'right' }); await p.getByRole('menuitem', { name: /^Copy/ }).click(); await expect.poll(() => p.evaluate(() => navigator.clipboard.readText())).toBe('$1,235'); await money(p, 'Data migration').click(); await p.keyboard.press('Control+v'); await expect.poll(() => get(p, 'G5')).toBe(1234.567);
  await money(p, 'Pricing study').click(); await p.keyboard.press('Control+x'); await expect.poll(() => get(p, 'G4')).toBe(null); await money(p, 'Website refresh').click(); await p.keyboard.press('Control+v'); await expect.poll(() => get(p, 'G2')).toBe(1234.567);
  await p.evaluate(() => navigator.clipboard.writeText('77')); await p.keyboard.press('Control+v'); await expect.poll(() => get(p, 'G2')).toBe(77);
});
test('the timeline leaves an empty end date empty, and never ends before it starts', async ({ page: p }) => {
  await go(p, 'Timeline'); await set(p, 'F12', null); const bar = p.locator('.xts-tl-bar', { hasText: 'Brand photos' }), s = (await get(p, 'E12')) as number; await bar.focus(); await p.keyboard.press('ArrowRight'); expect([await get(p, 'E12'), await get(p, 'F12')]).toEqual([s + 1, null]);
  const b = (await bar.boundingBox())!; await p.mouse.move(b.x + 8, b.y + 10); await p.mouse.down(); await p.mouse.move(b.x + 8 + 34, b.y + 10, { steps: 5 }); await p.mouse.up(); expect([await get(p, 'E12'), await get(p, 'F12')]).toEqual([s + 3, null]);
  await bar.focus(); await p.keyboard.press('Shift+ArrowLeft'); expect(await get(p, 'F12')).toBe(null); await p.keyboard.press('Shift+ArrowRight'); expect(await get(p, 'F12')).toBe(s + 4); await p.keyboard.press('Shift+ArrowLeft'); await p.keyboard.press('Shift+ArrowLeft'); await p.keyboard.press('Shift+ArrowLeft'); expect(await get(p, 'F12')).toBe(s + 3);
});
test('a corrected form is sent with one click', async ({ page: p }) => {
  await go(p, 'Request form'); const f = p.locator('.xts-form'), n = await S(p, 's.sheet.meta.tables[0].ref.r2'); await f.getByLabel(/^Project/).fill('One click'); await f.getByLabel('Budget').fill('12 euros'); await f.getByLabel(/^Project/).focus(); await expect(f).toContainText('Enter a number.');
  await f.getByRole('button', { name: 'Submit' }).scrollIntoViewIfNeeded(); await f.getByLabel('Budget').fill('12'); const b = (await f.getByRole('button', { name: 'Submit' }).boundingBox())!; await p.mouse.click(b.x + b.width / 2, b.y + 4); await expect(p.getByRole('status').filter({ hasText: 'Thank' })).toBeVisible(); expect(await S(p, 's.sheet.meta.tables[0].ref.r2')).toBe(n + 1);
});
test('Ctrl+Z brings a removed attachment back', async ({ page: p }) => {
  await go(p, 'Gallery'); await p.locator('.xts-kcard', { hasText: 'Website refresh' }).click(); const d = p.getByRole('dialog'), n = () => S(p, 's.sheet.cell(1, 3).x?.files?.length ?? 0'); expect(await n()).toBe(2); await d.getByRole('button', { name: 'Remove Brief.pdf' }).click(); expect(await n()).toBe(1); await p.waitForTimeout(60); await p.keyboard.press('Control+z'); expect(await n()).toBe(2); await expect(d).toBeVisible();
});
test('a protected sheet keeps its board stacks', async ({ page: p }) => {
  await go(p, 'Board'); await S(p, "s.workbook.setMeta(s.sheet, 'protection', {})"); const opts = () => S(p, "s.sheet.meta.tables[0].columns[1].options.options.map((o) => o.name).join()"), was = await opts(); await p.getByRole('button', { name: /Add stack/ }).click(); await p.getByLabel('New stack name').fill('Extra'); await p.keyboard.press('Enter'); expect(await opts()).toBe(was);
});
test('Ctrl+P prints from every view', async ({ page: p }) => {
  for (const v of ['Grouped by owner', 'Board', 'Timeline']) { await go(p, v); await S(p, "(window.printed = 0, new MutationObserver((l) => l.forEach((m) => m.addedNodes.forEach((x) => { if (x.nodeName === 'IFRAME') { window.printed++; } }))).observe(document.body, { childList: true, subtree: true }), 0)"); await p.locator(v === 'Board' ? '.xts-kanban' : v === 'Timeline' ? '.xts-tl' : '.xts-rg').focus(); await p.keyboard.press('Control+p'); await expect.poll(() => S(p, 'window.printed')).toBeGreaterThan(0); }
});
test('phone: ribbon tabs scroll and the buttons beside them stay in view', async ({ page: p }) => {
  await p.setViewportSize({ width: 390, height: 780 }); await open(p); for (const n of [/^Undo/, /^Redo/, /^Find/, /omments/, /ollapse|ibbon \(/]) { const b = (await p.locator('.xts-ribbon-tabs').getByRole('button', { name: n }).first().boundingBox())!; expect(b.x).toBeGreaterThanOrEqual(0); expect(b.x + b.width).toBeLessThanOrEqual(390); }
  await p.getByRole('tab', { name: 'View', exact: true }).click(); await expect(p.getByRole('tab', { name: 'View', exact: true })).toHaveAttribute('aria-selected', 'true');
});
test('links to records with the same name are copied and filled down as they are', async ({ page: p }) => {
  await open(p); await p.evaluate(() => {
    const X = (window as any).api, s = (window as any).sheet, sh = s.sheet; sh.setValues('A1', [['Name', 'City'], ['Lee', 'Oslo'], ['Lee', 'Rome']]); sh.setValues('E1', [['Task', 'Who'], ['a', null], ['b', null], ['c', null]]);
    X.createTable(sh, { r1: 0, c1: 0, r2: 2, c2: 1 }, { header: true, name: 'People' }); const t = X.createTable(sh, { r1: 0, c1: 4, r2: 3, c2: 5 }, { header: true, name: 'Tasks' }); X.setColumnType(sh, t.id, t.columns[1].id, 'link', { table: 'People' });
    X.setLinks(sh, sh.meta.tables[1].columns[1], 1, 5, [X.linkKey(2, 'Lee')]); s.exec('addView', { table: t.id, type: 'grid' });
  });
  const ids = () => S(p, '[1, 2, 3].map((r) => JSON.stringify(s.sheet.cell(r, 5)?.x?.links ?? null))'), first = (await ids())[0]; expect(first).not.toBe('null');
  const pos = { position: { x: 4, y: 4 } }, at = (n: number) => p.locator('.xts-rg-row').nth(n).locator('.xts-rg-c').nth(1); await at(0).click(pos); await p.keyboard.press('Control+c'); await at(2).click(pos); await p.keyboard.press('Control+v'); await expect.poll(async () => (await ids())[2]).toBe(first);
  await at(1).click(pos); await p.keyboard.press('Control+d'); expect((await ids())[1]).toBe(first);
});
test('adding a record in a group of a computed field does not copy its value', async ({ page: p }) => {
  await open(p); await p.evaluate(() => {
    const X = (window as any).api, s = (window as any).sheet, sh = s.sheet; sh.setValues('A1', [['Task', 'No'], ['a', null], ['b', null]]); const t = X.createTable(sh, { r1: 0, c1: 0, r2: 2, c2: 1 }, { header: true, name: 'Tasks' }); X.setColumnType(sh, t.id, t.columns[1].id, 'autoNumber'); s.exec('addView', { table: t.id, type: 'grid' });
    const u = sh.meta.tables[0]; sh.wb.setMeta(sh, 'tables', [{ ...u, views: u.views.map((v: any) => ({ ...v, groupBy: [{ column: u.columns[1].id }] })) }]);
  });
  await p.locator('.xts-rg-add button').first().click(); await expect.poll(() => S(p, '[1, 2, 3].map((r) => s.sheet.value(r, 1)).sort().join()')).toBe('1,2,3');
});
