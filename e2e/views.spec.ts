import { expect, get, open, test } from './helpers';

const go = async (p: any, v: string) => { await open(p, ''); await p.click('.xts-sheet:has-text("Projects")'); await p.click(`.xts-vtab:has-text("${v}")`); };
const cell = (p: any, a: string) => get(p, a);
test('grouped grid: keyboard edit, paste, undo', async ({ page: p }) => {
  await go(p, 'Grouped by owner'); await p.locator('.xts-rg-c', { hasText: 'Mobile onboarding' }).click(); await p.keyboard.type('Mobile start'); await p.keyboard.press('Enter'); expect(await cell(p, 'A3')).toBe('Mobile start'); await p.keyboard.press('Control+z'); expect(await cell(p, 'A3')).toBe('Mobile onboarding');
  await p.locator('.xts-rg-c', { hasText: '$5,850' }).click(); await p.evaluate(() => navigator.clipboard.writeText('100\n200')); await p.keyboard.press('Control+v'); await expect.poll(() => cell(p, 'G3')).toBe(100); expect(await cell(p, 'G6')).toBe(200); // next record of the same owner
  await p.keyboard.press('Control+z'); expect(await cell(p, 'G6')).toBe(11400);
});
test('grouped grid: choices, new option, regrouping', async ({ page: p }) => {
  await go(p, 'Grouped by owner'); await p.locator('.xts-rg-c', { hasText: 'In progress' }).first().dblclick(); await p.locator('.xts-pop input').fill('Blocked'); await p.keyboard.press('Enter'); expect(await cell(p, 'B3')).toBe('Blocked'); await expect(p.locator('.xts-pop')).toHaveCount(0);
  await p.keyboard.press('ArrowRight'); await p.keyboard.press('Enter'); await p.locator('.xts-pop').getByText('Priya Nair').click(); expect(await cell(p, 'C3')).toBe('Priya Nair');
});
test('grouped grid: hide a field, filter, sort, summary and collapse', async ({ page: p }) => {
  await go(p, 'Grouped by owner'); await p.getByRole('button', { name: 'Show or hide fields' }).click(); await p.locator('.xts-frow', { hasText: 'Tags' }).locator('input').click(); await expect(p.getByRole('columnheader', { name: /Tags/ })).toHaveCount(0); await p.keyboard.press('Escape');
  await p.getByRole('button', { name: 'Filter records' }).click(); await p.getByRole('button', { name: 'Add condition' }).click(); await p.locator('.xts-pop').getByLabel('Field').selectOption({ label: 'Budget' }); await p.locator('.xts-pop').getByLabel('Condition', { exact: true }).selectOption('gt'); await p.locator('.xts-pop').getByLabel('Value').fill('15000'); await expect(p.locator('.xts-rg-foot')).toContainText('6 records'); await p.keyboard.press('Escape');
  await p.getByRole('button', { name: 'Summary for Budget' }).click(); await p.getByRole('menuitemcheckbox', { name: 'Sum', exact: true }).click(); await expect(p.locator('.xts-rg-foot')).toContainText('$118,350'); await p.locator('.xts-rg-gh').first().click(); await expect(p.locator('.xts-rg-gh').first()).toHaveAttribute('aria-expanded', 'false');
});
test('board: dragging a card changes its status', async ({ page: p }) => {
  await go(p, 'Board'); await p.locator('.xts-kcard', { hasText: 'Spring campaign' }).dragTo(p.locator('.xts-stack', { hasText: 'Done' }).last()); expect(await cell(p, 'B6')).toBe('Done'); await p.locator('.xts-kanban').focus(); await p.keyboard.press('Control+z'); expect(await cell(p, 'B6')).toBe('Planned');
  await p.locator('.xts-kcard', { hasText: 'Spring campaign' }).focus(); await p.keyboard.press('Control+ArrowRight'); expect(await cell(p, 'B6')).toBe('In progress');
});
test('record editor: edit, attach files, comment, move between records', async ({ page: p }) => {
  await go(p, 'Gallery'); await p.locator('.xts-kcard', { hasText: 'Mobile onboarding' }).click(); const d = p.getByRole('dialog'); await expect(d).toContainText('2 of 12'); await d.getByLabel('Budget').fill('7000'); await d.getByLabel('Budget').press('Enter'); expect(await cell(p, 'G3')).toBe(7000);
  const ch = p.waitForEvent('filechooser'); await d.getByRole('button', { name: /Attach files/ }).click(); await (await ch).setFiles({ name: 'notes.txt', mimeType: 'text/plain', buffer: Buffer.from('hello there') }); await expect(d).toContainText('notes.txt'); expect(await cell(p, 'D3')).toContain('notes.txt'); await d.getByRole('button', { name: 'Open notes.txt' }).click(); await expect(p.locator('.xts-viewer')).toContainText('hello there'); await p.keyboard.press('Escape'); await expect(p.locator('.xts-viewer')).toHaveCount(0);
  await d.getByLabel('Add a comment').fill('Nice'); await d.getByRole('button', { name: 'Post' }).click(); await expect(d).toContainText('Sam Rivera'); await d.getByRole('button', { name: 'Next record' }).click(); await expect(d).toContainText('3 of 12'); await p.keyboard.press('Escape'); await expect(d).toHaveCount(0);
});
test('calendar: drag to another day', async ({ page: p }) => {
  await go(p, 'Calendar'); const before = await cell(p, 'F9'); const day = p.locator('.xts-cv-day', { hasText: /^10$/ }); await p.locator('.xts-ev', { hasText: 'Help center' }).dragTo(day); expect(await cell(p, 'F9')).toBe((before as number) + 2);
});
test('timeline: move and resize a bar', async ({ page: p }) => {
  await go(p, 'Timeline'); const bar = p.locator('.xts-tl-bar', { hasText: 'Brand photos' }), b = (await bar.boundingBox())!, s = await cell(p, 'E12') as number, e = await cell(p, 'F12') as number; await p.mouse.move(b.x + 60, b.y + 10); await p.mouse.down(); await p.mouse.move(b.x + 60 + 51, b.y + 10, { steps: 5 }); await p.mouse.up(); expect([await cell(p, 'E12'), await cell(p, 'F12')]).toEqual([s + 3, e + 3]); await expect(p.getByRole('dialog')).toHaveCount(0);
  const q = (await bar.boundingBox())!; await p.mouse.move(q.x + q.width - 3, q.y + 10); await p.mouse.down(); await p.mouse.move(q.x + q.width - 3 + 34, q.y + 10, { steps: 5 }); await p.mouse.up(); expect(await cell(p, 'F12')).toBe(e + 5);
});
test('form: required fields and submit', async ({ page: p }) => {
  await go(p, 'Request form'); await p.getByRole('button', { name: 'Submit' }).click(); await expect(p.getByRole('alert')).toHaveText('This field is required.'); await p.locator('.xts-form').getByLabel(/^Project/).fill('From the form'); await p.locator('.xts-form').getByLabel('Budget').fill('1200'); await p.locator('.xts-choicebox').first().click(); await p.locator('.xts-pop').getByText('Review').click(); await p.getByRole('button', { name: 'Submit' }).click(); await expect(p.locator('.xts-form')).toContainText('Thank you'); expect([await cell(p, 'A14'), await cell(p, 'B14'), await cell(p, 'G14')]).toEqual(['From the form', 'Review', 1200]);
});
test('add a view of each type and a field of each type', async ({ page: p }) => {
  await go(p, 'Board'); for (const t of ['grid', 'kanban', 'gallery', 'calendar', 'timeline', 'form']) { await p.evaluate((x) => (window as any).sheet.exec('addView', { type: x }), t); await expect(p.locator(`.xts-view[data-view=${t}]`)).toBeVisible(); }
  await p.evaluate(() => (window as any).sheet.exec('showView', null)); const types = ['text', 'longText', 'attachment', 'checkbox', 'singleSelect', 'multiSelect', 'user', 'rating', 'number', 'currency', 'percent', 'progress', 'duration', 'date', 'datetime', 'url', 'email', 'phone', 'barcode', 'button', 'autoNumber', 'createdTime', 'modifiedTime', 'createdBy', 'modifiedBy'];
  for (const t of types) await p.evaluate((x) => { const c = (window as any).sheet.controller; c.exec('addField'); }, t).then(async () => { const d = p.getByRole('dialog'); await d.getByLabel('Field name').fill('F ' + t); const label = await p.evaluate((x) => (window as any).fieldLabel(x), t); await d.getByLabel('Find a field type').fill(label); await d.locator('.xts-list [role=button]', { hasText: label }).first().click(); await d.getByRole('button', { name: 'Add field' }).click(); await expect(d).toHaveCount(0); });
  expect(await p.evaluate(() => (window as any).sheet.sheet.meta.tables[0].columns.slice(12).map((c: any) => c.type ?? 'text'))).toEqual(types);
});
