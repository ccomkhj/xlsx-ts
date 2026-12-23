import { expect, get, open, test } from './helpers';

/** What someone else does while the user is busy. */
const remote = (p: any, src: string) => p.evaluate((x: string) => { const s = (window as any).sheet, wb = s.workbook, sh = wb.sheets.find((q: any) => q.name === 'Projects'); const ops = wb.capture(() => new Function('wb', 'sh', x)(wb, sh)); wb.announce(ops, 'Edit', 'remote'); }, src);
const go = async (p: any, v: string) => { await open(p, ''); await p.click('.xts-sheet:has-text("Projects")'); await p.click(`.xts-vtab:has-text("${v}")`); };
const INS = "wb.spliceAxis(sh,'row',1,2)", DEL = "wb.spliceAxis(sh,'row',2,-1)";

test('the record dialog stays with its record, and says when it is gone', async ({ page: p }) => {
  await go(p, 'Gallery'); await p.locator('.xts-kcard', { hasText: 'Mobile onboarding' }).click(); const d = p.getByRole('dialog'); await d.getByLabel('Budget').fill('7000'); await remote(p, INS); await expect(d.getByLabel('Budget')).toHaveValue('7000');
  await d.getByLabel('Budget').press('Enter'); expect(await get(p, 'G5')).toBe(7000); expect(await get(p, 'A5')).toBe('Mobile onboarding'); await remote(p, "wb.spliceAxis(sh,'row',4,-1)"); await expect(d).toHaveCount(0);
});
test('typing in a grouped grid goes to the right record', async ({ page: p }) => {
  await go(p, 'Grouped by owner'); await p.locator('.xts-rg-c', { hasText: 'Mobile onboarding' }).click(); await p.keyboard.type('Mobile st'); await remote(p, INS); await p.keyboard.type('art'); await p.keyboard.press('Enter'); await expect.poll(() => get(p, 'A5')).toBe('Mobile start');
  await p.locator('.xts-rg-c', { hasText: 'Mobile start' }).click(); await p.keyboard.type('x'); await remote(p, "wb.spliceAxis(sh,'row',4,-1)"); await expect(p.locator('.xts-toast')).toContainText('deleted'); await expect(p.locator('.xts-rg-edit')).toHaveCount(0);
});
test('an open cell editor closes when its row is deleted', async ({ page: p }) => {
  await open(p, ''); await p.click('.xts-sheet:has-text("Projects")'); await p.evaluate(() => { const s = (window as any).sheet; s.exec('showView', null); s.select('A3'); s.focus(); }); await p.keyboard.type('half'); await remote(p, DEL); await expect(p.locator('.xts-toast')).toContainText('deleted'); await p.keyboard.press('Enter'); expect(await get(p, 'A3')).not.toBe('half');
});
test('uploads arrive where they were dropped; one failure does not lose the others', async ({ page: p }) => {
  await open(p, 'lab'); await p.evaluate(() => { const w = window as any; w.go = {}; w.bad = []; w.setProps({ onError: (m: string) => w.bad.push(m), uploadFile: (f: File) => new Promise((ok, no) => { w.go[f.name] = (e?: string) => (e ? no(new Error(e)) : ok({ url: 'data:text/plain,' + f.name })); }) }); });
  await p.evaluate(() => { const s = (window as any).sheet; s.set('A3', null); void s.controller.attachFiles(['a.txt', 'b.txt', 'c.txt'].map((n) => new File(['x'], n, { type: 'text/plain' })), { r: 2, c: 0 }); }); await p.waitForFunction(() => Object.keys((window as any).go).length === 3);
  await p.evaluate(() => { const w = window as any, wb = w.sheet.workbook; wb.transact('i', () => wb.spliceAxis(w.sheet.sheet, 'row', 0, 3)); w.go['c.txt'](); w.go['b.txt']('disk full'); w.go['a.txt'](); }); await expect.poll(() => get(p, 'A6')).toBe('a.txt, c.txt'); expect(await get(p, 'A3')).toBe(null); expect(await p.evaluate(() => (window as any).bad)).toEqual(['b.txt could not be uploaded: disk full.']);
});
test('a form waits for its files and keeps them when the view changes', async ({ page: p }) => {
  await go(p, 'Request form'); await p.evaluate(() => { const w = window as any, c = w.sheet.controller; c.toAttachment = (f: File) => new Promise((ok) => { w.go = () => ok({ id: 'q', name: f.name, type: f.type, size: 1, url: 'data:text/plain,x' }); }); });
  const f = p.locator('.xts-form'); await f.getByLabel(/^Project/).fill('With file'); const ch = p.waitForEvent('filechooser'); await f.getByRole('button', { name: /Attach files/ }).first().click(); await (await ch).setFiles({ name: 'slow.txt', mimeType: 'text/plain', buffer: Buffer.from('x') });
  await p.getByRole('button', { name: 'Submit' }).click(); await expect(p.getByRole('alert')).toContainText('still being added'); await p.click('.xts-vtab:has-text("Board")'); await p.evaluate(() => (window as any).go()); await p.click('.xts-vtab:has-text("Request form")'); await expect(p.locator('.xts-form')).toContainText('slow.txt'); await expect(p.locator('.xts-form').getByLabel(/^Project/)).toHaveValue('With file');
});
