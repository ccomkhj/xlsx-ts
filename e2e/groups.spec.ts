import { expect, open, select, test, type } from './helpers';

const S = (p: any, fn: string, a?: any) => p.evaluate(([f, x]: any) => new Function('s', 'c', 'x', 'return ' + f)((window as any).sheet, (window as any).sheet.controller, x), [fn, a]);
const vals = (p: any, a: string) => S(p, 's.workbook.sheets.map((q) => { const [r, k] = x; return q.value(r, k); })', [+a.slice(1) - 1, a.charCodeAt(0) - 65]);
const three = async (p: any) => { await open(p); await S(p, "[1, 2].forEach(() => s.exec('addSheet'))"); await S(p, 's.workbook.sheets.forEach((q, i) => s.workbook.transact("x", () => { for (let r = 0; r < 4; r++) s.workbook.putCell(q, r, 0, { v: (i + 1) * 10 + r, s: 0 }); }))'); await S(p, 'c.activate(s.workbook.sheets[0])'); await S(p, "s.exec('groupSheets', { toggle: s.workbook.sheets[1].id })"); };
const pages = (p: any) => p.evaluate(async () => { (window as any).sheet.exec('print'); for (;;) { const f = document.querySelector('iframe[sandbox]') as HTMLIFrameElement; if (f?.contentDocument?.body?.innerHTML) { const l = [...f.contentDocument.querySelectorAll('section')].map((x) => ({ text: [...x.querySelectorAll('.t')].map((y) => y.textContent), w: x.offsetWidth, html: x.innerHTML })), css = f.contentDocument.querySelector('style')!.textContent!; f.remove(); return { l, css }; } await new Promise((r) => setTimeout(r, 10)); } });

test('commands change every grouped sheet, as one step', async ({ page: p }) => {
  await three(p); await select(p, 'A2'); await S(p, "s.exec('insertRows')"); expect(await vals(p, 'A3')).toEqual([11, 21, 32]); await p.keyboard.press('Control+z'); expect(await vals(p, 'A3')).toEqual([12, 22, 32]);
  await select(p, 'A1:A3'); await S(p, "s.exec('borders', { kind: 'all' })"); await S(p, "s.exec('setSize', { axis: 'col', size: 200 })"); expect(await S(p, 's.workbook.sheets.map((q) => [!!q.style(1, 0).bt, q.colGeom.size(0) === 200])')).toEqual([[true, true], [true, true], [false, false]]);
  await select(p, 'A1'); await p.keyboard.press('Control+c'); await select(p, 'C1'); await p.keyboard.press('Control+v'); await expect.poll(() => vals(p, 'C1')).toEqual([10, 10, null]);
  await select(p, 'D1:D2'); await p.keyboard.type('7'); await p.keyboard.press('Control+Enter'); expect(await vals(p, 'D2')).toEqual([7, 7, null]);
  await select(p, 'A5:B5'); await S(p, "s.exec('autoSum')"); expect(await vals(p, 'A5')).toEqual([46, 86, null]); expect(await S(p, 's.workbook.sheets.indexOf(c.sheet)')).toBe(0);
});
test('single-sheet commands wait until the sheets are ungrouped', async ({ page: p }) => {
  await three(p); await select(p, 'A1'); await S(p, "s.exec('sort', true)"); expect(await vals(p, 'A1')).toEqual([10, 20, 30]); await expect(p.getByText(/Ungroup the sheets/)).toBeVisible();
  await S(p, "s.workbook.setMeta(s.workbook.sheets[1], 'protection', {})"); await S(p, "s.exec('deleteRows')"); expect(await vals(p, 'A1')).toEqual([10, 20, 30]); // all or nothing
});
test('going to a sheet outside the group ends it', async ({ page: p }) => {
  await three(p); await expect(p.getByText('2 sheets grouped')).toBeVisible(); await S(p, 'c.activate(s.workbook.sheets[1])'); await expect(p.getByText('2 sheets grouped')).toBeVisible();
  await select(p, 'A1'); await p.keyboard.press('Control+PageDown'); await expect(p.getByText('2 sheets grouped')).toHaveCount(0); await select(p, 'B1'); await type(p, 'only'); expect(await vals(p, 'B1')).toEqual([null, null, 'only']);
});
test('an array formula is edited from any of its cells', async ({ page: p }) => {
  await open(p); await S(p, "[1, 2, 3].forEach((v, i) => s.set('A' + (i + 1), v))"); await select(p, 'B1:B3'); await p.keyboard.type('=A1:A3*2'); await p.keyboard.press('Control+Shift+Enter'); expect(await S(p, 's.sheet.value(2, 1)')).toBe(6);
  await select(p, 'B2'); await p.keyboard.press('F2'); expect(await S(p, 'c.edit.text')).toBe('=A1:A3*2'); await p.keyboard.press('Backspace'); await p.keyboard.type('5'); await p.keyboard.press('Control+Shift+Enter'); expect(await S(p, '[0, 1, 2].map((r) => s.sheet.value(r, 1))')).toEqual([5, 10, 15]);
});
test('turned text makes its row higher', async ({ page: p }) => { await open(p); await select(p, 'A1'); await type(p, 'A long heading'); await select(p, 'A1'); await S(p, "s.exec('rotate', 90)"); expect(await S(p, 's.sheet.rowGeom.size(0)')).toBeGreaterThan(70); });
test('pages: titles, breaks, scale, long text, whole-column print areas', async ({ page: p }) => {
  await open(p); await S(p, 's.workbook.transact("x", () => { for (let r = 0; r < 100; r++) for (let k = 0; k < 20; k++) s.workbook.putCell(s.sheet, r, k, { v: r ? r * 100 + k : "H" + k, s: 0 }); })');
  await S(p, "s.exec('setPage', { scale: 100, titleRows: [0, 0], titleCols: [0, 0], breaks: [10], paper: 9 })"); await S(p, "s.workbook.transact('h', () => s.workbook.putDim(s.sheet, 'row', 10, { hidden: true }))");
  let q = await pages(p); expect(q.css).toContain('size:8.27in 11.69in'); expect(q.l.length % 3).toBe(0); expect(q.l.every((x: any) => x.w <= 660)).toBe(true); expect(q.l.every((x: any) => x.text[0] === 'H0')).toBe(true); expect(q.l[0].text).toContain('900'); expect(q.l[0].text).not.toContain('1100'); expect(q.l[1].text).toContain('1100');
  const seen = q.l.flatMap((x: any) => x.text); for (const n of [101, 519, 1119, 5007, 9919]) expect(seen.filter((t: string) => t === String(n)).length, String(n)).toBe(1);
  await S(p, "s.workbook.setMeta(s.sheet, 'print', { area: { r1: 0, r2: 1048575, c1: 0, c2: 0 } })"); q = await pages(p); expect(q.l.flatMap((x: any) => x.text).length).toBe(99);
});
test('text past the last column is printed whole', async ({ page: p }) => { await open(p); await S(p, "s.set('A1', 'A heading that is much longer than its column')"); const q = await pages(p); expect(q.l[0].text).toEqual(['A heading that is much longer than its column']); expect(q.l[0].w).toBeGreaterThan(280); });
test('page setup keeps the columns to repeat', async ({ page: p }) => { await open(p); await S(p, "s.set('C3', 1)"); await S(p, "s.exec('pageSetup')"); const d = p.getByRole('dialog', { name: 'Page setup' }); await d.getByLabel('Columns to repeat').fill('a:b'); await d.getByRole('button', { name: 'OK' }).click(); expect(await S(p, 's.sheet.meta.print')).toEqual({ titleCols: [0, 1] }); await S(p, "s.exec('pageSetup')"); await expect(d.getByLabel('Columns to repeat')).toHaveValue('$A:$B'); await p.screenshot({ path: 'test-results/ps.png' }); });
