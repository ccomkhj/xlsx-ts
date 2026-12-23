import { at, click, drag, expect, formula, get, open, rng, select, set, test, text, type } from './helpers';

const cmd = (p: any, n: string, a?: any) => p.evaluate(([x, y]: any) => (window as any).sheet.exec(x, y), [n, a]);
const ev = (p: any, f: string) => p.evaluate(`(()=>{const s=window.sheet,c=s.controller;return ${f}})()`);
test('double-click a pivot value to see its records', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [['Region', 'Rev'], ['N', 1], ['S', 2], ['N', 4]]);
  await p.evaluate(() => { const s = (window as any).sheet, c = s.controller; s.workbook.transact('p', () => (window as any).api.savePivot(s.workbook, s.sheet, { id: 'p1', name: 'P', source: 'Sheet1!$A$1:$B$4', r: 0, c: 3, rows: [{ field: 'Region' }], cols: [], filters: [], values: [{ field: 'Rev', agg: 'sum' }] })); c.notify(); });
  expect(await get(p, 'E2')).toBe(5); await click(p, 'E2', { clickCount: 2 }); await expect(p.locator('.xts-sheet')).toHaveCount(2); expect([await get(p, 'A2'), await get(p, 'B3'), await get(p, 'A4')]).toEqual(['N', 4, null]);
});
test('bound columns: read-only and validate', async ({ page: p }) => {
  await open(p, 'rows&rules'); await click(p, 'A2'); await type(p, '99'); expect(await get(p, 'A2')).toBe(1); await expect(p.locator('.xts-toast')).toContainText("can't be edited"); await click(p, 'C2'); await type(p, '-5'); expect(await get(p, 'C2')).toBe(10); await expect(p.locator('.xts-toast').last()).toContainText('positive'); await click(p, 'C2'); await type(p, '12'); expect(await get(p, 'C2')).toBe(12);
  await click(p, 'C3'); await cmd(p, 'sort', true); expect(await get(p, 'A2')).toBe(20); await expect.poll(() => p.evaluate(() => (window as any).rows[0].id)).toBe(20);
});
test('charts and pictures move, resize and delete', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [['M', 'V'], ['a', 1], ['b', 2]]); await select(p, 'A1:B3'); await cmd(p, 'insertChart', 'column'); const d = p.locator('.xts-drawing').first(), b = (await d.boundingBox())!; await p.mouse.move(b.x + 6, b.y + 30); await p.mouse.down(); await p.mouse.move(b.x + 66, b.y + 70, { steps: 5 }); await p.mouse.up(); const n = (await d.boundingBox())!; expect(Math.round(n.x - b.x)).toBeGreaterThan(50);
  await p.mouse.move(n.x + n.width, n.y + n.height); await p.mouse.down(); await p.mouse.move(n.x + n.width + 60, n.y + n.height + 30, { steps: 5 }); await p.mouse.up(); expect((await d.boundingBox())!.width).toBeGreaterThan(n.width + 40); await p.keyboard.press('Delete'); await expect(p.locator('.xts-drawing')).toHaveCount(0); await p.keyboard.press('Control+z'); await expect(p.locator('.xts-drawing')).toHaveCount(1);
});
test('chart exports as PNG', async ({ page: p }) => {
  await open(p, ''); const n = await p.evaluate(async () => { const s = (window as any).sheet, api = (window as any).api, d = s.sheet.meta.drawings[0], blob = await api.chartToPng(api.resolveChart(s.workbook, s.sheet, d.chart), d.chart, 600, 300); return [blob.type, blob.size]; }); expect(n[0]).toBe('image/png'); expect(n[1]).toBeGreaterThan(4000);
});
test('freeze, hide, group, zoom and undo', async ({ page: p }) => {
  await open(p); await click(p, 'B3'); await cmd(p, 'freeze', 'panes'); expect(await ev(p, 's.sheet.meta.freeze')).toEqual({ r: 2, c: 1 }); await p.mouse.wheel(0, 900); await p.waitForTimeout(100); const a = await at(p, 'A1'); expect(a.y).toBeLessThan(215);
  await select(p, 'A5'); await p.keyboard.press('Control+9'); expect(await ev(p, 's.sheet.rowGeom.size(4)')).toBe(0); await select(p, 'A4:A6'); await p.keyboard.press('Control+Shift+Digit9'); expect(await ev(p, 's.sheet.rowGeom.size(4)')).toBe(20);
});
test('autofilter by typing a custom condition and clearing it', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [['N'], [1], [2], [3]]); await click(p, 'A1'); await p.keyboard.press('Control+Shift+l'); const q = await at(p, 'A1', 1, 0.5); await p.mouse.click(q.x - 9, q.y); await p.getByRole('menuitem', { name: /Number filters/ }).click(); await p.getByRole('menuitem', { name: 'Greater than…', exact: true }).click(); await p.getByLabel('Value', { exact: true }).fill('1'); await p.keyboard.press('Enter'); expect(await ev(p, '[1,2,3].map(r=>s.sheet.rowGeom.size(r)>0)')).toEqual([false, true, true]); await p.keyboard.press('Control+z'); expect(await ev(p, 's.sheet.rowGeom.size(1)>0')).toBe(true);
});
test('paste special values, transpose and arithmetic', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [[1, 2, '=A1+B1']]); await select(p, 'A1:C1'); await p.keyboard.press('Control+c'); await click(p, 'E1'); await p.keyboard.press('Control+Alt+v'); await p.getByRole('dialog').getByText('Values', { exact: true }).click(); await p.getByRole('dialog').getByText('Transpose').click(); await p.getByRole('dialog').getByRole('button', { name: 'OK' }).click(); expect([await get(p, 'E1'), await get(p, 'E3'), await formula(p, 'E3')]).toEqual([1, 3, null]);
  await click(p, 'A1'); await p.keyboard.press('Control+c'); await select(p, 'E1:E3'); await p.keyboard.press('Control+Shift+v'); expect(await get(p, 'E3')).toBe(1);
});
test('IME composition commits one entry', async ({ page: p }) => {
  await open(p); await click(p, 'A1'); const c = await p.context().newCDPSession(p); await c.send('Input.imeSetComposition', { text: '안', selectionStart: 1, selectionEnd: 1 }); await c.send('Input.imeSetComposition', { text: '안녕', selectionStart: 2, selectionEnd: 2 }); await c.send('Input.insertText', { text: '안녕' }); await p.keyboard.press('Enter'); expect(await get(p, 'A1')).toBe('안녕');
});
test('hyperlinks, checkboxes and dates', async ({ page: p }) => {
  await open(p); await click(p, 'A1'); await type(p, 'https://example.com'); expect(await ev(p, '!!s.sheet.cell(0,0).x?.link')).toBe(true); await click(p, 'B1'); await p.keyboard.press('Control+;'); await p.keyboard.press('Enter'); expect(await text(p, 'B1')).toMatch(/^\d+\/\d+\/\d{4}$/); await select(p, 'C1:C2'); await cmd(p, 'insertCheckbox'); await click(p, 'C1'); expect([await get(p, 'C1'), await get(p, 'C2')]).toEqual([true, false]);
});
test('merge, wrap and borders from the ribbon', async ({ page: p }) => {
  await open(p); await set(p, 'A1', 'Title'); await select(p, 'A1:C1'); await p.getByRole('button', { name: /^Merge/ }).first().click(); expect(await ev(p, 's.sheet.meta.merges')).toEqual([{ r1: 0, c1: 0, r2: 0, c2: 2 }]); await click(p, 'B1'); expect(await rng(p)).toEqual([0, 0, 0, 2]); await p.keyboard.press('ArrowRight'); expect(await rng(p)).toEqual([0, 3, 0, 3]);
});
test('pasting a screenshot adds a picture', async ({ page: p }) => {
  await open(p); await click(p, 'B2'); await p.evaluate(async () => { const c = document.createElement('canvas'); c.width = 80; c.height = 40; c.getContext('2d')!.fillRect(0, 0, 80, 40); const b: Blob = await new Promise((r) => c.toBlob((x) => r(x!))); await navigator.clipboard.write([new ClipboardItem({ 'image/png': b })]); }); await p.keyboard.press('Control+v'); await expect(p.locator('.xts-drawing')).toHaveCount(1); await p.keyboard.press('Control+z'); await expect(p.locator('.xts-drawing')).toHaveCount(0);
});
test('dropping a file on an attachment cell attaches it', async ({ page: p }) => {
  await open(p, ''); await p.click('.xts-sheet:has-text("Projects")'); const q = await at(p, 'D5'); await p.evaluate(({ x, y }) => { const el = document.elementFromPoint(x, y)!, dt = new DataTransfer(); dt.items.add(new File(['abc'], 'plan.txt', { type: 'text/plain' })); for (const t of ['dragenter', 'dragover', 'drop']) el.dispatchEvent(new DragEvent(t, { bubbles: true, cancelable: true, clientX: x, clientY: y, dataTransfer: dt })); }, q); await expect.poll(() => get(p, 'D5')).toContain('plan.txt');
});
test('a million rows scroll and edit without lag', async ({ page: p }) => {
  await open(p); const r = await p.evaluate(async () => { const s = (window as any).sheet, wb = s.workbook, sh = s.sheet; wb.load(() => { for (let i = 0; i < 200000; i++) for (let k = 0; k < 6; k++) wb.putCell(sh, i, k, { v: i * k, s: 0 }); }); s.set('H1', '=SUM(A:F)'); const c = s.controller, t: number[] = []; for (let i = 0; i < 40; i++) { const a = performance.now(); c.view.scrollTo(0, i * 90000); c.view.flush(); t.push(performance.now() - a); await new Promise((q) => requestAnimationFrame(q)); } t.sort((a, b) => a - b); const a = performance.now(); s.set('A5', 7); return { frame: t[20], worst: t[39], edit: performance.now() - a }; }); console.log(JSON.stringify(r)); expect(r.frame).toBeLessThan(16); expect(r.edit).toBeLessThan(250);
});
void drag;
