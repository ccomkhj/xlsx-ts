import { at, click, drag, expect, formula, get, open, rng, select, set, test, text, type } from './helpers';

const dialog = (p: any) => p.getByRole('dialog');
const cmd = (p: any, n: string, a?: any) => p.evaluate(([x, y]: any) => (window as any).sheet.exec(x, y), [n, a]);
test('every dialog and panel opens, closes with Escape and returns focus to the grid', async ({ page: p }) => {
  await open(p, ''); await click(p, 'C5');
  for (const [t, o] of [['pasteSpecial'], ['insertCells', { mode: 'insert' }], ['insertCells', { mode: 'delete' }], ['size', { axis: 'row' }], ['size', { axis: 'col' }], ['fillSeries'], ['insertFunction'], ['textToColumns'], ['validation'], ['goalSeek'], ['names'], ['defineName', { ref: 'Budget!$A$1' }], ['createNames'], ['pasteName'], ['goTo'], ['goToSpecial'], ['link'], ['note', { r: 4, c: 2 }], ['symbol'], ['unhideSheet'], ['protect'], ['protectWorkbook'], ...['number', 'alignment', 'font', 'border', 'fill', 'protection'].map((tab) => ['formatCells', { tab }]), ['cfRule', {}], ...['text', 'date', 'top', 'average', 'formula', 'scale', 'bar', 'icons'].map((type) => ['cfRule', { rule: type === 'scale' ? { type, points: [{ type: 'min', color: '#f00' }, { type: 'max', color: '#0f0' }] } : type === 'formula' ? { type, formula: '' } : type === 'icons' ? { type, set: '3Arrows' } : type === 'bar' ? { type, color: '#00f' } : type === 'text' ? { type, op: 'contains', text: '' } : type === 'date' ? { type, period: 'today' } : type === 'top' ? { type, n: 5 } : { type, op: 'above' } }]), ['cfManager'], ['shortcuts'], ['stats'], ['sparkline', { kind: 'line', data: 'B4:G4' }], ['pivot', { source: 'Budget!$A$3:$J$10' }], ['subtotal', { range: { r1: 2, c1: 0, r2: 9, c2: 9 } }], ['sort', { range: { r1: 2, c1: 0, r2: 9, c2: 9 }, header: true }], ['removeDuplicates', { range: { r1: 2, c1: 0, r2: 9, c2: 9 }, header: true }], ['createTable', { range: { r1: 2, c1: 0, r2: 9, c2: 9 }, header: true }]] as [string, any?][]) {
    await p.evaluate(([x, y]: any) => (window as any).sheet.controller.openDialog(x, y ?? {}), [t, o]); await expect(dialog(p), t).toBeVisible(); await p.keyboard.press('Escape'); await expect(dialog(p), t).toHaveCount(0); expect(await p.evaluate(() => document.activeElement?.tagName), t).toBe('TEXTAREA');
  }
  for (const t of ['find', 'comments', 'history']) { await p.evaluate((x) => (window as any).sheet.controller.openPanel(x, {}), t); await expect(p.locator('.xts-side')).toBeVisible(); await p.getByRole('button', { name: 'Close panel' }).click(); await expect(p.locator('.xts-side')).toHaveCount(0); }
});
test('every ribbon tab renders and its menus open', async ({ page: p }) => {
  await open(p, ''); await click(p, 'C5'); for (const t of ['Home', 'Insert', 'Formulas', 'Data', 'Review', 'View']) { await p.getByRole('tab', { name: t, exact: true }).click(); const b = p.locator('.xts-ribbon-body [aria-haspopup]:not([disabled]), .xts-ribbon-body [aria-expanded]:not([disabled])'), n = await b.count(); for (let i = 0; i < n; i++) { await b.nth(i).click(); await expect(p.locator('.xts-pop').first(), `${t} ${i}`).toBeVisible(); await p.keyboard.press('Escape'); await expect(p.locator('.xts-pop'), `${t} ${i}`).toHaveCount(0); } }
});
test('format cells dialog applies number, font and border', async ({ page: p }) => {
  await open(p); await set(p, 'A1', 0.256); await select(p, 'A1'); await p.keyboard.press('Control+1'); await dialog(p).getByText('Percentage', { exact: true }).click(); await dialog(p).getByRole('tab', { name: 'Font' }).click(); await dialog(p).getByText('Bold', { exact: true }).click(); await dialog(p).getByRole('tab', { name: 'Border' }).click(); await dialog(p).getByRole('button', { name: 'Outline' }).click(); await dialog(p).getByRole('button', { name: 'OK' }).click();
  expect(await text(p, 'A1')).toBe('26%'); expect(await p.evaluate(() => { const s = (window as any).sheet.sheet.style(0, 0); return [s.bold, s.bt?.style]; })).toEqual([true, 'thin']); await p.keyboard.press('Control+z'); expect(await text(p, 'A1')).toBe('0.256');
});
test('conditional format rule from a formula', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [[1], [5], [9]]); await select(p, 'A1:A3'); await p.evaluate(() => (window as any).sheet.controller.openDialog('cfRule', {})); await dialog(p).getByLabel('Rule type').selectOption('formula'); await dialog(p).getByLabel('Formula', { exact: true }).fill('=A1>4'); await dialog(p).getByRole('button', { name: 'OK' }).click();
  expect(await p.evaluate(() => { const c = (window as any).sheet.controller; return [0, 1, 2].map((r) => !!c.cf(c.sheet).at(r, 0)?.style); })).toEqual([false, true, true]);
});
test('data validation list and rejection', async ({ page: p }) => {
  await open(p); await select(p, 'A1'); await p.evaluate(() => (window as any).sheet.controller.openDialog('validation')); await dialog(p).getByLabel('Allow').selectOption('list'); await dialog(p).getByLabel('Items').fill('Yes, No'); await dialog(p).getByRole('button', { name: 'OK' }).click(); await click(p, 'A1'); await type(p, 'Maybe'); await expect(dialog(p)).toContainText("doesn't match"); await dialog(p).getByRole('button', { name: 'Cancel' }).click(); expect(await get(p, 'A1')).toBeNull();
  await p.keyboard.press('Alt+ArrowDown'); await p.locator('.xts-pop').getByText('Yes').click(); expect(await get(p, 'A1')).toBe('Yes');
});
test('find and replace', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [['red pen'], ['blue pen'], ['red cap']]); await select(p, 'C1'); await p.keyboard.press('Control+h'); await p.getByRole('textbox', { name: 'Find', exact: true }).fill('red'); await expect(p.locator('.xts-side')).toContainText('2 matches'); await p.getByLabel('Replace with').fill('green'); await p.getByRole('button', { name: 'Replace all' }).click(); expect(await get(p, 'A3')).toBe('green cap'); expect(await get(p, 'A2')).toBe('blue pen');
});
test('sort dialog with two levels', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [['Team', 'Pts'], ['b', 1], ['a', 1], ['c', 3]]); await select(p, 'A2'); await cmd(p, 'sortDialog'); await dialog(p).getByLabel('Column').selectOption({ label: 'Pts' }); await dialog(p).getByLabel('Order').selectOption('desc'); await dialog(p).getByRole('button', { name: 'Add level' }).click(); await dialog(p).getByRole('button', { name: 'OK' }).click(); expect([await get(p, 'A2'), await get(p, 'A3'), await get(p, 'A4')]).toEqual(['c', 'a', 'b']);
});
test('insert chart, edit it and undo', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [['M', 'Sales'], ['Jan', 3], ['Feb', 5]]); await select(p, 'A1:B3'); await p.keyboard.press('F11'); await expect(p.locator('.xts-drawing-chart').first()).toBeVisible(); await cmd(p, 'editChart'); await p.getByLabel('Chart type').selectOption('line'); expect(await p.evaluate(() => (window as any).sheet.sheet.meta.drawings[0].chart.type)).toBe('line'); await p.getByRole('tab', { name: 'Style' }).click(); await p.getByLabel('Chart title').fill('Growth'); await p.keyboard.press('Enter'); expect(await p.evaluate(() => (window as any).sheet.sheet.meta.drawings[0].chart.title)).toBe('Growth');
  await p.keyboard.press('Control+z'); await p.keyboard.press('Control+z'); await p.keyboard.press('Control+z'); await expect(p.locator('.xts-drawing-chart')).toHaveCount(0);
});
test('pivot table from the ribbon', async ({ page: p }) => {
  await open(p); await set(p, 'A1', [['Region', 'Rev'], ['N', 1], ['S', 2], ['N', 4]]); await select(p, 'A1'); await cmd(p, 'insertPivot'); await dialog(p).getByRole('button', { name: 'OK' }).click(); await expect(p.locator('.xts-side')).toContainText('PivotTable fields'); await p.locator('.xts-side .xts-check', { hasText: 'Region' }).click(); await p.locator('.xts-side .xts-check', { hasText: 'Rev' }).click(); const all = await p.evaluate(() => { const c = (window as any).sheet.controller, o: any[] = []; c.sheet.each({ r1: 0, c1: 0, r2: 20, c2: 5 }, (x: any) => o.push(x.v)); return o; }); expect(all).toContain(5); expect(all).toContain(7);
});
test('name box jumps and defines names', async ({ page: p }) => {
  await open(p); const b = p.locator('.xts-namebox input'); await b.fill('D10'); await b.press('Enter'); expect(await rng(p)).toEqual([9, 3, 9, 3]); await type(p, '7'); await select(p, 'D10'); await b.fill('Rate'); await b.press('Enter'); await click(p, 'A1'); await type(p, '=Rate*2'); expect(await get(p, 'A1')).toBe(14);
});
test('formula bar edits the active cell', async ({ page: p }) => {
  await open(p); await click(p, 'B2'); const b = p.locator('.xts-fbar-text textarea'); await b.click(); await p.keyboard.type('=2+3'); await p.keyboard.press('Enter'); expect(await get(p, 'B2')).toBe(5);
});
test('protected sheets refuse edits until the password is given', async ({ page: p }) => {
  await open(p); await set(p, 'A1', 1); await click(p, 'A1'); await cmd(p, 'protect'); await dialog(p).getByLabel('Password', { exact: true }).fill('abc'); await dialog(p).getByLabel('Repeat password').fill('abc'); await dialog(p).getByRole('button', { name: 'Protect' }).click(); await expect(dialog(p)).toHaveCount(0, { timeout: 15000 }); await click(p, 'A1'); await type(p, '5'); expect(await get(p, 'A1')).toBe(1); await cmd(p, 'protect'); await dialog(p).getByLabel('Password').fill('nope'); await dialog(p).getByRole('button', { name: 'OK' }).click(); await expect(dialog(p)).toContainText('not correct', { timeout: 15000 }); await dialog(p).getByLabel('Password').fill('abc'); await dialog(p).getByRole('button', { name: 'OK' }).click(); await expect(dialog(p)).toHaveCount(0, { timeout: 15000 }); await click(p, 'A1'); await type(p, '5'); expect(await get(p, 'A1')).toBe(5);
});
test('resize and auto-fit a column', async ({ page: p }) => {
  await open(p); await set(p, 'A1', 'a rather long piece of text'); const q = await at(p, 'A1', 1, 0.5); await p.mouse.move(q.x - 1, q.y - 21); await p.mouse.down(); await p.mouse.move(q.x + 60, q.y - 21, { steps: 4 }); await p.mouse.up(); const w = await p.evaluate(() => (window as any).sheet.sheet.colGeom.size(0)); expect(w).toBeGreaterThan(115); const e = await at(p, 'A1', 1, 0.5); await p.mouse.dblclick(e.x - 1, e.y - 21); expect(await p.evaluate(() => (window as any).sheet.sheet.colGeom.size(0))).not.toBe(w);
});
test('comments and notes', async ({ page: p }) => {
  await open(p); await click(p, 'B2'); await p.keyboard.press('Control+Alt+m'); await p.locator('.xts-side textarea').fill('Please check'); await p.getByRole('button', { name: 'Post' }).click(); await expect(p.locator('.xts-side')).toContainText('Sam Rivera'); await p.getByRole('button', { name: 'Resolve' }).click(); await expect(p.locator('.xts-side')).toContainText('Resolved');
});
test('xlsx export and re-import keeps the workbook', async ({ page: p }) => {
  await open(p, ''); const r = await p.evaluate(async () => { const s = (window as any).sheet, n = s.workbook.sheets.length, b = s.toXlsx(); await s.load(b); const t = s.workbook.sheets[1].meta.tables[0]; return [n, s.workbook.sheets.length, t.views.length, t.columns.find((c: any) => c.name === 'Files').type, s.workbook.sheets[0].meta.drawings.length]; }); expect(r).toEqual([4, 4, 6, 'attachment', 1]);
});
test('bound rows report edits, new and deleted records', async ({ page: p }) => {
  await open(p, 'rows'); await click(p, 'B3'); await type(p, 'Renamed'); await expect.poll(() => p.evaluate(() => (window as any).rows[1].name)).toBe('Renamed'); expect(await p.evaluate(() => (window as any).rows[1].id)).toBe(2);
  await p.evaluate(() => (window as any).setRows((r: any[]) => r.map((x) => (x.id === 3 ? { ...x, price: 99 } : x)))); await expect.poll(() => get(p, 'C4')).toBe(99); expect(await formula(p, 'E4')).toBeTruthy();
  await click(p, 'B22'); await type(p, 'New one'); await expect.poll(() => p.evaluate(() => (window as any).rows.length)).toBe(21); await p.keyboard.press('Control+z'); await expect.poll(() => p.evaluate(() => (window as any).rows.length)).toBe(20);
});
test('read-only mode blocks edits but allows copying', async ({ page: p }) => {
  await open(p, 'readonly'); await click(p, 'B4'); await type(p, '1'); expect(await get(p, 'B4')).toBe(42000); await click(p, 'B4'); await p.keyboard.press('Control+c'); expect(await p.evaluate(() => navigator.clipboard.readText())).toContain('42,000');
});
void drag;
