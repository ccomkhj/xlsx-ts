import { expect, get, open, select, test } from './helpers';

const S = (p: any, fn: string, a?: any) => p.evaluate(([f, x]: any) => new Function('s', 'c', 'x', 'return ' + f)((window as any).sheet, (window as any).sheet.controller, x), [fn, a]);
const cell = async (p: any, a: string) => { const b = await S(p, "(() => { const g = window.api.parseRange(x), v = c.view, b = v.box(g), o = document.querySelector('.xts-grid').getBoundingClientRect(); return [o.x + b.x + b.w / 2, o.y + b.y + b.h / 2]; })()", a); return b as [number, number]; };
const click = async (p: any, a: string, o?: any) => { const [x, y] = await cell(p, a); await p.mouse.click(x, y, o); };
const pivots = async (p: any) => { await open(p); await S(p, "s.sheet.setValues('A1', [['Reg', 'Mon', 'Cost'], ['E', 1, 10], ['E', 2, 20], ['W', 1, 5], ['W', 2, 6]])"); await S(p, "[['p', 'PT1', 0, 'Reg'], ['q', 'PT2', 8, 'Mon']].forEach(([id, name, r, f]) => window.api.savePivot(s.workbook, s.sheet, { id, name, source: 'Sheet1!$A$1:$C$5', r, c: 5, rows: [{ field: f }], cols: [], values: [{ field: 'Cost', agg: 'sum' }], filters: [] }))"); };

test('Ctrl+Shift+V pastes the exact values, with blanks, more than once', async ({ page: p }) => {
  await open(p); await S(p, "s.set('A1', '=1/3')"); await S(p, "s.sheet.setValues('A2', [[\"'007\"], [null]])"); await S(p, "window.api.setStyle(s.sheet, [{ r1: 0, c1: 0, r2: 0, c2: 0 }], { nf: '0%' })"); await S(p, "s.sheet.setValues('C1', [[9], [9], [9], [9]])"); await S(p, "s.sheet.setValues('E1', [[9], [9], [9]])");
  await select(p, 'A1:A3'); await p.keyboard.press('Control+c'); await select(p, 'C1'); await p.keyboard.press('Control+Shift+v'); await expect.poll(() => get(p, 'C1')).toBe(1 / 3); expect(await get(p, 'C2')).toBe(await get(p, 'A2')); expect(await get(p, 'C3')).toBe(null); expect(await get(p, 'C4')).toBe(9); expect(await S(p, "s.workbook.formulaText(s.sheet, 0, 2)")).toBeFalsy();
  await select(p, 'E1'); await p.keyboard.press('Control+Shift+v'); await expect.poll(() => get(p, 'E1')).toBe(1 / 3);
});
test('the PivotTable field list comes with the selection, follows it and can be closed and opened', async ({ page: p }) => {
  await pivots(p); const side = p.getByRole('complementary', { name: 'PivotTable fields' }), id = () => S(p, 'c.panel && c.panel.id'); await click(p, 'F2'); await expect(side).toBeVisible(); expect(await id()).toBe('p'); await click(p, 'F10'); await expect.poll(id).toBe('q'); await click(p, 'A1'); await expect(side).toHaveCount(0);
  await click(p, 'F2'); await side.getByRole('button', { name: 'Close panel' }).click(); await click(p, 'F3'); await expect(side).toHaveCount(0); await click(p, 'F3', { button: 'right' }); await p.getByRole('menuitem', { name: 'Show field list' }).click(); await expect(side).toBeVisible(); expect(await id()).toBe('p');
});
test('a deleted slicer leaves no hidden filter behind', async ({ page: p }) => {
  await pivots(p); await S(p, "s.workbook.setMeta(s.sheet, 'drawings', [{ id: 'd', kind: 'slicer', anchor: { r: 14, c: 0, dx: 0, dy: 0, w: 150, h: 120 }, slicer: { pivots: ['p'], field: 'Mon' } }])"); await p.getByRole('group', { name: 'Mon' }).getByRole('button', { name: '1', exact: true }).click(); await expect.poll(() => get(p, 'G4')).toBe(15);
  await S(p, "c.removeDrawing('d')"); await expect(p.locator('.xts-toast', { hasText: 'still filtered by Mon' })).toBeVisible(); await click(p, 'F2'); await p.getByRole('button', { name: 'Clear the filter on Mon' }).click(); await expect.poll(() => get(p, 'G4')).toBe(41);
});
test('names: relative to the selected cell, and not the name of a table', async ({ page: p }) => {
  await open(p); await S(p, "s.sheet.setValues('A1', [['H'], [1], [2], [40]])"); await S(p, "window.api.createTable(s.sheet, window.api.parseRange('A1:A4'), { name: 'Table1' })"); await select(p, 'C2'); await S(p, "s.exec('defineName')"); const d = p.getByRole('dialog', { name: 'New name' }); await d.getByLabel('Name', { exact: true }).fill('Table1'); await expect(d.getByText('already in use')).toBeVisible(); await expect(d.getByRole('button', { name: 'OK' })).toBeDisabled();
  await d.getByLabel('Name', { exact: true }).fill('Two'); await d.getByLabel('Refers to').fill('=Sheet1!A2'); await d.getByRole('button', { name: 'OK' }).click(); await S(p, "s.set('C4', '=Two')"); expect(await get(p, 'C4')).toBe(40); await select(p, 'D3'); await S(p, "s.exec('names')"); await expect(p.getByRole('option', { name: /^Two/ })).toContainText('Sheet1!B3');
});
test('what is typed is kept when the page is clicked, and a formula goes on where it was', async ({ page: p }) => {
  await open(p, 'lab'); await p.evaluate(() => { const b = document.createElement('input'); b.id = 'host'; b.style.cssText = 'position:fixed;right:0;bottom:0;z-index:99999;width:90px'; document.body.append(b); }); await click(p, 'B2'); await p.keyboard.type('half'); await p.click('#host'); expect(await get(p, 'B2')).toBe('half'); expect(await p.evaluate(() => document.activeElement!.id)).toBe('host');
  await click(p, 'B3'); await p.keyboard.type('=1+'); await p.click('#host'); expect(await S(p, 'c.edit.text')).toBe('=1+'); await click(p, 'A5'); await p.keyboard.type('+5'); await p.keyboard.press('Enter'); expect(await S(p, 's.workbook.formulaText(s.sheet, 2, 1)')).toBe('=1+A5+5'); expect(await p.inputValue('#host')).toBe('');
});
test('the keyboard stays with the cells when the first sheet changes', async ({ page: p }) => {
  await open(p); await select(p, 'A1'); await p.keyboard.press('Shift+F11'); await p.keyboard.type('hello'); await p.keyboard.press('Enter'); expect(await get(p, 'A1')).toBe('hello'); expect(await S(p, 's.workbook.sheets.length')).toBe(2);
  await p.locator('.xts-sheet').last().click({ button: 'right' }); await p.getByRole('menuitem', { name: 'Move left' }).click(); await expect.poll(() => p.evaluate(() => !!document.activeElement!.closest('.xts-grid'))).toBe(true);
});
test('drill-down fits its columns; Shift+F8 adds; a function without arguments is refused', async ({ page: p }) => {
  await pivots(p); await S(p, "s.set('C2', 123456789012)"); await S(p, "s.exec('refresh')"); await select(p, 'G2'); await S(p, "s.exec('openCell')"); expect(await S(p, 's.sheet.colGeom.size(2)')).toBeGreaterThan(80); await p.keyboard.press('Control+z');
  await select(p, 'A1'); await p.keyboard.press('Shift+F8'); await p.keyboard.press('ArrowRight'); await p.keyboard.press('ArrowRight'); await p.keyboard.press('Shift+ArrowDown'); expect(await S(p, 'c.sel.ranges.map((g) => window.api.rangeName(g))')).toEqual(['A1', 'C1:C2']); await p.keyboard.press('Escape'); await select(p, 'D8'); await p.keyboard.type('=SUM()'); await p.keyboard.press('Enter'); await expect(p.getByRole('dialog')).toContainText('SUM needs');
});
test('screen readers hear the size of a selection and the chosen suggestion; a closed record returns to its card', async ({ page: p }) => {
  await open(p); await S(p, "c.selectRange(window.api.parseRange('B2:C5'))"); await expect(p.locator('#xts-live')).toContainText('B2 to C5 selected, 4 by 2'); await select(p, 'A1'); await p.keyboard.type('=SU'); await p.keyboard.press('ArrowDown'); await expect(p.locator('.xts-assist .xts-sr')).toContainText(', 2 of ');
  await open(p, ''); await p.click('.xts-sheet:has-text("Projects")'); await p.locator('.xts-vtab', { has: p.locator('svg') }).filter({ hasText: /board|kanban/i }).first().click(); const card = p.locator('.xts-kcard').nth(1), r = await card.getAttribute('data-r'); await card.focus(); await p.keyboard.press('Enter'); await expect(p.getByRole('dialog')).toBeVisible(); await p.keyboard.press('Escape'); await expect.poll(() => p.evaluate(() => document.activeElement!.getAttribute('data-r'))).toBe(r);
});
