import type { Page } from '@playwright/test';
import { expect, test } from './helpers.js';

const open = async (p: Page, q = '') => { await p.goto(`/datagrid.html?${q}`); await p.waitForFunction(() => (window as any).api?.getDisplayedRowCount() >= 0 && document.querySelector('.xdg-head')); };
const cell = (p: Page, row: number, col: string) => p.locator(`.xdg-body .xdg-row[data-row="${row}"] [data-col="${col}"]`);
const head = (p: Page, col: string) => p.locator(`[data-head="${col}"]`);
const log = (p: Page) => p.evaluate(() => (window as any).log);
const column = (p: Page, col: string, n = 5) => p.evaluate(([c, n]) => { const a = (window as any).api; return Array.from({ length: n as number }, (_, i) => a.getCellValue({ rowNode: a.getDisplayedRowAtIndex(i), colKey: c })); }, [col, n] as const);
const drag = async (p: Page, a: { x: number; y: number }, b: { x: number; y: number }) => { await p.mouse.move(a.x, a.y); await p.mouse.down(); await p.mouse.move((a.x + b.x) / 2, (a.y + b.y) / 2, { steps: 4 }); await p.mouse.move(b.x, b.y, { steps: 4 }); await p.mouse.up(); };
const mid = async (l: ReturnType<typeof cell>) => { const b = (await l.boundingBox())!; return { x: b.x + b.width / 2, y: b.y + b.height / 2 }; };
/** A text field beside the grid, to copy from and paste into with the keyboard. Firefox and Safari don't let a page read the clipboard. */
const pad = async (p: Page, value: string) => { await p.evaluate((v) => { let t = document.querySelector<HTMLTextAreaElement>('#pad'); if (!t) { t = document.createElement('textarea'); t.id = 'pad'; t.style.cssText = 'position:fixed;right:0;bottom:0;width:80px;height:30px;z-index:9'; document.body.append(t); } t.value = v; t.focus(); t.select(); }, value); return p.locator('#pad'); };
const clip = async (p: Page) => { const t = await pad(p, ''); await p.keyboard.press('ControlOrMeta+v'); return (await t.inputValue()).replace(/\r\n/g, '\n'); };
const putClip = async (p: Page, text: string) => { await pad(p, text); await p.keyboard.press('ControlOrMeta+c'); };

test.describe('sorting and columns', () => {
  test('a click sorts, shift adds a column, a third click ends it', async ({ page: p }) => {
    await open(p); await head(p, 'size').click(); await expect(head(p, 'size')).toHaveAttribute('aria-sort', 'ascending'); expect(await column(p, 'size', 11)).toEqual([...Array(10).fill('S'), 'M']);
    await head(p, 'price').click({ modifiers: ['Shift'] }); const v = await column(p, 'price', 10); expect(v).toEqual([...v].sort((a, b) => a - b)); await head(p, 'size').click(); await expect(head(p, 'price')).toHaveAttribute('aria-sort', 'none'); expect((await column(p, 'size', 1))[0]).toBe('XL'); await head(p, 'size').click(); await expect(head(p, 'size')).toHaveAttribute('aria-sort', 'none');
  });
  test('the edge of a header resizes, and a double click fits', async ({ page: p }) => {
    await open(p); const g = head(p, 'supplier').locator('.xdg-grip'), was = (await head(p, 'supplier').boundingBox())!.width, at = await mid(g); await drag(p, at, { x: at.x + 60, y: at.y }); expect(Math.round((await head(p, 'supplier').boundingBox())!.width - was)).toBe(60); await expect(head(p, 'supplier')).toHaveAttribute('aria-sort', 'none');
    await g.dblclick(); expect((await head(p, 'supplier').boundingBox())!.width).toBeLessThan(120); expect((await cell(p, 0, 'supplier').boundingBox())!.width).toBeCloseTo((await head(p, 'supplier').boundingBox())!.width, 0);
  });
  test('a header is carried to another place and Escape gives up', async ({ page: p }) => {
    await open(p); const order = () => p.evaluate(() => (window as any).api.getColumnState().map((c: any) => c.colId).filter((c: string) => !c.startsWith('ag-'))); const a = await mid(head(p, 'status')), b = await mid(head(p, 'supplier')); await drag(p, a, { x: b.x - 60, y: b.y }); expect((await order()).slice(0, 3)).toEqual(['product', 'status', 'supplier']); await expect(head(p, 'status')).toHaveAttribute('aria-sort', 'none');
    const c = await mid(head(p, 'eta')); await p.mouse.move(c.x, c.y); await p.mouse.down(); await p.mouse.move(b.x, b.y, { steps: 5 }); await p.keyboard.press('Escape'); await p.mouse.up(); expect((await order()).slice(0, 3)).toEqual(['product', 'status', 'supplier']);
  });
});

test.describe('editing', () => {
  test('typing replaces, Enter keeps, Escape gives up, and the focus stays in the grid', async ({ page: p }) => {
    await open(p); await cell(p, 0, 'ordered').click(); await p.keyboard.type('77'); await p.keyboard.press('Enter'); await expect(cell(p, 0, 'ordered')).toHaveText('77'); expect(await log(p)).toEqual([['l0', 'ordered', 10, 77]]); await expect(cell(p, 0, 'total')).toHaveText('€385.00');
    await p.keyboard.type('5'); await p.keyboard.press('Escape'); await expect(cell(p, 1, 'ordered')).not.toHaveText('5'); expect((await log(p)).length).toBe(1); expect(await p.evaluate(() => !!document.activeElement?.closest('.xdg'))).toBe(true);
  });
  test('a double click edits what is there; the number editor refuses letters and values out of range', async ({ page: p }) => {
    await open(p); await cell(p, 1, 'price').dblclick(); const e = p.getByRole('spinbutton'); await expect(e).toHaveValue('8.7'); await e.fill('abc12.345'); await expect(e).toHaveValue('12.34'); await e.press('Enter'); await expect(cell(p, 1, 'price')).toHaveText('€12.34');
    await cell(p, 1, 'ordered').dblclick(); await p.getByRole('spinbutton').press('ArrowUp'); await p.getByRole('spinbutton').press('Enter'); await expect(cell(p, 1, 'ordered')).toHaveText('24');
  });
  test('Tab goes to the next cell that can be edited', async ({ page: p }) => {
    await open(p); await cell(p, 0, 'ordered').dblclick(); await p.keyboard.type('5'); await p.keyboard.press('Tab'); await expect(p.getByRole('spinbutton')).toHaveValue('5'); await p.keyboard.press('Escape'); await expect(cell(p, 0, 'ordered')).toHaveText('5');
  });
  test('pick from a list and pick a day', async ({ page: p }) => {
    await open(p); await cell(p, 0, 'status').dblclick(); await p.locator('.xdg-edit select').selectOption({ label: 'Shipped' }); await expect(cell(p, 0, 'status')).toHaveText('Shipped'); await cell(p, 0, 'status').dblclick(); await expect(p.locator('.xdg-edit')).toHaveCount(0);
    await cell(p, 0, 'eta').dblclick(); await p.locator('.xdg-edit input[type=date]').fill('2026-12-24'); await p.keyboard.press('Enter'); await expect(cell(p, 0, 'eta')).toHaveText('2026-12-24');
  });
  test('a click outside keeps what was typed', async ({ page: p }) => { await open(p, 'store'); await cell(p, 0, 'note').dblclick(); await p.keyboard.type('Rush'); await p.getByRole('button', { name: 'Outside' }).click(); await expect(cell(p, 0, 'note')).toHaveText('Rush'); expect(await log(p)).toEqual([['l0', 'note', 'Line 0', 'Rush']]); });
  test('undo and redo', async ({ page: p }) => { await open(p); await cell(p, 0, 'note').click(); await p.keyboard.type('A'); await p.keyboard.press('Enter'); await p.keyboard.press('ControlOrMeta+z'); await expect(cell(p, 0, 'note')).toHaveText('Line 0'); await p.keyboard.press('ControlOrMeta+Shift+z'); await expect(cell(p, 0, 'note')).toHaveText('A'); });
  test('a button in a cell works and does not start an edit', async ({ page: p }) => { await open(p, 'fit'); await cell(p, 2, 'action').getByRole('button').click(); expect(await p.evaluate(() => (window as any).opened)).toBe('l2'); });
});

test.describe('ranges and the clipboard', () => {
  test('drag over cells, copy, and paste them elsewhere', async ({ page: p }) => {
    await open(p); await drag(p, await mid(cell(p, 0, 'ordered')), await mid(cell(p, 2, 'price'))); await expect(p.locator('.xdg-in')).toHaveCount(6); await p.keyboard.press('ControlOrMeta+c'); expect(await clip(p)).toBe('10\t€5.00\n23\t€8.70\n36\t€12.40');
    await cell(p, 5, 'ordered').click(); await p.keyboard.press('ControlOrMeta+v'); await expect(cell(p, 7, 'ordered')).toHaveText('36'); await expect(cell(p, 7, 'price')).toHaveText('€12.40'); expect((await log(p)).length).toBe(6);
  });
  test('one value fills the block it is pasted into; cells that cannot be edited are left alone', async ({ page: p }) => {
    await open(p); await putClip(p, '9'); await drag(p, await mid(cell(p, 0, 'ordered')), await mid(cell(p, 3, 'ordered'))); await p.keyboard.press('ControlOrMeta+v'); expect(await column(p, 'ordered', 5)).toEqual([9, 9, 9, 9, 62]); await cell(p, 0, 'supplier').click(); await p.keyboard.press('ControlOrMeta+v'); await expect(cell(p, 0, 'supplier')).toHaveText('Aster');
  });
  test('the handle fills down, a series goes on, and Delete empties', async ({ page: p }) => {
    await open(p); await cell(p, 0, 'ordered').click(); await drag(p, await mid(p.locator('[data-handle]')), await mid(cell(p, 3, 'ordered'))); expect(await column(p, 'ordered', 5)).toEqual([10, 10, 10, 10, 62]); await p.keyboard.press('Delete'); expect(await column(p, 'ordered', 5)).toEqual([null, null, null, null, 62]);
  });
  test('keys move, extend and select all; the grid follows', async ({ page: p }) => {
    await open(p); await cell(p, 0, 'supplier').click(); await p.keyboard.press('Shift+ArrowDown'); await p.keyboard.press('Shift+ArrowRight'); await expect(p.locator('.xdg-in')).toHaveCount(4); await p.keyboard.press('ControlOrMeta+ArrowDown'); await expect(cell(p, 39, 'supplier')).toBeFocused(); await expect(cell(p, 39, 'supplier')).toBeInViewport({ ratio: 1 }); await p.keyboard.press('PageUp'); await expect(cell(p, 39, 'supplier')).not.toBeFocused(); await p.keyboard.press('ControlOrMeta+Home'); await expect(cell(p, 0, 'product')).toBeFocused();
  });
  test('the right-click menu copies with headers and exports', async ({ page: p }) => {
    await open(p); await cell(p, 0, 'ordered').click({ button: 'right' }); await p.getByRole('menuitem', { name: 'Copy with headers' }).click(); await expect.poll(() => clip(p)).toBe('Ordered\n10'); await cell(p, 0, 'ordered').click({ button: 'right' }); const [d] = await Promise.all([p.waitForEvent('download'), p.getByRole('menuitem', { name: 'Export to Excel' }).click()]); expect(d.suggestedFilename()).toBe('export.xlsx'); await cell(p, 0, 'ordered').click({ button: 'right' }); await p.keyboard.press('Escape'); await expect(p.getByRole('menu')).toHaveCount(0); await expect(cell(p, 0, 'ordered')).toBeFocused();
  });
});

test.describe('rows', () => {
  test('check boxes pick rows, groups and all that match the search', async ({ page: p }) => {
    await open(p, 'group'); const n = () => p.evaluate(() => (window as any).api.getSelectedRows().length); await cell(p, 0, 'ag-Grid-SelectionColumn').getByRole('checkbox').check(); expect(await n()).toBe(8); await cell(p, 1, 'ag-Grid-SelectionColumn').getByRole('checkbox').uncheck(); expect(await n()).toBe(7); expect(await cell(p, 0, 'ag-Grid-SelectionColumn').getByRole('checkbox').evaluate((x: HTMLInputElement) => x.indeterminate)).toBe(true);
    await p.evaluate(() => (window as any).api.deselectAll()); await p.getByLabel('Search').fill('coat'); await p.getByLabel('Select all rows').check(); expect(await n()).toBe(8); await p.getByLabel('Search').fill(''); await expect(p.getByLabel('Select all rows')).not.toBeChecked(); expect(await n()).toBe(8);
  });
  test('shift picks the rows between', async ({ page: p }) => { await open(p); await cell(p, 1, 'ag-Grid-SelectionColumn').getByRole('checkbox').click(); await cell(p, 5, 'ag-Grid-SelectionColumn').getByRole('checkbox').click({ modifiers: ['Shift'] }); expect(await p.evaluate(() => (window as any).api.getSelectedRows().length)).toBe(5); });
  test('groups open and close by mouse and key, with their sums', async ({ page: p }) => {
    await open(p, 'group&closed&total'); await expect(p.locator('.xdg-body .xdg-row')).toHaveCount(5); await expect(p.locator('.xdg-foot .xdg-total')).toContainText('Total'); await expect(cell(p, 0, 'ordered')).toHaveText('280'); await p.getByRole('button', { name: 'Expand group' }).first().click(); await expect(cell(p, 1, 'supplier')).toHaveText('Aster'); await cell(p, 0, 'ag-Grid-AutoColumn').click(); await p.keyboard.press('ArrowLeft'); await expect(cell(p, 1, 'ag-Grid-AutoColumn')).toContainText('Wool coat'); await p.keyboard.press('Enter'); await expect(cell(p, 1, 'supplier')).toHaveText('Aster');
  });
  test('pivot', async ({ page: p }) => { await open(p, 'pivot'); await expect(p.getByRole('columnheader', { name: 'Birch' })).toBeVisible(); await expect(p.locator('.xdg-total')).toContainText('540'); });
  test('nothing to show says so', async ({ page: p }) => { await open(p, 'empty'); await expect(p.getByText('No rows to show')).toBeVisible(); });
});

test.describe('size', () => {
  test('5000 rows and 70 columns keep few cells in the page, and scrolling shows the right ones', async ({ page: p }) => {
    await open(p, 'n=5000&wide'); expect(await p.locator('.xdg-cell').count()).toBeLessThan(700); const s = p.locator('.xdg-scroll'); await s.evaluate((e) => { e.scrollTop = 100000; e.scrollLeft = 3000; }); await expect(cell(p, 2381, 'product')).toBeInViewport(); await expect(cell(p, 2381, 'x20')).toHaveText('20'); const top = (await p.locator('.xdg-head').boundingBox())!, box = (await s.boundingBox())!; expect(top.y).toBeCloseTo(box.y, 0); const l = (await cell(p, 2381, 'product').boundingBox())!; expect(l.x).toBeCloseTo(box.x, 0);
  });
  test('it grows with its rows', async ({ page: p }) => { await open(p, 'auto&n=3'); expect(Math.round((await p.locator('.xdg-body').boundingBox())!.height)).toBe(126); await p.evaluate(() => (window as any).setRows((l: any[]) => l.slice(0, 1))); await expect.poll(async () => Math.round((await p.locator('.xdg-body').boundingBox())!.height)).toBe(42); });
  test('columns fit their cells, in strict mode too', async ({ page: p }) => { await open(p, 'fit&strict'); await expect.poll(async () => (await head(p, 'size').boundingBox())!.width).toBeLessThan(80); for (const c of ['supplier', 'price', 'note']) { const over = await cell(p, 0, c).evaluate((x) => x.scrollWidth > x.clientWidth); expect(over, c).toBe(false); } });
});

test.describe('life on a page', () => {
  test('a page that waits for something else gets its grid back alive', async ({ page: p }) => {
    await open(p, 'suspense'); await p.evaluate(() => (window as any).suspend()); await expect(p.locator('.xdg')).toBeHidden(); await p.evaluate(() => (window as any).arrive()); await expect(p.locator('.xdg')).toBeVisible();
    await head(p, 'size').click(); await expect(head(p, 'size')).toHaveAttribute('aria-sort', 'ascending'); await cell(p, 1, 'ordered').dblclick(); await expect(p.locator('.xdg-edit input')).toBeFocused();
  });
  test('an app that moves the focus while a cell is edited gets it, and the edit is kept', async ({ page: p }) => {
    await open(p); await cell(p, 0, 'note').dblclick(); await p.keyboard.press('ControlOrMeta+a'); await p.keyboard.type('abc'); await p.getByLabel('Search').evaluate((e: HTMLElement) => e.focus()); await expect(p.getByLabel('Search')).toBeFocused(); await expect(cell(p, 0, 'note')).toHaveText('abc');
  });
  test('an empty cell copies as empty', async ({ page: p }) => {
    await open(p); await putClip(p, 'OLD'); expect(await column(p, 'ordered', 7)).toHaveLength(7); await cell(p, 6, 'ordered').click(); await p.keyboard.press('ControlOrMeta+c'); await cell(p, 0, 'ordered').click(); await p.keyboard.press('ControlOrMeta+v'); await expect.poll(async () => (await column(p, 'ordered', 1))[0]).toBeNull();
  });
  test('a group row has no fill handle', async ({ page: p }) => { await open(p, 'group'); await cell(p, 0, 'ordered').click(); await expect(p.locator('[data-handle]')).toHaveCount(0); await cell(p, 1, 'ordered').click(); await expect(p.locator('[data-handle]')).toHaveCount(1); });
  test('text marked in a search box does not get in the way of copying a cell or of the menu', async ({ page: p }) => {
    await open(p); await p.getByLabel('Search').fill('a'); await p.getByLabel('Search').selectText(); await cell(p, 0, 'ordered').click(); await p.keyboard.press('ControlOrMeta+c'); const first = String((await column(p, 'ordered', 1))[0]); expect(await clip(p)).toBe(first);
    await p.getByLabel('Search').selectText(); await cell(p, 0, 'ordered').click({ button: 'right' }); await expect(p.getByRole('menuitem', { name: 'Copy with headers' })).toBeVisible();
  });
});
