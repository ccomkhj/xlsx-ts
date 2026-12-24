import { click, expect, get, open, select, set, test } from './helpers';

const ev = (p: any, f: string) => p.evaluate((x: string) => new Function('s', 'c', 'v', 'return ' + x)((window as any).sheet, (window as any).sheet.controller, (window as any).sheet.controller.view), f);
const props = (p: any, f: string) => p.evaluate((x: string) => (window as any).setProps(new Function('return ' + x)()), f);
const tab = (p: any) => p.getByRole('tab', { name: 'Design', exact: true }).click(), theme = (p: any, name: string) => p.locator('.xts-side,.xts-ribbon,.xts-pop').getByRole('button', { name, exact: true }).first();
/** Colour of the canvas at the middle top of a cell. */
const pixel = (p: any, r: number, k: number) => p.evaluate(([r, k]: number[]) => { const v = (window as any).sheet.controller.view, b = v.box({ r1: r, c1: k, r2: r, c2: k }), d = v.bc.getImageData(Math.round((b.x + b.w / 2) * v.dpr), Math.round((b.y + 2) * v.dpr), 1, 1).data; return '#' + [d[0], d[1], d[2]].map((x) => x.toString(16).padStart(2, '0')).join(''); }, [r, k]);
const list = [['Region', 'Q1', 'Q2'], ['North', 12, 15], ['South', 9, 11], ['Total', '=SUM(B2:B3)', '=SUM(C2:C3)']];

test('a theme shows while the pointer rests on it, stays when clicked, and is undone', async ({ page: p }) => {
  await open(p); await click(p, 'A1'); await tab(p); await theme(p, 'Ledger').hover(); await expect.poll(() => pixel(p, 0, 3)).toBe('#fcfefa'); expect(await ev(p, 'c.wb.meta.design')).toBeUndefined();
  await p.mouse.move(600, 500); await expect.poll(() => pixel(p, 0, 3)).toBe('#ffffff'); await theme(p, 'Ledger').click(); await expect(theme(p, 'Ledger')).toHaveAttribute('aria-pressed', 'true'); expect(await ev(p, 'c.wb.meta.design')).toBe('ledger');
  await expect.poll(() => p.locator('.xts-app').evaluate((e) => getComputedStyle(e).getPropertyValue('--xpanel'))).toBe('#e9f2e6'); await p.mouse.move(600, 500); await p.keyboard.press('Control+z'); await expect.poll(() => ev(p, 'c.wb.meta.design')).toBeUndefined(); await expect.poll(() => pixel(p, 0, 3)).toBe('#ffffff');
});
test('the full list opens from the ribbon, and a theme picked there joins the strip', async ({ page: p }) => {
  await open(p); await tab(p); await p.getByRole('button', { name: 'More themes' }).click(); await p.locator('.xts-pop').getByRole('button', { name: 'Midnight', exact: true }).click(); await p.keyboard.press('Escape'); await expect(p.locator('.xts-ribbon').getByRole('button', { name: 'Midnight', exact: true })).toHaveAttribute('aria-pressed', 'true');
  expect(await ev(p, '[v.theme.dark, v.theme.bg]')).toEqual([true, '#101830']);
});
test('cells are decorated around the cursor, and their colours follow the theme', async ({ page: p }) => {
  await open(p); await set(p, 'A1', list); await select(p, 'B2'); await tab(p); await p.getByRole('radio', { name: 'Color 2' }).click(); await p.getByRole('button', { name: 'Banner', exact: true }).click(); await select(p, 'F9'); await expect.poll(() => pixel(p, 0, 0)).toBe('#ed7d31');
  expect(await ev(p, '[s.sheet.style(3, 0).bold, s.sheet.style(1, 0).bold]')).toEqual([true, undefined]); await theme(p, 'Ledger').click(); await p.mouse.move(600, 500); await expect.poll(() => pixel(p, 0, 0)).toBe('#b0432f');
  await select(p, 'A2'); await p.getByRole('button', { name: 'Remove the decoration' }).click(); expect(await ev(p, 's.sheet.style(0, 0).bg')).toBeUndefined(); expect(await get(p, 'B4')).toBe(21);
});
test('a fill colour picked from the theme changes with it; a standard colour stays', async ({ page: p }) => {
  await open(p); await select(p, 'B2'); for (const [cell, k] of [['B2', 4], ['B3', -1]] as const) { await select(p, cell); await p.getByRole('button', { name: 'Fill color options' }).click(); const g = p.locator('.xts-pop .xts-swatches'); await (k < 0 ? g.nth(6).locator('button').nth(1) : g.first().locator('button').nth(k)).click(); }
  expect(await ev(p, '[s.sheet.style(1, 1).bg, s.sheet.style(2, 1).bg]')).toEqual(['theme:4', '#ff0000']); await ev(p, "s.exec('theme', 'lagoon')"); await select(p, 'F9'); await expect.poll(() => pixel(p, 1, 1)).toBe('#0a7583'); expect(await pixel(p, 2, 1)).toBe('#ff0000');
});
test('header and total row can be set by hand, and one’s own colours become a theme', async ({ page: p }) => {
  await open(p); await set(p, 'A1', list); await select(p, 'A1'); await ev(p, "s.exec('design')"); const side = p.locator('.xts-side'); await expect(side.getByLabel('Header row')).toBeChecked(); await side.getByLabel('Total row').uncheck(); await side.getByRole('button', { name: 'Soft', exact: true }).click(); expect(await ev(p, '[s.sheet.style(0, 0).bold, s.sheet.style(3, 0).bold]')).toEqual([true, undefined]);
  await side.getByRole('button', { name: /Colors and font/ }).click(); await side.getByLabel('Accent').fill('#aa3366'); await expect.poll(() => ev(p, 'c.wb.meta.design?.accent')).toBe('#aa3366'); await expect(side.getByRole('button', { name: 'My theme', exact: true })).toHaveAttribute('aria-pressed', 'true'); await side.getByLabel('Paper').fill('#fff4e0'); await expect.poll(() => ev(p, 'v.theme.bg')).toBe('#fff4e0'); expect(await ev(p, 'c.wb.meta.design.accent')).toBe('#aa3366');
});
test('the app can ask for a theme, follow dark mode, limit the choice or keep it', async ({ page: p }) => {
  await open(p, 'lab'); await props(p, "({ theme: 'blossom' })"); await expect.poll(() => ev(p, 'v.theme.bg')).toBe('#fffbfc'); await props(p, "({ theme: 'blossom', mode: 'dark' })"); await expect.poll(() => ev(p, 'v.theme.dark')).toBe(true);
  await props(p, "({ theme: 'blossom', themes: ['slate', { name: 'House', paper: '#fffdf0', ink: '#222222', accent: '#224488' }], onThemeChange: (t) => { window.picked = t; } })"); await tab(p); await expect(p.locator('.xts-ribbon .xts-theme')).toHaveText([/Default/, /Slate/, /House/]); await theme(p, 'House').click(); await expect.poll(() => ev(p, 'v.theme.bg')).toBe('#fffdf0'); expect(await p.evaluate(() => (window as any).picked.name)).toBe('House');
  await props(p, "({ theme: 'blossom', themes: false })"); await expect.poll(() => ev(p, 'v.theme.bg')).toBe('#fffbfc'); await expect(p.locator('.xts-ribbon .xts-theme')).toHaveCount(0); await props(p, "({ theme: 'nonsense' })"); await expect.poll(() => ev(p, 'v.theme.bg')).toBe('#fffdf0');
});
test('inside a page, a theme brings its paper and font and turns dark with the page', async ({ page: p }) => {
  await open(p, 'cells'); await props(p, "({ theme: 'manuscript' })"); await expect.poll(() => ev(p, 'v.theme.bg')).toBe('#fdfcf8'); expect(await ev(p, 'v.theme.font')).toContain('Palatino'); await p.evaluate(() => { const d = document.querySelector('#page') as HTMLElement; d.style.background = '#101010'; d.style.color = 'white'; }); await expect.poll(() => ev(p, 'v.theme.dark')).toBe(true);
  await click(p, 'A1'); await p.keyboard.press('Shift+ArrowRight'); await p.locator('.xts-bar').getByRole('button', { name: 'Design', exact: true }).click(); await p.locator('.xts-pop').getByRole('button', { name: 'Tiles', exact: true }).click(); expect(await ev(p, 's.sheet.style(0, 0).bg')).toContain('theme:4'); await p.locator('.xts-bar').getByRole('button', { name: 'Design', exact: true }).click(); await p.getByRole('button', { name: 'Themes and more' }).click(); await expect(p.locator('.xts-side')).toBeVisible();
});
test('a picture lies behind the cells; one from another site loads only when allowed', async ({ page: p }) => {
  await open(p); let asked = 0; await p.route('https://pictures.example/**', (r) => { asked++; return r.abort(); }); const red = "data:image/svg+xml," + encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" width="40" height="40"><path fill="#f00" d="M0 0h40v40H0z"/></svg>');
  await p.evaluate((u) => { (window as any).sheet.exec('background', u); (window as any).sheet.exec('backgroundStrength', 1); }, red); await expect.poll(() => pixel(p, 5, 3)).toBe('#ff0000'); await ev(p, "s.exec('background', 'https://pictures.example/a.png')"); await expect.poll(() => pixel(p, 5, 3)).toBe('#ffffff'); await p.waitForTimeout(200); expect(asked).toBe(0);
});
test('a view-only spreadsheet offers no design tools, and still shows its theme', async ({ page: p }) => {
  await open(p, 'lab'); await props(p, "({ readOnly: true, theme: 'ledger' })"); await expect.poll(() => ev(p, 'v.theme.bg')).toBe('#fcfefa'); await ev(p, "s.exec('theme', 'midnight')"); await ev(p, "s.exec('decorate', 'clean')"); expect(await ev(p, 'c.wb.meta.design')).toBeUndefined(); await tab(p).catch(() => {}); await expect(p.locator('.xts-theme')).toHaveCount(0);
});
