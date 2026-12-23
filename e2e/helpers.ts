import { test as base, expect, type Page } from '@playwright/test';
export { expect };
/** Fails on any console error or uncaught exception. */
export const test = base.extend<{ page: Page }>({
  page: async ({ page }, use) => { const errs: string[] = []; page.on('pageerror', (e) => errs.push(String(e.stack))); page.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); }); await use(page); expect(errs, 'browser errors').toEqual([]); },
});
export const open = async (p: Page, q = 'empty') => { await p.goto('/?' + q); await p.waitForFunction(() => (window as any).sheet?.controller?.view); };
export const get = (p: Page, a: string) => p.evaluate((x) => (window as any).sheet.get(x), a);
export const text = (p: Page, a: string) => p.evaluate((x) => { const c = (window as any).sheet.controller, m = /([A-Z]+)(\d+)/.exec(x)!; let k = 0; for (const ch of m[1]) k = k * 26 + ch.charCodeAt(0) - 64; return c.text(+m[2] - 1, k - 1); }, a);
export const formula = (p: Page, a: string) => p.evaluate((x) => { const s = (window as any).sheet, m = /([A-Z]+)(\d+)/.exec(x)!; let k = 0; for (const ch of m[1]) k = k * 26 + ch.charCodeAt(0) - 64; return s.workbook.formulaText(s.sheet, +m[2] - 1, k - 1); }, a);
export const select = async (p: Page, a: string) => { await p.evaluate((x) => { const s = (window as any).sheet; s.select(x); s.focus(); }, a); };
/** Client position of a cell's centre. */
export const at = (p: Page, a: string, dx = 0.5, dy = 0.5) => p.evaluate(([x, dx, dy]) => { const c = (window as any).sheet.controller, m = /([A-Z]+)(\d+)/.exec(x as string)!; let k = 0; for (const ch of m[1]) k = k * 26 + ch.charCodeAt(0) - 64; const r = +m[2] - 1, b = c.view.box({ r1: r, r2: r, c1: k - 1, c2: k - 1 }), q = c.view.pointer.client(b.x + b.w * (dx as number), b.y + b.h * (dy as number)); return { x: q.x, y: q.y }; }, [a, dx, dy] as const);
export const click = async (p: Page, a: string, o: any = {}) => { const q = await at(p, a); await p.mouse.click(q.x, q.y, o); };
export const drag = async (p: Page, a: string, b: string, from = [0.5, 0.5]) => { const x = await at(p, a, from[0], from[1]), y = await at(p, b); await p.mouse.move(x.x, x.y); await p.mouse.down(); await p.mouse.move((x.x + y.x) / 2, (x.y + y.y) / 2, { steps: 3 }); await p.mouse.move(y.x, y.y, { steps: 4 }); await p.mouse.up(); };
export const type = async (p: Page, t: string, key = 'Enter') => { await p.keyboard.type(t); if (key) await p.keyboard.press(key); };
export const sel = (p: Page) => p.evaluate(() => (window as any).sheet.controller.nameBox as string);
export const rng = (p: Page) => p.evaluate(() => { const g = (window as any).sheet.controller.range; return [g.r1, g.c1, g.r2, g.c2]; });
export const set = (p: Page, a: string, v: any) => p.evaluate(([x, y]) => (window as any).sheet.set(x, y), [a, v] as const);
