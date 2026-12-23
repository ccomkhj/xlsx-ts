import { expect, test } from './helpers';
test('two people edit the same workbook', async ({ page: p }) => {
  await p.goto('/?pair'); await p.waitForFunction(() => { const a = (window as any).sheet, b = (window as any).sheet1; return a?.workbook.sheets.length === 4 && b?.workbook.sheets.length === 4 && b.controller.view; });
  const v = (i: string, a: string) => p.evaluate(([i, a]) => (window as any)['sheet' + i].get(a), [i, a]);
  await p.evaluate(() => { const b = (window as any).sheet1; b.select('B12'); b.focus(); }); await p.waitForTimeout(250); expect(await p.evaluate(() => (window as any).sheet.controller.cursors.map((c: any) => [c.name, c.sheet, c.ranges[0].r1]))).toEqual([['Priya Nair', 'Budget', 11]]);
  await p.keyboard.type('typ'); await p.evaluate(() => { const a = (window as any).sheet; a.select('A4'); a.exec('insertRows'); }); await expect.poll(() => v('1', 'A5')).toBe('Payroll'); await p.keyboard.type('ing'); await p.keyboard.press('Enter'); await expect.poll(() => v('', 'B13')).toBe('typing'); // the open editor followed its row
  await p.keyboard.press('Control+z'); await expect.poll(() => v('', 'B13')).toBeCloseTo(64953, 0); expect(await v('', 'A5')).toBe('Payroll');
});
