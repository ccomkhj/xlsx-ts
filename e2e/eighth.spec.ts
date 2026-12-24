import { expect, get, open, select, test, type } from './helpers';

const S = (p: any, fn: string, a?: any) => p.evaluate(([f, x]: any) => new Function('s', 'c', 'x', 'return ' + f)((window as any).sheet, (window as any).sheet.controller, x), [fn, a]);

test('a validation formula is written for the active cell and stays right when part of it is cleared', async ({ page: p }) => {
  await open(p); await S(p, "s.sheet.setValues('B1', [[1], [0], [1], [0], [1]])"); await S(p, "c.selectRange({ r1: 0, c1: 0, r2: 4, c2: 0 }, { r: 4, c: 0 })"); await S(p, "s.exec('dialog', 'validation')").catch(() => null); if (!(await p.getByRole('dialog').count())) await S(p, "c.openDialog('validation')");
  const act = await S(p, 'c.sel.active.r'); await p.getByLabel('Allow').selectOption('custom'); await p.getByLabel('Formula', { exact: true }).fill(`=B${act + 1}>0`); await p.getByRole('button', { name: 'OK' }).click(); expect(await S(p, 's.sheet.meta.dv[0].f1')).toBe('B1>0');
  await select(p, 'A3'); await S(p, "c.openDialog('validation')"); await expect(p.getByLabel('Formula', { exact: true })).toHaveValue('=B3>0'); await p.keyboard.press('Escape');
  await select(p, 'A1'); await S(p, "c.openDialog('validation')"); await p.getByRole('dialog').getByRole('button', { name: 'Clear' }).click(); await p.getByRole('button', { name: 'OK' }).click(); expect(await S(p, 's.sheet.meta.dv[0].f1')).toBe('B2>0'); await select(p, 'A3'); await type(p, '5'); expect(await get(p, 'A3')).toBe(5);
});
test('name manager by keyboard: choose, open and rename; formulas follow', async ({ page: p }) => {
  await open(p); await S(p, "s.sheet.setValues('A1', [[1], [2]])"); await S(p, "s.workbook.setWb('names', [{ name: 'Aa', ref: 'Sheet1!$A$1' }, { name: 'Qtys', ref: 'Sheet1!$A$1:$A$2' }])"); await S(p, "s.set('C1', '=SUM(Qtys)')"); await S(p, "c.openDialog('names')");
  await p.getByRole('option', { name: /^Aa/ }).focus(); await p.keyboard.press('ArrowDown'); await expect(p.getByRole('option', { name: /^Qtys/ })).toHaveAttribute('aria-selected', 'true'); await p.keyboard.press('Enter'); await p.getByLabel('Name', { exact: true }).fill('Amounts'); await p.getByRole('button', { name: 'OK' }).click();
  expect(await S(p, 's.workbook.formulaText(s.sheet, 0, 2)')).toBe('=SUM(Amounts)'); expect(await get(p, 'C1')).toBe(3);
});
test('another chart type keeps names, axes and trendlines of its series', async ({ page: p }) => {
  await open(p); await S(p, "s.sheet.setValues('A1', [['K', 'V', 'W'], ['a', 1, 4], ['b', 2, 5], ['c', 3, 7]])"); await select(p, 'A1:C4'); await S(p, "s.exec('insertChart', 'column')"); const ch = () => S(p, 's.sheet.meta.drawings[0].chart'); const id = await S(p, 's.sheet.meta.drawings[0].id');
  await S(p, "c.updateDrawing(x, (d) => ({ ...d, chart: { ...d.chart, series: d.chart.series.map((q, i) => (i ? { ...q, name: 'My costs', secondary: true, trendline: 'linear' } : q)) } }))", id); await S(p, "s.exec('editChart', x)", id); await p.getByLabel('Chart type').selectOption('line'); expect((await ch()).type).toBe('line'); expect((await ch()).series[1]).toMatchObject({ name: 'My costs', secondary: true, trendline: 'linear' });
  await p.getByLabel('Data range').fill('Sheet1!A1:C3'); await p.keyboard.press('Enter'); await expect.poll(async () => (await ch()).series[1].values).toContain('$C$3'); expect((await ch()).series[1]).toMatchObject({ secondary: true, trendline: 'linear' });
});
test('a file can not take the place of bound rows', async ({ page: p }) => {
  await open(p, 'rows'); const was = await S(p, 's.sheet.value(1, 1)'), wb = await S(p, '(window.w0 = s.workbook) && 1'); expect(wb).toBe(1); await S(p, "s.exec('openFile', { file: new File(['a,b'], 'x.csv') })"); await expect(p.getByText("can't take their place")).toBeVisible(); expect(await S(p, 'window.w0 === s.workbook')).toBe(true); expect(await S(p, 's.sheet.value(1, 1)')).toBe(was);
});
test('locking the sheet ends an edit without saving it', async ({ page: p }) => {
  await open(p, 'lab'); await p.evaluate(() => (window as any).setProps({ defaultValue: [[1]] })); await p.waitForFunction(() => (window as any).sheet); await select(p, 'B2'); await p.keyboard.type('abc'); await p.evaluate(() => (window as any).setProps({ defaultValue: [[1]], readOnly: true })); await expect.poll(() => S(p, '!!c.edit')).toBe(false); await p.keyboard.type('x'); await p.keyboard.press('Enter'); expect(await get(p, 'B2')).toBe(null);
});
test('the history panel comes forward again from the very start', async ({ page: p }) => {
  await open(p); for (const [a, v] of [['A1', '1'], ['A2', '2'], ['A3', '3']]) { await select(p, a); await type(p, v); } await S(p, "s.exec('panel', 'history')").catch(() => null); if (!(await p.getByRole('listbox', { name: 'Changes' }).count())) await S(p, "c.openPanel?.('history')"); const l = p.getByRole('listbox', { name: 'Changes' }).getByRole('option'); await expect(l).toHaveCount(3); await l.last().click(); expect(await get(p, 'A1')).toBe(null); await expect(l).toHaveCount(3); await l.first().click(); expect(await get(p, 'A3')).toBe(3);
});
