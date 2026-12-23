import { click, expect, get, open, test, type } from './helpers';
/** `state.rows` is what a parent would hold; `take` decides what it does with an edit. */
const bind = (p: any, setup: string) => p.evaluate((src: string) => { const w = window as any; w.log = []; w.render = () => w.setProps({ ...w.state, onRowsChange: (n: any[], ch: any) => { w.log.push(ch); if (w.take) return w.take(n, ch); w.state.rows = n; w.render(); } }); w.take = null; new Function(src)(); w.render(); }, setup);
const st = (p: any) => p.evaluate(() => (window as any).state.rows), run = (p: any, src: string) => p.evaluate((x: string) => new Function(x)(), src), log = (p: any) => p.evaluate(() => (window as any).log.map((c: any) => [c.added, c.updated, c.removed])), hist = (p: any) => p.evaluate(() => (window as any).sheet.workbook.undoStack.length);
const col = (...f: string[]) => JSON.stringify(f.map((field) => ({ field }))), UK = 'getRowId:(r)=>r.id';

test('undo gives a deleted record back whole', async ({ page: p }) => {
  await open(p, 'lab'); await bind(p, `window.state={rows:[{id:'u1',name:'Ann',x:{k:1}},{id:'u2',name:'Bob'},{id:'u3',name:'Bob'}],columns:${col('name')},${UK}}`); await expect.poll(() => get(p, 'A2')).toBe('Ann');
  for (const cmd of ['sheet.select("A2:A3");sheet.exec("deleteRows")', 'api.deleteRecords(sheet.sheet,sheet.sheet.meta.tables[0].id,[1,2])', 'sheet.set("C2","side");api.deleteRecords(sheet.sheet,sheet.sheet.meta.tables[0].id,[1,2])']) { await run(p, cmd); await expect.poll(async () => (await st(p)).length).toBe(1); await run(p, 'sheet.undo()'); await expect.poll(() => st(p)).toEqual([{ id: 'u1', name: 'Ann', x: { k: 1 } }, { id: 'u2', name: 'Bob' }, { id: 'u3', name: 'Bob' }]); }
  await run(p, 'sheet.select("A2"); sheet.exec("sort", true)'); await expect.poll(async () => (await st(p)).map((r: any) => r.id)).toEqual(['u2', 'u3', 'u1']);
});
test('rows inserted above the table leave records alone; pasting shifted values keeps identities', async ({ page: p }) => {
  await open(p, 'lab'); await bind(p, `window.state={rows:[{id:1,n:1},{id:2,n:2},{id:3,n:3}],columns:${col('n')}}`); await expect.poll(() => get(p, 'A2')).toBe(1); await run(p, 'api.insertAxis(sheet.sheet,"row",0,2)'); expect(await log(p)).toEqual([]); await click(p, 'A5'); await type(p, '9'); await expect.poll(() => st(p)).toEqual([{ id: 1, n: 1 }, { id: 2, n: 9 }, { id: 3, n: 3 }]);
  await run(p, 'sheet.workbook.setRange(sheet.sheet,3,0,[[9],[3],[4]])'); await expect.poll(() => st(p)).toEqual([{ id: 1, n: 9 }, { id: 2, n: 3 }, { id: 3, n: 4 }]);
});
test('rows and columns may arrive later and change', async ({ page: p }) => {
  await open(p, 'lab'); await bind(p, `window.state={rows:undefined}`); await run(p, `state.rows=[{a:1,b:5},{a:2,b:6}];render()`); await expect.poll(() => get(p, 'A2')).toBe(1);
  await run(p, `state.columns=${col('a')};render()`); await expect.poll(() => get(p, 'B2')).toBe(null); await click(p, 'A2'); await type(p, '7'); await expect.poll(async () => (await st(p))[0]).toEqual({ a: 7, b: 5 }); await run(p, `state.columns=${col('a', 'b')};render()`); await expect.poll(() => get(p, 'B3')).toBe(6);
});
test('equal rows in new objects keep undo; server values are taken over cell by cell', async ({ page: p }) => {
  await open(p, 'lab'); await bind(p, `window.state={rows:[{id:1,a:1,s:'x'},{id:2,a:2,s:'y'}],columns:${col('id', 'a', 's')},${UK}}; window.take=(n)=>{state.rows=n.map((r)=>({...r,s:r.s.toUpperCase()}));render()}`); await expect.poll(() => get(p, 'B2')).toBe(1); await click(p, 'B2'); await type(p, '5'); await expect.poll(() => get(p, 'C2')).toBe('X'); expect(await hist(p)).toBe(1); await p.keyboard.press('Control+z'); await expect.poll(async () => (await st(p))[0]).toEqual({ id: 1, a: 1, s: 'X' });
});
test('a refused edit is taken back', async ({ page: p }) => {
  await open(p, 'lab'); await bind(p, `window.state={rows:[{a:1},{a:2}],columns:${col('a')}}; window.take=()=>false`); await expect.poll(() => get(p, 'A2')).toBe(1); await click(p, 'A2'); await type(p, '99'); await expect.poll(() => get(p, 'A2')).toBe(1); expect(await hist(p)).toBe(0); expect(await p.evaluate(() => (window as any).log.length)).toBe(1); await run(p, 'take=null'); await click(p, 'A3'); await type(p, '5'); await expect.poll(() => st(p)).toEqual([{ a: 1 }, { a: 5 }]);
});
test('the newest validate is used', async ({ page: p }) => {
  await open(p, 'lab'); await bind(p, `window.max=10; window.cols=(m)=>[{field:'a',validate:(v)=>v>m?'too big':null}]; window.state={rows:[{a:1}],columns:cols(10)}`); await expect.poll(() => get(p, 'A2')).toBe(1); await run(p, 'state.columns=cols(100);render()'); await click(p, 'A2'); await type(p, '50'); expect(await get(p, 'A2')).toBe(50); await click(p, 'A2'); await type(p, '500'); expect(await get(p, 'A2')).toBe(50);
});
test('big integers and dates with a time zone survive', async ({ page: p }) => {
  await open(p, 'lab'); await bind(p, `window.state={rows:[{id:1n,big:12345678901234567890n,d:'2024-01-15T00:00:00Z',a:1}],columns:[{field:'id'},{field:'big'},{field:'d',type:'date'},{field:'a'}]}`); await expect.poll(() => get(p, 'D2')).toBe(1); expect(await p.evaluate(() => (window as any).sheet.controller.text(1, 2))).toMatch(/Jan 15, 2024|1\/15\/2024/); await click(p, 'D2'); await type(p, '2'); await click(p, 'A2'); await type(p, '3'); await click(p, 'C2'); await type(p, '1/20/2024');
  expect(await p.evaluate(() => { const r = (window as any).state.rows[0]; JSON.stringify((window as any).sheet.toJSON()); return [typeof r.id, String(r.id), typeof r.big, String(r.big), r.d, r.a]; })).toEqual(['bigint', '3', 'bigint', '12345678901234567890', '2024-01-20T00:00:00Z', 2]);
});
test('new rows push down what is below the table', async ({ page: p }) => {
  await open(p, 'lab'); await bind(p, `window.state={rows:[{a:1},{a:2}],columns:${col('a')}}`); await expect.poll(() => get(p, 'A2')).toBe(1); await run(p, `sheet.set('A6','Note'); state.rows=[1,2,3,4,5,6].map((a)=>({a})); render()`); await expect.poll(() => get(p, 'A7')).toBe(6); expect(await get(p, 'A10')).toBe('Note');
});
test('ref: load, set, toCsv and onReady', async ({ page: p }) => {
  await open(p, 'lab'); const r = await p.evaluate(async () => { const w = window as any, out: any[] = [], wait = () => new Promise((r) => setTimeout(r, 80)); await new Promise<void>((ok) => w.setProps({ workbook: new w.api.Workbook(), onReady: (s: any) => { out.push(s === w.sheet || !!s.get); ok(); } })); await wait(); const s = w.sheet; s.set('A1', '42'); s.set('A2', '1/15/2024'); s.set('A3', '=A1*2'); out.push(s.get('A1'), s.get('A2'), s.get('A3')); s.load([[7]]); const n = new w.api.Workbook(); n.sheets[0].set('B2', 8); s.load(n); out.push(w.sheet.get('B2'), w.sheet.get('A1')); try { s.toCsv('Missing'); } catch (e: any) { out.push(e.message); } w.setProps({ rows: [{ a: 1 }] }); await wait(); try { w.sheet.load(n); } catch (e: any) { out.push(e.message.slice(0, 6)); } return out; });
  expect(r).toEqual([true, 42, 45306, 84, 8, null, 'There is no sheet named "Missing".', 'load()']);
});
test('two grids can share a workbook', async ({ page: p }) => {
  await open(p, 'lab'); expect(await p.evaluate(async () => { const w = window as any, wait = () => new Promise((r) => setTimeout(r, 100)), wb = new w.api.Workbook(); w.setProps({ two: 2, workbook: wb }); await wait(); const a = !!wb.captureState; w.setProps({ two: 1, workbook: wb }); await wait(); return [a, !!wb.captureState]; })).toEqual([true, true]);
});
test('printing never runs scripts from the document', async ({ page: p }) => {
  await open(p, ''); await p.evaluate(() => { const w = window as any, s = w.sheet; s.workbook.transact('x', () => { s.sheet.meta = { ...s.sheet.meta, print: { margins: { t: '1}</style><script>top.pwned=1</script><style>{', l: 1, r: 1, b: 1 } }, drawings: [{ id: 'q', kind: 'shape', shape: 'rect', anchor: { r: 0, c: 0, dx: 0, dy: 0, w: '1"><img src=x onerror="top.pwned=1">', h: 9 }, strokeWidth: '1"><script>top.pwned=1</script>' }] }; }); s.exec('print'); }); await p.waitForTimeout(400); expect(await p.evaluate(() => { const f = document.querySelector('iframe[sandbox]') as HTMLIFrameElement; return [(window as any).pwned, f.contentDocument!.querySelectorAll('.t').length > 10]; })).toEqual([undefined, true]);
});
test('printed styles and texts cannot add markup', async ({ page: p }) => {
  await open(p); await p.evaluate(() => { const s = (window as any).sheet, bad = '#fff;"><img src=x onerror="top.pwned=1">'; s.workbook.transact('y', () => s.workbook.putCell(s.sheet, 1, 0, { v: '<img src=x onerror="top.pwned=1">', s: s.workbook.styles.intern({ bt: { style: 'thin', color: bad }, font: bad, bg: bad, color: bad }) })); s.exec('print'); }); await p.waitForTimeout(300);
  expect(await p.evaluate(() => { const d = (document.querySelector('iframe[sandbox]') as HTMLIFrameElement).contentDocument!; return [(window as any).pwned, d.querySelectorAll('img').length, d.querySelector('.t')!.textContent]; })).toEqual([undefined, 0, '<img src=x onerror="top.pwned=1">']);
});
test('a web page posing as a PDF is not shown', async ({ page: p }) => {
  await open(p, 'empty'); const view = (u: string) => p.evaluate((url) => { const c = (window as any).sheet.controller; c.viewer = { files: [{ id: '1' + url.length, name: 'a.pdf', type: 'application/pdf', size: 10, url }], index: 0 }; c.notify(); }, u); await view('/index.html'); await expect(p.locator('.xts-viewer')).toContainText("could not be loaded"); await expect(p.locator('.xts-viewer iframe')).toHaveCount(0); await view('data:application/pdf;base64,' + Buffer.from('%PDF-1.4\n%%EOF').toString('base64')); await expect(p.locator('.xts-viewer iframe')).toHaveAttribute('src', /^blob:/);
});
