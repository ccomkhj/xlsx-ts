import { DatabaseSync } from 'node:sqlite';
import { describe, expect, it } from 'vitest';
import { colName, createTable, fromRecords, fromText, httpStore, memoryStore, openStore, setInput, setStyle, sortRange, sqliteStore, sqlSchema, sqlStore, storeHandler, textStore, toJSON, toRecords, toText, Workbook, type Store, type StoreChange } from '../../src/core/index';

const never = { delay: 1e8 };
const book = () => { const wb = new Workbook(), s = wb.sheets[0]; wb.setRange(s, 0, 0, [['Item', 'Qty', 'Price', 'Total'], ['Desk', 2, 200, '=B2*C2'], ['Chair', 4, 90, '=B3*C3'], ['Lamp', 1, 40, '=B4*C4']]); return wb; };
const type = (w: Workbook, r: number, c: number, v: string) => w.transact('Type', () => setInput(w.sheets[0], r, c, v)), val = (w: Workbook, r: number, c: number) => w.sheets[0].value(r, c);
const sqlite = () => { const db = new DatabaseSync(':memory:'); return { db, store: sqliteStore(db as any, 'budget'), all: (q: string) => db.prepare(q).all().map((r) => Object.values(r as object)) }; };
const text = () => { const f = { t: '' }; return { f, store: textStore({ read: () => f.t, write: (t) => { f.t = t; } }) }; };
const http = (inner: Store) => { const h = storeHandler(() => inner); return httpStore('http://x/api/sheet', { fetch: ((u: string, i: RequestInit) => { const r = new Request(u, { method: i.method, body: i.body, headers: i.headers }); return i.method === 'POST' ? h.POST(r, null) : h.GET(r, null); }) as any }); };

for (const [name, make] of [['memory', () => memoryStore()], ['SQLite', () => sqlite().store], ['text', () => text().store], ['HTTP to SQLite', () => http(sqlite().store)]] as [string, () => Store][]) describe(`a workbook in a store: ${name}`, () => {
  const two = async () => { const st = make(), a = await openStore(st, { ...never, poll: 0, seed: book() }); await a.flush(); const b = await openStore(st, { ...never, poll: 0 }); return { st, a, b }; };
  it('opens with what was saved', async () => { const { a, b } = await two(); expect(val(b.workbook, 1, 3)).toBe(400); expect(toRecords(b.workbook)).toEqual(toRecords(a.workbook)); expect(b.unsaved).toBe(false); await a.close(); await b.close(); });
  it('merges edits made at the same time, and undo leaves the edits of others', async () => {
    const { a, b } = await two(); type(a.workbook, 1, 1, '3'); type(b.workbook, 2, 1, '5'); await a.flush(); await b.flush(); await a.pull();
    for (const s of [a, b]) expect([val(s.workbook, 1, 3), val(s.workbook, 2, 3)]).toEqual([600, 450]); a.workbook.undo(); await a.flush(); await b.pull(); for (const s of [a, b]) expect([val(s.workbook, 1, 3), val(s.workbook, 2, 3)]).toEqual([400, 450]);
  });
  it('an edit follows its row when someone else inserted, deleted or sorted rows', async () => {
    const { a, b } = await two(); a.workbook.transact('Insert', () => a.workbook.spliceAxis(a.workbook.sheets[0], 'row', 1, 2)); type(b.workbook, 3, 1, '7'); await a.flush(); await b.flush(); await a.pull(); for (const s of [a, b]) expect([val(s.workbook, 5, 0), val(s.workbook, 5, 3)]).toEqual(['Lamp', 280]);
    a.workbook.transact('Delete', () => a.workbook.spliceAxis(a.workbook.sheets[0], 'row', 1, -2)); sortRange(a.workbook.sheets[0], { r1: 1, c1: 0, r2: 3, c2: 3 }, [{ col: 0 }]); type(b.workbook, 5, 1, '8'); await a.flush(); await b.flush(); await a.pull();
    for (const s of [a, b]) expect([1, 2, 3].map((r) => [val(s.workbook, r, 0), val(s.workbook, r, 3)])).toEqual([['Chair', 360], ['Desk', 400], ['Lamp', 320]]);
  });
  it('sheets, formats, tables, sizes and deleted cells arrive', async () => {
    const { a, b } = await two(), w = a.workbook, s = w.sheets[0]; w.transact('x', () => { w.addSheet('Notes'); w.setRange(w.sheets[1], 0, 0, [['=Sheet1!D2*2']]); w.renameSheet(s, 'Costs'); setStyle(s, [{ r1: 0, c1: 0, r2: 0, c2: 3 }], { bold: true }); w.putDim(s, 'col', 0, { size: 140 }); w.putCell(s, 3, 0, undefined); }); createTable(s, { r1: 0, c1: 0, r2: 3, c2: 3 }, { header: true, name: 'Costs1' }); await a.flush(); await b.pull();
    const q = b.workbook.sheets; expect(q.map((x) => x.name)).toEqual(['Costs', 'Notes']); expect(q[1].value(0, 0)).toBe(800); expect(q[0].style(0, 1).bold).toBe(true); expect(q[0].colInfo.get(0)?.size).toBe(140); expect(q[0].value(3, 0)).toBe(null); expect(q[0].meta.tables[0].name).toBe('Costs1'); expect(toJSON(fromRecords(toRecords(w))).sheets.length).toBe(2);
  });
});

describe('a cell is a row in SQL', () => {
  it('holds the address, the value as a number and the formula, and an edit writes only what changed', async () => {
    const { store, all } = sqlite(), a = await openStore(store, { ...never, seed: book() }); await a.flush(); expect(all("select address, type, value, number, formula from sheet_cells where row_num = 2 order by col_num")).toEqual([['A2', 'text', 'Desk', null, null], ['B2', 'number', '2', 2, null], ['C2', 'number', '200', 200, null], ['D2', 'number', '400', 400, '=B2*C2']]);
    type(a.workbook, 1, 1, '3'); await a.flush(); expect(all('select address, value from sheet_cells where rev = 2 order by address')).toEqual([['B2', '3'], ['D2', '600']]); expect(all("select sheet, address from sheet_values where number > 500")).toEqual([['Sheet1', 'D2']]);
  });
  it('changes made with plain SQL show up, and the results of formulas follow in the database', async () => {
    const { store, db, all } = sqlite(), a = await openStore(store, { ...never, seed: book() }); await a.flush();
    db.exec("update sheet_cells set value = '10' where address = 'B2'"); expect(await a.pull()).toBe(true); expect(val(a.workbook, 1, 3)).toBe(2000); await a.flush(); expect(all("select value from sheet_cells where address = 'D2'")).toEqual([['2000']]);
    db.exec("insert into sheet_cells (doc, sheet_id, row_num, col_num, type, value) values ('budget', 1, 5, 1, 'text', 'Rug')"); await a.pull(); expect(val(a.workbook, 4, 0)).toBe('Rug'); db.exec("delete from sheet_cells where address = 'A5'"); await a.pull(); expect(val(a.workbook, 4, 0)).toBe(null); await a.flush(); expect(await a.pull()).toBe(false);
  });
  it('column letters are right, documents are apart, and text stays text', async () => {
    const { db, store, all } = sqlite(), wb = new Workbook(), s = wb.sheets[0], cols = [0, 25, 26, 51, 52, 701, 702, 728, 1378, 16383]; wb.transact('x', () => { cols.forEach((c) => setInput(s, 0, c, '1')); setInput(s, 1, 0, "'007"); s.wb.setRange(s, 2, 0, [["it's \"x\" ? \u0000$1 😀\ud800", true]]); }); const a = await openStore(store, { ...never, seed: wb }); await a.flush();
    expect(all('select address from sheet_cells where row_num = 1 order by col_num').flat()).toEqual(cols.map((c) => colName(c) + 1)); const b = await openStore(store, never); expect([val(b.workbook, 1, 0), val(b.workbook, 2, 0), val(b.workbook, 2, 1)]).toEqual(['007', "it's \"x\" ? $1 😀", true]); expect((await openStore(sqliteStore(db as any, "o'ther"), never)).workbook.sheets[0].rowCount).toBe(0);
  });
  it('the schema can be run by a migration, twice', () => { const db = new DatabaseSync(':memory:'); for (let i = 0; i < 2; i++) for (const q of sqlSchema('sqlite')) db.exec(q); expect(() => sqlSchema('postgres', 'x; drop table y')).toThrow(/prefix/); expect(() => sqlStore('a', { dialect: 'sqlite', prefix: 'a b', run: () => [] })).toThrow(/prefix/); });
});

describe('when saving goes wrong', () => {
  it('tries again, and a save whose answer got lost counts once', async () => {
    const m = memoryStore(); let fail = ''; const st: Store = { load: (r) => m.load(r), save: async (d) => { const f = fail; fail = ''; if (f === 'before') throw new Error('down'); const a = await m.save!(d); if (f === 'after') throw new Error('down'); return a; } }, a = await openStore(st, { ...never, seed: book() }); await a.flush(); const rev = m.rev;
    fail = 'before'; type(a.workbook, 1, 1, '3'); await expect(a.flush()).rejects.toThrow('down'); expect([a.status, a.unsaved]).toEqual(['offline', true]); await a.flush(); expect([a.status, a.unsaved, m.rev]).toEqual(['saved', false, rev + 1]);
    fail = 'after'; type(a.workbook, 1, 1, '4'); await expect(a.flush()).rejects.toThrow(); await a.flush(); expect(m.rev).toBe(rev + 2); expect(val(fromRecords(await m.load()), 1, 1)).toBe(4); await a.close();
  });
  it('a store without save is read-only, and an empty one stays empty', async () => { const m = memoryStore(), a = await openStore({ load: (r) => m.load(r) }, { ...never, seed: book() }); expect(a.readOnly).toBe(true); type(a.workbook, 1, 1, '3'); await a.flush(); expect(m.rev).toBe(0); });
  it('the route refuses strangers and broken changes', async () => {
    const m = memoryStore(), h = storeHandler((r) => (r.headers.get('x-user') === 'ana' ? m : r.headers.get('x-user') === 'guest' ? { ...m, save: undefined } : null)), post = (body: unknown, user = 'ana', t = 'application/json') => h.POST(new Request('http://x/', { method: 'POST', body: typeof body === 'string' ? body : JSON.stringify(body), headers: { 'content-type': t, 'x-user': user } }), null).then((r) => r.status);
    const ok: StoreChange = { id: 'abcd', base: '', moved: false, cells: [{ sheet: 1, row: 0, col: 0, value: 1 }], removed: [], parts: [['book:sheets', [1]], ['sheet:1:name', 'A']], removedParts: [] };
    expect(await post(ok, 'eve')).toBe(403); expect(await post(ok, 'guest')).toBe(403); expect(await post(ok, 'ana', 'text/plain')).toBe(415); for (const bad of ['{', 'null', { ...ok, id: "x' or 1" }, { ...ok, cells: [{ sheet: 1, row: -1, col: 0, value: 1 }] }, { ...ok, cells: [{ sheet: 1, row: 0, col: 0, value: { a: 1 } }] }, { ...ok, parts: [['__proto__', 1]] }, { ...ok, removed: [['1', 0, 0]] }]) expect(await post(bad)).toBe(400);
    expect(m.rev).toBe(0); expect(await post(ok)).toBe(200); expect((await (await h.GET(new Request('http://x/', { headers: { 'x-user': 'guest' } }), null)).json()).readOnly).toBe(true);
  });
});

describe('text for Git', () => {
  it('has a line per row, and an edit changes that line alone', () => {
    const w = book(), was = toText(w).split('\n'); expect(was).toEqual(['{"xlsx-ts":1}', '{"sheet":1,"name":"Sheet1"}', '["Item","Qty","Price","Total"]', '["Desk",2,200,"=B2*C2"]', '["Chair",4,90,"=B3*C3"]', '["Lamp",1,40,"=B4*C4"]', '']); type(w, 2, 1, '5'); expect(toText(w).split('\n').filter((l, i) => l !== was[i])).toEqual(['["Chair",5,90,"=B3*C3"]']);
    type(w, 2, 1, '4'); w.transact('i', () => w.spliceAxis(w.sheets[0], 'row', 3, 1)); expect(toText(w).split('\n').length).toBe(was.length + 1);
  });
  it('comes back the same, with formats, gaps and text that looks like a formula', () => {
    const w = book(), s = w.sheets[0]; w.transact('x', () => { setStyle(s, [{ r1: 0, c1: 0, r2: 0, c2: 3 }], { bold: true }); w.setRange(s, 500, 30, [[1]]); setInput(s, 6, 0, "'=no"); setInput(s, 7, 0, '=SEQUENCE(2,2)'); w.putDim(s, 'row', 2, { size: 44 }); w.putDim(s, 'row', 9, { size: 50 }); w.addSheet('Zwei'); }); const t = toText(w), b = fromText(t); expect(toText(b)).toBe(t); expect(toRecords(b)).toEqual(toRecords(w)); expect(val(b, 8, 1)).toBe(4); expect(val(b, 6, 0)).toBe('=no');
    expect(toText(fromText(t.replace(/\n/g, '\r\n')))).toBe(t);
  });
  it('says where a file is broken', () => { const t = toText(book()); expect(() => fromText(t.replace('["Desk"', '<<<<<<< HEAD\n["Desk"'))).toThrow(/Line 4.*conflict/); expect(() => fromText(t.replace('4,90,', '4,90,,'))).toThrow(/Line 5/); expect(fromText('').sheets.length).toBe(1); });
});

/** Two people edit, insert, delete, sort, save and look at random, and some answers get lost. Every edit must end up in the row it was made in. */
for (const [name, make] of [['memory', () => memoryStore()], ['SQLite', () => sqlite().store]] as [string, () => Store][]) it(`random edits at the same time: ${name}`, async () => {
  for (let seed = 1; seed <= 150; seed++) {
    let x = seed * 7919; const r = () => (x = (x * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff, inner = make(), st: Store = { load: (v) => inner.load(v), save: async (d) => { if (r() < 0.06) { if (r() < 0.5) await inner.save!(d); throw new Error('lost'); } return inner.save!(d); } };
    const settle = async (s: { flush(): Promise<void> }) => { for (;;) try { return await s.flush(); } catch (e) { if ((e as Error).message !== 'lost') throw e; } };
    const wb = new Workbook(); wb.setRange(wb.sheets[0], 0, 0, [['Key', 'A', 'B'], ...Array.from({ length: 10 }, (_, i) => ['k' + i, i, 100 - i])]); if (seed % 2) createTable(wb.sheets[0], { r1: 0, c1: 0, r2: 10, c2: 2 }, { header: true, name: 'T' });
    const a = await openStore(st, { ...never, seed: wb }); await settle(a); const both = [a, await openStore(st, never)], want = new Map<string, string[]>(), gone = new Set<unknown>();
    for (let i = 0; i < 14; i++) {
      const k = both[r() < 0.5 ? 0 : 1], s = k.workbook.sheets[0], row = 1 + Math.floor(r() * (s.rowCount - 1)), key = s.value(row, 0), q = r();
      if (q < 0.5) { if (typeof key !== 'string') continue; const c = 1 + Math.floor(r() * 2), v = 'v' + i; type(k.workbook, row, c, v); want.set(key + ':' + c, [...(want.get(key + ':' + c) ?? []), v]); }
      else if (q < 0.7) { if (q > 0.62) gone.add(key); k.workbook.transact('x', () => k.workbook.spliceAxis(s, 'row', row, q > 0.62 ? -1 : 1)); } else if (q < 0.8) sortRange(s, { r1: 1, c1: 0, r2: s.rowCount - 1, c2: 2 }, [{ col: 0, desc: r() < 0.5 }]); else if (q < 0.9) await settle(k); else await k.pull();
    }
    for (const k of [...both, ...both]) await settle(k); for (const k of both) await k.pull(); expect(toText(both[1].workbook), 'seed ' + seed).toBe(toText(both[0].workbook)); expect(toText(fromRecords(await inner.load())), 'seed ' + seed).toBe(toText(both[0].workbook));
    const s = both[0].workbook.sheets[0]; for (const [k, v] of want) { const [key, c] = k.split(':'); let at = -1; for (let q = 0; q < s.rowCount; q++) if (s.value(q, 0) === key) at = q; if (at < 0) expect(gone, `seed ${seed} ${key}`).toContain(key); else expect(v, `seed ${seed} ${k}`).toContain(s.value(at, +c)); }
  }
});
