import { describe, expect, it } from 'vitest';
import { Collab, CollabHost, deleteAxis, FormulaSyntaxError, fromJSON, getLocale, insertAxis, readXlsx, sheetToCsv, toJSON, Workbook, writeXlsx } from '../../src/core/index';
import { applyChange } from '../../src/core/change';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const book = (rows: any[][]) => { const w = new Workbook(); w.setRange(w.sheets[0], 0, 0, rows); return w; };
const ev = (f: string, w = new Workbook()) => { let v = w.evaluate(f, w.sheets[0], 50, 50) as any; if (Array.isArray(v) && v.length === 1 && v[0].length === 1) v = v[0][0]; return v && typeof v === 'object' && 'code' in v ? v.code : v && typeof v === 'object' && 'r1' in v ? v.at(0, 0) : v; };
describe('large edits', () => {
  it('insert and restore hundreds of thousands of rows', () => {
    const w = book([[1], [2], [3]]), s = w.sheets[0]; insertAxis(s, 'row', 1, 200000); expect(s.value(200001, 0)).toBe(2); deleteAxis(s, 'row', [[1, 200000]]); expect(s.value(1, 0)).toBe(2); w.undo(); expect(s.value(200002, 0)).toBe(3); w.undo(); expect(s.value(1, 0)).toBe(2); expect(w.canRedo).toBe(true);
  });
});
describe('formulas that would hang', () => {
  const quick = (f: () => void, ms = 1500) => { const t = performance.now(); f(); expect(performance.now() - t).toBeLessThan(ms); };
  it('match wildcards without backtracking', () => {
    const w = book([['a'.repeat(200)], ['The cat sat'], ['a*b'], ['']]); quick(() => expect(ev('=COUNTIF(A1,"*a*a*a*a*a*a*a*a*b")', w)).toBe(0));
    expect(['=COUNTIF(A1:A3,"*cat*")', '=COUNTIF(A1:A3,"the?cat*")', '=COUNTIF(A1:A3,"a~*b")', '=SEARCH("c?t",A2)', '=SEARCH("*sat",A2)', '=SEARCH("s*",A2,6)', '=COUNTIF(A1:A3,"*t")', '=COUNTIF(A1:A3,"?*")', '=MATCH("*at",A1:A3,0)'].map((f) => ev(f, w))).toEqual([1, 1, 1, 5, 1, 9, 1, 3, 2]); expect(ev('=SEARCH("z*",A2)', w)).toBe('#VALUE!');
  });
  it('run nested quantifiers in linear time', () => quick(() => { expect(ev('=REGEXTEST(REPT("a",2000)&"!","^(a+)+$")')).toBe(false); expect(ev('=REGEXEXTRACT(REPT("ab",500)&"c","(?:a|ab|b)*c")')).toBe('ab'.repeat(500) + 'c'); expect(ev('=REGEXREPLACE("10,200,3000 and 4,5 and also more text","(\\d+,)*(\\d+)","<$2>")')).toBe('<3000> and <5> and also more text'); }));
  it('limit arrays and lambda calls', () => quick(() => { expect(ev('=SUM(SEQUENCE(100000)*TRANSPOSE(SEQUENCE(16000)))')).toBe('#NUM!'); expect(ev('=REDUCE(0,SEQUENCE(100000),LAMBDA(a,b,REDUCE(a,SEQUENCE(100000),LAMBDA(c,d,c+d))))')).toBe('#NUM!'); }, 20000), 30000);
  it('ignore repeated column definitions', () => {
    const z = unzipSync(writeXlsx(book([[1]]))), p = 'xl/worksheets/sheet1.xml', x = strFromU8(z[p]).replace(/<cols>.*<\/cols>/, ''); z[p] = strToU8(x.replace('<sheetData', `<cols><col min="1" max="1" width="30" customWidth="1"/>${'<col min="1" max="16384" width="9" customWidth="1"/>'.repeat(2000)}</cols><sheetData`)); quick(() => { const w = readXlsx(zipSync(z)); expect(w.sheets[0].colGeom.size(0)).toBeGreaterThan(200); expect(w.sheets[0].colGeom.size(5)).toBeLessThan(80); });
  });
});
describe('formula details', () => {
  it('intersection, and a space before the bracket', () => { const w = book([[1, 2], [3, 4], [5, 6], [7, 8]]); expect(ev('=SUM(A1:B4 A2:B2)', w)).toBe(7); expect(ev('=A1:A4 A3:B3', w)).toBe(5); expect(ev('=SUM(A1:A2 B1:B2)', w)).toBe('#NULL!'); w.sheets[0].set('D1', '=SUM (A1:A2)'); expect(w.formulaText(w.sheets[0], 0, 3)).toBe('=SUM(A1:A2)'); w.sheets[0].set('D2', '=A1:B4 B2'); expect(w.sheets[0].value(1, 3)).toBe(4); });
  it('bounded ranges keep their blank cells', () => { const w = book([[1], [2]]); expect(['=ROWS(MAP(A1:A10,LAMBDA(x,1)))', '=REDUCE(0,A1:A10,LAMBDA(a,b,a+1))', '=INDEX(MAP(A1:A10,LAMBDA(x,IF(x="","none",x))),5)'].map((f) => ev(f, w))).toEqual([10, 10, 'none']); w.sheets[0].set('D1', '=A1:A10'); w.sheets[0].set('E1', '=ROWS(D1#)'); expect([w.sheets[0].value(0, 4), w.sheets[0].value(9, 3)]).toEqual([10, 0]); });
  it('text is read in the language of the workbook', () => { const w = new Workbook({ locale: 'en-GB' } as any); w.locale = getLocale('en-GB'); expect(ev('="02/03/2023"+0', w)).toBe(44987); expect(ev('="13/02/2023"+0', w)).toBe(44970); const d = book([['1,5'], [1.5], ['x']]); d.locale = getLocale('de-DE'); expect([ev('="1,5"+1', d), ev('=COUNTIF(A1:A3,"1,5")', d)]).toEqual([2.5, 2]); expect(ev('="1.5"+1')).toBe(2.5); });
  it('currency follows the region', () => expect(['en-US', 'en-GB', 'ja-JP', 'en-IN', 'pl-PL', 'de-CH', 'de-DE', 'fr'].map((l) => getLocale(l).currency)).toEqual(['$', '£', '￥', '₹', 'zł', 'CHF', '€', '€']));
  it('3-D references survive losing an end', () => { const w = book([[1]]), s = w.sheets[0], b = w.addSheet('B'), c = w.addSheet('C'); b.set('A1', 2); c.set('A1', 4); s.set('C1', '=SUM(Sheet1:C!A1)'); w.removeSheet(c); expect(w.formulaText(s, 0, 2)).toBe('=SUM(Sheet1:B!A1)'); expect(s.value(0, 2)).toBe(3); w.undo(); expect(s.value(0, 2)).toBe(7); });
  it('evaluate looks up sheets anew', () => { const w = new Workbook(), d = w.addSheet('Data'); d.set('A1', 1); expect(ev('=Data!A1', w)).toBe(1); w.removeSheet(d); w.addSheet('Data').set('A1', 2); expect(ev('=Data!A1', w)).toBe(2); });
  it('syntax errors can be recognised', () => expect(() => new Workbook().sheets[0].set('A1', '=1+')).toThrow(FormulaSyntaxError));
  it('csv defuses formulas, not numbers', () => { const w = book([[-5, 3]]); w.sheets[0].set('C1', 1); w.setRange(w.sheets[0], 1, 0, [['-5', '+x']]); w.transact('t', () => w.putCell(w.sheets[0], 0, 2, { v: '=HYPERLINK("x")', s: 0 })); expect(sheetToCsv(w.sheets[0], { escapeFormulas: true }).trim()).toBe(`-5,3,"'=HYPERLINK(""x"")"\r\n-5,'+x,`); });
});
describe('damaged and hostile data', () => {
  it('snapshots open without their bad parts', () => {
    const j = JSON.parse(JSON.stringify(toJSON(book([[1, 2], [3, 4]])))); Object.assign(j.sheets[0].meta, { merges: [null, { r1: 2, c1: 0, r2: 3, c2: 1 }], zoom: 'x', print: { margins: { t: '1}</style><script>' } }, drawings: [{ id: 'a', kind: 'shape', shape: 'rect', anchor: { r: 0, c: 0, dx: 0, dy: 0, w: 1, h: 1 }, strokeWidth: '1"><img>' }], tables: 5 }); j.styles.push({ font: 7, bold: true }); j.sheets[0].rows = [[1, { size: 'x' }]]; j.meta.names = [{ name: 3 }];
    const w = fromJSON(j), m = w.sheets[0].meta; expect([m.merges, m.zoom, m.print, m.drawings, m.tables, w.meta.names]).toEqual([[{ r1: 2, c1: 0, r2: 3, c2: 1 }], 1, undefined, [], [], []]); expect(w.sheets[0].value(1, 1)).toBe(4);
  });
  const peer = { id: 'x1', name: 'X', color: '#ff0000' }, key = 'secret-key-1', join = (h: CollabHost, user?: any) => { const got: any[] = [], l = h.connect((m) => got.push(JSON.parse(m)), user); return { got, say: (m: any) => l.receive(typeof m === 'string' ? m : JSON.stringify(m)) }; };
  it('the host refuses malformed edits and ignores nonsense', () => {
    const h = new CollabHost(book([[1]])), a = join(h); for (const m of ['x', 'null', '5', '{}', '{"t":"hello"}', '{"t":"edit"}', '{"t":"hello","peer":{"id":5}}']) a.say(m); expect(a.got).toEqual([]); a.say({ t: 'hello', peer, key, seq: 0 }); expect(a.got[0].t).toBe('doc'); let n = 0; const id = h.workbook.sheets[0].id;
    const bad = [{ t: 'meta', sheet: id, k: 'merges', d: { r: null } }, { t: 'meta', sheet: id, k: 'merges', d: { r: [null] } }, { t: 'meta', sheet: id, k: 'zoom', d: { r: 'x' } }, { t: 'meta', sheet: id, k: 'nonsense', d: { r: 1 } }, { t: 'splice', s: [id, 'row', 0, 1e9] }, { t: 'add', id: 5, name: 'a/b', index: 0 }, { t: 'boom' }, null];
    for (const s of bad) { a.say({ t: 'edit', client: 'x1', n: ++n, base: h.seq, changes: [{ steps: [s], cells: [], styles: [] }] }); expect(a.got.at(-1)).toMatchObject({ t: 'refused', n }); } for (const changes of [null, [null], [{ steps: [], cells: [[id, [[0, 0, { v: { a: 1 } }]]]], styles: [] }], [{ steps: [], cells: [[id, [[-1, 0, 0]]]], styles: [] }]]) { a.say({ t: 'edit', client: 'x1', n: ++n, base: h.seq, changes }); expect(a.got.at(-1).t).toBe('refused'); } expect(h.seq).toBe(0);
    a.say({ t: 'edit', client: 'x1', n: ++n, base: 0, changes: [{ steps: [], cells: [[id, [[0, 0, { v: 9 }]]]], styles: [] }] }); expect(h.workbook.sheets[0].value(0, 0)).toBe(9); void applyChange;
  });
  it('nobody can take over another person', () => {
    const h = new CollabHost(book([[1]]), { allow: (u) => u.ok }), a = join(h, { ok: true, name: 'Ann' }), b = join(h, { ok: false, name: 'Bob' }); a.say({ t: 'hello', peer: { ...peer, name: 'Boss' }, key, seq: 0 }); b.say({ t: 'hello', peer, key: 'other-key-22', seq: 0 }); expect(b.got.at(-1)).toEqual({ t: 'taken' }); b.say({ t: 'hello', peer: { ...peer, id: 'b' }, key: 'other-key-22', seq: 0 });
    expect(h.peers.map((p) => p.name)).toEqual(['Ann', 'Bob']); b.say({ t: 'hello', peer, key, seq: 0 }); expect(h.peers.map((p) => p.id)).toEqual(['x1', 'b']); b.say({ t: 'edit', client: 'b', n: 1, base: 0, changes: [] }); expect(b.got.at(-1).t).toBe('refused'); const a2 = join(h, { ok: true }); a2.say({ t: 'hello', peer, key, seq: 0 }); expect(a2.got[0].t).toBe('doc');
  });
  it('a client whose id was taken gets a new one', () => { const h = new CollabHost(book([[1]])), w = new Workbook(); let c!: Collab, first = true; const l = h.connect((m) => c.receive(m)); c = new Collab(w, { send: (m) => { if (first) { first = false; const p = JSON.parse(m).peer; join(h).say({ t: 'hello', peer: p, key: 'thief-thief', seq: 0 }); } l.receive(m); } }); c.open(); expect(c.status).toBe('online'); w.sheets[0].set('A1', 5); expect(h.workbook.sheets[0].value(0, 0)).toBe(5); });
});
