import { describe, expect, it } from 'vitest';
import { addColumn, addRecord, Collab, CollabHost, createTable, dataRange, deleteColumn, deleteRecords, setColumnType, setInput, toJSON, uid, updateTable, Workbook } from '../../src/core/index.js';

const rng = (a: number) => () => ((a = (a * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff);
class Net {
  q: (() => void)[][] = []; host: CollabHost; wbs: Workbook[] = [];
  constructor(n: number, start: Workbook) { this.host = new CollabHost(start); for (let i = 0; i < n; i++) { const up = this.q.push([]) - 1, down = this.q.push([]) - 1, wb = new Workbook(); let c!: Collab; const link = this.host.connect((m) => this.q[down].push(() => c.receive(m))); c = new Collab(wb, { name: 'P' + i, send: (m) => { this.q[up].push(() => link.receive(m)); } }); c.open(); this.wbs.push(wb); } this.drain(); }
  step(r: () => number) { const l = this.q.filter((x) => x.length); if (!l.length) return false; l[Math.floor(r() * l.length)].shift()!(); return true; }
  drain(r = rng(1)) { while (this.step(r)); }
}
const start = (rows = 3) => { const wb = new Workbook(), s = wb.sheets[0]; wb.transact('x', () => { wb.setRange(s, 0, 0, [['Name', 'Qty', 'No'], ...Array.from({ length: rows }, (_, i) => ['r' + i, i, null])]); const t = createTable(s, { r1: 0, c1: 0, r2: rows, c2: 2 }, { header: true }); setColumnType(s, t.id, t.columns[2].id, 'autoNumber'); }); return wb; };
const sh = (w: Workbook) => w.sheets[0], tb = (w: Workbook) => sh(w).meta.tables[0], names = (w: Workbook) => { const d = dataRange(tb(w)), l: any[] = []; for (let r = d.r1; r <= d.r2; r++) l.push(sh(w).value(r, d.c1)); return l; };
const snap = (w: Workbook) => { const j = toJSON(w) as any; delete j.names; return JSON.stringify([sh(w).meta.tables, (() => { const o: any[] = []; sh(w).each({ r1: 0, c1: 0, r2: 1e5, c2: 1e3 }, (x, r, c) => { if (x.v !== null || x.x) o.push([r, c, x.v, x.x]); }); return o.sort((a, b) => a[0] - b[0] || a[1] - b[1]); })()]); };
const agree = (n: Net) => { const h = snap(n.host.workbook); for (const w of n.wbs) expect(snap(w)).toBe(h); };

describe('two people working in one table', () => {
  it('both records survive when added at the same moment', () => {
    const n = new Net(2, start()), [a, b] = n.wbs; addRecord(sh(a), tb(a).id, { Name: 'Sam', Qty: 111 }); addRecord(sh(b), tb(b).id, { Name: 'Priya' }); addRecord(sh(b), tb(b).id, { Name: 'Priya 2', Qty: 5 }); n.drain(); agree(n);
    expect(names(a).slice(0, 3)).toEqual(['r0', 'r1', 'r2']); expect(names(a).slice(3).sort()).toEqual(['Priya', 'Priya 2', 'Sam']); const i = names(a).indexOf('Priya') + 1; expect(sh(a).value(i, 1)).toBe(null); expect(new Set([1, 2, 3, 4, 5, 6].map((r) => sh(a).value(r, 2))).size).toBe(6);
    a.undo(); n.drain(); agree(n); expect(names(b)).toEqual(['r0', 'r1', 'r2', 'Priya', 'Priya 2']);
  });
  it('the first two records of an empty table', () => { const n = new Net(2, (() => { const w = new Workbook(), s = w.sheets[0]; w.transact('x', () => { w.setRange(s, 0, 0, [['Name', 'Qty']]); createTable(s, { r1: 0, c1: 0, r2: 1, c2: 1 }, { header: true }); }); return w; })()), [a, b] = n.wbs; addRecord(sh(a), tb(a).id, { Name: 'A' }); addRecord(sh(b), tb(b).id, { Name: 'B' }); n.drain(); agree(n); expect(names(a).sort()).toEqual(['A', 'B']); });
  it('a record at the end and one further up', () => { const n = new Net(2, start()), [a, b] = n.wbs; addRecord(sh(a), tb(a).id, { Name: 'end' }); addRecord(sh(b), tb(b).id, { Name: 'up' }, 2); n.drain(); agree(n); expect(names(a)).toEqual(['r0', 'up', 'r1', 'r2', 'end']); });
  it('a record typed in the sheet and one added in a form', () => { const n = new Net(2, start()), [a, b] = n.wbs; setInput(sh(a), 4, 0, 'typed'); addRecord(sh(b), tb(b).id, { Name: 'form' }); n.drain(); agree(n); expect(names(a).slice(3).sort()).toEqual(['form', 'typed']); });
  it('a record and a field, and two fields with one name', () => {
    const n = new Net(2, start()), [a, b] = n.wbs; addRecord(sh(a), tb(a).id, { Name: 'new' }); addColumn(sh(b), tb(b).id, { name: 'Extra', type: 'checkbox' }); addColumn(sh(a), tb(a).id, { name: 'extra' }); n.drain(); agree(n);
    expect(names(a)).toEqual(['r0', 'r1', 'r2', 'new']); expect(tb(a).columns.map((c) => c.name).slice(3).sort()).toEqual(expect.arrayContaining([expect.stringMatching(/^extra/i)])); expect(tb(a).ref.c2).toBe(4); expect(tb(a).columns).toHaveLength(5); expect(new Set(tb(a).columns.map((c) => c.name.toLowerCase())).size).toBe(5); tb(a).columns.forEach((c, i) => expect(sh(a).value(0, i)).toBe(c.name));
  });
  it('comments and files put on one cell', () => {
    const n = new Net(2, start()), f = (id: string) => ({ id, name: id + '.txt', url: 'data:,' + id, type: 'text/plain', size: 1 }), add = (w: Workbook, x: any, v: any = 'r0') => w.transact('c', () => { const o = sh(w).cell(1, 0)!; w.putCell(sh(w), 1, 0, { v, s: o.s, x: { ...o.x, ...x } }); }), [a, b] = n.wbs;
    add(a, { thread: { entries: [{ id: '1', author: 'A', at: '2026-01-01', text: 'one' }] } }); add(b, { thread: { entries: [{ id: '2', author: 'B', at: '2026-01-01', text: 'two' }] } }); n.drain(); agree(n); expect(sh(a).cell(1, 0)!.x!.thread!.entries.map((e) => e.text).sort()).toEqual(['one', 'two']);
    add(a, { files: [f('a')] }, 'a.txt'); add(b, { files: [f('b')] }, 'b.txt'); n.drain(); agree(n); expect(sh(a).cell(1, 0)!.x!.files).toHaveLength(2); expect(String(sh(a).value(1, 0)).split(', ').sort()).toEqual(['a.txt', 'b.txt']); a.undo(); n.drain(); agree(n); expect(sh(b).cell(1, 0)!.x!.files!.map((x) => x.id)).toEqual(['b']);
  });
  it.each([false, true])('never loses a record in random sessions (undo: %s)', (undo) => {
    for (let seed = 1; seed <= 200; seed++) {
      const r = rng(seed * 104729), n = new Net(3, start(4)), I = (k: number) => Math.floor(r() * k); let made = 0; const live = new Set<string>(['r0', 'r1', 'r2', 'r3']), dead = new Set<string>();
      for (let i = 0; i < 30; i++) {
        const w = n.wbs[I(3)], s = sh(w), t = tb(w), d = dataRange(t), k = I(9);
        if (undo && r() < 0.25) { if (r() < 0.7) w.undo(); else w.redo(); } else if (k < 3) { const m = 'n' + made++; live.add(m); addRecord(s, t.id, { Name: m, Qty: made }, r() < 0.4 ? d.r1 + I(d.r2 - d.r1 + 2) : undefined); }
        else if (k === 3) { const m = 'n' + made++; live.add(m); setInput(s, d.r2 + 1, 0, m); }
        else if (k === 4 && d.r2 - d.r1 > 3) { const q = d.r1 + I(d.r2 - d.r1 + 1); dead.add(String(s.value(q, 0))); deleteRecords(s, t.id, [q]); }
        else if (k === 5 && t.columns.length < 7) addColumn(s, t.id, { name: 'F' + I(3), type: r() < 0.5 ? 'number' : undefined }, r() < 0.4 ? 1 + I(t.columns.length) : undefined); else if (k === 6 && t.columns.length > 4) deleteColumn(s, t.id, t.columns[t.columns.length - 1].id);
        else if (k === 7) updateTable(s, t.id, { views: [...(t.views ?? []), { id: uid(), name: 'V', type: 'grid' }] }); else { const c = t.columns.findIndex((x) => x.name === 'Qty'); setInput(s, d.r1 + I(d.r2 - d.r1 + 1), c, String(I(1000))); }
        for (let j = I(6); j > 0; j--) n.step(r);
      }
      n.drain(r); const h = snap(n.host.workbook); n.wbs.forEach((w, i) => { if (snap(w) !== h) throw new Error(`seed ${seed}: client ${i} differs`); });
      const have = new Set(names(n.host.workbook)); if (!undo) for (const m of live) if (!dead.has(m) && !have.has(m)) throw new Error(`seed ${seed}: ${m} is lost; ${[...have]}`); const t = tb(n.host.workbook); if (t.ref.c2 - t.ref.c1 + 1 !== t.columns.length) throw new Error(`seed ${seed}: ${t.columns.length} fields in ${t.ref.c2 - t.ref.c1 + 1} columns`);
      const c0 = t.columns.findIndex((c) => c.type === 'autoNumber'); if (c0 >= 0) { const d = dataRange(t), l: any[] = []; for (let q = d.r1; q <= d.r2; q++) l.push(sh(n.host.workbook).value(q, c0)); if (new Set(l.filter((x) => x !== null)).size !== l.filter((x) => x !== null).length) throw new Error(`seed ${seed}: repeated numbers ${l}`); }
    }
  }, 60000);
});
