import { describe, expect, it } from 'vitest';
import { bindRows } from '../../src/react/binding.js';
import { addRecord, dataRange, patchExtra, setInput, setStyle, Workbook } from '../../src/core/index.js';

const rng = (a: number) => () => ((a = (a * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff);
const setup = (rows: any[], more: any = {}) => {
  const wb = new Workbook(), p: any = { rows, columns: [{ field: 'id' }, { field: 'n' }, { field: 'twice', formula: '[@n]*2' }], getRowId: (r: any) => r.id, onRowsChange: (n: any[]) => { p.rows = n; }, ...more }, b = bindRows(wb, () => p); b.sync();
  const s = wb.sheets[0], t = () => s.meta.tables[0], lines = () => { const d = dataRange(t()), l: any[] = []; for (let r = d.r1; r <= d.r2; r++) l.push([s.value(r, 0), s.value(r, 1), s.value(r, 2), s.cell(r, 0)?.x?.note ?? null, !!s.style(r, 0).bold]); return l; };
  return { wb, s, p, b, t, lines, rowOf: (id: string) => lines().findIndex((l) => l[0] === id) + dataRange(t()).r1, give: (r: any[]) => { p.rows = r; b.sync(); } };
};
const R = (...ids: string[]) => ids.map((id, i) => ({ id, n: i + 1 }));
const mark = (x: ReturnType<typeof setup>, id: string) => x.wb.transact('m', () => { const r = x.rowOf(id); patchExtra(x.s, r, 0, { note: 'about ' + id }); setStyle(x.s, [{ r1: r, r2: r, c1: 0, c2: 0 }], { bold: true }); });

describe('records from the host app', () => {
  it('formats and comments stay with their record when others come, go or move', () => {
    const x = setup(R('a', 'b', 'c', 'd')); mark(x, 'c');
    for (const l of [R('new', 'a', 'b', 'c', 'd'), R('b', 'c'), R('c', 'b'), R('z', 'y', 'c', 'x', 'b', 'a')]) { x.give(l); expect(x.lines()).toEqual(l.map((r) => [r.id, r.n, r.n * 2, r.id === 'c' ? 'about c' : null, r.id === 'c'])); expect(x.t().ref).toMatchObject({ r1: 0, r2: l.length }); }
  });
  it('undo takes back the edit where the record is now', () => {
    const x = setup(R('a', 'b', 'c')); setInput(x.s, x.rowOf('b'), 1, '50'); x.b.sync(); expect(x.p.rows[1].n).toBe(50);
    x.give([{ id: 'q', n: 9 }, { id: 'p', n: 8 }, ...x.p.rows.filter((r: any) => r.id !== 'a')]); expect(x.lines().map((l) => l[1])).toEqual([9, 8, 50, 3]);
    x.wb.undo(); x.b.sync(); expect(x.lines().map((l) => l.slice(0, 2))).toEqual([['q', 9], ['p', 8], ['b', 2], ['c', 3]]); expect(x.p.rows.map((r: any) => r.n)).toEqual([9, 8, 2, 3]);
    x.wb.redo(); expect(x.s.value(x.rowOf('b'), 1)).toBe(50);
  });
  it('a row being filled in stays when the server sends another record', () => {
    const x = setup(R('a', 'b')); addRecord(x.s, x.t().id, {}); expect(x.lines()).toHaveLength(3); x.b.sync(); x.give(R('a', 'b', 'server')); expect(x.lines().map((l) => l[0])).toEqual(expect.arrayContaining(['a', 'b', 'server', null])); setInput(x.s, x.lines().findIndex((l) => l[0] === null) + 1, 0, 'mine'); expect(x.p.rows.map((r: any) => r.id).sort()).toEqual(['a', 'b', 'mine', 'server']);
  });
  it('from and to no records at all', () => { const x = setup(R('a', 'b')); x.give([]); expect(x.p.rows).toEqual([]); x.give(R('c', 'd', 'e')); expect(x.lines().map((l) => l[0])).toEqual(['c', 'd', 'e']); x.give([]); x.give(R('a')); expect(x.lines()).toEqual([['a', 1, 2, null, false]]); });
  it('content beside and below the table stays', () => { const x = setup(R('a', 'b', 'c')); x.s.wb.transact('n', () => { setInput(x.s, 2, 5, 'side'); setInput(x.s, 8, 0, 'below'); }); mark(x, 'c'); x.give(R('n1', 'n2', 'a', 'c')); expect(x.s.value(2, 5)).toBe('side'); expect(x.lines()[3]).toEqual(['c', 4, 8, 'about c', true]); });
  it('any sequence of updates, edits and undo', () => {
    for (let seed = 1; seed <= 300; seed++) {
      const r = rng(seed), pick = (n: number) => Math.floor(r() * n), x = setup(R(...'abcdefgh'.split(''))); let id = 0; for (const k of ['b', 'e']) mark(x, k); x.b.sync(); const seen = new Set('abcdefgh');
      for (let k = 0; k < 12; k++) {
        const w = pick(4);
        if (w === 0 && x.p.rows.length) { const rec = x.p.rows[pick(x.p.rows.length)]; setInput(x.s, x.rowOf(rec.id), 1, String(pick(99))); x.b.sync(); }
        else if (w === 1) { if (r() < 0.6) x.wb.undo(); else x.wb.redo(); x.b.sync(); }
        else { const l = [...x.p.rows]; for (let q = 1 + pick(3); q--;) { const m = pick(3); if (m === 0) { const i = 'n' + ++id; seen.add(i); l.splice(pick(l.length + 1), 0, { id: i, n: pick(50) }); } else if (l.length > 1) { const [o] = l.splice(pick(l.length), 1); if (m === 1) l.splice(pick(l.length + 1), 0, { ...o }); } } x.give(l); }
        const at = `seed ${seed} step ${k}`, l = x.lines(); expect(l.map((q) => q.slice(0, 3)), at).toEqual(x.p.rows.map((q: any) => [q.id, q.n, q.n * 2])); for (const q of l) if (q[3]) expect(q[3], at).toBe('about ' + q[0]);
      }
    }
  });
});
