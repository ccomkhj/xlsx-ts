import { describe, expect, it } from 'vitest';
import * as X from '../../src/core/index.js';

const R = (t: string) => X.parseRange(t)!;
const rng = (a: number) => () => ((a = (a * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff);
class Net {
  q: (() => void)[][] = []; host: X.CollabHost; wbs: X.Workbook[] = []; cs: X.Collab[] = []; links: any[] = []; on: boolean[] = [];
  constructor(n: number, start: X.Workbook) { this.host = new X.CollabHost(start); for (let i = 0; i < n; i++) { const wb = new X.Workbook(); this.q.push([], []); this.on.push(true); this.wbs.push(wb); this.link(i); this.cs.push(new X.Collab(wb, { name: 'P' + i, send: (m) => { if (this.on[i]) this.q[i * 2].push(() => this.links[i].receive(m)); } })); this.cs[i].open(); } this.drain(); }
  link(i: number) { this.links[i] = this.host.connect((m) => { this.q[i * 2 + 1].push(() => this.cs[i].receive(m)); }); }
  off(i: number) { this.on[i] = false; this.links[i].close(); this.q[i * 2] = []; this.q[i * 2 + 1] = []; this.cs[i].close(); } back(i: number) { this.on[i] = true; this.link(i); this.cs[i].open(); }
  drain(r: () => number = () => 0) { for (;;) { const l = this.q.filter((x) => x.length); if (!l.length) return; l[Math.floor(r() * l.length)].shift()!(); } }
}
const grid = (s: any) => { const u = s.usedRange() ?? { r2: -1, c2: -1 }, o: string[] = []; for (let r = 0; r <= u.r2; r++) { const l: string[] = []; for (let c = 0; c <= u.c2; c++) l.push(X.displayText(s, r, c)); o.push(l.join('|')); } return o; };
const agree = (n: Net) => { const h = n.host.workbook.sheets.map(grid); for (const w of n.wbs) expect(w.sheets.map(grid)).toEqual(h); return h; };
const DATA = [['Reg', 'Mon', 'Prod', 'Cost'], ['E', 'Jan', 'X', 10], ['E', 'Feb', 'Y', 20], ['W', 'Jan', 'X', 5], ['W', 'Feb', 'Y', 6], ['N', 'Jan', 'Y', 7], ['N', 'Mar', 'X', 8]];
const base = (pivot = false) => { const wb = new X.Workbook(), s = wb.sheets[0], p = wb.addSheet('P'); wb.transact('x', () => { s.setValues('A1', DATA as any); X.createTable(s, R('A1:D7'), { name: 'Data' }); if (pivot) X.savePivot(wb, p, { id: 'p', name: 'PT', source: 'Data', r: 0, c: 0, rows: [{ field: 'Reg' }], cols: [], values: [{ field: 'Cost', agg: 'sum' }], filters: [] }); }); return wb; };
const body = R('A2:D7'), P = (w: X.Workbook) => w.sheets[1].meta.pivots[0];
/** The cells of a pivot are what a refresh would write. */
const settled = (n: Net) => { const was = agree(n)[1], w = n.wbs[0]; X.refreshPivots(w); expect(grid(w.sheets[1])).toEqual(was); return was; };

describe('several people at once', () => {
  it('an edit made while someone else sorts stays with its record, in either order', () => {
    for (const first of [0, 1]) {
      const n = new Net(2, base()), [a, b] = n.wbs; if (first) b.sheets[0].setValues('D4', [[999]]); X.sortRange(a.sheets[0], body, [{ col: 3, desc: true }]); if (!first) b.sheets[0].setValues('D4', [[999]]); b.sheets[0].set('E4', '=D4*2'); n.drain(first ? undefined : rng(3));
      const g = agree(n)[0]; expect(g.some((l) => l.startsWith('W|Jan|X|999'))).toBe(true); expect(g.filter((l) => l.startsWith('N|Mar|X|8')).length).toBe(1); a.undo(); n.drain(); expect(agree(n)[0][3]).toMatch(/^W\|Jan\|X\|999/);
    }
  });
  it('edits find their record through random sorts, inserts and deletes', () => {
    for (let seed = 1; seed <= 300; seed++) {
      const r = rng(seed * 7919), I = (k: number) => Math.floor(r() * k), wb = new X.Workbook(); wb.sheets[0].setValues('A1', Array.from({ length: 12 }, (_, i) => [`k${i}`, I(50), 0]));
      const n = new Net(3, wb), want = new Map<string, number>(), gone = new Set<string>(); let v = 0;
      for (let i = 0; i < 14; i++) {
        const who = I(3), s = n.wbs[who].sheets[0], last = s.rowCount - 1, k = I(6);
        if (k === 0) X.sortRange(s, { r1: 0, c1: 0, r2: last, c2: 2 }, [{ col: 1, desc: !!I(2) }]); else if (k === 1) X.sortRange(s, { r1: I(4), c1: 0, r2: last, c2: 2 }, [{ col: 0, desc: !!I(2) }]); else if (k === 2) X.insertAxis(s, 'row', I(last), 1 + I(2)); else if (k === 3 && last > 5) { const at = I(last); const key = s.value(at, 0); if (key) gone.add(String(key)); X.deleteAxis(s, 'row', [[at, at]]); }
        else { const at = I(last), key = s.value(at, 0); if (key && !want.has(String(key))) { s.setValues(`C${at + 1}`, [[++v]]); want.set(String(key), v); } } // each record once, so that nobody overwrites anybody
        for (let j = I(4); j > 0; j--) { const l = n.q.filter((x) => x.length); if (l.length) l[I(l.length)].shift()!(); }
      }
      n.drain(r); const g = agree(n)[0], at = new Map(g.map((l) => { const [k, , x] = l.split('|'); return [k, x]; })); for (const [k, x] of want) if (!gone.has(k)) expect([seed, k, at.get(k)]).toEqual([seed, k, String(x)]);
    }
  });
  it('PivotTables show the merged settings, also after one person undoes', () => {
    { const n = new Net(2, base(true)), [a, b] = n.wbs; X.savePivot(a, a.sheets[1], { ...P(a), cols: [{ field: 'Mon' }] }); X.savePivot(b, b.sheets[1], { ...P(b), rows: [{ field: 'Reg' }, { field: 'Prod' }] }); n.drain(); expect(settled(n)[2]).toBe('E|20|10||30'); }
    { const n = new Net(2, base(true)), [a, b] = n.wbs; X.savePivot(a, a.sheets[1], { ...P(a), rows: [{ field: 'Reg' }, { field: 'Prod' }] }); X.setSlicer(b, { pivots: ['p'], field: 'Reg' }, ['E']); n.drain(); expect(settled(n).length).toBe(5); }
    { const n = new Net(2, base(true)), [a, b] = n.wbs; X.savePivot(a, a.sheets[1], { ...P(a), rows: [{ field: 'Reg' }, { field: 'Prod' }] }); n.drain(); X.savePivot(b, b.sheets[1], { ...P(b), cols: [{ field: 'Mon' }] }); n.drain(); a.undo(); n.drain(); expect(settled(n)).toEqual(['Sum of Cost|Mon|||', 'Reg|Feb|Jan|Mar|Grand Total', 'E|20|10||30', 'N||7|8|15', 'W|6|5||11', 'Grand Total|26|22|8|56']); }
    { const n = new Net(2, base(true)), [a, b] = n.wbs; a.sheets[0].setValues('D2', [[100]]); b.sheets[0].setValues('D3', [[200]]); X.refreshPivots(a); X.refreshPivots(b); n.drain(); expect(settled(n)[1]).toBe('E|300'); }
  });
  it('undoing a filter leaves what the other filters say', () => {
    const n = new Net(2, base()), [a, b] = n.wbs, f = (w: X.Workbook, i: number, values: string[]) => { const s = w.sheets[0], t = s.meta.tables[0]; X.setColumnFilter(s, { filter: { ...(t.filter ?? { cols: {} }), ref: t.ref }, table: t, body: X.dataRange(t) }, i, { values }); };
    f(a, 0, ['E', 'W']); n.drain(); f(b, 1, ['Jan']); n.drain(); a.undo(); n.drain(); for (const w of [...n.wbs, n.host.workbook]) expect([1, 2, 3, 4, 5, 6].filter((r) => !w.sheets[0].rowInfo.get(r)?.filtered)).toEqual([1, 3, 5]);
  });
  it('a formula with a name, table or column that is renamed at that moment uses the new one', () => {
    const cases: [(w: X.Workbook) => void, string, string][] = [[(w) => X.updateName(w, w.meta.names[0], { ...w.meta.names[0], name: 'Quota' }), '=Rate+1', '=Quota+1'], [(w) => X.renameTable(w.sheets[0], w.sheets[0].meta.tables[0].id, 'Facts'), '=MAX(Data[Cost])', '=MAX(Facts[Cost])'], [(w) => { const t = w.sheets[0].meta.tables[0]; X.renameColumn(w.sheets[0], t.id, t.columns[3].id, 'Amount'); }, '=MAX(Data[Cost])', '=MAX(Data[Amount])']];
    for (const [ren, f, now] of cases) for (const first of [0, 1]) { const wb = base(); wb.setWb('names', [{ name: 'Rate', ref: '0.5' }]); const n = new Net(2, wb), [a, b] = n.wbs; if (first) { b.sheets[1].set('A1', f); ren(a); } else { ren(a); b.sheets[1].set('A1', f); } n.drain(); for (const w of [...n.wbs, n.host.workbook]) expect(w.formulaText(w.sheets[1], 0, 0)).toBe(now); a.undo(); n.drain(); expect(b.formulaText(b.sheets[1], 0, 0)).toBe(f); }
  });
  it('offline edits find their record when the host started anew', () => {
    const wb = new X.Workbook(); wb.sheets[0].setValues('A1', [['Job', 'Hours'], ['J1', 1], ['J2', 2], ['J3', 3], ['J4', 4]]); const n = new Net(2, wb), [a, b] = n.wbs; n.off(0); a.sheets[0].setValues('B4', [[33]]); a.sheets[0].setValues('B2', [[11]]);
    X.insertAxis(b.sheets[0], 'row', 1, 1); b.sheets[0].setValues('A2', [['J0', 0]]); X.sortRange(b.sheets[0], R('A2:B6'), [{ col: 0, desc: true }]); n.drain(); n.off(1); n.host = new X.CollabHost(X.fromJSON(JSON.parse(JSON.stringify(X.toJSON(n.host.workbook))))); n.back(1); n.drain(); n.back(0); n.drain();
    expect(agree(n)[0]).toEqual(['Job|Hours', 'J4|4', 'J3|33', 'J2|2', 'J1|11', 'J0|0']); expect(n.cs[0].unsaved).toBe(false);
  });
});
describe('fields', () => {
  it('a renamed column keeps everything in views that names it', () => {
    const wb = base(), s = wb.sheets[0], t = () => s.meta.tables[0]; X.setViews(s, t().id, [{ id: 'v', name: 'V', type: 'grid', filter: { join: 'and', items: [{ column: 'Cost', cond: { op: 'gt', value: 7 } }, { join: 'or', items: [{ column: 'Cost', cond: { op: 'lt', value: 99 } }] }] }, summaries: { Cost: 'sum' }, widths: { Cost: 200 }, form: { fields: ['Cost'], required: ['Cost'] } as any }]);
    const was = X.viewRows(s, t(), t().views![0]); expect(was).toEqual([1, 2, 6]); X.renameColumn(s, t().id, t().columns[3].id, 'Amount'); const v = t().views![0]; expect(X.viewRows(s, t(), v)).toEqual(was); expect(JSON.stringify(v)).not.toContain('Cost');
  });
  it('values fit the new type of a field', () => {
    const conv = (vals: any[], to: any, options: any = {}) => { const wb = new X.Workbook(), s = wb.sheets[0]; s.setValues('A1', [['V'], ...vals.map((v) => [v])]); const t = X.createTable(s, { r1: 0, c1: 0, r2: vals.length, c2: 0 }); X.setColumnType(s, t.id, t.columns[0].id, to, options); return vals.map((_, i) => s.value(i + 1, 0)); };
    expect(conv([true, false], 'number')).toEqual([1, 0]); expect(conv([3, 9, 2.6], 'rating', { max: 5 })).toEqual([3, 5, 3]); expect(conv([46000.75, 46001], 'date')).toEqual([46000, 46001]); expect(conv(['Y', 'y', 'n'], 'singleSelect')).toEqual(['Y', 'Y', 'n']);
  });
  it('a name that reads as a cell is refused', () => { const wb = base(); wb.setWb('names', [{ name: 'Rate', ref: '0.5' }]); expect(() => X.updateName(wb, wb.meta.names[0], { ...wb.meta.names[0], name: 'N4' })).toThrow(/can't be used as a name/); });
});
