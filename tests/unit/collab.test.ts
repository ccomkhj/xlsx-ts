import { describe, expect, it } from 'vitest';
import { Collab, CollabHost, createTable, insertAxis, deleteAxis, mergeCells, setStyle, sortRange, toJSON, uid, updateTable, Workbook } from '../../src/core/index.js';

const rng = (a: number) => () => ((a = (a * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff);
/** Comparable content: values, formulas, formats and settings, without cached results or ids handed out while editing. */
const snap = (wb: Workbook) => { const j = toJSON(wb), f = j.formulas; return JSON.stringify([wb.meta.names, wb.sheets.map((s) => { const cells: any[] = []; s.each({ r1: 0, c1: 0, r2: 1e6, c2: 1e4 }, (x, r, c) => { if (x.p && !x.x) return; if (x.v === null && !x.f && !x.s && !x.x) return; cells.push([r, c, x.f ? '=' + x.f.text({ r, c, sheetName: wb.sheetNameOf }) : x.v, wb.styles.get(x.s), x.x ?? 0]); }); return [s.id, { ...s.meta }, cells, [...s.rowInfo].sort((a, b) => a[0] - b[0]), [...s.colInfo].sort((a, b) => a[0] - b[0])]; }), void f]); };
class Net {
  q: (() => void)[][] = []; host: CollabHost; clients: { c: Collab; wb: Workbook; link: any; up: number; down: number }[] = [];
  constructor(n: number, start: Workbook) { this.host = new CollabHost(start); for (let i = 0; i < n; i++) this.join(); }
  join() { const up = this.q.push([]) - 1, down = this.q.push([]) - 1, wb = new Workbook(); let c!: Collab; const link = this.host.connect((m) => this.q[down].push(() => c.receive(m))); c = new Collab(wb, { name: 'P' + up, send: (m) => { this.q[up].push(() => link.receive(m)); } }); this.clients.push({ c, wb, link, up, down }); c.open(); }
  step(r: () => number) { const l = this.q.filter((x) => x.length); if (!l.length) return false; l[Math.floor(r() * l.length)].shift()!(); return true; }
  drain(r: () => number) { while (this.step(r)); }
}
const rule = (s: any, c: number, n: number) => s.wb.setMeta(s, 'cf', [...s.meta.cf, { id: uid(), ranges: [{ r1: 0, c1: c, r2: 5, c2: c }], type: 'top', n }]);
const base = () => { const wb = new Workbook(), s = wb.sheets[0]; wb.transact('x', () => { wb.setRange(s, 0, 0, Array.from({ length: 12 }, (_, i) => [i, i * 2, `=A${i + 1}+B${i + 1}`, 'x' + i])); wb.setRange(s, 14, 0, [['=SUM(A1:A12)', '=SUM(B1:B12)']]); wb.setRange(s, 20, 5, [['Name', 'Qty'], ['a', 1], ['b', 2]]); createTable(s, { r1: 20, c1: 5, r2: 22, c2: 6 }, { header: true }); }); return wb; };

describe('collaboration', () => {
  it('merges edits to different cells and settings', () => {
    const r = rng(1), n = new Net(2, base()); n.drain(r); const [a, b] = n.clients, sa = a.wb.sheets[0], sb = b.wb.sheets[0];
    a.wb.setRange(sa, 0, 0, [[100]]); b.wb.setRange(sb, 1, 0, [[200]]); setStyle(sb, [{ r1: 0, c1: 0, r2: 0, c2: 0 }], { bold: true }); rule(sa, 0, 3); rule(sb, 1, 2);
    n.drain(r); expect(snap(a.wb)).toBe(snap(b.wb)); expect(sa.value(0, 0)).toBe(100); expect(sa.style(0, 0).bold).toBe(true); expect(sa.meta.cf).toHaveLength(2); expect(sa.value(14, 0)).toBe(sb.value(14, 0));
  });
  it('moves typing past rows inserted by someone else', () => {
    const r = rng(2), n = new Net(2, base()); n.drain(r); const [a, b] = n.clients;
    insertAxis(a.wb.sheets[0], 'row', 3, 2); b.wb.setRange(b.wb.sheets[0], 8, 4, [['=A9*10']]); n.drain(r);
    expect(snap(a.wb)).toBe(snap(b.wb)); expect(a.wb.formulaText(a.wb.sheets[0], 10, 4)).toBe('=A11*10'); expect(a.wb.formulaText(b.wb.sheets[0], 16, 0)).toBe('=SUM(A1:A14)');
  });
  it('undo takes back only your own change', () => {
    const r = rng(3), n = new Net(2, base()); n.drain(r); const [a, b] = n.clients;
    a.wb.setRange(a.wb.sheets[0], 5, 0, [['mine']]); n.drain(r); insertAxis(b.wb.sheets[0], 'row', 0, 1); b.wb.setRange(b.wb.sheets[0], 6, 1, [['theirs']]); n.drain(r); expect(a.wb.sheets[0].value(6, 0)).toBe('mine');
    a.wb.undo(); n.drain(r); expect([a.wb.sheets[0].value(6, 0), a.wb.sheets[0].value(6, 1)]).toEqual([5, 'theirs']); a.wb.redo(); n.drain(r); expect(b.wb.sheets[0].value(6, 0)).toBe('mine'); expect(snap(a.wb)).toBe(snap(b.wb));
  });
  it('resumes after a lost connection without losing or repeating edits', () => {
    const r = rng(4), n = new Net(2, base()); n.drain(r); const [a, b] = n.clients;
    a.wb.setRange(a.wb.sheets[0], 0, 0, [['one']]); n.q[a.up].shift()!(); n.q[a.down] = []; a.link.close(); a.c.close(); // the host has it, the author doesn't know
    a.wb.setRange(a.wb.sheets[0], 0, 1, [['two']]); insertAxis(b.wb.sheets[0], 'row', 0, 1); n.drain(r);
    a.link = n.host.connect((m) => n.q[a.down].push(() => a.c.receive(m))); n.q[a.up] = []; (a.c as any).o.send = (m: string) => n.q[a.up].push(() => a.link.receive(m)); a.c.open(); n.drain(r);
    expect(snap(a.wb)).toBe(snap(b.wb)); expect([a.wb.sheets[0].value(1, 0), a.wb.sheets[0].value(1, 1)]).toEqual(['one', 'two']); expect(a.c.unsaved).toBe(false);
  });
  it('refuses edits from viewers and restores their copy', () => {
    const host = new CollabHost(base(), { allow: (u) => u?.role !== 'viewer' }), wb = new Workbook(); let c!: Collab; const q: (() => void)[] = [], link = host.connect((m) => q.push(() => c.receive(m)), { role: 'viewer' }); c = new Collab(wb, { name: 'viewer', send: (m) => q.push(() => link.receive(m)) }); c.open(); const go = () => { while (q.length) q.shift()!(); }; go();
    wb.setRange(wb.sheets[0], 0, 0, [['no']]); go(); expect(wb.sheets[0].value(0, 0)).toBe(0); expect(host.seq).toBe(0);
  });
  it('converges for random concurrent edits', () => {
    for (let seed = 1; seed <= 150; seed++) {
      const r = rng(seed * 7919), n = new Net(3, base()), I = (k: number) => Math.floor(r() * k); n.drain(r); const trace: string[] = [];
      for (let i = 0; i < 40; i++) {
        const w = n.clients[I(3)].wb, s = w.sheets[I(w.sheets.length)], k = I(17); trace.push(`${n.clients.findIndex((x) => x.wb === w)}:${k}`);
        try {
          if (k < 5) w.setRange(s, I(24), I(8), [[r() < 0.4 ? `=SUM(A${1 + I(20)}:B${1 + I(20)})+${r() < 0.3 ? '$C$' : 'C'}${1 + I(20)}` : I(100)]]); else if (k < 7) insertAxis(s, r() < 0.7 ? 'row' : 'col', I(12), 1 + I(3)); else if (k < 9) { const at = I(12); deleteAxis(s, r() < 0.7 ? 'row' : 'col', [[at, at + I(3)]]); }
          else if (k === 9) setStyle(s, [{ r1: I(10), c1: I(5), r2: 10 + I(5), c2: 5 }], { bg: ['#ff0000', '#00ff00'][I(2)] }); else if (k === 10) w.undo(); else if (k === 11) { if (r() < 0.5) w.redo(); else w.undo(); }
          else if (k === 12) { if (w.sheets.length < 4) w.addSheet(); else w.removeSheet(s); } else if (k === 13) mergeCells(s, [{ r1: 26, c1: I(4), r2: 27, c2: 5 + I(3) }]); else if (k === 14) sortRange(s, { r1: 0, c1: 0, r2: 8, c2: 3 }, [{ col: 0, desc: r() < 0.5 }]);
          else if (k === 15) { const t = s.meta.tables[0]; if (t) updateTable(s, t.id, { views: [...(t.views ?? []), { id: uid(), name: 'V', type: 'grid' }] }); } else w.renameSheet(s, 'S' + I(1000));
        } catch (e) { if (!/^(EditError|Error)$/.test((e as Error).name)) throw e; }
        for (let j = I(6); j > 0; j--) n.step(r);
      }
      n.drain(r); const h = snap(n.host.workbook); n.clients.forEach((c, i) => { if (snap(c.wb) !== h) { const a = snap(c.wb); let p = 0; while (a[p] === h[p]) p++; throw new Error(`seed ${seed}, client ${i} differs: ${a.slice(Math.max(0, p - 120), p + 120)}\n  host: ${h.slice(Math.max(0, p - 120), p + 120)}\n${trace.join(' ')}`); } expect(c.c.unsaved).toBe(false); });
    }
  }, 60000);
});
