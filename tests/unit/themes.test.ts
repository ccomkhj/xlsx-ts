import { describe, expect, it } from 'vitest';
import { contrast, inkFor, isTheme, luminance, setBackground, setTheme, skinOf, THEMES, themeOf, type SheetTheme } from '../../src/core/themes.js';
import { DECORATIONS, decorate, fromJSON, insertAxis, parseRange, partsOfBlock, fromText, readXlsx, sortRange, toJSON, toText, Workbook, writeXlsx } from '../../src/core/index.js';
import { paletteOf } from '../../src/react/grid/theme.js';
import { resolveColor } from '../../src/react/grid/colors.js';
import { themeFor } from '../../src/react/charts/util.js';

const g = (t: string) => parseRange(t)!;
const list = () => { const wb = new Workbook(), s = wb.sheets[0]; wb.setRange(s, 1, 1, [['Region', 'Q1', 'Q2'], ['North', 12, 15], ['South', 9, 11], ['East', 20, 8], ['Total', '=SUM(C3:C5)', '=SUM(D3:D5)']]); return { wb, s }; };

describe('themes', () => {
  it('are readable in light and dark', () => {
    const weak: string[] = [], check = (what: string, a: string, b: string, min: number) => { const k = contrast(a, b); if (k < min) weak.push(`${what} ${k.toFixed(2)}`); };
    for (const [id, t] of Object.entries(THEMES) as [string, SheetTheme][]) for (const dark of [false, true]) {
      const k = skinOf(t, dark), n = `${id} ${dark ? 'dark' : 'light'}`, p = paletteOf(k, undefined, k.dark)!, c = themeFor(k);
      check(n + ' text', k.ink, k.paper, 7); check(n + ' text on panels', k.ink, k.panel, 7); if (k.band) check(n + ' text on bands', k.ink, k.band, 7);
      check(n + ' accent', k.accent, k.paper, 3); check(n + ' on accent', k.onAccent, k.accent, 4.5); check(n + ' header', k.headInk, k.headBg, 4.5);
      for (let i = 4; i < 10; i++) { check(`${n} white on colour ${i - 3}`, '#ffffff', k.palette[i], 3); check(`${n} heading ${i - 3}`, resolveColor(`theme:${i}:-0.4`, p)!, resolveColor(`theme:${i}:0.75`, p)!, 4.5); check(`${n} text on tint ${i - 3}`, k.ink, resolveColor(`theme:${i}:0.65`, p)!, 4.5); }
      c.palette.slice(0, 6).forEach((x, i) => check(`${n} chart colour ${i + 1}`, x, c.surface, 2.99)); check(n + ' chart labels', c.muted, c.surface, 4.5);
    }
    expect(weak).toEqual([]);
  });
  it('take only what can be used', () => {
    for (const id of Object.keys(THEMES)) expect(isTheme(themeOf(id))).toBe(true);
    expect(isTheme('nope')).toBe(false); expect(isTheme('toString')).toBe(false); expect(isTheme({ name: 'x', paper: 'white', ink: '#000000', accent: '#ff0000' })).toBe(false); expect(isTheme({ name: 'x', paper: '#ffffff', ink: '#000000', accent: '#ff0000', font: 'a;background:url(x)' })).toBe(false);
    expect(isTheme({ name: 'x', paper: '#ffffff', ink: '#000000', accent: '#ff0000' })).toBe(true); expect(() => setTheme(new Workbook(), 'nope' as any)).toThrow(/no theme named/);
  });
  it('make a dark version of a theme that has only three colours', () => {
    const k = skinOf({ name: 'x', paper: '#ffffff', ink: '#222222', accent: '#aa2266' }, true); expect(luminance(k.paper)).toBeLessThan(0.05); expect(contrast(k.accent, k.paper)).toBeGreaterThan(4.5); expect(inkFor('#ffd45e')).toBe('#14171a');
  });
  it('are one step to undo, and survive every way of saving', () => {
    const { wb, s } = list(); setTheme(wb, 'lagoon'); setBackground(s, 'data:image/png;base64,iVBORw0KGgo=', 0.3); expect(wb.meta.theme![4]).toBe('#0a7583');
    for (const w of [fromJSON(JSON.parse(JSON.stringify(toJSON(wb)))), fromText(toText(wb)), readXlsx(writeXlsx(wb))]) { expect(w.meta.design).toBe('lagoon'); expect(w.meta.theme![4]).toBe('#0a7583'); expect(w.sheets[0].meta.background).toEqual({ src: 'data:image/png;base64,iVBORw0KGgo=', strength: 0.3 }); }
    wb.undo(); expect(s.meta.background).toBeUndefined(); wb.undo(); expect(wb.meta.design).toBeUndefined(); expect(wb.meta.theme).toBeUndefined(); wb.redo(); expect(wb.meta.design).toBe('lagoon');
    const own = { name: 'Ours', paper: '#fffdf8', ink: '#201a10', accent: '#884400', font: 'Inter, sans-serif' }; setTheme(wb, own); expect(readXlsx(writeXlsx(wb)).meta.design).toEqual(own);
  });
  it('drop a broken theme from a file', () => { const j = JSON.parse(JSON.stringify(toJSON(list().wb))); (j.meta ?? j).design = { name: 1 }; let w: Workbook | null = null; try { w = fromJSON(j); } catch { /* refusing the file is fine too */ } expect(w?.meta.design).toBeUndefined(); });
});

describe('decorate', () => {
  it('finds the header and the totals', () => {
    const { wb, s } = list(); expect(partsOfBlock(s, g('B2:D6'))).toEqual({ header: true, total: true }); expect(partsOfBlock(s, g('B3:D5'))).toEqual({ header: false, total: false });
    wb.setRange(s, 10, 0, [['Name', 'City'], ['Mia', 'Bern'], ['Ada', 'Graz']]); expect(partsOfBlock(s, g('A11:B13'))).toEqual({ header: true, total: false });
  });
  it('is one step, leaves values and number formats alone, and can be taken away', () => {
    for (const d of DECORATIONS) {
      const { wb, s } = list(); wb.styles.list; s.wb.transact('nf', () => { for (const r of [2, 3, 4]) wb.putCell(s, r, 2, { ...s.cell(r, 2)!, s: wb.styles.intern({ nf: '0.00' }) }); }); const plain = JSON.stringify(toJSON(wb).sheets), steps = wb.undoStack.length;
      decorate(s, g('B2:D6'), d.id, { color: 3 }); expect(wb.undoStack.length).toBe(steps + 1); expect(s.style(1, 1).bold).toBe(true); expect(s.style(2, 2).nf).toBe('0.00'); expect(s.value(5, 2)).toBe(41); expect(s.style(1, 2).align).toBe('right');
      expect(JSON.stringify(toJSON(wb))).toContain('theme:6'); wb.undo(); expect(JSON.stringify(toJSON(wb).sheets)).toBe(plain); wb.redo();
      decorate(s, g('B2:D6'), null); expect(s.meta.cf).toEqual([]); for (let r = 1; r < 6; r++) for (let c = 1; c < 4; c++) { const { align, nf, ...rest } = s.style(r, c); void align; void nf; expect(rest).toEqual({}); }
    }
  });
  it('replaces the decoration before it', () => { const { s } = list(); decorate(s, g('B2:D6'), 'stripes'); decorate(s, g('B2:D6'), 'stripes', { color: 2 }); expect(s.meta.cf).toHaveLength(1); decorate(s, g('B2:D6'), 'clean'); expect(s.meta.cf).toHaveLength(0); expect(s.style(1, 1).bg).toBeUndefined(); });
  it('keeps stripes in place when rows are sorted or inserted, and rules of one’s own', () => {
    const { wb, s } = list(); wb.setMeta(s, 'cf', [{ id: 'mine', ranges: [g('C3:D5')], type: 'cell', op: 'gt', f1: '10', style: { bold: true } }]); decorate(s, g('B2:D6'), 'stripes'); insertAxis(s, 'row', 3, 1); sortRange(s, g('B3:D6'), [{ col: 1 }] as any);
    expect(s.meta.cf.map((r) => r.id === 'mine')).toEqual([true, false]); expect(s.meta.cf[1].ranges[0]).toMatchObject({ r1: 2, r2: 5 }); decorate(s, g('B2:D7'), null); expect(s.meta.cf.map((r) => r.id)).toEqual(['mine']);
  });
  it('gives tables a table style', async () => { const { s } = list(), { createTable } = await import('../../src/core/tables.js'); createTable(s, g('B2:D6')); decorate(s, g('B2:D6'), 'boxed', { color: 2 }); expect(s.meta.tables[0].style).toBe('TableStyleLight17'); expect(s.style(1, 1).bg).toBeUndefined(); });
  it('stays in the colours of the theme in Excel files', () => { const { wb, s } = list(); setTheme(wb, 'ledger'); decorate(s, g('B2:D6'), 'banner'); const w = readXlsx(writeXlsx(wb)), t = w.sheets[0]; expect(t.style(1, 1)).toMatchObject({ bg: 'theme:4', color: 'theme:0', bold: true }); expect(resolveColor(t.style(1, 1).bg, w.meta.theme)).toBe('#1f7040'); });
});
