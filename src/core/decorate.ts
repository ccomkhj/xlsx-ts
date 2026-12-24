import { intersects, type Range } from './address.js';
import { setStyle, withoutRules } from './edit.js';
import type { CfRule } from './model.js';
import type { Sheet } from './sheet.js';
import type { Border, StylePatch } from './style.js';
import { updateTable } from './tables.js';

/** Ways to decorate a block of cells. */
export const DECORATIONS = [
  { id: 'clean', label: 'Clean' }, { id: 'banner', label: 'Banner' }, { id: 'stripes', label: 'Stripes' }, { id: 'soft', label: 'Soft' }, { id: 'boxed', label: 'Boxed' }, { id: 'tiles', label: 'Tiles' }, { id: 'report', label: 'Report' }, { id: 'headline', label: 'Headline' },
] as const;
export type Decoration = (typeof DECORATIONS)[number]['id'];
export interface DecorateOptions {
  /** Which of the six colours of the theme, 1 to 6. */ color?: number;
  /** Whether the first row holds names and the last row totals. Found out when left out. */ header?: boolean; total?: boolean;
}
const FRESH: StylePatch = { bg: null, color: null, bold: null, italic: null, size: null, pattern: null, patternColor: null, bt: null, bb: null, bl: null, br: null };
const number = (v: unknown) => typeof v === 'number';
/** Whether a block starts with names and ends with totals. */
export function partsOfBlock(s: Sheet, g: Range): { header: boolean; total: boolean } {
  if (g.r2 === g.r1) return { header: false, total: false }; let names = 0, other = 0, below = 0, sums = 0, word = false;
  for (let c = g.c1; c <= g.c2; c++) {
    const v = s.value(g.r1, c); if (typeof v === 'string' && v !== '') names++; else if (v !== null && v !== '') other++; for (let r = g.r1 + 1; r <= Math.min(g.r2, g.r1 + 8); r++) if (number(s.value(r, c))) { below++; break; }
    const x = s.cell(g.r2, c); if (x?.f && /\b(SUM|SUBTOTAL|AVERAGE|COUNTA?|AGGREGATE)\(/i.test(s.wb.formulaText(s, g.r2, c) ?? '')) sums++; if (typeof x?.v === 'string' && /^(grand |sub ?)?total\b|^(sum|summe|gesamt|insgesamt|somme|suma|totale)\b/i.test(x.v.trim())) word = true;
  }
  let bold = false; for (let c = g.c1; c <= g.c2 && !bold; c++) bold = !!s.style(g.r1, c).bold && !s.style(g.r1 + 1, c).bold;
  return { header: other === 0 && names > 0 && (names >= (g.c2 - g.c1 + 1) / 2) && (below > 0 || bold || g.r2 - g.r1 >= 2), total: g.r2 - g.r1 >= 2 && (word || sums > 0) };
}
const TABLE: Record<Decoration, (k: number) => string> = { clean: (k) => 'Light' + (1 + k), banner: (k) => 'Light' + (8 + k), stripes: (k) => 'Medium' + (1 + k), soft: (k) => 'Medium' + (22 + k), boxed: (k) => 'Light' + (15 + k), tiles: (k) => 'Medium' + (8 + k), report: (k) => 'Light' + (1 + k), headline: (k) => 'Light' + (1 + k) };
const bandsIn = (l: CfRule[], g: Range) => l.some((r) => r.id.startsWith('decor-') && r.ranges.some((q) => intersects(q, g)));

/** Style a block of cells at once: header, body, totals. The colours are those of the theme, and change with it. `null` takes fills, lines and text styles away. Number formats and values stay. A table inside gets the matching table style. */
export function decorate(s: Sheet, g: Range, how: Decoration | null, o: DecorateOptions = {}) {
  const { wb } = s, k = Math.max(1, Math.min(6, Math.round(o.color ?? 1))), A = `theme:${3 + k}`, t = (x: number) => `${A}:${x}`, line = (style: Border['style'], color = A): Border => ({ style, color });
  wb.transact(how ? 'Decorate' : 'Remove Decoration', () => {
    const tables = s.meta.tables.filter((q) => intersects(q.ref, g)); if (tables.length) { for (const q of tables) updateTable(s, q.id, { style: how ? 'TableStyle' + TABLE[how](k) : undefined }); return; }
    if (bandsIn(s.meta.cf, g)) { const own = s.meta.cf.filter((r) => r.id.startsWith('decor-')), rest = s.meta.cf.filter((r) => !r.id.startsWith('decor-')); wb.setMeta(s, 'cf', [...rest, ...withoutRules(wb, own, [g])]); }
    setStyle(s, [g], FRESH); if (!how) return;
    const guess = partsOfBlock(s, g), header = (o.header ?? guess.header) && g.r2 > g.r1, total = (o.total ?? guess.total) && g.r2 > g.r1 + (header ? 1 : 0), body: Range = { ...g, r1: g.r1 + (header ? 1 : 0), r2: g.r2 - (total ? 1 : 0) }, head: Range = { ...g, r2: g.r1 }, foot: Range = { ...g, r1: g.r2 };
    const put = (r: Range, p: StylePatch) => { if (r.r2 >= r.r1 && r.c2 >= r.c1) setStyle(s, [r], p); }, onHead = (p: StylePatch) => { if (header) put(head, { bold: true, ...p }); }, onFoot = (p: StylePatch) => { if (total) put(foot, { bold: true, ...p }); };
    const inner = (r: Range, b: Border) => put({ ...r, r2: r.r2 - 1 }, { bb: b }), frame = (b: Border) => { put({ ...g, r2: g.r1 }, { bt: b }); put({ ...g, r1: g.r2 }, { bb: b }); put({ ...g, c2: g.c1 }, { bl: b }); put({ ...g, c1: g.c2 }, { br: b }); };
    if (how === 'clean') { inner(body, line('thin', t(0.8))); onHead({ color: t(-0.25), bb: line('medium') }); onFoot({ bt: line('thin') }); }
    else if (how === 'banner') { inner(body, line('thin', t(0.8))); put({ ...body, r1: body.r2 }, { bb: line('medium') }); onHead({ bg: A, color: 'theme:0' }); onFoot({ bb: line('medium') }); }
    else if (how === 'stripes') {
      onHead({ bg: A, color: 'theme:0' }); onFoot({ bt: line('medium') }); if (body.r2 > body.r1) wb.setMeta(s, 'cf', [...s.meta.cf, { id: 'decor-' + Math.random().toString(36).slice(2), type: 'formula', formula: `MOD(ROW(),2)=${(body.r1 + 2) % 2}`, ranges: [body], style: { bg: t(0.85) } } as CfRule]); // a rule, so that the stripes stay even after sorting and inserting
    } else if (how === 'soft') { put(g, { bg: t(0.9) }); onHead({ bg: t(0.75), color: t(-0.4) }); onFoot({ bg: t(0.75) }); }
    else if (how === 'boxed') { inner(g, line('thin', t(0.6))); put({ ...g, c2: g.c2 - 1 }, { br: line('thin', t(0.6)) }); onHead({ bg: t(0.85), color: t(-0.4) }); onFoot({ bt: line('medium') }); frame(line('medium')); }
    else if (how === 'tiles') { put(g, { bg: t(0.85) }); onHead({ bg: A, color: 'theme:0' }); onFoot({ bg: t(0.65) }); const gap = line('thick', 'theme:0'); inner(g, gap); put({ ...g, c2: g.c2 - 1 }, { br: gap }); }
    else if (how === 'report') { put(head, { bt: line('medium', t(-0.4)) }); onHead({ bt: line('medium', t(-0.4)), bb: line('thin', t(-0.4)) }); if (total) onFoot({ bt: line('thin', t(-0.4)), bb: line('double', t(-0.4)) }); else put(foot, { bb: line('medium', t(-0.4)) }); }
    else { onHead({ size: 14, color: A, bb: line('thick') }); put({ ...body, c2: body.c1 }, { bold: true }); onFoot({ size: 13, color: A, bt: line('thin') }); }
    if (header) for (let c = g.c1; c <= g.c2; c++) { const v = s.value(body.r1, c), st = s.style(g.r1, c); if (number(v) && !st.align) setStyle(s, [{ r1: g.r1, r2: g.r1, c1: c, c2: c }], { align: 'right' }); }
  });
}
