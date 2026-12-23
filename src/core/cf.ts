import { inRange, type Range } from './address.js';
import { dateToSerial, serialToParts } from './dates.js';
import { displayText } from './display.js';
import { CellError } from './errors.js';
import { compare, equals, scalar } from './formula/coerce.js';
import type { Scalar } from './formula/values.js';
import type { CfPoint, CfRule } from './model.js';
import type { Sheet } from './sheet.js';
import type { StylePatch } from './style.js';

export interface CfResult {
  style?: StylePatch;
  bar?: { from: number; to: number; axis: number; color: string; negative: boolean; gradient: boolean; hideValue: boolean };
  icon?: { set: string; index: number; count: number; hideValue: boolean };
}
export const ICON_SETS: Record<string, number> = {
  '3Arrows': 3, '3ArrowsGray': 3, '3Triangles': 3, '3TrafficLights1': 3, '3TrafficLights2': 3, '3Signs': 3, '3Symbols': 3, '3Symbols2': 3, '3Flags': 3, '3Stars': 3,
  '4Arrows': 4, '4ArrowsGray': 4, '4RedToBlack': 4, '4Rating': 4, '4TrafficLights': 4, '5Arrows': 5, '5ArrowsGray': 5, '5Rating': 5, '5Quarters': 5, '5Boxes': 5,
};
interface Stats { nums: number[]; sorted: number[]; min: number; max: number; avg: number; sd: number; counts: Map<string, number> | null }
const key = (v: Scalar) => (typeof v === 'string' ? 's' + v.toLowerCase() : typeof v === 'number' ? 'n' + v : typeof v === 'boolean' ? 'b' + v : '');

/** Evaluates a sheet's conditional formats, caching per workbook version. */
export class CfEngine {
  private version = -1; private rules: CfRule[] | null = null;
  private stats = new Map<string, Stats>();
  private cells = new Map<number, CfResult | null>();
  private consts = new Map<string, Scalar>();
  constructor(readonly sheet: Sheet) {}

  at(r: number, c: number): CfResult | null {
    const s = this.sheet, rules = s.meta.cf;
    if (!rules.length) return null;
    if (this.version !== s.wb.version || this.rules !== rules) { this.version = s.wb.version; this.rules = rules; this.stats.clear(); this.cells.clear(); this.consts.clear(); }
    const k = r * 16384 + c;
    let out = this.cells.get(k);
    if (out === undefined) { this.cells.set(k, (out = this.compute(r, c))); }
    return out;
  }
  private compute(r: number, c: number): CfResult | null {
    let out: CfResult | null = null;
    for (const rule of this.sheet.meta.cf) {
      if (!rule.ranges.some((g) => inRange(g, r, c))) continue;
      const hit = this.apply(rule, r, c);
      if (!hit) continue;
      out ??= {};
      if (hit.style) out.style = { ...hit.style, ...out.style };
      if (hit.bar && !out.bar) out.bar = hit.bar;
      if (hit.icon && !out.icon) out.icon = hit.icon;
      if (rule.stop) break;
    }
    return out;
  }
  private getStats(rule: CfRule): Stats {
    let st = this.stats.get(rule.id);
    if (!st) {
      const nums: number[] = [];
      for (const g of rule.ranges) this.sheet.each(g, (x) => { if (typeof x.v === 'number') nums.push(x.v); });
      const sum = nums.reduce((a, b) => a + b, 0), avg = sum / (nums.length || 1);
      let counts: Map<string, number> | null = null;
      if (rule.type === 'duplicate' || rule.type === 'unique') { counts = new Map(); for (const g of rule.ranges) this.sheet.each(g, (x) => { const k = key(x.v); if (k) counts!.set(k, (counts!.get(k) ?? 0) + 1); }); }
      const sorted = nums.slice().sort((a, b) => a - b);
      st = { nums, sorted, min: sorted[0] ?? 0, max: sorted[sorted.length - 1] ?? 0, avg, sd: Math.sqrt(nums.reduce((a, b) => a + (b - avg) ** 2, 0) / (nums.length || 1)), counts };
      this.stats.set(rule.id, st);
    }
    return st;
  }
  private formula(f: string, rule: { ranges: Range[] }, r: number, c: number): Scalar {
    const g = rule.ranges[0];
    const plain = /^-?[\d.]+$/.test(f) ? +f : /^"[^"]*"$/.test(f) ? f.slice(1, -1) : undefined;
    if (plain !== undefined) return plain;
    return scalar(this.sheet.wb.evaluate(f, this.sheet, r, c, { r: g.r1, c: g.c1 }));
  }
  private point(p: CfPoint, rule: CfRule, st: Stats, side: 'min' | 'max'): number {
    const n = () => { const v = this.formula(String(p.value ?? 0), rule, rule.ranges[0].r1, rule.ranges[0].c1); return typeof v === 'number' ? v : 0; };
    switch (p.type) {
      case 'min': return st.min; case 'max': return st.max;
      case 'auto': return side === 'min' ? Math.min(0, st.min) : Math.max(0, st.max);
      case 'percent': return st.min + ((st.max - st.min) * n()) / 100;
      case 'percentile': { const a = st.sorted; if (!a.length) return 0; const i = ((a.length - 1) * n()) / 100, lo = Math.floor(i); return a[lo] + ((a[lo + 1] ?? a[lo]) - a[lo]) * (i - lo); }
      default: return n();
    }
  }
  private apply(rule: CfRule, r: number, c: number): CfResult | null {
    const s = this.sheet, v = s.value(r, c), yes = (b: boolean): CfResult | null => (b ? { style: rule.style } : null);
    switch (rule.type) {
      case 'formula': { const x = this.formula(rule.formula, rule, r, c); return yes(x === true || (typeof x === 'number' && x !== 0)); }
      case 'cell': {
        if (v instanceof CellError) return null;
        const a = this.formula(rule.f1, rule, r, c), b = rule.f2 !== undefined ? this.formula(rule.f2, rule, r, c) : null;
        if (a instanceof CellError || b instanceof CellError) return null;
        if (v === null && rule.op !== 'eq' && rule.op !== 'ne' && rule.op !== 'lt' && rule.op !== 'lte' && rule.op !== 'between') return null;
        const x = compare(v, a);
        switch (rule.op) {
          case 'gt': return yes(x > 0); case 'gte': return yes(x >= 0); case 'lt': return yes(v !== null && x < 0); case 'lte': return yes(v !== null && x <= 0);
          case 'eq': return yes(equals(v, a)); case 'ne': return yes(!equals(v, a));
          default: { const [lo, hi] = compare(a, b) <= 0 ? [a, b] : [b, a], inside = v !== null && compare(v, lo) >= 0 && compare(v, hi) <= 0; return yes(rule.op === 'between' ? inside : !inside); }
        }
      }
      case 'text': {
        const t = displayText(s, r, c).toLowerCase(), q = (/^=/.test(rule.text) ? String(this.formula(rule.text.slice(1), rule, r, c) ?? '') : rule.text).toLowerCase();
        return yes(rule.op === 'contains' ? t.includes(q) && q !== '' : rule.op === 'notContains' ? !t.includes(q) : rule.op === 'begins' ? t.startsWith(q) && q !== '' : t.endsWith(q) && q !== '');
      }
      case 'date': {
        if (typeof v !== 'number') return null;
        const d = Math.floor(v), t = Math.floor(dateToSerial(new Date())), p = serialToParts(d), n = serialToParts(t), wk = t - n.dow, mo = (p.y - n.y) * 12 + p.m - n.m;
        switch (rule.period) {
          case 'yesterday': return yes(d === t - 1); case 'today': return yes(d === t); case 'tomorrow': return yes(d === t + 1);
          case 'last7Days': return yes(d <= t && d > t - 7); case 'lastWeek': return yes(d >= wk - 7 && d < wk); case 'thisWeek': return yes(d >= wk && d < wk + 7); case 'nextWeek': return yes(d >= wk + 7 && d < wk + 14);
          case 'lastMonth': return yes(mo === -1); case 'thisMonth': return yes(mo === 0); case 'nextMonth': return yes(mo === 1);
        }
        return null;
      }
      case 'blank': return yes(v === null || v === ''); case 'notBlank': return yes(v !== null && v !== '');
      case 'error': return yes(v instanceof CellError); case 'notError': return yes(!(v instanceof CellError));
      case 'duplicate': case 'unique': { const k = key(v); if (!k) return null; const n = this.getStats(rule).counts!.get(k) ?? 0; return yes(rule.type === 'duplicate' ? n > 1 : n === 1); }
      case 'top': {
        if (typeof v !== 'number') return null;
        const { sorted } = this.getStats(rule), n = rule.percent ? Math.max(1, Math.floor((sorted.length * rule.n) / 100)) : Math.min(rule.n, sorted.length);
        return yes(rule.bottom ? v <= sorted[n - 1] : v >= sorted[sorted.length - n]);
      }
      case 'average': {
        if (typeof v !== 'number') return null;
        const st = this.getStats(rule), k = rule.stdDev ?? 0, up = st.avg + k * st.sd, dn = st.avg - k * st.sd;
        return yes(rule.op === 'above' ? v > up : rule.op === 'below' ? v < dn : rule.op === 'aboveEq' ? v >= up : v <= dn);
      }
      case 'scale': {
        if (typeof v !== 'number') return null;
        const st = this.getStats(rule), ps = rule.points.map((p, i) => ({ v: this.point(p, rule, st, i ? 'max' : 'min'), c: p.color ?? '#ffffff' }));
        let i = 0; while (i < ps.length - 2 && v > ps[i + 1].v) i++;
        const a = ps[i], b = ps[i + 1], f = b.v === a.v ? (v >= b.v ? 1 : 0) : Math.max(0, Math.min(1, (v - a.v) / (b.v - a.v)));
        return { style: { bg: mix(a.c, b.c, f) } };
      }
      case 'bar': {
        if (typeof v !== 'number') return null;
        const st = this.getStats(rule), lo = this.point(rule.min ?? { type: 'auto' }, rule, st, 'min'), hi = this.point(rule.max ?? { type: 'auto' }, rule, st, 'max'), span = hi - lo || 1;
        const axis = lo < 0 && hi > 0 ? -lo / span : hi <= 0 ? 1 : 0, x = Math.max(0, Math.min(1, (v - lo) / span));
        return { bar: { from: Math.min(axis, x), to: Math.max(axis, x), axis, color: v < 0 && lo < 0 ? rule.negativeColor ?? '#ff0000' : rule.color, negative: v < 0, gradient: rule.gradient !== false, hideValue: rule.showValue === false } };
      }
      case 'icons': {
        if (typeof v !== 'number') return null;
        const n = ICON_SETS[rule.set] ?? 3, st = this.getStats(rule);
        const pts = rule.points ?? Array.from({ length: n }, (_, i): CfPoint => ({ type: 'percent', value: Math.round((100 * i) / n) }));
        let ix = 0; for (let i = 1; i < n; i++) { const p = this.point(pts[i], rule, st, 'max'); if (pts[i].gte === false ? v > p : v >= p) ix = i; }
        return { icon: { set: rule.set, index: rule.reverse ? n - 1 - ix : ix, count: n, hideValue: rule.showValue === false } };
      }
    }
  }
}
export function mix(a: string, b: string, t: number): string {
  const x = parseInt(a.slice(1), 16), y = parseInt(b.slice(1), 16), f = (s: number) => Math.round(((x >> s) & 255) * (1 - t) + ((y >> s) & 255) * t);
  return '#' + [16, 8, 0].map((s) => f(s).toString(16).padStart(2, '0')).join('');
}
