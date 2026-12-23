import { ERR } from '../../errors.js';
import { textToNumber } from '../../parseInput.js';
import { str } from '../coerce.js';
import { def } from '../registry.js';
import type { Scalar } from '../values.js';

def('ENCODEURL', 'Web', 'text', 'Percent-encodes a text for use in a web address', 's', ([t]) => {
  try { return encodeURIComponent(str(t)).replace(/[!'()*]/g, (c) => '%' + c.charCodeAt(0).toString(16).toUpperCase()); } catch { throw ERR.VALUE; }
});

// ---- FILTERXML: a small XML reader and the common part of XPath 1.0 ---------------------------------------------
interface El { name: string; attrs: Record<string, string>; kids: (El | string)[]; up: El | null }
type Item = El | { attr: string; value: string; of: El } | { text: string; of: El };
type XV = Item[] | string | number | boolean;

const ENT: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const unescape = (s: string) => s.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(\w+));/gi, (_, h, d, n) => { if (n) { if (!(n in ENT)) throw ERR.VALUE; return ENT[n]; } return String.fromCodePoint(h ? parseInt(h, 16) : +d); });
function parseXml(src: string): El {
  const doc: El = { name: '#document', attrs: {}, kids: [], up: null };
  let at = doc, last = 0;
  const re = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[([\s\S]*?)\]\]>|<!DOCTYPE[^>]*>|<\/([\w:.-]+)\s*>|<([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*(?:"[^"<]*"|'[^'<]*'))*)\s*(\/?)>/g;
  const text = (s: string, raw = false) => { if (!s || (at === doc && !s.trim())) return; if (at === doc || (!raw && s.includes('<'))) throw ERR.VALUE; at.kids.push(raw ? s : unescape(s)); };
  for (let m; (m = re.exec(src));) {
    text(src.slice(last, m.index)); last = re.lastIndex;
    if (m[1] !== undefined) text(m[1], true);
    else if (m[2]) { if (at.name !== m[2] || !at.up) throw ERR.VALUE; at = at.up; }
    else if (m[3]) {
      if (at === doc && doc.kids.length) throw ERR.VALUE;
      const e: El = { name: m[3], attrs: {}, kids: [], up: at };
      for (const a of m[4].matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) e.attrs[a[1]] = unescape(a[2] ?? a[3]);
      at.kids.push(e);
      if (!m[5]) at = e;
    }
  }
  text(src.slice(last));
  if (at !== doc || !doc.kids.length) throw ERR.VALUE;
  return doc;
}
const isEl = (x: Item | string): x is El => typeof x === 'object' && 'kids' in x;
const textOf = (x: Item | string): string => (typeof x === 'string' ? x : isEl(x) ? x.kids.map(textOf).join('') : 'attr' in x ? x.value : x.text);
const parentOf = (x: Item): El | null => (isEl(x) ? x.up : x.of);
const toStr = (v: XV): string => (Array.isArray(v) ? (v.length ? textOf(v[0]) : '') : typeof v === 'number' ? (Number.isNaN(v) ? 'NaN' : String(v)) : String(v));
const toNum = (v: XV): number => { if (typeof v === 'number') return v; if (typeof v === 'boolean') return +v; const s = toStr(v).trim(); return /^-?(\d+\.?\d*|\.\d+)$/.test(s) ? +s : NaN; };
const toBool = (v: XV): boolean => (Array.isArray(v) ? v.length > 0 : typeof v === 'number' ? !!v && !Number.isNaN(v) : typeof v === 'string' ? v !== '' : v);

class XPath {
  private t: string[]; private i = 0;
  constructor(src: string, private doc: El) {
    this.t = src.match(/"[^"]*"|'[^']*'|\d+\.?\d*|\.\d+|\/\/|::|\.\.|!=|<=|>=|[\w:-]*\w(?<!:)|[^\s]/g) ?? [];
    // `axis::name` must not be read as one qualified name
    this.t = this.t.flatMap((x) => { const m = /^([\w-]+)::([\w:.-]+)$/.exec(x); return m ? [m[1], '::', m[2]] : [x]; });
  }
  evaluate(): XV { const v = this.or({ n: this.doc, p: 1, s: 1 }); if (this.i < this.t.length) throw ERR.VALUE; return v; }
  private eat(...x: string[]): string | null { return x.includes(this.t[this.i]) ? this.t[this.i++] : null; }
  private need(x: string) { if (!this.eat(x)) throw ERR.VALUE; }
  private or(c: Cx): XV { let a = this.and(c); while (this.eat('or')) { const b = this.and(c); a = toBool(a) || toBool(b); } return a; }
  private and(c: Cx): XV { let a = this.cmp(c); while (this.eat('and')) { const b = this.cmp(c); a = toBool(a) && toBool(b); } return a; }
  private cmp(c: Cx): XV {
    let a = this.sum(c);
    for (let o; (o = this.eat('=', '!=', '<', '>', '<=', '>='));) {
      const b = this.sum(c), l: (string | number | boolean)[] = Array.isArray(a) ? a.map(textOf) : [a], r: (string | number | boolean)[] = Array.isArray(b) ? b.map(textOf) : [b];
      a = l.some((x) => r.some((y) => {
        if (o === '=' || o === '!=') return (typeof x === 'number' || typeof y === 'number' ? toNum(x) === toNum(y) : typeof x === 'boolean' || typeof y === 'boolean' ? toBool(x) === toBool(y) : x === y) === (o === '=');
        const p = toNum(x), q = toNum(y); return o === '<' ? p < q : o === '>' ? p > q : o === '<=' ? p <= q : p >= q;
      }));
    }
    return a;
  }
  private sum(c: Cx): XV { let a = this.product(c); for (let o; (o = this.eat('+', '-'));) { const b = toNum(this.product(c)); a = o === '+' ? toNum(a) + b : toNum(a) - b; } return a; }
  private product(c: Cx): XV { let a = this.unary(c); for (let o; (o = this.eat('*', 'div', 'mod'));) { const b = toNum(this.unary(c)); a = o === '*' ? toNum(a) * b : o === 'div' ? toNum(a) / b : toNum(a) % b; } return a; }
  private unary(c: Cx): XV { if (this.eat('-')) return -toNum(this.unary(c)); let a = this.path(c); while (this.eat('|')) { const b = this.path(c); if (!Array.isArray(a) || !Array.isArray(b)) throw ERR.VALUE; a = [...new Set([...a, ...b])]; } return a; }
  private path(c: Cx): XV {
    const t = this.t[this.i];
    if (t === undefined) throw ERR.VALUE;
    if (/^["']/.test(t)) { this.i++; return t.slice(1, -1); }
    if (/^[\d.]*\d/.test(t)) { this.i++; return +t; }
    let set: Item[];
    if (t === '(') { this.i++; const v = this.or(c); this.need(')'); if (!Array.isArray(v)) return v; set = this.filters(v); if (!this.isSlash()) return set; } else if (this.t[this.i + 1] === '(' && !['text', 'node'].includes(t)) {
      this.i += 2;
      const at = this.i, args: XV[] = [];
      if (!this.eat(')')) { do args.push(this.or(c)); while (this.eat(',')); this.need(')'); }
      void at;
      return this.fn(t, args, c);
    } else if (t === '/' || t === '//') { set = [this.doc]; if (t === '/' && !this.t[++this.i]) return set; if (t === '/') set = this.step(set); } else set = this.step([c.n]);
    while (this.isSlash()) {
      if (this.eat('//')) { const all: Item[] = []; const go = (x: Item) => { all.push(x); if (isEl(x)) x.kids.forEach((k) => typeof k !== 'string' && go(k)); }; set.forEach(go); set = this.step([...new Set(all)]); } else { this.i++; set = this.step(set); }
    }
    return set;
  }
  private isSlash() { return this.t[this.i] === '/' || this.t[this.i] === '//'; }
  /** One location step applied to every context node, with its predicates. */
  private step(from: Item[]): Item[] {
    if (this.eat('.')) return from;
    if (this.eat('..')) return [...new Set(from.map(parentOf).filter((x): x is El => !!x))];
    let axis = 'child';
    if (this.eat('@')) axis = 'attribute';
    else if (this.t[this.i + 1] === '::') { axis = this.t[this.i]; this.i += 2; }
    const name = this.t[this.i++];
    if (name === undefined || !/^(\*|[\w:.-]+)$/.test(name)) throw ERR.VALUE;
    const isText = (name === 'text' || name === 'node') && this.t[this.i] === '(';
    if (isText) { this.need('('); this.need(')'); }
    const start = this.i, out = new Set<Item>();
    let end = start;
    const els = (l: (El | string)[]) => l.filter((k): k is El => typeof k !== 'string');
    for (const x of from) {
      let l: Item[];
      const sib = isEl(x) && x.up ? els(x.up.kids) : [];
      if (axis === 'attribute') l = isEl(x) ? Object.entries(x.attrs).filter(([k]) => name === '*' || k === name).map(([attr, value]) => ({ attr, value, of: x })) : [];
      else if (isText) l = isEl(x) ? x.kids.flatMap((k): Item[] => (typeof k === 'string' ? [{ text: k, of: x }] : name === 'node' ? [k] : [])) : [];
      else {
        const desc = (e: El): El[] => els(e.kids).flatMap((k) => [k, ...desc(k)]), ups = (e: Item): El[] => { const p = parentOf(e); return p && p !== this.doc ? [p, ...ups(p)] : []; };
        const around = (e: Item, side: string): El[] => { // document order, without ancestors (preceding) or descendants (following)
          const all = desc(this.doc), me = isEl(e) ? e : e.of, at = all.indexOf(me), up = new Set(ups(e)), below = new Set(desc(me));
          return side === 'preceding' ? all.slice(0, at).filter((k) => !up.has(k)).reverse() : all.slice(at + 1).filter((k) => !below.has(k));
        };
        l = (axis === 'child' ? (isEl(x) ? els(x.kids) : []) : axis === 'descendant' ? (isEl(x) ? desc(x) : []) : axis === 'descendant-or-self' ? (isEl(x) ? [x, ...desc(x)] : []) : axis === 'parent' ? ups(x).slice(0, 1) : axis === 'ancestor' ? ups(x)
          : axis === 'preceding' || axis === 'following' ? around(x, axis) : axis === 'self' ? [x as El] : axis === 'following-sibling' ? sib.slice(sib.indexOf(x as El) + 1) : axis === 'preceding-sibling' ? sib.slice(0, sib.indexOf(x as El)).reverse() : (() => { throw ERR.VALUE; })()).filter((e) => isEl(e) && (name === '*' || e.name === name));
      }
      this.i = start; l = this.filters(l); end = this.i;
      l.forEach((y) => out.add(y));
    }
    if (!from.length) { this.filters([]); end = this.i; }
    this.i = end;
    return [...out];
  }
  private filters(l: Item[]): Item[] {
    while (this.eat('[')) {
      const start = this.i;
      let end = -1;
      const keep = l.filter((n, k) => { this.i = start; const v = this.or({ n, p: k + 1, s: l.length }); end = this.i; return typeof v === 'number' ? v === k + 1 : toBool(v); });
      if (end < 0) { let d = 1; for (this.i = start; this.i < this.t.length; this.i++) { if (this.t[this.i] === '[') d++; if (this.t[this.i] === ']' && --d === 0) break; } } else this.i = end;
      this.need(']');
      l = keep;
    }
    return l;
  }
  private fn(name: string, a: XV[], c: Cx): XV {
    const s = (k: number) => (a[k] === undefined ? textOf(c.n) : toStr(a[k]));
    switch (name) {
      case 'position': return c.p;
      case 'last': return c.s;
      case 'count': if (!Array.isArray(a[0])) throw ERR.VALUE; return a[0].length;
      case 'sum': if (!Array.isArray(a[0])) throw ERR.VALUE; return a[0].reduce((x, y) => x + toNum(textOf(y)), 0);
      case 'not': return !toBool(a[0]);
      case 'true': return true;
      case 'false': return false;
      case 'boolean': return toBool(a[0]);
      case 'number': return a.length ? toNum(a[0]) : toNum(textOf(c.n));
      case 'string': return s(0);
      case 'name': case 'local-name': { const n = a.length ? (a[0] as Item[])[0] : c.n; const q = !n ? '' : isEl(n) ? n.name : 'attr' in n ? n.attr : ''; return name === 'name' ? q : q.replace(/^.*:/, ''); }
      case 'contains': return s(0).includes(s(1));
      case 'starts-with': return s(0).startsWith(s(1));
      case 'substring-before': { const i = s(0).indexOf(s(1)); return i < 0 ? '' : s(0).slice(0, i); }
      case 'substring-after': { const i = s(0).indexOf(s(1)); return i < 0 ? '' : s(0).slice(i + s(1).length); }
      case 'substring': { const f = Math.round(toNum(a[1])), n = a[2] === undefined ? Infinity : Math.round(toNum(a[2])); return [...s(0)].filter((_, i) => i + 1 >= f && i + 1 < f + n).join(''); }
      case 'string-length': return s(0).length;
      case 'normalize-space': return s(0).trim().replace(/\s+/g, ' ');
      case 'translate': { const f = [...s(1)], t = [...s(2)]; return [...s(0)].map((x) => { const i = f.indexOf(x); return i < 0 ? x : t[i] ?? ''; }).join(''); }
      case 'concat': return a.map(toStr).join('');
      case 'floor': return Math.floor(toNum(a[0]));
      case 'ceiling': return Math.ceil(toNum(a[0]));
      case 'round': return Math.round(toNum(a[0]));
      default: throw ERR.VALUE;
    }
  }
}
interface Cx { n: Item; p: number; s: number }
def('FILTERXML', 'Web', 'xml, xpath', 'Returns the values an XPath expression selects from XML text', 's', ([x, p]) => {
  const v = new XPath(str(p), parseXml(str(x))).evaluate();
  const cell = (s: string): Scalar => textToNumber(s) ?? s;
  if (!Array.isArray(v)) return typeof v === 'number' && !Number.isFinite(v) ? ERR.VALUE : typeof v === 'string' ? cell(v) : v;
  if (!v.length) throw ERR.VALUE;
  return v.map((n) => [cell(textOf(n))]);
});
