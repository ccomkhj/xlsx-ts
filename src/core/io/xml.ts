/**
 * Small XML toolkit without DOM dependencies: a forward-only pull parser that can decode its input in chunks
 * (worksheets reach hundreds of megabytes), a light tree for the small parts, and escaping helpers.
 */

export const enum X { End = 0, Open = 1, Close = 2, Text = 3 }

const NAMED: ReadonlyMap<string, string> = new Map([['amp', '&'], ['lt', '<'], ['gt', '>'], ['quot', '"'], ['apos', "'"]]);
const ENTITY = /&(?:#[xX]([0-9a-fA-F]{1,6})|#(\d{1,7})|(\w+));/g;
const codePoint = (n: number) => (n > 0 && n <= 0x10ffff ? String.fromCodePoint(n) : '');
export function unescapeXml(s: string): string {
  if (s.indexOf('\r') >= 0) s = s.replace(/\r\n?/g, '\n');
  if (s.indexOf('&') < 0) return s;
  return s.replace(ENTITY, (m, hex, dec, name) => (hex ? codePoint(parseInt(hex, 16)) : dec ? codePoint(+dec) : NAMED.get(name) ?? m));
}
/** Attribute names keep their prefix; element names are reduced to the local part. */
const local = (s: string) => { const k = s.indexOf(':'); return k < 0 ? s : s.slice(k + 1); };

const CHUNK = 1 << 23;
function decoderFor(b: Uint8Array): TextDecoder {
  if (b[0] === 0xff && b[1] === 0xfe) return new TextDecoder('utf-16le');
  if (b[0] === 0xfe && b[1] === 0xff) return new TextDecoder('utf-16be');
  let head = '';
  for (let i = 0; i < 120 && i < b.length; i++) head += String.fromCharCode(b[i]);
  const m = /^[^<]*<\?xml[^>]*encoding=["']([\w.:-]+)["']/.exec(head);
  if (m && !/^utf-?(8|16)$/i.test(m[1])) { try { return new TextDecoder(m[1]); } catch { /* unknown label: assume utf-8 */ } }
  return new TextDecoder('utf-8');
}

/** Pull parser. Lenient: mismatched or truncated markup ends the document instead of throwing. */
export class XmlReader {
  /** Local name of the current element. */
  name = '';
  /** Decoded character data after a `Text` token. */
  text = '';
  private s = ''; private i = 0;
  private a0 = 0; private a1 = 0;
  private pending = false;
  private bytes: Uint8Array | null = null; private pos = 0; private dec: TextDecoder | null = null;

  constructor(src: Uint8Array | string) {
    if (typeof src === 'string') this.s = src;
    else { this.bytes = src; this.dec = decoderFor(src); this.more(); }
  }
  private more(): boolean {
    if (!this.bytes) return false;
    const end = Math.min(this.bytes.length, this.pos + CHUNK), last = end === this.bytes.length;
    const add = this.dec!.decode(this.bytes.subarray(this.pos, end), { stream: !last });
    this.s = this.i < this.s.length ? this.s.slice(this.i) + add : add;
    this.i = 0; this.pos = end;
    if (last) { this.bytes = null; this.dec = null; }
    return true;
  }
  /** Skip to just after `mark`; false when the input ends first. */
  private skip(mark: string, from: number): number {
    let at = this.s.indexOf(mark, this.i + from);
    while (at < 0 && this.more()) at = this.s.indexOf(mark, this.i + from);
    return at;
  }
  next(): X {
    if (this.pending) { this.pending = false; return X.Close; }
    for (;;) {
      const s = this.s, i = this.i, n = s.length;
      if (i >= n) { if (this.more()) continue; return X.End; }
      if (s.charCodeAt(i) !== 60) {
        let e = s.indexOf('<', i);
        if (e < 0) { if (this.more()) continue; e = n; }
        this.text = unescapeXml(s.slice(i, e));
        this.i = e;
        return X.Text;
      }
      const c = s.charCodeAt(i + 1);
      if (c === 47) { // </name>
        const e = s.indexOf('>', i + 2);
        if (e < 0) { if (this.more()) continue; this.i = n; return X.End; }
        this.name = local(s.slice(i + 2, e).trimEnd());
        this.i = e + 1;
        return X.Close;
      }
      if (c === 33 || c === 63) {
        if (n - i < 9 && this.more()) continue;
        if (s.startsWith('<![CDATA[', i)) {
          const e = this.skip(']]>', 9);
          if (e < 0) { this.i = this.s.length; return X.End; }
          this.text = this.s.slice(this.i + 9, e); this.i = e + 3;
          return X.Text;
        }
        const mark = c === 63 ? '?>' : s.startsWith('<!--', i) ? '-->' : '>';
        let e = this.skip(mark, 2);
        if (mark === '>' && e >= 0) { const sub = this.s.indexOf('[', this.i); if (sub >= 0 && sub < e) { e = this.skip(']>', 2); if (e >= 0) e++; } }
        if (e < 0) { this.i = this.s.length; return X.End; }
        this.i = e + mark.length;
        continue;
      }
      if (i + 1 >= n) { if (this.more()) continue; this.i = n; return X.End; }
      let k = i + 1, colon = -1;
      for (; k < n; k++) { const x = s.charCodeAt(k); if (x <= 32 || x === 62 || x === 47) break; if (x === 58) colon = k; }
      const nameEnd = k;
      let found = false;
      for (; k < n; k++) {
        const x = s.charCodeAt(k);
        if (x === 62) { found = true; break; }
        if (x === 34 || x === 39) { k = s.indexOf(x === 34 ? '"' : "'", k + 1); if (k < 0) break; }
      }
      if (!found) { if (this.more()) continue; this.i = n; return X.End; }
      this.name = s.slice(colon < 0 ? i + 1 : colon + 1, nameEnd);
      this.a0 = nameEnd;
      this.pending = s.charCodeAt(k - 1) === 47;
      this.a1 = this.pending ? k - 1 : k;
      this.i = k + 1;
      return X.Open;
    }
  }
  /** Attribute of the element just opened, by its name as written. */
  attr(name: string): string | undefined {
    const s = this.s, end = this.a1, len = name.length;
    let i = this.a0;
    while (i < end) {
      while (i < end && s.charCodeAt(i) <= 32) i++;
      const eq = s.indexOf('=', i);
      if (eq < 0 || eq >= end) return undefined;
      let q = eq + 1;
      while (q < end && s.charCodeAt(q) <= 32) q++;
      const quote = s.charCodeAt(q) === 39 ? "'" : '"', e = s.indexOf(quote, q + 1);
      if (e < 0 || e > end) return undefined;
      if ((eq - i === len || s.charCodeAt(i + len) <= 32) && s.startsWith(name, i)) return unescapeXml(s.slice(q + 1, e));
      i = e + 1;
    }
    return undefined;
  }
  /** Read several unprefixed attributes in one pass; slots of `out` follow the order of `names`. */
  pick(names: readonly string[], out: (string | undefined)[]) {
    const s = this.s, end = this.a1;
    for (let k = 0; k < names.length; k++) out[k] = undefined;
    for (let i = this.a0; i < end;) {
      while (i < end && s.charCodeAt(i) <= 32) i++;
      const eq = s.indexOf('=', i);
      if (eq < 0 || eq >= end) return;
      let q = eq + 1, last = eq;
      while (q < end && s.charCodeAt(q) <= 32) q++;
      while (last > i && s.charCodeAt(last - 1) <= 32) last--;
      const e = s.indexOf(s.charCodeAt(q) === 39 ? "'" : '"', q + 1), len = last - i;
      if (e < 0 || e > end) return;
      for (let k = 0; k < names.length; k++) if (names[k].length === len && s.startsWith(names[k], i)) { out[k] = unescapeXml(s.slice(q + 1, e)); break; }
      i = e + 1;
    }
  }
  /** Shortcut for the next sibling being exactly `<tag>text</tag>`: returns the text and moves past it, or undefined without moving. */
  leaf(tag: string): string | undefined {
    const s = this.s, i = this.i, n = tag.length;
    if (this.pending || s.charCodeAt(i) !== 60 || s.charCodeAt(i + n + 1) !== 62 || !s.startsWith(tag, i + 1)) return undefined;
    const from = i + n + 2, e = s.indexOf('<', from);
    if (e < 0 || s.charCodeAt(e + 1) !== 47 || s.charCodeAt(e + n + 2) !== 62 || !s.startsWith(tag, e + 2)) return undefined;
    this.i = e + n + 3;
    return unescapeXml(s.slice(from, e));
  }
  attrs(): Map<string, string> | null {
    const s = this.s, end = this.a1;
    let i = this.a0, out: Map<string, string> | null = null;
    while (i < end) {
      const eq = s.indexOf('=', i);
      if (eq < 0 || eq >= end) break;
      let q = eq + 1;
      while (q < end && s.charCodeAt(q) <= 32) q++;
      const quote = s.charCodeAt(q) === 39 ? "'" : '"', e = s.indexOf(quote, q + 1);
      if (e < 0 || e > end) break;
      (out ??= new Map()).set(s.slice(i, eq).trim(), unescapeXml(s.slice(q + 1, e)));
      i = e + 1;
    }
    return out;
  }
  /** After an `Open` token: consume the whole element and return it as a tree. */
  tree(): XNode {
    const root = new XNode(this.name, this.attrs()), stack = [root];
    while (stack.length) {
      const t = this.next();
      if (t === X.End) break;
      const top = stack[stack.length - 1];
      if (t === X.Text) top.text = top.text ? top.text + this.text : this.text;
      else if (t === X.Close) {
        stack.pop();
        if (top.name === 'AlternateContent' && stack.length) {
          const p = stack[stack.length - 1], pick = alternate(top);
          p.kids.pop();
          if (pick) p.kids.push(...pick.kids);
        }
      } else { const n = new XNode(this.name, this.attrs()); top.kids.push(n); stack.push(n); }
    }
    return root;
  }
  /** After an `Open` token: discard the element. */
  skipElement() { let d = 1; while (d > 0) { const t = this.next(); if (t === X.Open) d++; else if (t === X.Close) d--; else if (t === X.End) return; } }
}

/** Namespaces (by conventional prefix) whose extensions are understood; others take the fallback branch. */
const KNOWN = /^(?:x14|x14ac|x15|x16r2|xr|a14|a16|c14|c15|c16|c16r2|c16r3|cx1|cx2|cx4|cx|sle15|wpc|xdr|xda|mc|asvg|p14|v2|thm15)$/;
function alternate(n: XNode): XNode | undefined {
  for (const k of n.kids) if (k.name === 'Choice' && (k.a('Requires') ?? '').split(/\s+/).every((p) => KNOWN.test(p))) return k;
  return n.c('Fallback');
}

const NONE: XNode[] = [];
export class XNode {
  kids: XNode[] = []; text = '';
  constructor(readonly name: string, readonly attrs: Map<string, string> | null) {}
  a(name: string): string | undefined { return this.attrs?.get(name); }
  /** Attribute by local name under any prefix (`r:id`, `rel:id`...). */
  ans(name: string): string | undefined { if (this.attrs) for (const [k, v] of this.attrs) if (k.length > name.length && k.endsWith(':' + name)) return v; return undefined; }
  num(name: string): number | undefined { const v = this.a(name); if (v === undefined || v.trim() === '') return undefined; const n = +v; return Number.isFinite(n) ? n : undefined; }
  bool(name: string, dflt = false): boolean { const v = this.a(name); return v === undefined ? dflt : v === '1' || v === 'true' || v === 'on'; }
  c(name: string): XNode | undefined { for (const k of this.kids) if (k.name === name) return k; return undefined; }
  all(name: string): XNode[] { return this.kids.length ? this.kids.filter((k) => k.name === name) : NONE; }
  /** Follow a chain of first children. */
  at(...path: string[]): XNode | undefined { let n: XNode | undefined = this; for (const p of path) { n = n.c(p); if (!n) return undefined; } return n; }
  /** `val` attribute of a named child. */
  val(name: string): string | undefined { return this.c(name)?.a('val'); }
  /** First descendant with a name, depth first. */
  find(name: string): XNode | undefined {
    const st = this.kids.slice().reverse();
    while (st.length) { const n = st.pop()!; if (n.name === name) return n; for (let i = n.kids.length - 1; i >= 0; i--) st.push(n.kids[i]); }
    return undefined;
  }
  findAll(name: string): XNode[] {
    const out: XNode[] = [], st = this.kids.slice().reverse();
    while (st.length) { const n = st.pop()!; if (n.name === name) out.push(n); for (let i = n.kids.length - 1; i >= 0; i--) st.push(n.kids[i]); }
    return out;
  }
}
/** Parse a whole part into a tree; undefined when there is no root element. */
export function parseXml(src: Uint8Array | string): XNode | undefined {
  const r = new XmlReader(src);
  for (;;) { const t = r.next(); if (t === X.End) return undefined; if (t === X.Open) return r.tree(); }
}

// ---- ST_Xstring: characters XML cannot carry are written as _xHHHH_ ----------------------------------------------
export const decodeX = (s: string): string => (s.indexOf('_x') < 0 ? s : s.replace(/_x([0-9a-fA-F]{4})_/g, (_, h) => String.fromCharCode(parseInt(h, 16))));
const DIRTY = /[&<>"\x00-\x1f\ud800-\udfff\ufffe\uffff]/;
const ESC: Record<string, string> = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', '\n': '&#10;', '\t': '&#9;', '\r': '&#13;' };
const LONE = /[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g;
/** Escape for attribute values; characters illegal in XML are dropped. */
export function esc(s: string): string {
  if (!DIRTY.test(s)) return s;
  return s.replace(LONE, '\ufffd').replace(/[&<>"\x00-\x1f\ufffe\uffff]/g, (c) => ESC[c] ?? '');
}
const hex4 = (c: string) => `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`;
/** Escape ST_Xstring element content: keeps tabs and newlines, encodes other control characters. */
export function escText(s: string): string {
  if (s.indexOf('_x') >= 0) s = s.replace(/_(?=x[0-9a-fA-F]{4}_)/g, '_x005F_');
  if (!DIRTY.test(s)) return s;
  return s.replace(LONE, '\ufffd').replace(/[&<>\x00-\x08\x0b-\x1f\ufffe\uffff]/g, (c) => ESC[c] && c !== '\r' ? ESC[c] : hex4(c));
}
/** Escape an ST_Xstring attribute value. */
export function escAttr(s: string): string {
  if (s.indexOf('_x') >= 0) s = s.replace(/_(?=x[0-9a-fA-F]{4}_)/g, '_x005F_');
  if (!DIRTY.test(s)) return s;
  return s.replace(LONE, '\ufffd').replace(/[&<>"\x00-\x1f\ufffe\uffff]/g, (c) => (c > '\x1f' && ESC[c]) || hex4(c));
}
/** ` name="value"` for each defined entry; booleans become 1/0, undefined and null are skipped. */
export function attrs(o: Record<string, string | number | boolean | undefined | null>): string {
  let s = '';
  for (const k in o) { const v = o[k]; if (v !== undefined && v !== null) s += ` ${k}="${typeof v === 'string' ? esc(v) : typeof v === 'boolean' ? (v ? 1 : 0) : v}"`; }
  return s;
}
export const el = (name: string, a: Parameters<typeof attrs>[0] = {}, body = ''): string => (body ? `<${name}${attrs(a)}>${body}</${name}>` : `<${name}${attrs(a)}/>`);
export const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
