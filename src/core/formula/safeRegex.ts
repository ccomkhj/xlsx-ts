import { ERR } from '../errors.js';

/**
 * Regular expressions that can't hang the page. Patterns that make the built-in engine backtrack for ever, such as `(a+)+$`,
 * run on a matcher that visits every (instruction, position) pair once; all others use the built-in engine.
 */
type Ins = { t: 'one' | 'zero'; re: RegExp } | { t: 'split'; a: number; b: number } | { t: 'jmp'; a: number } | { t: 'save'; n: number } | { t: 'clear'; a: number; b: number } | { t: 'match' };
type Node = { t: 'one' | 'zero'; src: string; flags: string } | { t: 'seq'; l: Node[] } | { t: 'alt'; l: Node[] } | { t: 'group'; n: number; a: Node; from: number; to: number } | { t: 'rep'; a: Node; min: number; max: number; lazy: boolean; from: number; to: number };
class Unsupported extends Error {}

function parse(src: string, flags: string): { ast: Node; groups: number; loops: number; nested: boolean; names: [string, number][] } {
  let i = 0, groups = 0, loops = 0, nested = false; const names: [string, number][] = [];
  const alt = (f: string): [Node, number] => { const l: Node[] = [], [a, d] = seq(f); let depth = d; l.push(a); while (src[i] === '|') { i++; const [b, e] = seq(f); l.push(b); depth = Math.max(depth, e); } return l.length > 1 ? [{ t: 'alt', l }, Math.max(depth, 1)] : [a, depth]; };
  /** The number is 1 when the part can match a text in several ways. */
  const seq = (f: string): [Node, number] => {
    const l: Node[] = []; let ways = 0;
    while (i < src.length && src[i] !== '|' && src[i] !== ')') {
      const from = groups + 1; let [a, w] = atom(f); const q = /^(?:[*+?]|\{(\d+)(?:(,)(\d*))?\})\??/.exec(src.slice(i));
      if (q) { i += q[0].length; const c = q[0][0], min = c === '+' ? 1 : c === '{' ? +q[1] : 0, max = c === '?' ? 1 : c === '{' ? (q[2] ? (q[3] ? +q[3] : Infinity) : min) : Infinity; if (max > 10) { loops++; if (w) nested = true; } a = { t: 'rep', a, min, max, lazy: q[0].length > 1 && q[0].endsWith('?'), from, to: groups }; w = max === min ? w : 1; }
      ways = Math.max(ways, w); l.push(a);
    }
    return [l.length === 1 ? l[0] : { t: 'seq', l }, ways];
  };
  const atom = (f: string): [Node, number] => {
    const c = src[i];
    if (c === '(') {
      const m = /^\((?:\?(?:(:)|<([A-Za-z_$][\w$]*)>|([ims]*)(?:-([ims]+))?:))?/.exec(src.slice(i))!; if (src[i + 1] === '?' && m[0].length === 1) throw new Unsupported(); i += m[0].length; let g = f; if (m[3] !== undefined) g = [...new Set(f + m[3])].filter((x) => !m[4]?.includes(x)).join('');
      const cap = m[0] === '(' || !!m[2], n = cap ? ++groups : 0; if (m[2]) names.push([m[2], n]); const [a, w] = alt(g); i++; return [cap ? { t: 'group', n, a, from: n, to: groups } : a, w];
    }
    if (c === '^' || c === '$') { i++; return [{ t: 'zero', src: c, flags: f }, 0]; }
    if (c === '[') { let k = i + 1; while (src[k] !== ']') k += src[k] === '\\' ? 2 : 1; const s = src.slice(i, k + 1); i = k + 1; return [{ t: 'one', src: s, flags: f }, 0]; }
    if (c === '\\') {
      const m = /^\\(?:([bB])|([1-9]|k<)|[pP]\{[^}]*\}|x[\da-fA-F]{2}|u\{[\da-fA-F]+\}|u[dD][89abAB][\da-fA-F]{2}\\u[dD][c-fC-F][\da-fA-F]{2}|u[\da-fA-F]{4}|c[A-Za-z]|[^])/u.exec(src.slice(i))!; if (m[2]) throw new Unsupported(); i += m[0].length; return [{ t: m[1] ? 'zero' : 'one', src: m[0], flags: f }, 0];
    }
    const ch = String.fromCodePoint(src.codePointAt(i)!); i += ch.length; return [{ t: 'one', src: ch, flags: f }, 0];
  };
  const [ast] = alt(flags); return { ast, groups, loops, nested, names };
}
function compile(ast: Node): Ins[] {
  const out: Ins[] = [], put = (x: Ins) => { if (out.length > 5000) throw new Unsupported(); return out.push(x) - 1; }, known = new Map<string, RegExp>();
  const go = (n: Node) => {
    switch (n.t) {
      case 'one': case 'zero': { const k = n.flags + n.src; let re = known.get(k); if (!re) known.set(k, (re = new RegExp(n.t === 'zero' ? n.src : `(?:${n.src})`, n.flags.replace(/[gy]/g, '') + 'y'))); put({ t: n.t, re }); break; }
      case 'seq': n.l.forEach(go); break;
      case 'alt': { const ends: number[] = []; n.l.forEach((x, k) => { if (k === n.l.length - 1) { go(x); return; } const s = put({ t: 'split', a: 0, b: 0 }) as number; (out[s] as any).a = s + 1; go(x); ends.push(put({ t: 'jmp', a: 0 })); (out[s] as any).b = out.length; }); for (const e of ends) (out[e] as any).a = out.length; break; }
      case 'group': put({ t: 'save', n: n.n * 2 }); go(n.a); put({ t: 'save', n: n.n * 2 + 1 }); break;
      case 'rep': {
        const body = () => { if (n.to >= n.from) put({ t: 'clear', a: n.from * 2, b: n.to * 2 + 1 }); go(n.a); }; for (let k = 0; k < n.min; k++) body();
        const fork = () => { const s = put({ t: 'split', a: 0, b: 0 }); (out[s] as any)[n.lazy ? 'b' : 'a'] = s + 1; return s; }, leave = (s: number) => { (out[s] as any)[n.lazy ? 'a' : 'b'] = out.length; };
        if (n.max === Infinity) { const s = fork(); body(); put({ t: 'jmp', a: s }); leave(s); } else { const l: number[] = []; for (let k = n.min; k < n.max; k++) { l.push(fork()); body(); } l.forEach(leave); }
      }
    }
  };
  go(ast); put({ t: 'match' }); return out;
}

export class SafeRegExp extends RegExp {
  private info: ReturnType<typeof parse> | null = null; private prog: Ins[] | null | undefined; private seen: Int32Array | null = null; private gen = 0; private last: string | null = null;
  constructor(src: string | RegExp, flags?: string) { super(src, flags); try { this.info = parse(this.source, this.flags); } catch (e) { if (!(e instanceof Unsupported)) throw e; } }
  exec(text: string): RegExpExecArray | null {
    const s = String(text), k = this.info, odd = !k && s.length > 25 && /[*+}][^]*\)[*+{]|[*+][^]*[*+][^]*[*+]/.test(this.source); if (k ? !(k.nested ? s.length > 20 : k.loops > 2 && s.length > 300) : !odd) return super.exec(s);
    if (!k) throw ERR.VALUE; if (this.prog === undefined) { try { this.prog = compile(k.ast); } catch (e) { if (!(e instanceof Unsupported)) throw e; this.prog = null; } }
    const P = this.prog; if (!P) throw ERR.VALUE; const W = s.length + 1; if (P.length * W > 3e7) throw ERR.VALUE; if (!this.seen || this.seen.length < P.length * W || this.last !== s) { if (!this.seen || this.seen.length < P.length * W) { this.seen = new Int32Array(P.length * W); this.gen = 0; } this.last = s; }
    const seen = this.seen, gen = ++this.gen, move = this.global || this.sticky, caps = new Int32Array(k.groups * 2 + 2).fill(-1), st: number[] = [];
    for (let at = move ? this.lastIndex : 0; at <= s.length; at += s.codePointAt(at)! > 0xffff ? 2 : 1) {
      caps.fill(-1); st.push(0, at, -1); // entries: instruction, position, -1 or capture slot, old value, slot
      while (st.length) {
        const c = st.pop()!; let pos = st.pop()!, pc = st.pop()!; if (c >= 0) { caps[c] = pos; continue; }
        for (;;) {
          const v = pc * W + pos; if (seen[v] === gen) break; seen[v] = gen; const x = P[pc];
          if (x.t === 'one') { x.re.lastIndex = pos; if (!x.re.test(s)) break; pos = x.re.lastIndex; pc++; } else if (x.t === 'zero') { x.re.lastIndex = pos; if (!x.re.test(s)) break; pc++; } else if (x.t === 'split') { st.push(x.b, pos, -1); pc = x.a; } else if (x.t === 'jmp') pc = x.a;
          else if (x.t === 'save') { st.push(0, caps[x.n], x.n); caps[x.n] = pos; pc++; } else if (x.t === 'clear') { for (let q = x.a; q <= x.b; q++) if (caps[q] >= 0) { st.push(0, caps[q], q); caps[q] = -1; } pc++; }
          else {
            if (move) this.lastIndex = pos; const out = [s.slice(at, pos)] as unknown as RegExpExecArray, part = (n: number) => (caps[n * 2] >= 0 && caps[n * 2 + 1] >= 0 ? s.slice(caps[n * 2], caps[n * 2 + 1]) : undefined); for (let n = 1; n <= k.groups; n++) out.push(part(n) as string); out.index = at; out.input = s; out.groups = k.names.length ? Object.fromEntries(k.names.map(([n, q]) => [n, part(q)!])) : undefined; return out;
          }
        }
      }
      if (this.sticky) break;
    }
    if (move) this.lastIndex = 0; return null;
  }
}
