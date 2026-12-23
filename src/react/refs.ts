import type { Range } from '../core/address.js';
import { isRef } from '../core/formula/values.js';
import type { Sheet } from '../core/sheet.js';
import type { Workbook } from '../core/workbook.js';

export interface Token { text: string; from: number; to: number; kind: 'ref' | 'fn' | 'str' | 'num' | 'op' | 'err' | 'text' | 'ws' }
const RE = /"(?:[^"]|"")*"?|#(?:N\/A|NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|SPILL!|CALC!)|(?:'(?:[^']|'')+'|[A-Za-z_\u0080-\uffff][\w.\u0080-\uffff]*)!\$?[A-Za-z]{0,3}\$?\d*(?::\$?[A-Za-z]{0,3}\$?\d*)?#?|\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?#?(?![\w(.])|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}(?![\w(.])|\$?\d{1,7}:\$?\d{1,7}(?![\w.])|[A-Za-z_\u0080-\uffff][\w.\u0080-\uffff]*(?:\[(?:[^[\]]|\[[^\]]*\])*\])?|\[(?:[^[\]]|\[[^\]]*\])*\]|\d+(?:\.\d*)?(?:[eE][-+]?\d+)?|\.\d+|\s+|<>|<=|>=|./gsu;
/** Tolerant tokenizer for colouring half-typed formulas. */
export function tokenize(t: string): Token[] {
  const out: Token[] = []; if (t[0] !== '=') return t ? [{ text: t, from: 0, to: t.length, kind: 'text' }] : [];
  out.push({ text: '=', from: 0, to: 1, kind: 'op' }); RE.lastIndex = 1; let m: RegExpExecArray | null;
  while ((m = RE.exec(t))) {
    const x = m[0], from = m.index, to = from + x.length; if (!x) { RE.lastIndex++; continue; }
    const rest = t.slice(to), up = x.toUpperCase();
    let kind: Token['kind'] = 'op';
    if (x[0] === '"') kind = 'str'; else if (x[0] === '#') kind = 'err'; else if (/^\s/.test(x)) kind = 'ws'; else if (/^\s*\(/.test(rest) && /^[A-Za-z_][\w.]*$/.test(x)) kind = 'fn';
    else if (up === 'TRUE' || up === 'FALSE') kind = 'num'; else if (/!/.test(x) || /^\$?[A-Za-z]{1,3}\$?\d{1,7}(:|#|$)/.test(x) || /^\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}$/.test(x) || /^\$?\d+:\$?\d+$/.test(x) || /\[/.test(x)) kind = 'ref'; else if (/^[\d.]/.test(x)) kind = 'num'; else if (/^[A-Za-z_\u0080-\uffff]/.test(x)) kind = 'text';
    out.push({ text: x, from, to, kind });
  }
  return out;
}
export const refsIn = (t: string) => tokenize(t).filter((k) => k.kind === 'ref' || (k.kind === 'text' && k.text.length > 1));
const cache = new Map<string, { v: number; out: (Range & { sheet: Sheet }) | null }>();
export function rangeOfRef(wb: Workbook, sheet: Sheet, text: string, r: number, c: number): (Range & { sheet: Sheet }) | null {
  const k = `${sheet.id}|${r}|${c}|${text}`, o = cache.get(k); if (o && o.v === wb.version && (!o.out || wb.sheets.includes(o.out.sheet))) return o.out;
  let out: (Range & { sheet: Sheet }) | null = null;
  try { const v = wb.evaluate(text, sheet, r, c); if (isRef(v) && 'r1' in v) out = { sheet: v.sheet, r1: v.r1, c1: v.c1, r2: v.r2, c2: v.c2 }; } catch { /* incomplete text */ }
  if (cache.size > 500) cache.clear(); cache.set(k, { v: wb.version, out }); return out;
}
