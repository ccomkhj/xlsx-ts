import { contains, inRange, intersect, intersects, type Range } from './address.js';
import { daysInMonth, serialToParts, ymdToSerial } from './dates.js';
import { cellFormat, displayText } from './display.js';
import { computedCells, computedError, covered, dropPivots, EditError, refuseParts, setValue, withoutRules } from './edit.js';
import type { Scalar } from './formula/values.js';
import type { Cell, TableColumn } from './model.js';
import { formatKind, isDateFormat } from './numfmt.js';
import type { Sheet } from './sheet.js';
import { LISTS } from './sortfilter.js';
import { afterTableEdit, followKeys } from './tables.js';

export type FillMode = 'auto' | 'copy' | 'series' | 'formats' | 'values' | 'days' | 'weekdays' | 'months' | 'years' | 'growth';

/** Value generator for one line of source values: `k` counts cells beyond the source (may be negative-going). */
function generator(vals: Scalar[], date: boolean, mode: FillMode, time = false): ((i: number) => Scalar) | null {
  const n = vals.length;
  if (mode === 'copy') return null;
  if (vals.every((v): v is number => typeof v === 'number')) {
    if (date && (mode === 'months' || mode === 'years' || (mode === 'auto' && n > 1 && monthly(vals)))) {
      const step = mode === 'years' ? 12 : mode === 'months' ? 1 : monthly(vals)!, a = serialToParts(vals[0]), frac = vals[0] % 1;
      const base = n > 1 && mode !== 'auto' ? (monthly(vals) ?? step) : step;
      return (i) => { const m = a.m - 1 + base * i, y = a.y + Math.floor(m / 12), mm = ((m % 12) + 12) % 12 + 1; return ymdToSerial(y, mm, Math.min(a.d, daysInMonth(y, mm))) + frac; };
    }
    if (date && mode === 'weekdays') return (i) => { let d = vals[0]; const dir = i < 0 ? -1 : 1; for (let k = Math.abs(i); k > 0;) { d += dir; const w = serialToParts(d).dow; if (w !== 0 && w !== 6) k--; } return d; };
    if (n === 1 && time && mode !== 'growth') return (i) => Math.round((vals[0] + i / 24) * 86400) / 86400;
    if (n === 1) { if (mode === 'auto' && !date) return null; const st = mode === 'growth' ? 2 : 1; return (i) => (mode === 'growth' ? vals[0] * Math.pow(st, i) : vals[0] + i); }
    if (mode === 'growth') { const q = Math.pow(vals[n - 1] / vals[0], 1 / (n - 1)); return (i) => vals[0] * Math.pow(q, i); }
    // least squares line, exact for arithmetic progressions
    const mx = (n - 1) / 2, my = vals.reduce((a, b) => a + b, 0) / n;
    let sxy = 0, sxx = 0; vals.forEach((v, i) => { sxy += (i - mx) * (v - my); sxx += (i - mx) ** 2; });
    const st = +(sxy / sxx).toPrecision(14), b = my - st * mx;
    return (i) => +(b + st * i).toPrecision(14);
  }
  if (vals.every((v): v is string => typeof v === 'string')) {
    const lists = LISTS;
    for (const l of lists) {
      const ix = vals.map((v) => l.findIndex((x) => x.toLowerCase() === v.toLowerCase()));
      if (ix.every((x) => x >= 0)) {
        const st = n > 1 ? ix[1] - ix[0] : 1;
        if (n > 2 && ix.some((x, i) => i > 0 && ((x - ix[i - 1] - st) % l.length + l.length) % l.length !== 0)) return null;
        const up = vals[0] === vals[0].toUpperCase(), lo = vals[0] === vals[0].toLowerCase();
        return (i) => { const t = l[(((ix[0] + st * i) % l.length) + l.length) % l.length]; return up ? t.toUpperCase() : lo ? t.toLowerCase() : t; };
      }
    }
    const q = vals.map((v) => /^(Q|Qtr\s?|Quarter\s?)([1-4])$/i.exec(v));
    if (q.every(Boolean)) { const st = n > 1 ? +q[1]![2] - +q[0]![2] : 1; return (i) => q[0]![1] + ((((+q[0]![2] - 1 + st * i) % 4) + 4) % 4 + 1); }
    const ms = vals.map((v) => /^(.*?)(\d+)$/s.exec(v) ?? /^()(\d+)(\D.*)$/s.exec(v));
    if (ms.every(Boolean) && ms.every((m) => m![1] === ms[0]![1] && (m![3] ?? '') === (ms[0]![3] ?? '') && m![2].length <= 15)) {
      const a = +ms[0]![2], st = n > 1 ? +ms[1]![2] - a : 1, w = ms[0]![2][0] === '0' ? ms[0]![2].length : 0;
      if (ms.every((m, i) => +m![2] === a + st * i)) {
        const suffix = ms[0]![3] ?? '';
        const ord = /^(st|nd|rd|th)$/i.test(suffix);
        return (i) => { const x = Math.abs(a + st * i); return ms[0]![1] + String(x).padStart(w, '0') + (ord ? ordinal(x) : suffix); };
      }
    }
  }
  return null;
}
const ordinal = (n: number) => (n % 100 >= 11 && n % 100 <= 13 ? 'th' : ['th', 'st', 'nd', 'rd'][n % 10] ?? 'th');
function monthly(v: number[]): number | null {
  const p = v.map(serialToParts), st = (p[1].y - p[0].y) * 12 + p[1].m - p[0].m;
  if (!st) return null;
  for (let i = 1; i < p.length; i++) {
    const m = (p[i].y - p[i - 1].y) * 12 + p[i].m - p[i - 1].m;
    if (m !== st || (p[i].d !== p[0].d && p[i].d !== daysInMonth(p[i].y, p[i].m))) return null;
  }
  return st;
}
/** Drag-fill `src` out to `dst` (which contains src and extends it in one direction). */
export function autoFill(s: Sheet, src: Range, dst: Range, mode: FillMode = 'auto') {
  const vert = dst.r1 !== src.r1 || dst.r2 !== src.r2;
  const back = vert ? dst.r1 < src.r1 : dst.c1 < src.c1;
  const n = vert ? src.r2 - src.r1 + 1 : src.c2 - src.c1 + 1;
  const total = vert ? (back ? src.r1 - dst.r1 : dst.r2 - src.r2) : back ? src.c1 - dst.c1 : dst.c2 - src.c2;
  if (total <= 0) return;
  if (mode !== 'formats') refuseParts(s, [vert ? (back ? { ...dst, r2: src.r1 - 1 } : { ...dst, r1: src.r2 + 1 }) : back ? { ...dst, c2: src.c1 - 1 } : { ...dst, c1: src.c2 + 1 }], true);
  const cross = vert ? src.c2 - src.c1 + 1 : src.r2 - src.r1 + 1;
  const pos = (line: number, i: number): [number, number] => (vert ? [src.r1 + i, src.c1 + line] : [src.r1 + line, src.c1 + i]);
  s.wb.transact('AutoFill', () => followKeys(s, dst, () => {
    const fixed = mode === 'formats' ? null : computedCells(s, dst); let kept: TableColumn | null = null, wrote = false;
    const skipHidden = vert && [...s.rowInfo].some(([r, d]) => d.filtered && r >= dst.r1 && r <= dst.r2);
    const repeats = s.meta.merges.some((m) => contains(src, m)), hid = (r: number, c: number) => !repeats && mode !== 'formats' && covered(s, r, c);
    for (let line = 0; line < cross; line++) {
      const cells: (Cell | undefined)[] = [];
      for (let i = 0; i < n; i++) { const [r, c] = pos(line, i); const x = s.cell(r, c); cells.push(x?.p ? { v: inRange(src, x.p.r, x.p.c) ? null : x.v, s: x.s, x: x.x } : x); } // results come with their array formula
      // split into runs of like cells; each run continues its own series, repeating with the source period
      const gens: { g: ((i: number) => Scalar) | null; at: number; len: number; k: number }[] = [];
      const kind = (x: Cell | undefined, r: number, c: number) => (!x || (x.v === null && !x.f) ? 'blank' : x.f ? 'formula' : typeof x.v === 'number' ? (isDateFormat(cellFormat(s, r, c)) ? 'date' : 'num') : typeof x.v === 'string' ? (/\d+$|^\d+\D/.test(x.v) ? 'textnum' : 'text') : 'other');
      const kinds = cells.map((x, i) => kind(x, ...pos(line, i)));
      for (let i = 0; i < n;) {
        let j = i + 1;
        const group = (a: string, b: string) => a === b && a !== 'formula';
        while (j < n && group(kinds[i], kinds[j])) j++;
        let vals = cells.slice(i, j).map((x) => x?.v ?? null);
        let g = kinds[i] === 'formula' || kinds[i] === 'blank' ? null : generator(vals, kinds[i] === 'date', mode, kinds[i] === 'date' && formatKind(cellFormat(s, ...pos(line, i))) === 'time' && (mode === 'auto' || mode === 'series'));
        if (!g && kinds[i].startsWith('text') && j - i > 1) { // each text cell may still be its own series
          for (let k = i; k < j; k++) { vals = [cells[k]!.v]; g = generator(vals, false, mode); gens.push({ g, at: k, len: 1, k: 1 }); }
        } else gens.push({ g, at: i, len: j - i, k: j - i });
        i = j;
      }
      const genOf = new Array(n); gens.forEach((q) => { for (let k = 0; k < q.len; k++) genOf[q.at + k] = q; });
      for (let t = 1; t <= total; t++) {
        const i = back ? -t : n - 1 + t; // position relative to source start
        const [r, c] = pos(line, i);
        if ((skipHidden && s.rowInfo.get(r)?.filtered) || hid(r, c)) continue; const q0 = fixed?.(r, c); if (q0) { kept = q0; continue; } wrote = true;
        const si = ((i % n) + n) % n, x = cells[si], q = genOf[si], period = Math.floor(i / n);
        const st = mode === 'values' ? s.styleId(r, c) : x ? x.s : s.styleId(...pos(line, si));
        if (mode === 'formats') { const o = s.cell(r, c); s.wb.putCell(s, r, c, { v: o?.p ? null : o?.v ?? null, f: o?.f, s: st, x: o?.x }); continue; }
        if (x?.f?.cse && !contains(dst, { r1: r, c1: c, r2: r + x.f.cse.rows - 1, c2: c + x.f.cse.cols - 1 })) throw new EditError('There is no room for the whole array. Fill a multiple of its size.');
        if (x?.f) { { const rid = s.cell(r, c)?.x?.rid; s.wb.putCell(s, r, c, { v: null, f: x.f, s: st, ...(rid ? { x: { rid } } : {}) }); } continue; }
        const v = q.g ? q.g(period * q.len + (si - q.at)) : x?.v ?? null;
        const old = s.cell(r, c);
        if (v === null && !st && !old && !x?.x) continue;
        s.wb.putCell(s, r, c, { v, s: st, x: x?.x?.files || x?.x?.checkbox || x?.x?.links || old?.x?.rid ? { ...(x?.x?.files ? { files: x.x.files } : {}), ...(x?.x?.checkbox ? { checkbox: x.x.checkbox } : {}), ...(x?.x?.links ? { links: x.x.links } : {}), ...(old?.x?.rid ? { rid: old.x.rid } : {}) } : undefined });
      }
    }
    if (kept && !wrote) throw computedError(kept);
    // merged pattern repeats when it divides evenly
    const merges = s.meta.merges.filter((m) => m.r1 >= src.r1 && m.r2 <= src.r2 && m.c1 >= src.c1 && m.c2 <= src.c2);
    if (merges.length) {
      const add: Range[] = [];
      for (let k = 1; k * n <= total; k++) for (const m of merges) { const o = (back ? -k : k) * n; add.push(vert ? { ...m, r1: m.r1 + o, r2: m.r2 + o } : { ...m, c1: m.c1 + o, c2: m.c2 + o }); }
      const outside = s.meta.merges.filter((m) => merges.includes(m) || m.r1 > dst.r2 || m.r2 < dst.r1 || m.c1 > dst.c2 || m.c2 < dst.c1);
      s.wb.setMeta(s, 'merges', [...outside, ...add]);
    }
    if (mode !== 'values' && !skipHidden) fillRules(s, src, dst, vert, back, n, total, mode !== 'formats');
    afterTableEdit(s, dst);
  }));
}
/** Highlight rules and dropdowns are filled with their cells. */
function fillRules(s: Sheet, src: Range, dst: Range, vert: boolean, back: boolean, n: number, total: number, dv: boolean) {
  const zone: Range = vert ? (back ? { ...dst, r2: src.r1 - 1 } : { ...dst, r1: src.r2 + 1 }) : back ? { ...dst, c2: src.c1 - 1 } : { ...dst, c1: src.c2 + 1 };
  for (const key of dv ? (['cf', 'dv'] as const) : (['cf'] as const)) {
    const l = s.meta[key] as { id: string; ranges: Range[] }[]; if (!l.some((k) => k.ranges.some((g) => intersects(g, dst)))) continue;
    const left = new Map(withoutRules(s.wb, l, [zone]).map((k) => [k.id, k])), out = l.flatMap((k) => {
      const add: Range[] = [], own = left.get(k.id);
      for (const g of k.ranges) {
        const q = intersect(g, src); if (!q) continue;
        if (vert ? q.r1 === src.r1 && q.r2 === src.r2 : q.c1 === src.c1 && q.c2 === src.c2) { add.push(vert ? { ...zone, c1: q.c1, c2: q.c2 } : { ...zone, r1: q.r1, r2: q.r2 }); continue; }
        for (let i = 1; i <= Math.ceil(total / n) && i <= 2000; i++) { const o = (back ? -i : i) * n, p = intersect(vert ? { ...q, r1: q.r1 + o, r2: q.r2 + o } : { ...q, c1: q.c1 + o, c2: q.c2 + o }, zone); if (p) add.push(p); }
      }
      return own ? [add.length ? { ...own, ranges: joined([...own.ranges, ...add]) } : own] : [];
    });
    if (out.length !== l.length || out.some((k, i) => k !== l[i])) s.wb.setMeta(s, key, out as any);
  }
}
/** Ranges that continue the first one become part of it. */
function joined(l: Range[]): Range[] { const o = [...l]; for (let i = 1; i < o.length;) { const a = o[0], b = o[i], down = a.c1 === b.c1 && a.c2 === b.c2 && b.r1 === a.r2 + 1, side = a.r1 === b.r1 && a.r2 === b.r2 && b.c1 === a.c2 + 1; if (down || side) { o[0] = down ? { ...a, r2: b.r2 } : { ...a, c2: b.c2 }; o.splice(i, 1); i = 1; } else i++; } return o; }
/** Ctrl+D / Ctrl+R: copy the first row/column of the selection (or the neighbour of a single row) through it. */
export function fillDir(s: Sheet, g: Range, dir: 'down' | 'right' | 'up' | 'left') {
  const vert = dir === 'down' || dir === 'up';
  if (vert ? g.r1 === g.r2 : g.c1 === g.c2) {
    const d = dir === 'down' || dir === 'right' ? -1 : 1;
    if (vert) g = d < 0 ? { ...g, r1: Math.max(0, g.r1 - 1) } : { ...g, r2: g.r2 + 1 }; else g = d < 0 ? { ...g, c1: Math.max(0, g.c1 - 1) } : { ...g, c2: g.c2 + 1 };
    if (vert ? g.r1 === g.r2 : g.c1 === g.c2) return;
  }
  const src = dir === 'down' ? { ...g, r2: g.r1 } : dir === 'up' ? { ...g, r1: g.r2 } : dir === 'right' ? { ...g, c2: g.c1 } : { ...g, c1: g.c2 };
  autoFill(s, src, g, 'copy');
}
/** Fill Series dialog. */
export function fillSeries(s: Sheet, g: Range, o: { by: 'rows' | 'cols'; type: 'linear' | 'growth' | 'date'; unit?: 'day' | 'weekday' | 'month' | 'year'; step: number; stop?: number }) {
  refuseParts(s, [g], true); s.wb.transact('Series', () => {
    dropPivots(s, [g]);
    const lines = o.by === 'cols' ? g.c2 - g.c1 + 1 : g.r2 - g.r1 + 1, len = o.by === 'cols' ? g.r2 - g.r1 + 1 : g.c2 - g.c1 + 1;
    for (let l = 0; l < lines; l++) {
      const p = (i: number): [number, number] => (o.by === 'cols' ? [g.r1 + i, g.c1 + l] : [g.r1 + l, g.c1 + i]);
      const v0 = s.value(...p(0));
      if (typeof v0 !== 'number') continue;
      const st = s.styleId(...p(0));
      let v = v0;
      for (let i = 1; i < len || (len === 1 && o.stop !== undefined && i < 10000); i++) {
        if (o.type === 'growth') v *= o.step;
        else if (o.type === 'date' && o.unit === 'weekday') { for (let k = Math.abs(Math.trunc(o.step)); k > 0;) { v += Math.sign(o.step); const w = serialToParts(v).dow; if (w && w !== 6) k--; } }
        else if (o.type === 'date' && (o.unit === 'month' || o.unit === 'year')) { const a = serialToParts(v0), m = a.m - 1 + i * o.step * (o.unit === 'year' ? 12 : 1), y = a.y + Math.floor(m / 12), mm = (((m % 12) + 12) % 12) + 1; v = ymdToSerial(y, mm, Math.min(a.d, daysInMonth(y, mm))); }
        else v = +(v0 + o.step * i).toPrecision(15);
        if (o.stop !== undefined && (o.step >= 0 ? v > o.stop : v < o.stop)) break;
        const [r, c] = p(i); if (covered(s, r, c)) continue;
        s.wb.putCell(s, r, c, { v, s: st });
      }
    }
  });
}

// ---- Flash Fill --------------------------------------------------------------------------------------------------
type Piece = (row: string[]) => string | null;
const CASES: [string, (s: string) => string][] = [['same', (s) => s], ['lower', (s) => s.toLowerCase()], ['upper', (s) => s.toUpperCase()], ['proper', (s) => s.toLowerCase().replace(/(^|[^\p{L}])(\p{L})/gu, (_, a, b) => a + b.toUpperCase())]];
const TOK = /\d+(?:\.\d+)?|\p{L}+/gu;
/** Candidate ways of producing `out` from the start of a row, most general first. */
function pieces(out: string, row: string[]): { len: number; key: string; f: Piece }[] {
  const res: { len: number; key: string; f: Piece }[] = [];
  const add = (txt: string | null, key: string, f: Piece) => { if (txt && out.startsWith(txt)) res.push({ len: txt.length, key, f }); };
  row.forEach((src, ci) => {
    if (!src) return;
    for (const [cn, cf] of CASES) add(cf(src), `c${ci}:${cn}`, (r) => (r[ci] ? cf(r[ci]) : null));
    const toks = src.match(TOK) ?? [];
    toks.forEach((_, ti) => {
      for (const [ref, idx] of [['f', (n: number) => ti + 0 * n], ['l', (n: number) => n - (toks.length - ti)]] as const) {
        const pick = (r: string[]) => { const t = (r[ci] ?? '').match(TOK) ?? []; return t[idx(t.length)] ?? null; };
        for (const [cn, cf] of CASES) add(cf(toks[ti]), `t${ci}:${ref}${ref === 'f' ? ti : toks.length - ti}:${cn}`, (r) => { const t = pick(r); return t === null ? null : cf(t); });
        for (const [cn, cf] of CASES) add(cf(toks[ti][0]), `i${ci}:${ref}${ref === 'f' ? ti : toks.length - ti}:${cn}`, (r) => { const t = pick(r); return t === null ? null : cf(t[0]); });
      }
    });
    for (const d of ['@', ',', ';', '-', '/', ' ', '.', '_', ':', '(', ')', '|']) {
      const i = src.indexOf(d);
      if (i > 0) add(src.slice(0, i).trim(), `b${ci}:${d}`, (r) => { const k = (r[ci] ?? '').indexOf(d); return k > 0 ? r[ci].slice(0, k).trim() : null; });
      const j = src.lastIndexOf(d);
      if (j >= 0 && j < src.length - 1) add(src.slice(j + 1).trim(), `a${ci}:${d}`, (r) => { const k = (r[ci] ?? '').lastIndexOf(d); return k >= 0 ? r[ci].slice(k + 1).trim() : null; });
    }
  });
  return res;
}
/** Infer a text transformation from examples; returns null when nothing consistent is found. */
export function inferTransform(examples: { row: string[]; out: string }[]): Piece | null {
  if (!examples.length) return null;
  let budget = 40000;
  const first = examples[0];
  const check = (ps: Piece[]) => examples.every((e) => { let o = ''; for (const p of ps) { const t = p(e.row); if (t === null) return false; o += t; } return o === e.out; });
  const go = (rest: string, ps: Piece[], lits: number): Piece[] | null => {
    if (budget-- < 0) return null;
    if (!rest) return lits < ps.length && check(ps) ? ps : null;
    const seen = new Set<string>();
    for (const p of pieces(rest, first.row).sort((a, b) => b.len - a.len)) {
      if (seen.has(p.key)) continue; seen.add(p.key);
      const r = go(rest.slice(p.len), [...ps, p.f], lits);
      if (r) return r;
    }
    const m = /^(?:[^\p{L}\d]+|\p{L}+|\d)/u.exec(rest)!;
    const lit = m[0];
    return go(rest.slice(lit.length), [...ps, () => lit], lits + 1);
  };
  const best = go(first.out, [], 0);
  return best && ((row) => { let o = ''; for (const p of best) { const t = p(row); if (t === null) return null; o += t; } return o; });
}
/** Ctrl+E: complete a column from the examples already typed in it. Returns the number of cells filled. */
export function flashFill(s: Sheet, r: number, c: number): number {
  const reg = s.currentRegion(r, c);
  const rows = (i: number) => { const o: string[] = []; for (let k = reg.c1; k <= reg.c2; k++) if (k !== c) o.push(displayText(s, i, k)); return o; };
  const ex: { row: string[]; out: string }[] = [], blanks: number[] = [];
  for (let i = reg.r1; i <= reg.r2; i++) { const t = displayText(s, i, c); if (s.cell(i, c)?.f) continue; if (t) ex.push({ row: rows(i), out: t }); else blanks.push(i); }
  if (!ex.length || !blanks.length) throw new EditError('Type at least one example next to your data, then use Flash Fill.');
  // the first row may be a header
  const f = inferTransform(ex) ?? (ex.length > 1 ? inferTransform(ex.slice(1)) : null);
  if (!f) throw new EditError("We looked at all the data next to your selection and didn't see a pattern for filling in values.");
  let n = 0;
  s.wb.transact('Flash Fill', () => { for (const i of blanks) { const t = f(rows(i)); if (t !== null && t !== '') { setValue(s, i, c, /^\d{1,15}$/.test(t) && !/^0\d/.test(t) ? +t : t); n++; } } });
  return n;
}
