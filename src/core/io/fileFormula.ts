import type { Node, Operand, SRef } from '../formula/ast.js';
import { operandText, type Formula } from '../formula/formula.js';
import { tokenize } from '../formula/lexer.js';
import { getFunction } from '../formula/registry.js';
import type { Sheet } from '../sheet.js';
import type { Workbook } from '../workbook.js';

/** Functions newer than the 2007 file format: stored with an `_xlfn.` prefix. */
const FUTURE = new Set(('ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW CEILING.MATH CEILING.PRECISE '
  + 'CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COPILOT COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DETECTLANGUAGE '
  + 'DROP ENCODEURL ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FIELDVALUE FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY '
  + 'FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS GROUPBY HSTACK HYPGEOM.DIST IFNA IFS IMAGE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA '
  + 'ISOMITTED ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC '
  + 'PERCENTILE.INC PERCENTOF PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI PIVOTBY POISSON.DIST QUARTILE.EXC QUARTILE.INC QUERYSTRING RANDARRAY RANK.AVG RANK.EQ REDUCE REGEXEXTRACT REGEXREPLACE REGEXTEST RRI '
  + 'SCAN SEC SECH SEQUENCE SHEET SHEETS SKEW.P SORTBY STDEV.P STDEV.S STOCKHISTORY SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW TRANSLATE '
  + 'TRIMRANGE UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST').split(' '));
const WORKSHEET = new Set(['FILTER', 'SORT', 'PY']);
const fileFn = (n: string) => (FUTURE.has(n) ? '_xlfn.' + n : WORKSHEET.has(n) ? '_xlfn._xlws.' + n : n);

/** Functions whose result is (or may be) an array, so the cell must be stored as a dynamic array formula. */
const ARRAY_FN = new Set(('BYCOL BYROW CHOOSECOLS CHOOSEROWS DROP EXPAND FILTER FREQUENCY GROUPBY GROWTH HSTACK LAMBDA LET LINEST LOGEST MAKEARRAY MAP MINVERSE MMULT MODE.MULT MUNIT PIVOTBY RANDARRAY REDUCE REGEXEXTRACT SCAN '
  + 'SEQUENCE SORT SORTBY STOCKHISTORY TAKE TEXTSPLIT TOCOL TOROW TRANSPOSE TREND TRIMRANGE UNIQUE VSTACK WRAPCOLS WRAPROWS XLOOKUP').split(' '));
/** Argument behaviour the registry does not express: `s` scalar test, `p` passes through to the result. */
const FLOW: Record<string, string> = { IF: 'sp', IFERROR: 'p', IFNA: 'p', CHOOSE: 'sp', IFS: 'sp', SWITCH: 'sp' };
/** Functions that natively evaluate their arguments as arrays, even in classic formulas. */
const NATIVE = new Set(['SUMPRODUCT']);

const multiSref = (o: SRef) => !(o.items.length > 0 && o.items.every((i) => i !== 'All' && i !== 'Data') && ((o.c1 !== undefined && o.c2 === undefined) || o.items.length === 0));
function multiCell(o: Operand, wb: Workbook, sheet: Sheet | null, depth = 0): boolean {
  if (o.t === 'ref') return !o.dead && (o.kind !== 'cell' || o.sheet2 !== undefined) && !(o.kind === 'area' && o.r1 === o.r2 && o.c1 === o.c2 && o.ar1 === o.ar2 && o.ac1 === o.ac2);
  if (o.t === 'sref') return multiSref(o);
  if (o.t === 'name' && depth < 5) {
    const f = wb.resolveName(o.name, o.sheet ?? sheet?.id ?? -1);
    return f ? f.ast.t === 'op' && multiCell(f.ops[f.ast.i], wb, sheet, depth + 1) : wb.tableByName(o.name) !== null;
  }
  return false;
}
/**
 * Find operands that would spill or lift where a classic formula applied implicit intersection.
 * `deep` also looks inside aggregate arguments and reports array-valued functions.
 */
function arrayUse(f: Formula, wb: Workbook, sheet: Sheet | null, deep: boolean, hit: (op: number) => void): void {
  const go = (n: Node, scalar: boolean): void => {
    switch (n.t) {
      case 'op': if (scalar && multiCell(f.ops[n.i], wb, sheet)) hit(n.i); return;
      case 'arr': if (scalar && deep && (n.v.length > 1 || n.v[0].length > 1)) hit(-1); return;
      case 'bin': go(n.a, true); go(n.b, true); return;
      case 'neg': case 'pos': case 'pct': go(n.a, true); return;
      case 'range': case 'isect': case 'union': if (scalar && deep) hit(-1); return;
      case 'spill': if (deep) hit(-1); return;
      case 'at': return;
      case 'invoke': if (deep) hit(-1); return;
      case 'call': {
        if (deep && ARRAY_FN.has(n.name)) { hit(-1); return; }
        if (NATIVE.has(n.name)) return;
        const kinds = FLOW[n.name] ?? getFunction(n.name)?.kinds ?? 'a';
        n.args.forEach((a, i) => {
          const k = kinds[Math.min(i, kinds.length - 1)];
          if (k === 's' || k === 'e') go(a, true);
          else if (k === 'p') go(a, scalar);
          else if (deep) go(a, false);
        });
        return;
      }
      default: return;
    }
  };
  go(f.ast, true);
}

const STRINGS = /"(?:[^"]|"")*"/g;
/** Apply `fn` to the parts of a formula outside string literals. */
const outside = (s: string, fn: (x: string) => string): string => {
  let out = '', at = 0;
  for (const m of s.matchAll(STRINGS)) { out += fn(s.slice(at, m.index)) + m[0]; at = m.index! + m[0].length; }
  return out + fn(s.slice(at));
};
const FN = /[A-Za-z_\u0080-\uffff][\w.\u0080-\uffff]*(?=\()/g;

/** Formula text as stored in a file. `ok: false` means Excel would reject it and only the value may be stored. */
export interface FileFormula { text: string; ok: boolean; /** Must be stored as a dynamic array formula. */ dyn: boolean }

/** Prints formulas in file syntax and collects the external workbooks they mention. */
export class FormulaWriter {
  /** External workbook name -> index and referenced sheets. */
  readonly books = new Map<string, { index: number; sheets: Set<string> }>();
  private pieces = new Map<string, { s: string; special: boolean }>();
  private bad = false;
  constructor(private wb: Workbook) {}

  private piece(p: string) {
    let e = this.pieces.get(p);
    if (!e) {
      let special = false;
      const s = outside(p, (x) => { if (/[#@]|\b(?:LET|LAMBDA)\(/i.test(x)) special = true; return x.replace(FN, fileFn); });
      if (this.pieces.size > 20000) this.pieces.clear();
      this.pieces.set(p, (e = { s, special }));
    }
    return e;
  }
  private operand(o: Operand, sheet: Sheet | null, r: number, c: number): string {
    switch (o.t) {
      case 'ref': if (o.sheet === -1) this.bad = true; if (o.trim) return `_xlfn._TRO_${['LEADING', 'TRAILING', 'ALL'][o.trim - 1]}(${operandText({ ...o, trim: undefined }, { r, c, sheetName: this.wb.sheetNameOf })})`; break;
      case 'name': {
        if (o.sheet === -1) this.bad = true;
        else if (o.sheet === undefined && getFunction(o.name.toUpperCase()) && !this.wb.resolveName(o.name, sheet?.id ?? -1)) return '_xleta.' + o.name.toUpperCase();
        break;
      }
      case 'sref': return this.sref(o, sheet, r, c);
      case 'ext': return this.external(o.text);
    }
    return operandText(o, { r, c, sheetName: this.wb.sheetNameOf });
  }
  /** Files spell out `[#This Row]` and always name the table. */
  private sref(o: SRef, sheet: Sheet | null, r: number, c: number): string {
    const t = o.table === '' ? sheet?.tableAt(r, c)?.name : this.wb.tableByName(o.table)?.name;
    if (!t) { this.bad = true; return '#REF!'; }
    const col = (s: string) => `[${s.replace(/[[\]#'@]/g, "'$&")}]`;
    const items = o.items.map((i) => (i === 'ThisRow' ? '[#This Row]' : `[#${i}]`));
    const cols = o.c1 === undefined ? '' : o.c2 === undefined ? col(o.c1) : `${col(o.c1)}:${col(o.c2)}`;
    if (!items.length) return cols ? (o.c2 === undefined ? t + cols : `${t}[${cols}]`) : `${t}[]`;
    return !cols && items.length === 1 ? t + items[0] : `${t}[${[...items, ...(cols ? [cols] : [])].join(',')}]`;
  }
  private external(text: string): string {
    const m = /^('?)\[([^\]]+)\]((?:[^'!]|'')*)'?!(.*)$/.exec(text);
    if (!m || /^\d+$/.test(m[2])) { this.bad = true; return text; }
    let b = this.books.get(m[2]);
    if (!b) this.books.set(m[2], (b = { index: this.books.size + 1, sheets: new Set() }));
    const name = m[3].replace(/''/g, "'");
    if (name) b.sheets.add(name);
    return `${m[1]}[${b.index}]${m[3]}${m[1]}!${m[4]}`;
  }
  print(f: Formula, sheet: Sheet | null, r: number, c: number): { text: string; ok: boolean } {
    this.bad = false;
    let s = '', special = false;
    for (const p of f.src) {
      if (typeof p === 'number') s += this.operand(f.ops[p], sheet, r, c);
      else { const e = this.piece(p); if (e.special) special = true; s += e.s; }
    }
    if (special) s = this.slow(f, sheet, r, c);
    if (s.length > 8192) this.bad = true;
    return { text: s, ok: !this.bad };
  }
  /** Token-level printing for `A1#`, `@x` and LET/LAMBDA parameters. */
  private slow(f: Formula, sheet: Sheet | null, r: number, c: number): string {
    const T = tokenize(f.text({ r, c, sheetName: this.wb.sheetNameOf }), { r, c, sheetId: (n) => this.wb.sheet(n)?.id });
    const close = (i: number) => { let d = 0; for (let k = i; k < T.length; k++) { if (T[k].k === '(' || T[k].k === '{') d++; else if ((T[k].k === ')' || T[k].k === '}') && --d === 0) return k; } return T.length - 1; };
    const params = new Map<string, string>(), optional = new Set<number>();
    T.forEach((t, i) => {
      if (t.k !== 'func' || (t.s !== 'LET' && t.s !== 'LAMBDA')) return;
      const end = close(i + 1), args: number[][] = [[]];
      for (let k = i + 2, d = 0; k < end; k++) {
        if (T[k].k === '(' || T[k].k === '{') d++; else if (T[k].k === ')' || T[k].k === '}') d--;
        if (!d && T[k].k === ',') args.push([]); else if (T[k].k !== 'ws') args[args.length - 1].push(k);
      }
      args.slice(0, -1).forEach((a, j) => {
        if (a.length !== 1 || (t.s === 'LET' && j % 2)) return;
        const o = T[a[0]].o;
        if (o?.t === 'name' && o.sheet === undefined) params.set(o.name.toUpperCase(), o.name);
        else if (o?.t === 'sref' && !o.table && o.c1 && t.s === 'LAMBDA') { params.set(o.c1.toUpperCase(), o.c1); optional.add(a[0]); }
      });
    });
    const out = T.map((t, i): string => {
      if (t.k === 'func') { const p = params.get(t.s); return p ? '_xlpm.' + p : fileFn(t.s); }
      if (t.k !== 'operand') return t.k === 'err' && t.s === '#CIRC!' ? '#VALUE!' : t.s;
      const o = t.o!;
      if (optional.has(i) && o.t === 'sref') return '_xlop.' + o.c1;
      const p = o.t === 'name' && o.sheet === undefined ? params.get(o.name.toUpperCase()) : undefined;
      return p ? '_xlpm.' + p : this.operand(o, sheet, r, c);
    });
    // start of the primary that ends at token i
    const start = (i: number): number => {
      if (T[i].k !== ')') return i;
      let d = 0, k = i;
      for (; k > 0; k--) { if (T[k].k === ')') d++; else if (T[k].k === '(' && --d === 0) break; }
      if (T[k - 1]?.k === 'func') return k - 1;
      return T[k - 1]?.k === ')' ? start(k - 1) : k;
    };
    const ws = (i: number) => { while (T[i]?.k === 'ws') i++; return i; };
    const isOp = (i: number, s: string) => T[i]?.k === 'op' && T[i].s === s;
    const unaryEnd = (i: number): number => {
      i = ws(i);
      while (T[i]?.k === 'op' && '+-@'.includes(T[i].s)) i = ws(i + 1);
      let e = T[i]?.k === 'func' ? close(i + 1) : T[i]?.k === '(' || T[i]?.k === '{' ? close(i) : i;
      for (;;) {
        if (isOp(e + 1, '#')) e++;
        else if (T[e + 1]?.k === '(') e = close(e + 1);
        else if (isOp(ws(e + 1), '%')) e = ws(e + 1);
        else if (isOp(ws(e + 1), ':')) e = unaryEnd(ws(e + 1) + 1);
        else return Math.min(e, T.length - 1);
      }
    };
    T.forEach((t, i) => {
      if (t.k !== 'op') return;
      if (t.s === '#' && i) { const a = start(i - 1); out[a] = '_xlfn.ANCHORARRAY(' + out[a]; out[i] = ')' + out[i].slice(1); }
    });
    T.forEach((t, i) => { if (t.k === 'op' && t.s === '@') { const e = unaryEnd(i + 1); out[i] = '_xlfn.SINGLE(' + out[i].slice(1); out[e] += ')'; } });
    return out.join('');
  }
  cell(f: Formula, sheet: Sheet, r: number, c: number): FileFormula {
    const p = this.print(f, sheet, r, c);
    let dyn = false;
    if (!f.cse) { const n = sheet.rows[r]?.[c]?.node; if (n?.spill || n?.blocked) dyn = true; else arrayUse(f, this.wb, sheet, true, () => { dyn = true; }); }
    return { ...p, dyn };
  }
  /** Convert formula text held in metadata; null when it cannot be stored. */
  text(src: string, sheet: Sheet | null = null, r = 0, c = 0): string | null {
    try { const p = this.print(this.wb.compile(src.replace(/^=/, ''), r, c), sheet, r, c); return p.ok && p.text ? p.text : null; } catch { return null; }
  }
}

/** Convert file syntax to what a user types: drops prefixes, restores `A1#`, `@x` and `[optional]` parameters. */
export function fromFile(s: string, books?: string[]): string {
  if (books?.length && s.includes('[')) {
    s = outside(s, (x) => x.replace(/(^|[^\w\])])\[(\d+)\]([\w.\u0080-\uffff]+(?=!))?/g, (m, a: string, n: string, sheet: string | undefined) => {
      const b = books[+n - 1], q = b?.replace(/'/g, "''");
      if (!b) return m;
      return a === "'" ? `'[${q}]${sheet ?? ''}` : sheet && /[^\w.\u0080-\uffff]/.test(b) ? `${a}'[${q}]${sheet}'` : `${a}[${b}]${sheet ?? ''}`;
    }));
  }
  // XlsxWriter leaves out the inner brackets of the column
  if (/\[#This Row\],/i.test(s)) s = outside(s, (x) => x.replace(/\[\[#This Row\],\s*([^[\]]+)\]/gi, '[[#This Row],[$1]]'));
  if (!/_xl/i.test(s)) return s;
  if (/_TRO_/i.test(s)) s = outside(s, (x) => x.replace(/_xlfn\._TRO_(LEADING|TRAILING|ALL)\(((?:'(?:[^']|'')*'|[^()':])+):([^():']+)\)/gi, (_, k: string, a: string, b: string) => `${a}${k.toUpperCase() === 'LEADING' ? '.:' : k.toUpperCase() === 'TRAILING' ? ':.' : '.:.'}${b}`));
  s = outside(s, (x) => x.replace(/_xlop\.([\w.\u0080-\uffff]+)/gi, '[$1]').replace(/_(?:xlpm|xlfn|xlws|xludf|xll|xleta)\./gi, ''));
  if (!/\b(?:ANCHORARRAY|SINGLE)\(/i.test(s)) return s;
  const T = tokenize(s, { r: 0, c: 0 }), out = T.map((t) => t.s);
  T.forEach((t, i) => {
    if (t.k !== 'func' || (t.s !== 'ANCHORARRAY' && t.s !== 'SINGLE') || T[i + 1]?.k !== '(') return;
    let d = 0, e = i + 1, ops = 0, plain = 0;
    for (; e < T.length; e++) {
      if (T[e].k === '(') d++;
      else if (T[e].k === ')') { if (--d === 0) break; }
      else if (d === 1 && T[e].k === 'op' && T[e].s !== '#' && T[e].s !== '%' && T[e].s !== ':') ops++;
      else if (d === 1 && T[e].k !== 'ws') plain++;
    }
    if (e >= T.length) return;
    const wrap = ops > 0 || !plain;
    if (t.s === 'SINGLE') { out[i] = '@'; if (!wrap) out[i + 1] = out[e] = ''; }
    else { out[i] = ''; if (!wrap) { out[i + 1] = ''; out[e] = '#'; } else out[e] = ')#'; }
  });
  return out.join('');
}

/** Compile the text of a classic (non-dynamic) cell formula, making implicit intersection explicit with `@`. */
export function compileClassic(text: string, wb: Workbook, sheet: Sheet, r: number, c: number): Formula {
  const f = wb.compile(text, r, c);
  if (!f.ops.some((o) => (o.t === 'ref' ? o.kind !== 'cell' : o.t !== 'ext'))) return f;
  const at = new Set<number>();
  arrayUse(f, wb, sheet, false, (i) => { if (i >= 0) at.add(i); });
  if (!at.size) return f;
  let s = '';
  for (const p of f.src) s += typeof p === 'string' ? p : (at.has(p) ? '@' : '') + operandText(f.ops[p], { r, c, sheetName: wb.sheetNameOf });
  return wb.compile(s, r, c);
}
