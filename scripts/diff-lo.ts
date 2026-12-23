/**
 * Differential test: evaluate formulas with this engine and with LibreOffice headless, and report disagreements.
 *
 *   npx tsx scripts/diff-lo.ts [formulas.txt ...] [--tol 1e-9] [--all] [--codes] [--tmp DIR]
 *
 * Input files hold one item per line (without files, scripts/diff-lo-numeric.txt is used):
 *   # comment
 *   @ A1 = 12.5              set a data cell: JSON literal, or bare text; a leading `=` after the sign makes a formula
 *   =SUM(A1:A3)              formula to compare; array results are compared cell by cell
 *   =CEILING(-2.5,2) ;; why  known difference: still evaluated, listed separately with its reason
 * --all lists matches too, --codes also fails on "both errors, but different ones".
 * Exit status is 1 when there are unexplained mismatches.
 */
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { parseCell } from '../src/core/address.js';
import { CellError } from '../src/core/errors.js';
import '../src/core/formula/functions/index.js';
import { RangeVal, type Scalar } from '../src/core/formula/values.js';
import { Workbook } from '../src/core/workbook.js';

/** Functions stored with a prefix in the file format. */
const XLFN = new Set(`ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW
CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH
DAYS DECIMAL DROP ENCODEURL ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FIELDVALUE FILTERXML FLOOR.MATH FLOOR.PRECISE
FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS HSTACK HYPGEOM.DIST
IFNA IFS IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISO.CEILING ISOMITTED ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT
NEGBINOM.DIST NETWORKDAYS.INTL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI POISSON.DIST
QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG RANK.EQ REDUCE RRI SCAN SEC SECH SEQUENCE SHEET SHEETS SINGLE SKEW.P SORTBY STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST
TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST WORKDAY.INTL WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST`.split(/\s+/));
/** Names LibreOffice only recognises without the prefix. */
const PLAIN = new Set(['NETWORKDAYS.INTL', 'WORKDAY.INTL', 'ISO.CEILING', 'IMCOSH', 'IMCOT', 'IMCSC', 'IMCSCH', 'IMSEC', 'IMSECH', 'IMSINH', 'IMTAN']);
export function filePrefix(f: string): string {
  return f.split(/("(?:[^"]|"")*")/).map((s, i) => i % 2 ? s : s.replace(/\b([A-Za-z][A-Za-z0-9.]*)\(/g, (m, n: string) => {
    const u = n.toUpperCase();
    if (u === 'FILTER' || u === 'SORT') return `_xlfn._xlws.${u}(`;
    return XLFN.has(u) && !PLAIN.has(u) ? `_xlfn.${u}(` : m;
  })).join('');
}

const PY = String.raw`
import sys, json, subprocess, os, zipfile, re
import xml.etree.ElementTree as ET
import openpyxl
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.utils import get_column_letter as L
job = json.load(sys.stdin); d = job['dir']
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Sheet1'
for a, v in job['cells']: ws[a] = v
for r, c, R, C, f in job['formulas']:
    a = L(c) + str(r)
    ws[a] = ArrayFormula(a + ':' + L(c + C - 1) + str(r + R - 1), f)
    for i in range(R):
        for j in range(C): ws.cell(r + i, c + j).number_format = '0.0'
src = os.path.join(d, 'in.xlsx'); out = os.path.join(d, 'out'); wb.save(src)
p = subprocess.run(['soffice', '-env:UserInstallation=file://' + os.path.join(d, 'profile'), '--headless', '--convert-to', 'xlsx', '--outdir', out, src], capture_output=True, text=True, timeout=900)
res = os.path.join(out, 'in.xlsx')
if not os.path.exists(res): sys.exit('soffice failed: ' + p.stdout + p.stderr)
N = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
z = zipfile.ZipFile(res); shared = []
if 'xl/sharedStrings.xml' in z.namelist():
    shared = [''.join(t.text or '' for t in si.iter(N + 't')) for si in ET.fromstring(z.read('xl/sharedStrings.xml')).iter(N + 'si')]
vals = {}
for c in ET.fromstring(z.read('xl/worksheets/sheet1.xml')).iter(N + 'c'):
    v = c.find(N + 'v'); t = c.get('t', 'n')
    if v is None or v.text is None: vals[c.get('r')] = None if t != 'str' else ['s', '']; continue
    vals[c.get('r')] = ['s', shared[int(v.text)]] if t == 's' else [{'str': 's', 'e': 'e', 'b': 'b', 'n': 'n'}[t], v.text]
json.dump([[[vals.get(L(c + j) + str(r + i)) for j in range(C)] for i in range(R)] for r, c, R, C, f in job['formulas']], sys.stdout)
`;

interface Item { f: string; note: string }
type Out = ['n' | 's' | 'b' | 'e', string] | null;

export function parseItems(text: string) {
  const cells: [string, unknown][] = [], items: Item[] = [];
  for (const raw of text.split(/\r?\n/)) {
    const line = raw.trim();
    if (!line || line[0] === '#') continue;
    const m = /^@\s*([A-Za-z]+\d+)\s*=\s?([\s\S]*)$/.exec(line);
    if (m) { let v: unknown = m[2]; if (m[2][0] !== '=') try { v = JSON.parse(m[2]); } catch { /* text */ } cells.push([m[1].toUpperCase(), v]); continue; }
    if (line[0] !== '=') throw new Error('cannot parse: ' + line);
    const k = line.indexOf(' ;; ');
    items.push(k < 0 ? { f: line, note: '' } : { f: line.slice(0, k).trim(), note: line.slice(k + 4).trim() });
  }
  return { cells, items };
}
const show = (v: Scalar) => (v instanceof CellError ? v.code : v === null ? '(blank)' : typeof v === 'string' ? JSON.stringify(v) : String(v));
const showLo = (v: Out) => (v === null ? '(blank)' : v[0] === 's' ? JSON.stringify(v[1]) : v[1]);
function same(a: Scalar, b: Out, tol: number): 'ok' | 'code' | 'no' {
  if (a instanceof CellError) return b?.[0] === 'e' ? (b[1] === a.code ? 'ok' : 'code') : 'no';
  if (b === null) return a === null || a === '' || a === 0 ? 'ok' : 'no';
  if (b[0] === 'e') return 'no';
  if (b[0] === 's') return a === b[1] || (a === null && b[1] === '') ? 'ok' : 'no';
  const x = typeof a === 'boolean' ? +a : a === null ? 0 : a, y = +b[1];
  if (typeof x !== 'number') return 'no';
  return x === y || Math.abs(x - y) <= tol * Math.max(Math.abs(x), Math.abs(y)) || Math.abs(x - y) < 1e-14 * +(Math.abs(y) < 1e-14 || Math.abs(x) < 1e-14) ? 'ok' : 'no';
}

/** Run the comparison; returns the number of unexplained mismatches. */
export function diff(files: string[], opts: { tol: number; all: boolean; codes: boolean; tmp: string }): number {
  let bad = 0;
  for (const file of files) {
    const { cells, items } = parseItems(readFileSync(file, 'utf8'));
    const wb = new Workbook(), sh = wb.sheets[0];
    wb.transact('data', () => {
      for (const [a, v] of cells) {
        const p = parseCell(a)!;
        if (typeof v === 'string' && v[0] === '=') wb.putCell(sh, p.r, p.c, { v: null, f: wb.compile(v.slice(1), p.r, p.c), s: 0 });
        else wb.putCell(sh, p.r, p.c, { v: v as Scalar, s: 0 });
      }
    });
    let row = 1;
    const ours: Scalar[][][] = [], formulas: [number, number, number, number, string][] = [], col = 60;
    for (const it of items) {
      const v = wb.evaluate(it.f, sh, row - 1, col - 1);
      const m = v instanceof RangeVal ? v.toMatrix(true) : Array.isArray(v) ? v : [[v as Scalar]];
      ours.push(m);
      formulas.push([row, col, m.length, m[0].length, filePrefix(it.f)]);
      row += m.length;
    }
    const dir = mkdtempSync(join(opts.tmp, 'diff-lo-'));
    let theirs: Out[][][];
    try {
      const p = spawnSync('python3', ['-c', PY], {
        input: JSON.stringify({ dir, formulas, cells: cells.map(([a, v]) => [a, typeof v === 'string' && v[0] === '=' ? filePrefix(v) : v]) }), encoding: 'utf8', maxBuffer: 1 << 28,
      });
      if (p.status) throw new Error(p.stderr);
      theirs = JSON.parse(p.stdout);
    } finally { rmSync(dir, { recursive: true, force: true }); }
    let ok = 0;
    const known: string[] = [], codes: string[] = [], wrong: string[] = [], stale: string[] = [];
    items.forEach((it, k) => {
      let worst: 'ok' | 'code' | 'no' = 'ok', at = '';
      ours[k].forEach((r, i) => r.forEach((v, j) => {
        const s = same(v, theirs[k][i][j], opts.tol);
        if (s === 'ok' || worst === 'no' || (worst === 'code' && s === 'code')) return;
        worst = s; at = `${ours[k].length * r.length > 1 ? `[${i + 1},${j + 1}] ` : ''}ours ${show(v)}  LO ${showLo(theirs[k][i][j])}`;
      }));
      const w = worst as 'ok' | 'code' | 'no';
      if (w === 'ok') { ok++; if (it.note) stale.push(`  ${it.f}   (${it.note})`); if (opts.all) console.log(`  = ${it.f}  ${show(ours[k][0][0])}`); }
      else if (it.note) known.push(`  ${it.f}\n      ${at}   (${it.note})`);
      else (w === 'code' ? codes : wrong).push(`  ${it.f}\n      ${at}`);
    });
    console.log(`${file}: ${items.length} formulas, ${ok} agree, ${known.length} known differences, ${codes.length} different error codes, ${wrong.length} mismatches`);
    if (wrong.length) console.log('MISMATCHES\n' + wrong.join('\n'));
    if (codes.length) console.log('DIFFERENT ERROR CODES\n' + codes.join('\n'));
    if (known.length && opts.all) console.log('KNOWN DIFFERENCES\n' + known.join('\n'));
    if (stale.length) console.log('MARKED AS KNOWN BUT EQUAL\n' + stale.join('\n'));
    bad += wrong.length + (opts.codes ? codes.length : 0);
  }
  return bad;
}

const argv = process.argv.slice(2), files: string[] = [];
const opts = { tol: 1e-9, all: false, codes: false, tmp: tmpdir() };
for (let i = 0; i < argv.length; i++) {
  if (argv[i] === '--tol') opts.tol = +argv[++i];
  else if (argv[i] === '--tmp') opts.tmp = argv[++i];
  else if (argv[i] === '--all') opts.all = true;
  else if (argv[i] === '--codes') opts.codes = true;
  else files.push(argv[i]);
}
process.exitCode = diff(files.length ? files : [join(dirname(fileURLToPath(import.meta.url)), 'diff-lo-numeric.txt')], opts) ? 1 : 0;
