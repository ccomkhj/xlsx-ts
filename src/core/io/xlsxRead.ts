import { unzipSync } from 'fflate';
import { colIndex, inRange, MAX_COLS, MAX_ROWS, parseCell, parseRange, type Range } from '../address.js';
import { displayText, fieldFormat } from '../display.js';
import { anchorRule, corner } from '../edit.js';
import { ERR, errorFromCode, type CellError } from '../errors.js';
import { walkAst, type Formula } from '../formula/formula.js';
import { getFunction } from '../formula/registry.js';
import type { Scalar } from '../formula/values.js';
import type { Attachment, AutoFilter, Cell, CellExtra, CfOp, CfPoint, CfRule, CfRuleBody, ColumnFilter, CommentThread, DefinedName, Drawing, FilterCondition, Protection, RichRun, SheetMeta, SortKey, Sparkline, Table, TableColumn, Validation } from '../model.js';
import { readPivot } from './pivotRead.js';
import { BUILTIN_FORMATS, formatKind, isDateFormat } from '../numfmt.js';
import { serialToParts, ymdToSerial } from '../dates.js';
import type { Sheet } from '../sheet.js';
import type { Border, BorderStyle, HAlign, Style, StylePatch } from '../style.js';
import { uid, Workbook } from '../workbook.js';
import { readChart, readChartEx, type ChartReadContext } from './chartXml.js';
import { compileClassic, fromFile } from './fileFormula.js';
import { toBase64 } from './password.js';
import { isTheme } from '../themes.js';
import { APP_NAME, colWidthToPx, defaultIconPoints, EMU, PAYLOAD_NS, type Payload, type SheetPayload } from './payload.js';
import { DEFAULT_THEME, hexColor, INDEXED, readColor, readDrawingColor, readStyleColor, readTheme, type Palette } from './theme.js';
import { decodeX, parseXml, X, XmlReader, XNode } from './xml.js';

const MAX_INFLATED = 1.5e9;
/** Run an optional step of the import; a broken part never takes the rest of the workbook down. */
function attempt<T>(fn: () => T): T | undefined { try { return fn(); } catch { return undefined; } }

// ---- container --------------------------------------------------------------------------------------------------
class Zip {
  private names = new Map<string, { raw: string; size: number }>(); private small = new Map<string, Uint8Array>();
  constructor(private data: Uint8Array) {
    let total = 0;
    try {
      unzipSync(data, { filter: (f) => { total += f.originalSize; if (f.originalSize > 0) this.names.set(norm(f.name), { raw: f.name, size: f.originalSize }); return false; } });
    } catch { throw new Error('The file is damaged: its zip container cannot be read.'); }
    if (total > MAX_INFLATED) throw new Error('The file is too large to open: its contents exceed 1.5 GB when unpacked.');
    // most parts are tiny, so one pass over the archive fetches them all
    const some = attempt(() => unzipSync(data, { filter: (f) => f.originalSize > 0 && f.originalSize < 2e6 && /\.(?:xml|rels|vml)$/i.test(f.name) && f.name !== '__proto__' }));
    if (some) for (const k of Object.keys(some)) this.small.set(norm(k), some[k]);
  }
  has(path: string) { return this.names.has(norm(path)); }
  list(): string[] { return [...this.names.keys()]; }
  get(path: string): Uint8Array | undefined {
    const k = norm(path), hit = this.small.get(k), e = this.names.get(k);
    if (hit || !e) return hit;
    return attempt(() => { let out: Uint8Array | undefined; const r = unzipSync(this.data, { filter: (f) => f.name === e.raw }); for (const n of Object.keys(r)) out = r[n]; return out; });
  }
  xml(path: string): XNode | undefined { const b = this.get(path); return b && attempt(() => parseXml(b)); }
}
/** Part names are case-insensitive; some writers use backslashes. */
const norm = (p: string) => p.replace(/\\/g, '/').replace(/^\/+/, '').toLowerCase();
interface Rel { type: string; target: string; external: boolean }
function rels(zip: Zip, owner: string): Map<string, Rel> {
  const k = owner.lastIndexOf('/') + 1, dir = owner.slice(0, k), out = new Map<string, Rel>();
  for (const n of zip.xml(`${dir}_rels/${owner.slice(k)}.rels`)?.all('Relationship') ?? []) {
    const external = n.a('TargetMode') === 'External', t = n.a('Target') ?? '', type = (n.a('Type') ?? '').replace(/^.*\//, '');
    out.set(n.a('Id') ?? '', { type, external, target: external || t[0] === '#' ? t : resolvePath(dir, t) });
  }
  return out;
}
function resolvePath(dir: string, t: string): string {
  let p = t.replace(/\\/g, '/').replace(/#.*$/, '');
  if (/%[0-9a-f]{2}/i.test(p)) p = attempt(() => decodeURIComponent(p)) ?? p;
  if (p[0] === '/') return p.slice(1);
  const out: string[] = [];
  for (const s of (dir + p).split('/')) if (s === '..') out.pop(); else if (s && s !== '.') out.push(s);
  return out.join('/');
}
const byType = (m: Map<string, Rel>, type: string) => [...m.values()].filter((r) => r.type.toLowerCase() === type.toLowerCase() && !r.external);

// ---- strings ----------------------------------------------------------------------------------------------------
interface Text { t: string; rich?: RichRun[] }
/** The body font at its usual size is what no font at all means here. */
const plainFont = (f: Style): Style => { if (f.font === 'Calibri') delete f.font; if (f.size === 11) delete f.size; return f; };
const runStyle = (n: XNode | undefined, pal: Palette): RichRun['style'] => {
  if (!n) return undefined;
  const f = plainFont(readFont(n, pal, 'rFont')), out: NonNullable<RichRun['style']> = {};
  for (const k of ['font', 'size', 'bold', 'italic', 'underline', 'strike', 'color', 'vertAlign'] as const) if (f[k] !== undefined) (out as Record<string, unknown>)[k] = f[k];
  return Object.keys(out).length ? out : undefined;
};
function richOf(n: XNode, pal: Palette): Text {
  const runs = n.all('r');
  if (!runs.length) return { t: decodeX(n.c('t')?.text ?? '') };
  const rich = runs.map((r): RichRun => { const style = runStyle(r.c('rPr'), pal), text = decodeX(r.c('t')?.text ?? ''); return style ? { text, style } : { text }; }).filter((r) => r.text);
  const t = decodeX(n.c('t')?.text ?? '') + rich.map((r) => r.text).join('');
  return rich.some((r) => r.style) && rich.map((r) => r.text).join('') === t ? { t, rich } : { t };
}
/** Runs in a file spell out their whole font; keep only what differs from the cell's own. */
function relativeRuns(rich: RichRun[], base: Style): RichRun[] | undefined {
  const out = rich.map((r): RichRun => {
    if (!r.style) return r;
    const st: Record<string, unknown> = {}, f = r.style as Record<string, unknown>, b = base as Record<string, unknown>;
    for (const k of ['font', 'size', 'color', 'vertAlign']) if (f[k] !== undefined && f[k] !== b[k]) st[k] = f[k];
    if (f.size === undefined && b.size) st.size = 11;
    if (f.font === undefined && b.font) st.font = 'Calibri';
    if (f.color === undefined && b.color) st.color = '#000000';
    for (const k of ['bold', 'italic', 'strike', 'underline']) if ((f[k] ?? false) !== (b[k] ?? false)) st[k] = f[k] ?? false;
    return Object.keys(st).length ? { text: r.text, style: st as RichRun['style'] } : { text: r.text };
  });
  return out.some((r) => r.style) ? out : undefined;
}
function sharedStrings(b: Uint8Array | undefined, pal: Palette): (string | Text)[] {
  const out: (string | Text)[] = [];
  if (!b) return out;
  const x = new XmlReader(b);
  for (;;) {
    const k = x.next();
    if (k === X.End) return out;
    if (k !== X.Open || x.name !== 'si') continue;
    // plain `<si><t>text</t></si>` is nearly all of a real file: handle it without building a tree
    let q = x.next();
    while (q === X.Text) q = x.next();
    if (q === X.Close) { out.push(''); continue; }
    if (q === X.Open && (x.name as string) === 't') {
      let s = '';
      for (;;) { const y = x.next(); if (y === X.Text) s = s ? s + x.text : x.text; else break; }
      out.push(decodeX(s));
      for (let d = 1; d > 0;) { const y = x.next(); if (y === X.Open) d++; else if (y === X.Close) d--; else if (y === X.End) return out; }
      continue;
    }
    if (q === X.End) return out;
    const n = new XNode('si', null);
    n.kids.push(x.tree());
    for (;;) { const y = x.next(); if (y === X.Open) n.kids.push(x.tree()); else if (y === X.Close) break; else if (y === X.End) return out; }
    const t = richOf(n, pal);
    out.push(t.rich ? t : t.t);
  }
}

// ---- styles -----------------------------------------------------------------------------------------------------
/** Number formats 5-8 and the East Asian date slots are not in the core table. */
const MORE_FORMATS = new Map<number, string>([[5, '$#,##0_);($#,##0)'], [6, '$#,##0_);[Red]($#,##0)'], [7, '$#,##0.00_);($#,##0.00)'], [8, '$#,##0.00_);[Red]($#,##0.00)'], ...[27, 28, 29, 30, 31, 36, 50, 51, 52, 53, 54, 57, 58].map((i): [number, string] => [i, 'm/d/yyyy']), ...[32, 33, 34, 35, 55, 56].map((i): [number, string] => [i, 'h:mm:ss'])]);
const flag = (n: XNode, k: string): boolean | undefined => { const c = n.c(k); return c && c.bool('val', true); };
function readFont(n: XNode | undefined, pal: Palette, nameTag = 'name'): Style {
  const s: Style = {};
  if (!n) return s;
  const size = +(n.val('sz') ?? NaN), name = n.val(nameTag), u = n.c('u'), va = n.val('vertAlign'), c = n.c('color');
  if (name) s.font = decodeX(name);
  if (Number.isFinite(size) && size > 0) s.size = size;
  if (flag(n, 'b')) s.bold = true;
  if (flag(n, 'i')) s.italic = true;
  if (flag(n, 'strike')) s.strike = true;
  if (u && u.a('val') !== 'none') s.underline = /^double/.test(u.a('val') ?? '') ? 'double' : true;
  if (va === 'superscript') s.vertAlign = 'super'; else if (va === 'subscript') s.vertAlign = 'sub';
  if (c && !(c.a('theme') === '1' && !c.num('tint') && pal.theme[1] === '#000000')) { const h = readStyleColor(c, pal); if (h) s.color = h; }
  return s;
}
function readFill(n: XNode | undefined, pal: Palette, dxf = false): Style {
  const g = n?.c('gradientFill');
  if (g) { const c = readStyleColor(g.at('stop', 'color'), pal); return c ? { bg: c } : {}; }
  const p = n?.c('patternFill');
  if (!p) return {};
  const type = p.a('patternType') ?? (dxf ? 'solid' : 'none'), fg = readStyleColor(p.c('fgColor'), pal), bg = readStyleColor(p.c('bgColor'), pal);
  if (type === 'none') return {};
  if (type === 'solid') { const c = dxf ? bg ?? fg : fg ?? (p.c('fgColor') ? '#000000' : bg); return c ? { bg: c } : {}; }
  return { pattern: type, ...(fg ? { patternColor: fg } : {}), ...(bg ? { bg } : {}) };
}
function readBorder(n: XNode | undefined, pal: Palette): Style {
  const s: Style = {};
  if (!n) return s;
  const side = (...t: string[]): Border | undefined => { const e = t.map((k) => n.c(k)).find(Boolean), st = e?.a('style'); if (!e || !st || st === 'none') return undefined; const color = readStyleColor(e.c('color'), pal); return color ? { style: st as BorderStyle, color } : { style: st as BorderStyle }; };
  const l = side('left', 'start'), r = side('right', 'end'), t = side('top'), b = side('bottom'), d = side('diagonal');
  if (t) s.bt = t; if (r) s.br = r; if (b) s.bb = b; if (l) s.bl = l;
  if (d && n.bool('diagonalDown')) s.dd = d;
  if (d && n.bool('diagonalUp')) s.du = d;
  return s;
}
function readAlign(n: XNode | undefined): Style {
  const s: Style = {};
  if (!n) return s;
  const h = n.a('horizontal'), v = n.a('vertical'), rot = n.num('textRotation'), indent = n.num('indent');
  if (h && h !== 'general') s.align = h as HAlign;
  if (v) s.valign = v === 'top' ? 'top' : v === 'bottom' ? 'bottom' : 'middle';
  if (n.bool('wrapText')) s.wrap = true;
  if (n.bool('shrinkToFit')) s.shrink = true;
  if (indent) s.indent = indent;
  if (rot) s.rotate = rot === 255 ? 255 : rot > 90 ? 90 - rot : rot;
  return s;
}
interface XfInfo { s: number; date: boolean; checkbox: boolean }
interface StyleSheet { xfs: XfInfo[]; dxfs: { patch: StylePatch; fill: string | null; font: string | null }[]; pal: Palette; format: (id: number) => string | undefined }
function readStyles(root: XNode | undefined, theme: readonly string[], wb: Workbook, checkboxes: boolean): StyleSheet {
  const pal: Palette = { theme, indexed: INDEXED };
  if (!root) return { xfs: [], dxfs: [], pal, format: (id) => BUILTIN_FORMATS[id] };
  const ix = root.at('colors', 'indexedColors')?.all('rgbColor');
  if (ix?.length) pal.indexed = INDEXED.map((c, i) => hexColor(ix[i]?.a('rgb')) ?? c);
  const nf = new Map<number, string>();
  for (const n of root.c('numFmts')?.all('numFmt') ?? []) nf.set(n.num('numFmtId') ?? -1, decodeX(n.a('formatCode') ?? ''));
  const format = (id: number) => { const c = nf.get(id) ?? BUILTIN_FORMATS[id] ?? MORE_FORMATS.get(id); return !c || /^general$/i.test(c) ? undefined : c; };
  const fonts = (root.c('fonts')?.all('font') ?? []).map((f) => readFont(f, pal)), fills = (root.c('fills')?.all('fill') ?? []).map((f) => readFill(f, pal)), borders = (root.c('borders')?.all('border') ?? []).map((f) => readBorder(f, pal));
  // the usual body fonts at 11pt are what an unformatted cell looks like here
  const base = fonts[root.c('cellStyleXfs')?.c('xf')?.num('fontId') ?? 0] ?? {}, plain = (base.font === 'Calibri' || base.font === 'Aptos Narrow') && base.size === 11 ? base.font : 'Calibri';
  for (const f of fonts) { if (f.font === plain) delete f.font; if (f.size === 11) delete f.size; }
  const xfs = (root.c('cellXfs')?.all('xf') ?? []).map((x): XfInfo => {
    const code = format(x.num('numFmtId') ?? 0), p = x.c('protection');
    const s: Style = { ...fonts[x.num('fontId') ?? 0], ...fills[x.num('fillId') ?? 0], ...borders[x.num('borderId') ?? 0], ...readAlign(x.c('alignment')) };
    if (code) s.nf = code;
    if (p?.a('locked') !== undefined && !p.bool('locked', true)) s.locked = false;
    if (p?.bool('hidden')) s.hiddenFormula = true;
    return { s: wb.styles.intern(s), date: isDateFormat(code) && formatKind(code) !== 'time', checkbox: checkboxes && !!x.c('extLst')?.find('xfComplement') };
  });
  const dxfs = (root.c('dxfs')?.all('dxf') ?? []).map((d) => dxfOf(d, pal, format));
  return { xfs, dxfs, pal, format };
}
function dxfOf(d: XNode, pal: Palette, format?: (id: number) => string | undefined): StyleSheet['dxfs'][number] {
  const fn = d.c('font'), font = readFont(fn, pal), fill = readFill(d.c('fill'), pal, true), n = d.c('numFmt'), patch: StylePatch = { ...font, ...fill, ...readBorder(d.c('border'), pal) };
  if (fn) for (const [k, t] of [['bold', 'b'], ['italic', 'i'], ['strike', 'strike']] as const) if (flag(fn, t) === false) patch[k] = false;
  const nf = n && (decodeX(n.a('formatCode') ?? '') || format?.(n.num('numFmtId') ?? 0));
  if (nf) patch.nf = nf;
  const color = readColor(fn?.c('color'), pal);
  if (color) patch.color = color;
  return { patch, fill: fill.bg ?? null, font: color ?? null };
}

const sq = (s: string | undefined): Range[] => (s ?? '').trim().split(/\s+/).slice(0, 20000).map(parseRange).filter((g): g is Range => !!g);
const OPS: Record<string, CfOp> = { greaterThan: 'gt', greaterThanOrEqual: 'gte', lessThan: 'lt', lessThanOrEqual: 'lte', equal: 'eq', notEqual: 'ne', between: 'between', notBetween: 'notBetween' };
const TOTALS = new Set(['none', 'average', 'count', 'countNums', 'max', 'min', 'sum', 'stdDev', 'var', 'custom']);
const isoToSerial = (s: string): number | null => {
  const m = /^(?:(\d{4})-(\d{2})-(\d{2}))?T?(?:(\d{2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?)?Z?$/.exec(s.trim());
  return m && (m[1] || m[4]) ? (m[1] ? ymdToSerial(+m[1], +m[2], +m[3]) : 0) + (+(m[4] ?? 0) * 3600 + +(m[5] ?? 0) * 60 + +(m[6] ?? 0)) / 86400 : null;
};

interface ArrayArea extends Range { live: boolean }
interface DateGroups { sheet: Sheet; table?: string; col: number; c: number; r1: number; r2: number; groups: XNode[]; blank: boolean; values: string[]; /** Keep the texts of the rows that show: the filter is of a kind this library doesn't have. */ shown?: boolean }

class Reader {
  wb = new Workbook({ empty: true });
  private styles!: StyleSheet; private sst: (string | Text)[] = []; private dyn: (n: number) => boolean = () => true; private books: string[] = [];
  private persons = new Map<string, string>(); private epoch = 0; private trusted = false; private recalc = false; private payload: Payload | undefined;
  private images = new Map<string, string>(); private richImages: string[] = []; private later: DateGroups[] = [];
  private pivotParts: [Sheet, string][] = [];
  constructor(private zip: Zip) {}

  run(): Workbook {
    const { zip, wb } = this;
    const main = byType(rels(zip, ''), 'officeDocument')[0]?.target ?? 'xl/workbook.xml';
    const root = zip.xml(main);
    if (!root || root.name !== 'workbook') {
      if (zip.has('xl/workbook.bin')) throw new Error('Binary workbooks (.xlsb) are not supported. Save the file as .xlsx and try again.');
      if (zip.has('content.xml')) throw new Error('OpenDocument spreadsheets (.ods) are not supported. Save the file as .xlsx and try again.');
      throw new Error('This is not an Excel workbook: no workbook part was found.');
    }
    const rl = rels(zip, main), one = (t: string) => byType(rl, t)[0]?.target, part = (t: string, d: string) => zip.xml(one(t) ?? d);
    const theme = attempt(() => readTheme(part('theme', 'xl/theme/theme1.xml')));
    this.trusted = zip.xml('docProps/app.xml')?.c('Application')?.text === APP_NAME;
    this.styles = attempt(() => readStyles(part('styles', 'xl/styles.xml'), theme ?? DEFAULT_THEME, wb, !!one('FeaturePropertyBag'))) ?? { xfs: [], dxfs: [], pal: { theme: theme ?? DEFAULT_THEME, indexed: INDEXED }, format: () => undefined };
    this.sst = attempt(() => sharedStrings(zip.get(one('sharedStrings') ?? 'xl/sharedStrings.xml'), this.styles.pal)) ?? [];
    attempt(() => this.metadata(part('sheetMetadata', 'xl/metadata.xml'), rl));
    for (const r of byType(rl, 'person')) for (const p of zip.xml(r.target)?.all('person') ?? []) this.persons.set(p.a('id') ?? '', p.a('displayName') ?? '');
    for (const e of root.c('externalReferences')?.all('externalReference') ?? []) {
      const t = rl.get(e.ans('id') ?? '')?.target, l = t && [...rels(zip, t).values()].find((r) => r.external), file = l && (attempt(() => decodeURIComponent(l.target)) ?? l.target).replace(/^.*[\\/]/, '');
      this.books.push(file && !/[[\]]/.test(file) ? file : '');
    }
    for (const r of byType(rl, 'customXml')) attempt(() => { const x = zip.get(r.target); if (!x || this.payload) return; const n = parseXml(x); if (n?.a('xmlns') === PAYLOAD_NS) { const p = JSON.parse(n.text) as Payload; if (p?.v === 1 && Array.isArray(p.sheets)) this.payload = p; } });
    const cp = root.c('calcPr'), wp = root.c('workbookPr');
    this.epoch = wp?.bool('date1904') ? 1462 : 0;
    this.recalc = !this.trusted && !!cp?.bool('fullCalcOnLoad');
    wb.load(() => {
      if (theme && theme.some((c, i) => c !== DEFAULT_THEME[i])) wb.setWb('theme', theme);
      const list: { s: Sheet; path: string | undefined; id: string }[] = [], used = new Set<string>();
      for (const n of root.c('sheets')?.all('sheet') ?? []) {
        const base = decodeX(n.a('name') ?? '').replace(/[\\/?*[\]:]/g, '_').slice(0, 31) || 'Sheet'; let name = base;
        for (let i = 2; used.has(name.toLowerCase()); i++) name = `${base.slice(0, 27)} (${i})`;
        used.add(name.toLowerCase());
        const s = wb.loadSheet(name), st = n.a('state'), r = rl.get(n.ans('id') ?? '');
        if (st === 'hidden') wb.setMeta(s, 'hidden', true); else if (st === 'veryHidden') wb.setMeta(s, 'hidden', 'very');
        list.push({ s, path: r?.target ?? (r ? undefined : attempt(() => `xl/worksheets/sheet${list.length + 1}.xml`)), id: r?.type ?? 'worksheet' });
      }
      if (!list.length) wb.loadSheet('Sheet1');
      if (wb.sheets.every((s) => s.meta.hidden)) wb.setMeta(wb.sheets[0], 'hidden', undefined);
      attempt(() => this.names(root, list.map((l) => l.s)));
      if (cp) wb.setWb('calc', { mode: cp.a('calcMode') === 'manual' ? 'manual' : 'auto', ...(cp.bool('iterate') ? { iterate: true } : {}), ...(cp.num('iterateCount') !== undefined ? { maxIterations: cp.num('iterateCount') } : {}), ...(cp.num('iterateDelta') !== undefined ? { maxChange: cp.num('iterateDelta') } : {}) });
      const pr = root.c('workbookProtection');
      if (pr && (pr.bool('lockStructure') || pr.a('workbookPassword') || pr.a('workbookHashValue'))) wb.setWb('protected', password(pr, 'workbook'));
      attempt(() => this.props());
      const tab = root.at('bookViews', 'workbookView')?.num('activeTab') ?? 0, active = wb.sheets[tab]?.meta.hidden ? undefined : wb.sheets[tab];
      if (active && tab > 0) wb.setWb('active' as never, active.id as never);
      // tables first: formulas anywhere may refer to them
      const parts = list.map(({ s, path }) => { const r = path ? rels(zip, path) : new Map<string, Rel>(); attempt(() => this.tables(s, r)); for (const q of byType(r, 'pivotTable')) this.pivotParts.push([s, q.target]); return r; });
      list.forEach(({ s, path }, i) => { if (path) attempt(() => new SheetReader(this, s, path, parts[i], this.payload?.sheets.find((p) => p.name === s.name)).run()); });
      attempt(() => { const p = this.payload; if (!p) return; if (p.design && isTheme(p.design)) wb.setWb('design', p.design); if (p.users) wb.setWb('users', p.users); if (this.trusted) { if (p.protected) wb.setWb('protected', p.protected); if (p.names) wb.setWb('names', [...wb.meta.names, ...p.names.map((n) => (n.scope === undefined ? n : { ...n, scope: wb.sheets[n.scope]?.id }))]); } });
      // PivotTables last: they need the (cached) values of their source
      for (const [s, path] of this.pivotParts) attempt(() => {
        const def = zip.xml(path), target = byType(rels(zip, path), 'pivotCacheDefinition')[0]?.target, cache = target && zip.xml(target); if (!def || !cache || (s.meta.pivots.length && this.payload)) return;
        const p = readPivot(def, cache, s, this.styles.format); if (p) wb.setMeta(s, 'pivots', [...s.meta.pivots, p]);
      });
    }, true);
    if (this.later.length) attempt(() => wb.load(() => this.dateGroups(), true));
    return wb;
  }

  private props() {
    const n = this.zip.xml('docProps/core.xml'), t = (k: string) => n?.c(k)?.text.trim() || undefined, d = (v: string | undefined) => { const x = v ? new Date(v) : null; return x && Number.isFinite(x.getTime()) ? x.toISOString() : undefined; };
    const p = { title: t('title'), author: t('creator'), created: d(t('created')), modified: d(t('modified')) }, set = Object.fromEntries(Object.entries(p).filter(([, v]) => v));
    if (Object.keys(set).length) this.wb.setWb('props', set);
  }
  private names(root: XNode, sheets: Sheet[]) {
    const out: DefinedName[] = [];
    for (const n of root.c('definedNames')?.all('definedName') ?? []) {
      const name = decodeX(n.a('name') ?? ''), at = n.num('localSheetId'), s = at !== undefined ? sheets[at] : undefined, body = n.text.trim();
      if (!name || !body || /^_xl(?:fn|pm|ws|udf)\b/i.test(name) || n.bool('function') || n.bool('vbProcedure') || n.bool('xlm') || (at !== undefined && !s)) continue;
      if (/^_xlnm\./i.test(name)) {
        if (!s) continue;
        const kind = name.slice(6).toLowerCase();
        const ranges = kind === 'print_area' || kind === 'print_titles' ? body.match(/(?:'(?:[^']|'')*'|[^,'!]+)![^,]+/g)?.map((x) => parseRange(x.slice(x.lastIndexOf('!') + 1))) ?? [] : [];
        for (const g of ranges) {
          if (!g) continue;
          const p = { ...s.meta.print };
          if (kind === 'print_area') { if (p.area) p.areas = [...(p.areas ?? []), g]; else p.area = g; } else if (g.c1 === 0 && g.c2 === MAX_COLS - 1) p.titleRows = [g.r1, g.r2]; else if (g.r1 === 0 && g.r2 === MAX_ROWS - 1) p.titleCols = [g.c1, g.c2];
          this.wb.setMeta(s, 'print', p);
        }
        continue;
      }
      const comment = n.a('comment');
      out.push({ name, ref: fromFile(body, this.books), ...(s ? { scope: s.id } : {}), ...(comment ? { comment } : {}), ...(n.bool('hidden') ? { hidden: true } : {}) });
    }
    if (out.length) this.wb.setWb('names', out);
  }
  /** Which `cm` indexes mean "dynamic array", and pictures placed in cells through `vm`. */
  private metadata(root: XNode | undefined, rl: Map<string, Rel>) {
    if (!root) return;
    const types = (root.c('metadataTypes')?.all('metadataType') ?? []).map((t) => t.a('name')), future = new Map(root.all('futureMetadata').map((f) => [f.a('name'), f.all('bk')]));
    const cells = (root.c('cellMetadata')?.all('bk') ?? []).map((bk) => bk.all('rc').some((rc) => {
      if (types[(rc.num('t') ?? 0) - 1] !== 'XLDAPR') return false;
      const p = future.get('XLDAPR')?.[rc.num('v') ?? 0]?.find('dynamicArrayProperties');
      return !p || p.bool('fDynamic');
    }));
    this.dyn = (n) => cells[n - 1] ?? false;
    const target = (t: string) => byType(rl, t)[0]?.target, rv = target('rdRichValue'), rel = target('richValueRel');
    if (!rv || !rel) return;
    const keys = (this.zip.xml(target('rdRichValueStructure') ?? '')?.all('s') ?? []).map((s) => ({ image: /image/i.test(s.a('t') ?? ''), at: s.all('k').findIndex((k) => /LocalImageIdentifier$/.test(k.a('n') ?? '')) }));
    const values = this.zip.xml(rv)?.all('rv') ?? [], rr = rels(this.zip, rel), ids = (this.zip.xml(rel)?.all('rel') ?? []).map((r) => rr.get(r.ans('id') ?? '')?.target);
    (root.c('valueMetadata')?.all('bk') ?? []).forEach((bk, i) => {
      const rc = bk.c('rc'), i1 = future.get('XLRICHVALUE')?.[rc?.num('v') ?? -1]?.find('rvb')?.num('i'), v = i1 === undefined ? undefined : values[i1], k = v && keys[v.num('s') ?? -1];
      const path = k?.image && k.at >= 0 ? ids[+(v!.all('v')[k.at]?.text ?? -1)] : undefined;
      if (path) this.richImages[i + 1] = path;
    });
  }
  image(path: string): string | undefined {
    let u = this.images.get(path);
    if (!u) {
      const b = this.zip.get(path), ext = path.replace(/^.*\./, '').toLowerCase();
      if (!b) return undefined;
      const mime = ({ jpg: 'image/jpeg', jpeg: 'image/jpeg', svg: 'image/svg+xml', tif: 'image/tiff', emf: 'image/x-emf', wmf: 'image/x-wmf' } as Record<string, string>)[ext] ?? 'image/' + ext;
      this.images.set(path, (u = `data:${mime};base64,${toBase64(b)}`));
    }
    return u;
  }
  get pal() { return this.styles.pal; }
  formula(t: string) { return fromFile(t, this.books); }
  /** Can the engine calculate this formula? If not, the cached value is all there is. */
  private computable(f: Formula, s: Sheet): boolean {
    if (f.external) return false;
    let ok = true; const local = new Set(f.ops.map((o) => (o.t === 'name' ? o.name.toUpperCase() : '')));
    walkAst(f.ast, (n) => { if (n.t === 'call' && !getFunction(n.name) && !local.has(n.name) && !this.wb.resolveName(n.name, s.id)) ok = false; });
    return ok;
  }

  private tables(s: Sheet, rl: Map<string, Rel>) {
    const out: Table[] = [];
    for (const r of byType(rl, 'table')) attempt(() => {
      const n = this.zip.xml(r.target), ref = parseRange(n?.a('ref') ?? '');
      if (!n || !ref) return;
      const st = n.c('tableStyleInfo'), name = decodeX(n.a('displayName') ?? n.a('name') ?? '') || `Table${out.length + 1}`;
      const columns = (n.c('tableColumns')?.all('tableColumn') ?? []).map((c): TableColumn => {
        const fn = c.a('totalsRowFunction'), lb = c.a('totalsRowLabel'), f = c.c('calculatedColumnFormula')?.text.trim();
        return { id: uid(), name: decodeX(c.a('name') ?? ''), ...(f ? { formula: this.formula(f) } : {}), ...(fn && TOTALS.has(fn) && fn !== 'none' ? { total: fn as TableColumn['total'] } : {}), ...(lb ? { total: 'none' as const, totalLabel: decodeX(lb) } : {}) };
      });
      while (columns.length < ref.c2 - ref.c1 + 1) columns.push({ id: uid(), name: `Column${columns.length + 1}` });
      columns.length = ref.c2 - ref.c1 + 1;
      const header = (n.num('headerRowCount') ?? 1) !== 0, totals = (n.num('totalsRowCount') ?? 0) > 0, t: Table = { id: uid(), name, ref, header, totals, columns };
      if (st?.a('name')) t.style = st.a('name');
      t.banded = st?.bool('showRowStripes') ?? false;
      if (st?.bool('showColumnStripes')) t.bandedCols = true;
      if (st?.bool('showFirstColumn')) t.firstCol = true;
      if (st?.bool('showLastColumn')) t.lastCol = true;
      t.filter = null;
      const af = n.c('autoFilter');
      if (af && header) { t.filter = this.filter(af, ref, s, t.id) ?? null; const k = this.sort(n.c('sortState')); if (t.filter && k) t.filter.sort = k; }
      out.push(t);
    });
    if (!out.length) return;
    this.wb.setMeta(s, 'tables', out);
    // show references to the table's own columns the way they are typed inside it
    this.wb.setMeta(s, 'tables', out.map((t) => ({ ...t, columns: t.columns.map((c, i) => (c.formula ? { ...c, formula: attempt(() => { const r = t.ref.r1 + +t.header, k = t.ref.c1 + i; return this.own(this.wb.compile(c.formula!, r, k), s, r, k).text({ r, c: k, sheetName: this.wb.sheetNameOf }); }) ?? c.formula } : c)) })));
  }
  /** `Table1[@Qty]` inside Table1 reads better as `[@Qty]`. */
  own(f: Formula, s: Sheet, r: number, c: number): Formula {
    if (!s.meta.tables.length || !f.ops.some((o) => o.t === 'sref' && o.table)) return f;
    const t = s.tableAt(r, c)?.name.toLowerCase();
    return t ? f.mapOps((o) => (o.t === 'sref' && o.table.toLowerCase() === t && o.items[0] === 'ThisRow' ? { ...o, table: '' } : o)) : f;
  }
  sort(n: XNode | undefined): SortKey[] | undefined {
    const l = (n?.all('sortCondition') ?? []).flatMap((c): SortKey[] => {
      const g = parseRange(c.a('ref') ?? '');
      if (!g) return [];
      const by = c.a('sortBy'), d = this.styles.dxfs[c.num('dxfId') ?? -1], list = c.a('customList');
      return [{ col: g.c1, ...(c.bool('descending') ? { desc: true } : {}), ...(by === 'cellColor' ? { by: 'bg' as const, color: d?.fill ?? undefined } : by === 'fontColor' ? { by: 'font' as const, color: d?.font ?? undefined } : {}), ...(list ? { list: list.split(',') } : {}) }];
    });
    return l.length ? l : undefined;
  }
  filter(n: XNode, ref: Range, sheet: Sheet, table?: string): AutoFilter {
    const f: AutoFilter = { ref, cols: {} }, sort = this.sort(n.c('sortState'));
    for (const c of n.all('filterColumn')) {
      const i = c.num('colId');
      if (i === undefined || i < 0 || i > ref.c2 - ref.c1) continue;
      const v = this.columnFilter(c, (groups, values, blank) => this.later.push({ sheet, table, col: i, c: ref.c1 + i, r1: ref.r1 + 1, r2: ref.r2, groups, values, blank }));
      if (v) f.cols[i] = v; else if (['dynamicFilter', 'iconFilter', 'customFilters', 'colorFilter'].some((k) => c.c(k))) { f.cols[i] = { values: [] }; this.later.push({ sheet, table, col: i, c: ref.c1 + i, r1: ref.r1 + 1, r2: ref.r2, groups: [], values: [], blank: false, shown: true }); }
    }
    if (sort) f.sort = sort;
    return f;
  }
  private columnFilter(c: XNode, dates: (g: XNode[], values: string[], blank: boolean) => void): ColumnFilter | undefined {
    const fl = c.c('filters'), top = c.c('top10'), cu = c.c('customFilters'), dy = c.c('dynamicFilter')?.a('type'), co = c.c('colorFilter');
    if (fl) {
      const values = fl.all('filter').map((x) => decodeX(x.a('val') ?? '')), g = fl.all('dateGroupItem'), blank = fl.bool('blank');
      if (g.length) dates(g, values, blank);
      return blank && !values.length && !g.length ? { conditions: [{ op: 'empty' }] } : { values: blank ? [...values, ''] : values };
    }
    if (top) return { top: { n: top.num('val') ?? 10, ...(top.bool('percent') ? { percent: true } : {}), ...(top.bool('top', true) ? {} : { bottom: true }) } };
    if (co) { const font = !co.bool('cellColor', true), d = this.styles.dxfs[co.num('dxfId') ?? -1]; return { color: { kind: font ? 'font' : 'bg', color: (font ? d?.font : d?.fill) ?? null } }; }
    if (dy) {
      if (dy === 'aboveAverage' || dy === 'belowAverage') return { average: dy === 'aboveAverage' ? 'above' : 'below' };
      if (dy === 'today' || dy === 'thisWeek' || dy === 'thisMonth' || dy === 'thisYear') return { conditions: [{ op: dy }] };
      const n = c.c('dynamicFilter')!, a = n.num('val'), b = n.num('maxVal');
      return a !== undefined && b !== undefined ? { conditions: [{ op: 'gte', value: a }, { op: 'lt', value: b }], join: 'and' } : undefined;
    }
    if (cu) {
      const conditions = cu.all('customFilter').map((x): FilterCondition => {
        const op = OPS[x.a('operator') ?? 'equal'] ?? 'eq', raw = decodeX(x.a('val') ?? '');
        if (op === 'eq' || op === 'ne') {
          if (raw.trim() === '') return { op: op === 'eq' ? 'empty' : 'notEmpty' };
          const m = /^(\*?)([^*?]*)(\*?)$/.exec(raw);
          if (m && m[2] && (m[1] || m[3]) && !/~$/.test(m[2])) { if (m[1] && m[3]) return { op: op === 'eq' ? 'contains' : 'notContains', value: m[2] }; if (op === 'eq') return { op: m[3] ? 'begins' : 'ends', value: m[2] }; }
        }
        return { op: op as FilterCondition['op'], value: raw !== '' && Number.isFinite(+raw) ? +raw : raw };
      });
      return conditions.length > 1 ? { conditions, join: cu.bool('and') ? 'and' : 'or' } : { conditions };
    }
    return undefined;
  }
  /** Year/month/day check boxes become the display texts they select, which needs the cells to be loaded. */
  private dateGroups() {
    for (const d of this.later) {
      const vals = new Set(d.values), keys = ['year', 'month', 'day', 'hour', 'minute', 'second'], s = d.sheet;
      for (let r = d.r1; r <= Math.min(d.r2, s.rowCount - 1); r++) {
        const v = s.value(r, d.c); if (d.shown) { if (!s.isRowHidden(r)) vals.add(displayText(s, r, d.c)); continue; }
        if (typeof v !== 'number') continue;
        const p = serialToParts(v), at = [p.y, p.m, p.d, p.hh, p.mm, p.ss];
        if (d.groups.some((g) => { const n = keys.indexOf(g.a('dateTimeGrouping') ?? 'day'); return keys.every((k, i) => i > n || g.num(k) === at[i]); })) vals.add(displayText(s, r, d.c));
      }
      const cf: ColumnFilter = { values: d.blank ? [...vals, ''] : [...vals] };
      if (d.table) this.wb.setMeta(s, 'tables', s.meta.tables.map((t) => (t.id === d.table && t.filter ? { ...t, filter: { ...t.filter, cols: { ...t.filter.cols, [d.col]: cf } } } : t)));
      else if (s.meta.filter) this.wb.setMeta(s, 'filter', { ...s.meta.filter, cols: { ...s.meta.filter.cols, [d.col]: cf } });
    }
  }
  // state shared with SheetReader
  readonly shared = {
    xfs: () => this.styles.xfs, dxfs: () => this.styles.dxfs, sst: () => this.sst, dyn: (n: number) => this.dyn(n), epoch: () => this.epoch, trusted: () => this.trusted, recalc: () => this.recalc,
    computable: (f: Formula, s: Sheet) => this.computable(f, s), person: (id: string) => this.persons.get(id), richImage: (vm: number) => this.richImages[vm], zip: () => this.zip,
  };
}
const password = (n: XNode, prefix: '' | 'workbook'): { hash?: string; salt?: string } => {
  const k = (s: string) => (prefix ? prefix + s[0].toUpperCase() + s.slice(1) : s), h = n.a(k('hashValue')), old = n.a(k('password'));
  return h ? { hash: `${n.a(k('algorithmName')) ?? 'SHA-512'}:${n.a(k('spinCount')) ?? 0}:${h}`, salt: n.a(k('saltValue')) ?? '' } : old && /^[0-9a-f]{1,4}$/i.test(old) ? { hash: old.toUpperCase().padStart(4, '0') } : {};
};
const CELL_ATTRS = ['r', 's', 't', 'cm', 'vm'] as const;
/** Formulas that differ only by where they stand have the same key. Limited to texts whose references are easy to spot. */
function fillKey(t: string, r: number, c: number): string | undefined {
  if (t.length > 300 || /["'[\]!#]|[^\x00-\x7f]/.test(t)) return undefined;
  const k = t.toUpperCase().replace(/(?<![\w.\\$?])(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![\w.(\\?])/g, (m, a: string, col: string, b: string, row: string) => (colIndex(col) >= MAX_COLS || +row > MAX_ROWS ? m : `{${a}${a ? col : colIndex(col) - c},${b}${b ? row : +row - 1 - r}}`));
  return /(?<!\}):|:(?!\{)/.test(k) ? undefined : k; // whole columns and rows such as A:A move too, but hold no cell address
}
/** Tell the loader to calculate this cell although other cached values are trusted. */
const DUE = { blocked: true } as unknown as Cell['node'];

class SheetReader {
  private arrays: ArrayArea[] = []; private sharedF = new Map<string, Formula>(); private filled = new Map<string, Formula>(); private hidden: number[] = []; private parts = new Map<string, XNode[]>(); private ext: XNode[] = [];
  constructor(private rd: Reader, private s: Sheet, private path: string, private rl: Map<string, Rel>, private extra: SheetPayload | undefined) {}
  private get wb() { return this.rd.wb; }
  private one(n: string) { return this.parts.get(n)?.[0]; }
  private all(n: string) { return this.parts.get(n) ?? []; }

  run() {
    const b = this.rd.shared.zip().get(this.path);
    if (!b) return;
    const x = new XmlReader(b);
    let root = '';
    for (;;) {
      const k = x.next();
      if (k === X.End) break;
      if (k !== X.Open) continue;
      if (!root) { root = x.name; continue; }
      if (x.name === 'sheetData') this.cells(x);
      else { const n = x.tree(); const l = this.parts.get(n.name); if (l) l.push(n); else this.parts.set(n.name, [n]); }
    }
    for (const e of this.one('extLst')?.all('ext') ?? []) this.ext.push(...e.kids);
    for (const step of [this.layout, this.views, this.merges, this.filters, this.links, this.comments, this.validations, this.condFormats, this.protection, this.print, this.sparklines, this.background, this.restoreCells, () => this.drawings(root === 'chartsheet'), this.restore]) attempt(() => step.call(this));
  }

  // ---- cells -----------------------------------------------------------------------------------------------------
  private cells(x: XmlReader) {
    const { wb, s } = this, sh = this.rd.shared, xfs = sh.xfs(), sst = sh.sst(), epoch = sh.epoch(), dfltH = s.meta.defaultRowHeight;
    const fmt = this.one('sheetFormatPr')?.num('defaultRowHeight'), std = fmt ? Math.round(fmt / 0.75) : dfltH;
    const at: (string | undefined)[] = [];
    let r = -1, c = -1;
    for (;;) {
      const k = x.next();
      if (k === X.End) return;
      if (k === X.Close) { if (x.name === 'sheetData') return; continue; }
      if (k !== X.Open) continue;
      if (x.name === 'row') {
        const rn = x.attr('r'); r = rn ? +rn - 1 : r + 1; c = -1;
        if (!(r >= 0 && r < MAX_ROWS)) { x.skipElement(); continue; }
        const ht = x.attr('ht'), custom = x.attr('customHeight'), level = x.attr('outlineLevel'), hid = x.attr('hidden'), col = x.attr('collapsed'), st = x.attr('s');
        if (ht !== undefined || level !== undefined || hid !== undefined || col !== undefined || st !== undefined) {
          const size = ht !== undefined && Number.isFinite(+ht) ? Math.round(+ht / 0.75 * 100) / 100 : undefined, fixed = custom === '1' || custom === 'true', cf = x.attr('customFormat');
          const style = st !== undefined && (cf === '1' || cf === 'true') ? xfs[+st]?.s : undefined;
          const d = { size: size !== undefined && (fixed || Math.round(size) !== std) ? (Math.abs(size - Math.round(size)) < 0.3 ? Math.round(size) : size) : undefined, fixed: fixed && size !== undefined || undefined, s: style, level: level ? Math.min(7, +level) || undefined : undefined, collapsed: col === '1' || col === 'true' || undefined };
          if (hid === '1' || hid === 'true') this.hidden.push(r);
          if (d.size !== undefined || d.s || d.level || d.collapsed) wb.putDim(s, 'row', r, d);
        }
        continue;
      }
      if (x.name !== 'c') { x.skipElement(); continue; }
      x.pick(CELL_ATTRS, at);
      const ref = at[0];
      if (ref) { let i = 0, n = 0; for (let d; i < ref.length && (d = ref.charCodeAt(i)) > 57; i++) n = n * 26 + (d & 0xdf) - 64; c = n - 1; n = 0; for (; i < ref.length; i++) n = n * 10 + ref.charCodeAt(i) - 48; if (n > 0) r = n - 1; } else c++;
      const xi = at[1], t = at[2], cm = at[3], vm = at[4], xf = xi === undefined ? undefined : xfs[+xi], st = xf ? xf.s : xfs.length ? xfs[0].s : 0;
      let raw: string | undefined, f: string | undefined, ft: string | undefined, fref: string | undefined, si: string | undefined, rich: RichRun[] | undefined, inline: Text | undefined;
      // nearly every cell is `<v>` or `<f>` then `<v>`, without attributes
      if (t !== 'inlineStr') { f = x.leaf('f'); raw = x.leaf('v'); }
      let q = x.next();
      while (q !== X.Close && q !== X.End) {
        if (q === X.Open) {
          const tag: string = x.name;
          if (tag === 'v') { raw = ''; while ((q = x.next()) === X.Text) raw = raw ? raw + x.text : x.text; if (q === X.Open) { x.skipElement(); while ((q = x.next()) !== X.Close && q !== X.End); } }
          else if (tag === 'f') { ft = x.attr('t'); fref = x.attr('ref'); si = x.attr('si'); f = ''; while ((q = x.next()) === X.Text) f = f ? f + x.text : x.text; if (q === X.Open) { x.skipElement(); while ((q = x.next()) !== X.Close && q !== X.End); } }
          else if (tag === 'is') inline = richOf(x.tree(), this.rd.pal);
          else x.skipElement();
        }
        q = x.next();
      }
      if (!(c >= 0 && c < MAX_COLS && r >= 0)) continue;
      let v: Scalar = null;
      if (inline) { v = inline.t; rich = inline.rich; }
      else if (raw !== undefined) switch (t) {
        case 's': { const e = sst[+raw]; if (typeof e === 'string') v = e; else if (e) { v = e.t; rich = e.rich; } break; }
        case 'str': case 'inlineStr': v = decodeX(raw); break;
        case 'b': v = raw.trim() === '1' || raw.trim() === 'true'; break;
        case 'e': v = errorFromCode(raw.trim()) ?? ERR.VALUE; break;
        case 'd': v = isoToSerial(raw) ?? raw; break;
        default: if (raw !== '') { const n = +raw; if (Number.isFinite(n)) v = epoch && xf?.date ? n + epoch : n; else if (raw.trim()) v = raw; }
      }
      let fo: Formula | undefined, due = false;
      if (f !== undefined) {
        const p = attempt(() => this.formula(f!, ft, fref, si, cm, r, c, raw !== undefined || t === 'str'));
        if (p) { fo = p.f; due = p.due; }
      }
      if (this.arrays.length && !fo) for (const a of this.arrays) if (a.live && inRange(a, r, c)) { v = null; rich = undefined; break; }
      let e: CellExtra | undefined;
      if (rich && !fo) { const q1 = relativeRuns(rich, wb.styles.get(st)); if (q1) e = { rich: q1 }; }
      if (xf?.checkbox && (typeof v === 'boolean' || v === null)) (e ??= {}).checkbox = true;
      if (vm !== undefined && v === ERR.VALUE) { const p = sh.richImage(+vm), url = p && this.rd.image(p); if (url) { (e ??= {}).files = [attachment(p, url)]; v = null; } }
      if (v === null && !fo && !e && !st) { const d = s.rowInfo.get(r)?.s; if (!d && xi === undefined) continue; }
      const cell: Cell = { v, s: st };
      if (fo) { cell.f = fo; if (due) cell.node = DUE; }
      if (e) cell.x = e;
      wb.putCell(s, r, c, cell);
    }
  }
  private formula(text: string, type: string | undefined, ref: string | undefined, si: string | undefined, cm: string | undefined, r: number, c: number, cached: boolean): { f: Formula; due: boolean } | undefined {
    const { wb, s } = this, sh = this.rd.shared;
    let f: Formula | undefined;
    if (type === 'dataTable') return undefined;
    if (type === 'array') {
      const g = parseRange(ref ?? '') ?? { r1: r, c1: c, r2: r, c2: c }, rows = g.r2 - g.r1 + 1, cols = g.c2 - g.c1 + 1, one = rows * cols === 1, dynamic = cm !== undefined && sh.dyn(+cm);
      f = this.rd.own(wb.compile(this.rd.formula(text), r, c), s, r, c);
      const live = rows * cols <= 1_000_000 && sh.computable(f, s) && g.r1 === r && g.c1 === c;
      if (!dynamic) { if (rows * cols > 1_000_000) return { f, due: false }; f = f.withCse({ rows, cols }); }
      if (!one && live) { this.arrays = this.arrays.filter((a) => a.r2 >= r); this.arrays.push({ ...g, live }); }
      return { f, due: live && (!one || !cached || sh.recalc()) };
    }
    if (type === 'shared' && si !== undefined) {
      if (!text) f = this.sharedF.get(si);
      else this.sharedF.set(si, (f = this.rd.own(compileClassic(this.rd.formula(text), wb, s, r, c), s, r, c)));
    } else if (text) {
      const key = fillKey(text, r, c);
      f = key === undefined ? undefined : this.filled.get(key);
      if (!f) { f = this.rd.own(compileClassic(this.rd.formula(text), wb, s, r, c), s, r, c); if (key !== undefined) this.filled.set(key, f); }
    }
    return f && { f, due: !cached || (sh.recalc() && sh.computable(f, s)) };
  }
  private patch(r: number, c: number, p: Partial<CellExtra>, v?: { v: Scalar }) {
    const cur = this.s.cell(r, c) ?? { v: null, s: this.s.styleId(r, c) }, x: CellExtra = { ...cur.x, ...p };
    for (const k of Object.keys(x) as (keyof CellExtra)[]) if (x[k] === undefined) delete x[k];
    this.wb.putCell(this.s, r, c, { ...cur, ...v, x: Object.keys(x).length ? x : undefined });
  }

  // ---- sheet settings --------------------------------------------------------------------------------------------
  private layout() {
    const { wb, s } = this, f = this.one('sheetFormatPr'), h = f?.num('defaultRowHeight'), w = f?.num('defaultColWidth'), base = f?.num('baseColWidth');
    if (h) wb.setMeta(s, 'defaultRowHeight', Math.max(1, Math.round(h / 0.75)));
    if (w) wb.setMeta(s, 'defaultColWidth', Math.max(1, colWidthToPx(w))); else if (base && base !== 8) wb.setMeta(s, 'defaultColWidth', Math.ceil((base * 7 + 5) / 8) * 8);
    const pr = this.one('sheetPr'), tab = readColor(pr?.c('tabColor'), this.rd.pal), ol = pr?.c('outlinePr');
    if (tab) wb.setMeta(s, 'tabColor', tab);
    if (ol && !ol.bool('summaryBelow', true)) wb.setMeta(s, 'summaryBelow', false);
    if (ol && !ol.bool('summaryRight', true)) wb.setMeta(s, 'summaryRight', false);
    const xfs = this.rd.shared.xfs(), dflt = s.meta.defaultColWidth, done = new Uint8Array(MAX_COLS); // spans must not overlap; the first one counts
    for (const n of this.one('cols')?.all('col') ?? []) {
      const a = (n.num('min') ?? 1) - 1, b = Math.min(MAX_COLS, n.num('max') ?? a + 1) - 1, cw = n.num('width'), px = cw === undefined ? undefined : colWidthToPx(cw);
      const d = { size: px !== undefined && px !== dflt && !(n.bool('hidden') && !px) ? px : undefined, hidden: n.bool('hidden') || undefined, s: xfs[n.num('style') ?? 0]?.s || undefined, level: n.num('outlineLevel') || undefined, collapsed: n.bool('collapsed') || undefined };
      if (a < 0 || !Object.values(d).some((v) => v !== undefined)) continue;
      for (let i = a; i <= b; i++) if (!done[i]) { done[i] = 1; wb.putDim(s, 'col', i, d); }
    }
  }
  private views() {
    const { wb, s } = this, v = this.one('sheetViews')?.c('sheetView') ?? this.one('sheetViews')?.kids[0];
    if (!v) return;
    if (!v.bool('showGridLines', true)) wb.setMeta(s, 'gridlines', false);
    if (!v.bool('showRowColHeaders', true)) wb.setMeta(s, 'headings', false);
    if (!v.bool('showZeros', true)) wb.setMeta(s, 'showZeros', false);
    if (v.bool('showFormulas')) wb.setMeta(s, 'showFormulas', true);
    if (v.bool('rightToLeft')) wb.setMeta(s, 'rtl', true);
    const z = v.num('zoomScale');
    if (z && z >= 10 && z <= 400 && z !== 100) wb.setMeta(s, 'zoom', z / 100);
    const p = v.c('pane');
    // frozen while scrolled down: the frozen lines start at the view's first cell; those before it are frozen as well, so that they can be reached
    const top = parseRange(v.a('topLeftCell') ?? ''), split = (k: 'ySplit' | 'xSplit', at: number, max: number) => { const n = Math.max(0, Math.trunc(p!.num(k) ?? 0)); return Math.min(max - 1, n && at <= 20 ? n + at : n); };
    if (p && /^frozen/.test(p.a('state') ?? '')) wb.setMeta(s, 'freeze', { r: split('ySplit', top?.r1 ?? 0, MAX_ROWS), c: split('xSplit', top?.c1 ?? 0, MAX_COLS) });
  }
  private merges() {
    const l = (this.one('mergeCells')?.all('mergeCell') ?? []).map((n) => parseRange(n.a('ref') ?? '')).filter((g): g is Range => !!g && (g.r1 !== g.r2 || g.c1 !== g.c2));
    if (l.length) this.wb.setMeta(this.s, 'merges', l);
  }
  private filters() {
    const { wb, s } = this, n = this.one('autoFilter'), g = parseRange(n?.a('ref') ?? '');
    if (n && g) { const f = this.rd.filter(n, g, s); f.sort ??= this.rd.sort(this.one('sortState')); if (!f.sort) delete f.sort; wb.setMeta(s, 'filter', f); }
    const zones: Range[] = [];
    if (s.meta.filter && Object.keys(s.meta.filter.cols).length) zones.push({ ...s.meta.filter.ref, r1: s.meta.filter.ref.r1 + 1 });
    for (const t of s.meta.tables) if (t.filter && Object.keys(t.filter.cols).length) zones.push({ ...t.ref, r1: t.ref.r1 + 1 });
    for (const r of this.hidden) wb.putDim(s, 'row', r, zones.some((z) => r >= z.r1 && r <= z.r2) ? { filtered: true } : { hidden: true });
  }
  private links() {
    for (const n of this.one('hyperlinks')?.all('hyperlink') ?? []) {
      const g = parseRange(n.a('ref') ?? ''), id = n.ans('id'), t = id ? this.rl.get(id)?.target : undefined, loc = n.a('location'), tip = n.a('tooltip');
      if (!g || (!t && !loc)) continue;
      const url = (t ?? '') + (loc ? '#' + decodeX(loc) : ''), link = tip ? { url, tip: decodeX(tip) } : { url };
      let n1 = 0;
      for (let r = g.r1; r <= g.r2 && n1 < 10000; r++) for (let c = g.c1; c <= g.c2 && n1 < 10000; c++, n1++) this.patch(r, c, { link });
    }
  }
  private comments() {
    const zip = this.rd.shared.zip(), threads = new Map<string, CommentThread>();
    for (const r of byType(this.rl, 'threadedComment')) attempt(() => {
      for (const n of zip.xml(r.target)?.all('threadedComment') ?? []) {
        const ref = n.a('ref') ?? '', at = n.a('dT') ?? '', d = new Date(/(?:Z|[+-]\d\d:\d\d)$/.test(at) ? at : at + 'Z'), t = threads.get(ref) ?? { entries: [] };
        t.entries.push({ id: n.a('id') ?? uid(), author: this.rd.shared.person(n.a('personId') ?? '') ?? '', text: decodeX(n.c('text')?.text ?? ''), at: Number.isFinite(d.getTime()) ? d.toISOString() : at });
        if (n.bool('done')) t.resolved = true;
        threads.set(ref, t);
      }
    });
    for (const [ref, thread] of threads) { const p = parseCell(ref); if (p) this.patch(p.r, p.c, { thread }); }
    for (const r of byType(this.rl, 'comments')) attempt(() => {
      const root = zip.xml(r.target), authors = (root?.c('authors')?.all('author') ?? []).map((a) => a.text);
      for (const n of root?.c('commentList')?.all('comment') ?? []) {
        const ref = n.a('ref') ?? '', p = parseCell(ref), t = n.c('text');
        if (!p || !t || (threads.has(ref) && /^tc=/.test(authors[n.num('authorId') ?? -1] ?? ''))) continue;
        this.patch(p.r, p.c, { note: richOf(t, this.rd.pal).t });
      }
    });
  }
  private validations() {
    const out: Validation[] = [], types: Record<string, Validation['type']> = { none: 'any', textLength: 'length', whole: 'whole', decimal: 'decimal', list: 'list', date: 'date', time: 'time', custom: 'custom' };
    const add = (n: XNode, f1: string | undefined, f2: string | undefined, ref: string | undefined) => {
      const ranges = sq(ref), type = types[n.a('type') ?? 'none'];
      if (!ranges.length || !type) return;
      const v: Validation = { id: uid(), ranges, type }, fx = (t: string | undefined) => { if (!t?.trim()) return undefined; const x = this.rd.formula(t.trim()), e = this.rd.shared.epoch(); return e && type === 'date' && Number.isFinite(+x) ? String(+x + e) : x; };
      if (type !== 'any' && type !== 'list' && type !== 'custom') v.op = OPS[n.a('operator') ?? 'between'] ?? 'between';
      const a = fx(f1), b = v.op === 'between' || v.op === 'notBetween' ? fx(f2) : undefined, text = (k: string) => { const t = n.a(k); return t ? decodeX(t) : undefined; }, es = n.a('errorStyle');
      if (a !== undefined) v.f1 = a;
      if (b !== undefined) v.f2 = b;
      if (n.bool('allowBlank')) v.allowBlank = true;
      if (type === 'list') v.dropdown = !n.bool('showDropDown');
      if (!n.bool('showErrorMessage')) v.showError = false; // on unless turned off, as in the dialog
      if (es === 'warning' || es === 'information') v.errorStyle = es;
      if (!n.bool('showInputMessage')) v.showPrompt = false;
      for (const k of ['errorTitle', 'error', 'promptTitle', 'prompt'] as const) { const t = text(k); if (t) v[k] = t; }
      out.push(anchorRule(this.wb, v, corner(ranges), ranges[0]));
    };
    for (const n of this.one('dataValidations')?.all('dataValidation') ?? []) attempt(() => add(n, n.c('formula1')?.text, n.c('formula2')?.text, n.a('sqref')));
    for (const e of this.ext) if (e.name === 'dataValidations') for (const n of e.all('dataValidation')) attempt(() => add(n, n.at('formula1', 'f')?.text, n.at('formula2', 'f')?.text, n.c('sqref')?.text));
    if (out.length) this.wb.setMeta(this.s, 'dv', out);
  }

  // ---- conditional formatting --------------------------------------------------------------------------------------
  private condFormats() {
    const list: { p: number; rule: CfRule }[] = [], x14 = new Map<string, XNode>(), linked = new Set<string>(), dxfs = this.rd.shared.dxfs();
    const blocks = this.ext.filter((e) => e.name === 'conditionalFormattings').flatMap((e) => e.all('conditionalFormatting'));
    for (const b of blocks) for (const n of b.all('cfRule')) if (n.a('id')) x14.set(n.a('id')!.toUpperCase(), n);
    for (const b of this.all('conditionalFormatting')) {
      const ranges = sq(b.a('sqref'));
      if (!ranges.length) continue;
      for (const n of b.all('cfRule')) attempt(() => {
        const id = n.c('extLst')?.find('id')?.text.trim().toUpperCase(), e = id ? x14.get(id) : undefined;
        if (id && e) linked.add(id);
        const body = this.cfBody(n, ranges, e);
        if (!body) return;
        const st = dxfs[n.num('dxfId') ?? -1]?.patch;
        list.push({ p: n.num('priority') ?? 1e6, rule: { ...body, id: uid(), ranges, ...(st && Object.keys(st).length ? { style: st } : {}), ...(n.bool('stopIfTrue') ? { stop: true } : {}) } });
      });
    }
    // rules that exist only in the extension: newer icon sets and references to other sheets
    for (const b of blocks) {
      const ranges = sq(b.c('sqref')?.text);
      if (ranges.length) for (const n of b.all('cfRule')) if (!linked.has((n.a('id') ?? '').toUpperCase())) attempt(() => {
        const body = this.cfBody(n, ranges, n.a('type') === 'dataBar' ? n : undefined), d = n.c('dxf'), st = d && dxfOf(d, this.rd.pal).patch;
        if (body) list.push({ p: n.num('priority') ?? 1e6, rule: { ...body, id: uid(), ranges, ...(st && Object.keys(st).length ? { style: st } : {}), ...(n.bool('stopIfTrue') ? { stop: true } : {}) } });
      });
    }
    if (list.length) this.wb.setMeta(this.s, 'cf', list.sort((a, b) => a.p - b.p).map((x) => x.rule));
  }
  private cfPoint(n: XNode): CfPoint {
    const t = n.a('type') ?? 'min', type = t === 'autoMin' || t === 'autoMax' ? 'auto' : (['min', 'max', 'num', 'percent', 'percentile', 'formula'].includes(t) ? t : 'num') as CfPoint['type'], v = n.a('val') ?? n.c('f')?.text;
    const p: CfPoint = { type };
    if (type !== 'min' && type !== 'max' && type !== 'auto' && v !== undefined) p.value = v.trim() !== '' && Number.isFinite(+v) ? +v : this.rd.formula(v);
    if (!n.bool('gte', true)) p.gte = false;
    return p;
  }
  /** The formulas in a file belong to the top left corner of all ranges together, ours to that of the first one. */
  private cfBody(n: XNode, ranges: Range[], x14: XNode | undefined): CfRuleBody | undefined {
    const g = corner(ranges), b = this.cfAt(n, g, x14); return b && anchorRule(this.wb, b, g, ranges[0]);
  }
  private cfAt(n: XNode, g: { r1: number; c1: number }, x14: XNode | undefined): CfRuleBody | undefined {
    const fx = [...n.all('formula').map((f) => f.text), ...n.all('f').map((f) => f.text)].map((t) => this.rd.formula(t.trim())), type = n.a('type'), pal = this.rd.pal;
    const expr = (): CfRuleBody | undefined => (fx[0] && attempt(() => this.wb.compile(fx[0], g.r1, g.c1)) ? { type: 'formula', formula: fx[0] } : undefined);
    switch (type) {
      case 'cellIs': { const op = OPS[n.a('operator') ?? 'equal'] ?? 'eq'; return fx[0] === undefined ? undefined : fx[1] !== undefined && (op === 'between' || op === 'notBetween') ? { type: 'cell', op, f1: fx[0], f2: fx[1] } : { type: 'cell', op, f1: fx[0] }; }
      case 'expression': return expr();
      case 'containsText': case 'notContainsText': case 'beginsWith': case 'endsWith': {
        const text = n.a('text');
        return text === undefined ? expr() : { type: 'text', op: ({ containsText: 'contains', notContainsText: 'notContains', beginsWith: 'begins', endsWith: 'ends' } as const)[type], text: decodeX(text) };
      }
      case 'timePeriod': { const p = n.a('timePeriod') as Extract<CfRuleBody, { type: 'date' }>['period']; return p ? { type: 'date', period: p } : expr(); }
      case 'containsBlanks': return { type: 'blank' };
      case 'notContainsBlanks': return { type: 'notBlank' };
      case 'containsErrors': return { type: 'error' };
      case 'notContainsErrors': return { type: 'notError' };
      case 'duplicateValues': return { type: 'duplicate' };
      case 'uniqueValues': return { type: 'unique' };
      case 'top10': return { type: 'top', n: n.num('rank') ?? 10, ...(n.bool('percent') ? { percent: true } : {}), ...(n.bool('bottom') ? { bottom: true } : {}) };
      case 'aboveAverage': { const up = n.bool('aboveAverage', true), eq = n.bool('equalAverage'), sd = n.num('stdDev'); return { type: 'average', op: up ? (eq ? 'aboveEq' : 'above') : eq ? 'belowEq' : 'below', ...(sd ? { stdDev: sd } : {}) }; }
      case 'colorScale': {
        const q = n.c('colorScale'), colors = q?.all('color') ?? [], points = (q?.all('cfvo') ?? []).map((v, i): CfPoint => ({ ...this.cfPoint(v), color: readColor(colors[i], pal) ?? '#ffffff' }));
        return points.length >= 2 ? { type: 'scale', points } : undefined;
      }
      case 'dataBar': {
        const q = n.c('dataBar'), e = x14?.c('dataBar'), p = (e ?? q)?.all('cfvo').map((v) => this.cfPoint(v)) ?? [], neg = readColor(e?.c('negativeFillColor'), pal), b: Extract<CfRuleBody, { type: 'bar' }> = { type: 'bar', color: readColor(q?.c('color') ?? e?.c('fillColor'), pal) ?? '#638ec6' };
        if (p[0] && p[0].type !== 'auto') b.min = p[0];
        if (p[1] && p[1].type !== 'auto') b.max = p[1];
        if (e && !e.bool('gradient', true)) b.gradient = false;
        if (!(e ?? q)?.bool('showValue', true) || !q?.bool('showValue', true) && q) b.showValue = false;
        if (neg && neg !== '#ff0000') b.negativeColor = neg;
        return b;
      }
      case 'iconSet': {
        const q = n.c('iconSet'), set = q?.a('iconSet') ?? '3TrafficLights1', points = (q?.all('cfvo') ?? []).map((v) => this.cfPoint(v)), d = defaultIconPoints(points.length);
        const usual = points.every((p, i) => p.type === 'percent' && p.value === d[i] && p.gte !== false);
        return { type: 'icons', set, ...(usual ? {} : { points }), ...(q?.bool('reverse') ? { reverse: true } : {}), ...(q?.bool('showValue', true) === false ? { showValue: false } : {}) };
      }
      default: return expr();
    }
  }
  private protection() {
    const n = this.one('sheetProtection');
    if (!n || !n.bool('sheet')) return;
    const allow: NonNullable<Protection['allow']> = {}, yes = (k: keyof typeof allow, a: string) => { if (!n.bool(a, true)) allow[k] = true; };
    for (const [k, a] of [['formatCells', 'formatCells'], ['formatCols', 'formatColumns'], ['formatRows', 'formatRows'], ['insertCols', 'insertColumns'], ['insertRows', 'insertRows'], ['insertLinks', 'insertHyperlinks'], ['deleteCols', 'deleteColumns'], ['deleteRows', 'deleteRows'], ['sort', 'sort'], ['filter', 'autoFilter'], ['pivot', 'pivotTables']] as const) yes(k, a);
    if (!n.bool('objects')) allow.objects = true;
    allow.selectLocked = !n.bool('selectLockedCells'); allow.selectUnlocked = !n.bool('selectUnlockedCells');
    this.wb.setMeta(this.s, 'protection', { ...password(n, ''), allow });
  }
  private print() {
    const { s } = this, p: NonNullable<SheetMeta['print']> = { ...s.meta.print }, m = this.one('pageMargins'), g = this.one('pageSetup'), o = this.one('printOptions'), h = this.one('headerFooter'), fit = this.one('sheetPr')?.c('pageSetUpPr')?.bool('fitToPage');
    const mg = m && { l: m.num('left') ?? 0.7, r: m.num('right') ?? 0.7, t: m.num('top') ?? 0.75, b: m.num('bottom') ?? 0.75 };
    const hm = m && { header: m.num('header') ?? 0.3, footer: m.num('footer') ?? 0.3 }; if (mg && hm && (hm.header !== 0.3 || hm.footer !== 0.3)) Object.assign(mg, hm);
    if (mg && ('header' in mg || mg.l !== 0.7 || mg.r !== 0.7 || mg.t !== 0.75 || mg.b !== 0.75)) p.margins = mg;
    const or = g?.a('orientation');
    if (or === 'landscape' || or === 'portrait') p.orientation = or;
    if (g?.num('paperSize')) p.paper = g.num('paperSize');
    if (g?.num('scale') && !fit) p.scale = g.num('scale');
    if (fit) { p.fitWidth = g?.num('fitToWidth') ?? 1; p.fitHeight = g?.num('fitToHeight') ?? 1; }
    if (o?.bool('gridLines')) p.gridlines = true;
    if (o?.bool('headings')) p.headings = true;
    if (o?.bool('horizontalCentered')) p.centerH = true;
    if (o?.bool('verticalCentered')) p.centerV = true;
    if (g?.a('pageOrder') === 'overThenDown') p.over = true;
    if (g?.bool('blackAndWhite')) p.blackWhite = true;
    if (g?.bool('useFirstPageNumber') && g.num('firstPageNumber') !== undefined) p.firstPage = g.num('firstPageNumber');
    const other = (k: 'first' | 'even', on: string) => { if (!h?.bool(on)) return; const a = h.c(k + 'Header')?.text, b = h.c(k + 'Footer')?.text; p[k] = { ...(a ? { header: decodeX(a) } : {}), ...(b ? { footer: decodeX(b) } : {}) }; };
    other('first', 'differentFirst'); other('even', 'differentOddEven');
    const hd = h?.c('oddHeader')?.text, ft = h?.c('oddFooter')?.text;
    if (hd) p.header = decodeX(hd);
    if (ft) p.footer = decodeX(ft);
    const br = (this.one('rowBreaks')?.all('brk') ?? []).map((b) => b.num('id') ?? 0).filter((b) => b > 0);
    if (br.length) p.breaks = br;
    const cb = (this.one('colBreaks')?.all('brk') ?? []).map((b) => b.num('id') ?? 0).filter((b) => b > 0 && b < MAX_COLS);
    if (cb.length) p.colBreaks = cb;
    if (Object.keys(p).length) this.wb.setMeta(s, 'print', p);
  }
  private sparklines() {
    const out: Sparkline[] = [], pal = this.rd.pal;
    for (const e of this.ext) if (e.name === 'sparklineGroups') for (const g of e.all('sparklineGroup')) {
      const t = g.a('type'), color = readColor(g.c('colorSeries'), pal), neg = readColor(g.c('colorNegative'), pal);
      for (const k of g.c('sparklines')?.all('sparkline') ?? []) {
        const f = k.c('f')?.text.trim(), p = parseCell((k.c('sqref')?.text ?? '').trim());
        if (!f || !p) continue;
        const sp: Sparkline = { id: uid(), r: p.r, c: p.c, data: this.rd.formula(f), type: t === 'column' ? 'column' : t === 'stacked' ? 'winLoss' : 'line' };
        if (color && color !== '#376092') sp.color = color;
        if (neg && neg !== '#d00000') sp.negativeColor = neg;
        for (const q of ['markers', 'high', 'low', 'first', 'last', 'negative'] as const) if (g.bool(q)) sp[q] = true;
        out.push(sp);
      }
    }
    if (out.length) this.wb.setMeta(this.s, 'sparklines', out);
  }

  // ---- drawings ----------------------------------------------------------------------------------------------------
  private drawings(chartsheet: boolean) {
    const id = this.one('drawing')?.ans('id'), path = id ? this.rl.get(id)?.target : undefined, { wb, s } = this;
    if (!path) return;
    const zip = this.rd.shared.zip(), root = zip.xml(path), rl = rels(zip, path), out: Drawing[] = [];
    s.invalidateGeometry();
    const X = s.colGeom, Y = s.rowGeom, theme = this.rd.pal.theme, px = (v: string | number | undefined) => (+(v ?? 0) || 0) / EMU;
    const pt = (n: XNode | undefined): [number, number] => { const g = (k: string) => +(n?.c(k)?.text ?? 0) || 0; const c = Math.max(0, Math.min(MAX_COLS - 1, g('col'))), r = Math.max(0, Math.min(MAX_ROWS - 1, g('row'))); return [X.offset(c) + Math.min(px(g('colOff')), Math.max(X.size(c), 0)), Y.offset(r) + Math.min(px(g('rowOff')), Math.max(Y.size(r), 0))]; };
    const usable: ChartReadContext['usable'] = (t) => attempt(() => { const f = wb.compile(t, 0, 0); return !f.external && f.ops.length > 0 && f.ops.every((o) => !(o.t === 'ref' && (o.dead || o.sheet === -1)) && !(o.t === 'name' && !wb.resolveName(o.name, o.sheet ?? s.id) && !wb.tableByName(o.name))); }) ?? false;
    const add = (n: XNode, x: number, y: number, w: number, h: number, top = false) => {
      const tf = n.name === 'grpSp' ? undefined : n.at('spPr', 'xfrm'), rot = tf ? ((((tf.num('rot') ?? 0) / 60000) % 360) + 360) % 360 : 0;
      if (top && rot && Math.round(rot / 90 - 1e-9) % 2) { x += (w - h) / 2; y += (h - w) / 2; [w, h] = [h, w]; } // the anchor is that of the object lying on its side
      if (n.name === 'grpSp') {
        const t = n.at('grpSpPr', 'xfrm'), o = t?.c('chOff'), e = t?.c('chExt'), ew = e?.num('cx') || 1, eh = e?.num('cy') || 1, ox = o?.num('x') ?? 0, oy = o?.num('y') ?? 0;
        for (const k of n.kids) {
          const q = k.name === 'grpSp' ? k.at('grpSpPr', 'xfrm') : k.at('spPr', 'xfrm') ?? k.c('xfrm'), a = q?.c('off'), b = q?.c('ext');
          if (a && b) add(k, x + (((a.num('x') ?? 0) - ox) / ew) * w, y + (((a.num('y') ?? 0) - oy) / eh) * h, ((b.num('cx') ?? 0) / ew) * w, ((b.num('cy') ?? 0) / eh) * h);
        }
        return;
      }
      const nv = n.kids.find((k) => /^nv/.test(k.name))?.c('cNvPr'), c = X.indexAt(x), r = Y.indexAt(y), rd = (v: number) => Math.round(v * 100) / 100;
      const base = { id: uid(), anchor: { r, c, dx: rd(x - X.offset(c)), dy: rd(y - Y.offset(r)), w: rd(w), h: rd(h) }, ...(nv?.a('name') ? { name: nv.a('name') } : {}), ...(nv?.a('descr') ? { alt: nv.a('descr') } : {}) } as Omit<Extract<Drawing, { kind: 'image' }>, 'kind' | 'src'>;
      const go = nv?.c('hlinkClick'), to = go && rl.get(go.ans('id') ?? '')?.target; if (to) base.link = to;
      if (nv?.bool('hidden')) return;
      const turn = { ...(rot ? { rot: Math.round(rot * 100) / 100 } : {}), ...(tf?.bool('flipH') ? { flipH: true } : {}), ...(tf?.bool('flipV') ? { flipV: true } : {}) };
      if (n.name === 'graphicFrame') {
        const cid = n.at('graphic', 'graphicData', 'chart')?.ans('id'), part = cid ? rl.get(cid)?.target : undefined, cr = part && zip.xml(part);
        const chart = cr && (cr.c('chartData') ? readChartEx(cr, { theme, usable }) : readChart(cr, { theme, usable }));
        if (chart) out.push({ ...base, kind: 'chart', chart });
      } else if (n.name === 'pic') {
        const b = n.at('blipFill', 'blip'), em = b?.find('svgBlip')?.ans('embed') ?? b?.ans('embed'), t = em ? rl.get(em) : rl.get(b?.ans('link') ?? ''), src = t && (t.external ? t.target : this.rd.image(t.target));
        const cut = n.at('blipFill', 'srcRect'), crop = cut && ['l', 't', 'r', 'b'].map((k) => (cut.num(k) ?? 0) / 1e5) as [number, number, number, number];
        if (src) out.push({ ...base, ...turn, kind: 'image', src, ...(crop && crop.some(Boolean) && crop[0] + crop[2] < 1 && crop[1] + crop[3] < 1 ? { crop } : {}) });
      } else if (n.name === 'sp' || n.name === 'cxnSp') {
        const sp = n.c('spPr'), prst = sp?.c('prstGeom')?.a('prst') ?? 'rect', ln = sp?.c('ln'), st = n.c('style'), line = n.name === 'cxnSp' || prst === 'line' || /Connector/.test(prst), d: Extract<Drawing, { kind: 'shape' }> = { ...base, ...turn, kind: 'shape', shape: line ? (ln && [ln.c('tailEnd'), ln.c('headEnd')].some((e) => e && (e.a('type') ?? 'none') !== 'none') ? 'arrow' : 'line') : n.at('nvSpPr', 'cNvSpPr')?.bool('txBox') ? 'text' : prst === 'ellipse' ? 'ellipse' : prst === 'roundRect' ? 'roundRect' : 'rect' };
        const ref = (k: string) => { const q = st?.c(k); return q && q.a('idx') !== '0' ? readDrawingColor(q, theme) : undefined; };
        const fill = sp?.c('noFill') ? undefined : readDrawingColor(sp?.c('solidFill'), theme) ?? readDrawingColor(sp?.at('gradFill', 'gsLst', 'gs'), theme) ?? ref('fillRef'), stroke = ln?.c('noFill') ? undefined : readDrawingColor(ln?.c('solidFill'), theme) ?? ref('lnRef');
        if (fill && !line) d.fill = fill;
        if (stroke) { d.stroke = stroke; const w1 = ln?.num('w'); if (w1 && Math.round(w1 / 12700 * 100) !== 100) d.strokeWidth = Math.round(w1 / 12700 * 100) / 100; }
        const ps = n.c('txBody')?.all('p') ?? [], text = ps.map((p) => p.kids.filter((k) => k.name === 'r' || k.name === 'br' || k.name === 'fld').map((k) => (k.name === 'br' ? '\n' : k.c('t')?.text ?? '')).join('')).join('\n');
        if (text) {
          d.text = text;
          const rp = ps.map((p) => p.at('r', 'rPr')).find(Boolean), a = ps[0]?.c('pPr')?.a('algn'), col = readDrawingColor(rp?.c('solidFill'), theme) ?? ref('fontRef'), sz = rp?.num('sz'), z: Style = {}, face = rp?.c('latin')?.a('typeface'), an = n.at('txBody', 'bodyPr')?.a('anchor');
          if (sz && sz !== 1100) z.size = sz / 100;
          if (rp?.bool('b')) z.bold = true;
          if (rp?.bool('i')) z.italic = true;
          if (rp?.a('u') && rp.a('u') !== 'none') z.underline = true;
          if (col && col !== '#000000') z.color = col;
          if (face && face[0] !== '+') z.font = face;
          if (a === 'ctr') z.align = 'center'; else if (a === 'r') z.align = 'right'; else if (a === 'l' && d.shape !== 'text') z.align = 'left';
          if (an === 'ctr') z.valign = 'middle'; else if (an === 'b') z.valign = 'bottom';
          if (Object.keys(z).length) d.style = z;
        }
        out.push(d);
      }
    };
    for (const a of root?.kids ?? []) attempt(() => {
      const objs = a.kids.filter((k) => /^(?:graphicFrame|pic|sp|cxnSp|grpSp)$/.test(k.name));
      let x: number, y: number, w: number, h: number;
      if (a.name === 'twoCellAnchor') { const [x1, y1] = pt(a.c('from')), [x2, y2] = pt(a.c('to')); x = x1; y = y1; w = Math.max(1, x2 - x1); h = Math.max(1, y2 - y1); }
      else if (a.name === 'oneCellAnchor' || a.name === 'absoluteAnchor') { const p = a.c('pos'), e = a.c('ext'); [x, y] = p ? [px(p.a('x')), px(p.a('y'))] : pt(a.c('from')); w = px(e?.a('cx')); h = px(e?.a('cy')); }
      else return;
      if (chartsheet) { w = Math.max(w, 900); h = Math.max(h, 560); }
      for (const o of objs) add(o, x, y, w, h, a.name === 'twoCellAnchor');
    });
    if (out.length) wb.setMeta(s, 'drawings', out);
  }

  // ---- our own extras ------------------------------------------------------------------------------------------------
  private background() {
    const b = this.extra?.background, t = this.rl.get(this.one('picture')?.ans('id') ?? ''), src = b && typeof b.src === 'string' && /^(data:image\/|https?:|\/)/i.test(b.src) ? b.src : t && !t.external ? this.rd.image(t.target) : undefined;
    if (src) this.wb.setMeta(this.s, 'background', { src, strength: b && typeof b.strength === 'number' ? b.strength : 1 });
  }
  /** Put back what the payload holds for cells, following text that moved when another program edited the file. */
  private restoreCells() {
    const p = this.extra, { s, wb } = this, same = this.rd.shared.trusted();
    if (!p) return;
    const taken = new Set<number>(), key = (r: number, c: number) => r * MAX_COLS + c, cols = new Map<number, Map<string, number[]>>();
    const find = (r: number, c: number, text: string): [number, number] | null => {
      if (displayText(s, r, c) === text && !taken.has(key(r, c))) return [r, c];
      if (!text) return null;
      let m = cols.get(c);
      if (!m) { cols.set(c, (m = new Map())); for (let i = 0; i < s.rowCount; i++) { const v = s.value(i, c); if (typeof v === 'string') { const l = m.get(v); if (l) l.push(i); else m.set(v, [i]); } } }
      const at = m.get(text)?.find((i) => !taken.has(key(i, c)));
      return at === undefined ? null : [at, c];
    };
    // exact positions win, so a duplicate text elsewhere cannot steal an entry
    const x = p.x ?? [], pending: typeof x = [];
    const put = (r: number, c: number, e: Partial<CellExtra>, standIn: boolean) => { taken.add(key(r, c)); this.patch(r, c, e, standIn ? { v: null } : undefined); };
    for (const e of x) if (same || displayText(s, e[0], e[1]) === e[3]) put(e[0], e[1], e[2], e[4]); else pending.push(e);
    for (const [r, c, e, text, standIn] of pending) { const at = find(r, c, text); if (at) put(at[0], at[1], e, standIn); }
    for (const [r, c, t] of p.long ?? []) { const cur = s.cell(r, c); if (cur && typeof cur.v === 'string' && t.startsWith(cur.v)) wb.putCell(s, r, c, { ...cur, v: t }); }
    if (!same) return;
    for (const [r, c, t] of p.fx ?? []) attempt(() => { const cur = s.cell(r, c), f = wb.compile(t, r, c); wb.putCell(s, r, c, { ...(cur ?? { v: null, s: 0 }), f }); });
    for (const [r, c, code] of p.errs ?? []) { const cur = s.cell(r, c), e: CellError | undefined = errorFromCode(code); if (cur && e) wb.putCell(s, r, c, { ...cur, v: e }); }
  }
  private restore() {
    const p = this.extra, { s, wb } = this, same = this.rd.shared.trusted();
    if (p?.tables) {
      const missing = same ? p.tables.filter((t) => !t.native && t.table).map((t) => t.table!) : [];
      const tables = s.meta.tables.map((t): Table => {
        const e = p.tables!.find((q) => q.name === t.name);
        if (!e) return t;
        const columns = t.columns.map((c, i): TableColumn => { const o = e.columns.find((q) => q.name === c.name) ?? (same ? e.columns[i] : undefined); return o ? { ...c, id: o.id, ...(o.type ? { type: o.type } : {}), ...(o.options ? { options: o.options } : {}), ...(o.description ? { description: o.description } : {}) } : c; });
        return { ...t, id: e.id, columns, ...(e.views ? { views: e.views } : {}), ...(same && e.filter !== undefined ? { filter: e.filter } : {}) };
      });
      wb.setMeta(s, 'tables', [...tables, ...missing]);
      // typed columns supply number formats and check boxes themselves; drop the copies written for Excel
      for (const t of s.meta.tables) t.columns.forEach((col, i) => {
        const nf = fieldFormat(col.type, col.options), box = col.type === 'checkbox', c = t.ref.c1 + i;
        if (!nf && !box) return;
        for (let r = t.ref.r1 + +t.header; r <= Math.min(t.ref.r2 - +t.totals, s.rowCount - 1); r++) {
          const x = s.cell(r, c);
          if (!x) continue;
          const st = nf && wb.styles.get(x.s).nf === nf ? wb.styles.patch(x.s, { nf: null }) : x.s;
          if (st !== x.s || (box && x.x?.checkbox)) { const e = box && x.x ? { ...x.x, checkbox: undefined } : x.x; if (e && box) delete e.checkbox; wb.putCell(s, r, c, { ...x, s: st, x: e && Object.keys(e).length ? e : undefined }); }
        }
      });
    }
    if (!p) return;
    if (p.pivots) wb.setMeta(s, 'pivots', p.pivots);
    if (!same) return;
    if (p.filter) wb.setMeta(s, 'filter', p.filter);
    if (p.protection) wb.setMeta(s, 'protection', p.protection);
    const merge = <T>(list: T[], add: [number, T][] | undefined, replace: boolean): T[] => { if (!add) return list; const o = list.slice(); for (const [i, x] of add.slice().sort((a, b) => a[0] - b[0])) o.splice(i, replace ? 1 : 0, x); return o; };
    if (p.cf) wb.setMeta(s, 'cf', merge(s.meta.cf, p.cf, false));
    if (p.dv) wb.setMeta(s, 'dv', merge(s.meta.dv, p.dv, false));
    if (p.drawings) { const cur = s.meta.drawings; wb.setMeta(s, 'drawings', merge(cur, p.drawings.map(([i, d]): [number, Drawing] => { const n = cur[i]; return [i, d.kind === 'image' && !d.src && n?.kind === 'image' ? { ...d, src: n.src } : d]; }), true)); }
  }
}
const attachment = (path: string, url: string): Attachment => ({ id: uid(), name: path.replace(/^.*\//, ''), type: /^data:([^;,]+)/.exec(url)?.[1] ?? '', size: Math.floor((url.length - url.indexOf(',') - 1) * 0.75), url });

const startsWith = (b: Uint8Array, ...m: number[]) => m.every((x, i) => b[i] === x);
function includesUtf16(b: Uint8Array, s: string): boolean {
  const first = s.charCodeAt(0);
  for (let i = b.indexOf(first); i >= 0 && i + s.length * 2 <= b.length; i = b.indexOf(first, i + 1)) { let k = 0; while (k < s.length && b[i + 2 * k] === s.charCodeAt(k) && b[i + 2 * k + 1] === 0) k++; if (k === s.length) return true; }
  return false;
}
/** Read an .xlsx/.xlsm file. Throws a descriptive Error when the data is not such a file; damaged parts inside it are skipped. */
export function readXlsx(data: ArrayBuffer | Uint8Array): Workbook {
  const b = data instanceof Uint8Array ? data : new Uint8Array(data);
  if (!b.length) throw new Error('The file is empty.');
  if (startsWith(b, 0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1)) {
    if (includesUtf16(b, 'EncryptedPackage')) throw new Error('This workbook is encrypted with a password. Remove the password in Excel and try again.');
    throw new Error('This is a legacy Excel 97-2003 (.xls) file, which is not supported. Save it as .xlsx and try again.');
  }
  if (!startsWith(b, 0x50, 0x4b)) throw new Error('This is not an .xlsx file.');
  return new Reader(new Zip(b)).run();
}
