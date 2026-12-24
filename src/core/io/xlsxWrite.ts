import { strToU8, zipSync, type Zippable } from 'fflate';
import { cellName, colIndex, colName, inRange, intersects, MAX_COLS, MAX_ROWS, quoteSheet, rangeName, type Range } from '../address.js';
import { fieldFormat, displayText } from '../display.js';
import { anchorRule, corner } from '../edit.js';
import { CellError } from '../errors.js';
import type { Scalar } from '../formula/values.js';
import { slicerState } from '../slicer.js';
import type { AutoFilter, Cell, CellExtra, CfPoint, CfRule, ColumnFilter, CommentThread, DimInfo, Drawing, FilterCondition, RichRun, Table } from '../model.js';
import { BUILTIN_FORMATS } from '../numfmt.js';
import type { Sheet } from '../sheet.js';
import type { Border, Style, StylePatch } from '../style.js';
import type { Workbook } from '../workbook.js';
import { chartXml } from './chartXml.js';
import { FormulaWriter } from './fileFormula.js';
import { fromBase64, isImportedHash } from './password.js';
import { isTheme } from '../themes.js';
import { APP_NAME, defaultIconPoints, EMU, ICONS, ICONS_X14, PAYLOAD_NS, pxToColWidth, type Payload, type SheetPayload } from './payload.js';
import { DEFAULT_THEME, hexColor, resolveColor, themeXml } from './theme.js';
import { attrs, el, esc, escAttr, escText, XML_HEAD } from './xml.js';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006';
const MS = 'http://schemas.microsoft.com/office';
const X14 = `${MS}/spreadsheetml/2009/9/main`, XM = `${MS}/excel/2006/main`;
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main', NS_XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
const FILE_ERRORS = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA']);
const PATTERNS = new Set(['mediumGray', 'darkGray', 'lightGray', 'darkHorizontal', 'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis', 'lightHorizontal', 'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis', 'gray125', 'gray0625']);
const MAX_TEXT = 32767;

/** Deterministic GUID, so the same workbook always produces the same bytes. */
function guid(seed: string): string {
  const m = /^\{?([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})\}?$/i.exec(seed);
  if (m) return `{${m[1].toUpperCase()}}`;
  let s = '';
  for (let k = 0; k < 4; k++) { let h = 0x811c9dc5 ^ (k * 0x9e3779b1); for (let i = 0; i < seed.length; i++) h = Math.imul(h ^ seed.charCodeAt(i), 0x01000193) ^ (h >>> 15); s += (h >>> 0).toString(16).padStart(8, '0'); }
  s = s.toUpperCase();
  return `{${s.slice(0, 8)}-${s.slice(8, 12)}-4${s.slice(13, 16)}-A${s.slice(17, 20)}-${s.slice(20, 32)}}`;
}

/** Collects parts, relationships and content types. */
class Package {
  readonly parts = new Map<string, Uint8Array>();
  private rels = new Map<string, string[]>();
  private types: string[] = []; private exts = new Map<string, string>([['rels', 'application/vnd.openxmlformats-package.relationships+xml'], ['xml', 'application/xml']]);
  add(path: string, data: string | Uint8Array, type?: string) { this.parts.set(path, typeof data === 'string' ? strToU8(data) : data); if (type) this.types.push(`<Override PartName="/${path}" ContentType="${type}"/>`); }
  ext(e: string, type: string) { this.exts.set(e, type); }
  rel(owner: string, type: string, target: string, external = false): string {
    let l = this.rels.get(owner);
    if (!l) this.rels.set(owner, (l = []));
    const id = `rId${l.length + 1}`;
    l.push(`<Relationship Id="${id}" Type="${type.startsWith('http') ? type : `${REL}/${type}`}" Target="${esc(target)}"${external ? ' TargetMode="External"' : ''}/>`);
    return id;
  }
  zip(): Uint8Array {
    for (const [owner, l] of this.rels) {
      const k = owner.lastIndexOf('/') + 1;
      this.add(`${owner.slice(0, k)}_rels/${owner.slice(k)}.rels`, `${XML_HEAD}<Relationships xmlns="${PKG}/relationships">${l.join('')}</Relationships>`);
    }
    const ct = `${XML_HEAD}<Types xmlns="${PKG}/content-types">${[...this.exts].map(([e, t]) => `<Default Extension="${e}" ContentType="${t}"/>`).join('')}${this.types.join('')}</Types>`;
    const out: Zippable = { '[Content_Types].xml': strToU8(ct) };
    // large sheets trade a little size for a lot of time; pictures are compressed already
    for (const [p, d] of this.parts) out[p] = [d, { level: /\.(?:png|jpe?g|gif|webp)$/.test(p) ? 0 : d.length > 4e6 ? 2 : 6 }];
    return zipSync(out, { mtime: new Date(2000, 0, 1) });
  }
}

// ---- styles -----------------------------------------------------------------------------------------------------
const BUILTIN_ID = new Map(Object.entries(BUILTIN_FORMATS).map(([k, v]) => [v, +k]));
class Pool { readonly list: string[] = []; private ix = new Map<string, number>(); add(x: string): number { let i = this.ix.get(x); if (i === undefined) { i = this.list.length; this.list.push(x); this.ix.set(x, i); } return i; } }
class Styles {
  private fonts = new Pool(); private fills = new Pool(); private borders = new Pool(); private xfs = new Pool(); private dxfs = new Pool();
  private nf = new Map<string, number>(); private byId: number[] = []; private check = new Map<number, number>(); private typed = new Map<string, number>();
  hasCheckbox = false;
  constructor(private wb: Workbook) {
    this.fonts.add(this.font({})); this.fills.add('<fill><patternFill patternType="none"/></fill>'); this.fills.add('<fill><patternFill patternType="gray125"/></fill>'); this.borders.add(this.border({}));
    this.xf(0);
  }
  color(tag: string, c: string | undefined): string {
    if (!c) return '';
    const m = /^theme:(\d+)(?::(-?[\d.eE-]+))?$/.exec(c);
    if (m) return `<${tag} theme="${m[1]}"${m[2] && +m[2] ? ` tint="${+m[2]}"` : ''}/>`;
    const h = hexColor(c);
    return h ? `<${tag} rgb="FF${h.slice(1).toUpperCase()}"/>` : '';
  }
  /** Children of a font element. `run` selects the rich-text spelling; `partial` leaves out defaults. */
  fontBody(s: Partial<Style>, run = false, partial = false): string {
    const name = s.font ?? (partial ? undefined : 'Calibri'), dflt = !partial && !s.font;
    const flag = (t: string, v: boolean | undefined | null) => (v ? `<${t}/>` : partial && v === false ? `<${t} val="0"/>` : '');
    return flag('b', s.bold) + flag('i', s.italic) + flag('strike', s.strike) + (s.underline ? (s.underline === 'double' ? '<u val="double"/>' : '<u/>') : '')
      + (s.vertAlign ? `<vertAlign val="${s.vertAlign === 'super' ? 'superscript' : 'subscript'}"/>` : '') + (s.size || !partial ? `<sz val="${s.size ?? 11}"/>` : '')
      + (this.color('color', s.color) || (partial ? '' : '<color theme="1"/>')) + (name ? `<${run ? 'rFont' : 'name'} val="${escAttr(name)}"/>` : '') + (dflt ? '<family val="2"/><scheme val="minor"/>' : '');
  }
  private font(s: Style) { return `<font>${this.fontBody(s)}</font>`; }
  private fill(s: Style, dxf = false): string {
    const p = s.pattern && PATTERNS.has(s.pattern) ? s.pattern : undefined;
    if (p) return `<fill><patternFill patternType="${p}">${this.color('fgColor', s.patternColor)}${this.color('bgColor', s.bg)}</patternFill></fill>`;
    if (!s.bg) return '<fill><patternFill patternType="none"/></fill>';
    return dxf ? `<fill><patternFill patternType="solid">${this.color('fgColor', s.bg)}${this.color('bgColor', s.bg)}</patternFill></fill>` : `<fill><patternFill patternType="solid">${this.color('fgColor', s.bg)}<bgColor indexed="64"/></patternFill></fill>`;
  }
  private border(s: Style, dxf = false): string {
    const e = (t: string, b?: Border | null) => (b?.style ? `<${t} style="${b.style}">${this.color('color', b.color) || '<color auto="1"/>'}</${t}>` : dxf ? '' : `<${t}/>`);
    const d = s.dd ?? s.du;
    return `<border${s.du ? ' diagonalUp="1"' : ''}${s.dd ? ' diagonalDown="1"' : ''}>${e('left', s.bl)}${e('right', s.br)}${e('top', s.bt)}${e('bottom', s.bb)}${dxf ? '' : e('diagonal', d)}</border>`;
  }
  private numFmt(code: string | undefined): number {
    if (!code || code === 'General') return 0;
    if ((code.match(/"/g)?.length ?? 0) % 2) code += '"';
    if (code.length > 255) return 0;
    const b = BUILTIN_ID.get(code);
    if (b !== undefined) return b;
    let i = this.nf.get(code);
    if (i === undefined) this.nf.set(code, (i = 164 + this.nf.size));
    return i;
  }
  private align(s: Style): string {
    const rot = s.rotate === undefined ? undefined : s.rotate === 255 ? 255 : s.rotate < 0 ? 90 - Math.max(-90, Math.round(s.rotate)) : Math.min(90, Math.round(s.rotate));
    if (!s.align && !s.valign && !s.wrap && !s.shrink && !s.indent && rot === undefined) return '';
    return el('alignment', { horizontal: s.align, vertical: s.valign === 'middle' ? 'center' : s.valign, textRotation: rot, wrapText: s.wrap || undefined, indent: s.indent, shrinkToFit: s.shrink || undefined });
  }
  private make(s: Style, checkbox: boolean): number {
    const n = this.numFmt(s.nf), f = this.fonts.add(this.font(s)), g = this.fills.add(this.fill(s)), b = this.borders.add(this.border(s)), al = this.align(s);
    const pr = s.locked === false || s.hiddenFormula ? el('protection', { locked: s.locked === false ? 0 : undefined, hidden: s.hiddenFormula ? 1 : undefined }) : '';
    const ext = checkbox ? `<extLst><ext uri="{C7286773-470A-42A8-94C5-96B5CB345126}" xmlns:xfpb="${MS}/spreadsheetml/2022/featurepropertybag"><xfpb:xfComplement i="0"/></ext></extLst>` : '';
    if (checkbox) this.hasCheckbox = true;
    return this.xfs.add(`<xf numFmtId="${n}" fontId="${f}" fillId="${g}" borderId="${b}" xfId="0"${n ? ' applyNumberFormat="1"' : ''}${f ? ' applyFont="1"' : ''}${g ? ' applyFill="1"' : ''}${b ? ' applyBorder="1"' : ''}${al ? ' applyAlignment="1"' : ''}${pr ? ' applyProtection="1"' : ''}${al || pr || ext ? `>${al}${pr}${ext}</xf>` : '/>'}`);
  }
  xf(i: number, checkbox = false): number {
    if (!checkbox) return (this.byId[i] ??= this.make(this.wb.styles.get(i), false));
    let x = this.check.get(i);
    if (x === undefined) this.check.set(i, (x = this.make(this.wb.styles.get(i), true)));
    return x;
  }
  /** Style `i` with a number format supplied by its table column. */
  xfTyped(i: number, nf: string): number {
    const k = i + '|' + nf; let x = this.typed.get(k);
    if (x === undefined) this.typed.set(k, (x = this.make({ ...this.wb.styles.get(i), nf }, false)));
    return x;
  }
  dxf(p: StylePatch | undefined): number | undefined {
    if (!p) return undefined;
    const s = Object.fromEntries(Object.entries(p).filter(([, v]) => v !== null)) as Style;
    const font = this.fontBody(s, false, true), bd = s.bt || s.br || s.bb || s.bl ? this.border(s, true) : '';
    const nf = s.nf ? `<numFmt numFmtId="${this.numFmt(s.nf)}" formatCode="${escAttr(s.nf)}"/>` : '';
    const body = (font ? `<font>${font}</font>` : '') + nf + (s.bg || s.pattern ? this.fill(s, true) : '') + bd;
    return body ? this.dxfs.add(`<dxf>${body}</dxf>`) : undefined;
  }
  colorDxf(c: string | null, font: boolean): number {
    return this.dxfs.add(c === null ? '<dxf><fill><patternFill patternType="none"/></fill></dxf>' : font ? `<dxf><font>${this.color('color', c)}</font></dxf>` : `<dxf>${this.fill({ bg: c }, true)}</dxf>`);
  }
  xml(): string {
    const l = (tag: string, p: Pool) => `<${tag} count="${p.list.length}">${p.list.join('')}</${tag}>`;
    return `${XML_HEAD}<styleSheet xmlns="${MAIN}">` + (this.nf.size ? `<numFmts count="${this.nf.size}">${[...this.nf].map(([c, i]) => `<numFmt numFmtId="${i}" formatCode="${escAttr(c)}"/>`).join('')}</numFmts>` : '')
      + l('fonts', this.fonts) + l('fills', this.fills) + l('borders', this.borders) + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' + l('cellXfs', this.xfs)
      + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' + (this.dxfs.list.length ? l('dxfs', this.dxfs) : '<dxfs count="0"/>')
      + '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/></styleSheet>';
  }
}

const sqref = (l: Range[]) => l.map((g) => (g.r1 === 0 && g.r2 === MAX_ROWS - 1 || g.c1 === 0 && g.c2 === MAX_COLS - 1 ? `${cellName(g.r1, g.c1)}:${cellName(g.r2, g.c2)}` : rangeName(g))).join(' ');
const space = (s: string) => (/^\s|\s$|\n|\s\s/.test(s) ? ' xml:space="preserve"' : '');
/** Excel repairs files with names it would read as a cell reference (`AB12`, `R1C1`). */
const validName = (n: string) => { const m = /^([a-z]{1,3})\d+$/i.exec(n); return n.length <= 255 && /^[\p{L}_\\][\p{L}\p{N}\p{M}_.\\?]*$/u.test(n) && !(m && colIndex(m[1]) < MAX_COLS) && !/^(?:r\d*(?:c\d*)?|c\d*)$/i.test(n); };
/** Table column names must be unique, non-empty and equal to the header cell text. */
function columnNames(t: Table): string[] {
  const used = new Set<string>();
  return t.columns.map((c, i) => { const base = c.name || `Column${i + 1}`; let n = base; for (let k = 2; used.has(n.toLowerCase()); k++) n = base + k; used.add(n.toLowerCase()); return n; });
}
const encodeUri = (u: string) => (/^www\./i.test(u) ? 'http://' + u : u).replace(/[^\x21\x23-\x3b\x3d\x3f-\x5b\x5d\x5f\x61-\x7a\x7e]/gu, (c) => { try { return encodeURIComponent(c); } catch { return ''; } }).replace(/%(?![0-9a-fA-F]{2})/g, '%25');
/** Relationship target: brackets are only legal around an IPv6 host, and only one `#` may appear. */
const uri = (u: string) => {
  const s = encodeUri(u), host = /^[a-z][\w+.-]*:\/\/(?:[^/?#@]*@)?\[[0-9a-f:.]+\]/i.exec(s)?.[0] ?? '', rest = s.slice(host.length).replace(/[[\]]/g, (c) => (c === '[' ? '%5B' : '%5D')), h = rest.indexOf('#') + 1;
  return host + (h ? rest.slice(0, h) + rest.slice(h).replace(/#/g, '%23') : rest);
};

class Writer {
  pkg = new Package(); styles: Styles; fw: FormulaWriter; payload: Payload = { v: 1, sheets: [] };
  private sst = new Map<string, number>(); private sstXml: string[] = []; private sstCount = 0;
  private dynamic = false; private media = new Map<string, string>(); private n = { table: 0, drawing: 0, chart: 0, comments: 0, vmlBlock: 1 }; private persons = new Map<string, string>(); private threads = 0;
  /** Index of the sheet to open with: the active one when visible, otherwise the first visible. */
  private active: number;
  constructor(private wb: Workbook) {
    const at = wb.sheets.findIndex((s) => s.id === activeId(wb) && !s.meta.hidden);
    this.active = at >= 0 ? at : Math.max(0, wb.sheets.findIndex((s) => !s.meta.hidden));
    this.styles = new Styles(wb); this.fw = new FormulaWriter(wb);
  }

  private str(s: string): number {
    this.sstCount++;
    let i = this.sst.get(s);
    if (i === undefined) { i = this.sstXml.length; this.sst.set(s, i); this.sstXml.push(`<si><t${space(s)}>${escText(s)}</t></si>`); }
    return i;
  }
  /** Runs carry a complete font, because readers do not agree on what an unspecified property falls back to. */
  private richText(runs: RichRun[], base: Style): string { return runs.filter((r) => r.text).map((r) => { const f = r.style && Object.keys(r.style).length ? this.styles.fontBody({ ...base, ...r.style }, true) : ''; return `<r>${f ? `<rPr>${f}</rPr>` : ''}<t${space(r.text)}>${escText(r.text)}</t></r>`; }).join(''); }
  private rich(runs: RichRun[], base: Style): number {
    this.sstCount++;
    const x = `<si>${this.richText(runs, base)}</si>`, k = '\0' + x;
    let i = this.sst.get(k);
    if (i === undefined) { i = this.sstXml.length; this.sst.set(k, i); this.sstXml.push(x); }
    return i;
  }

  run(): Uint8Array {
    const { wb, pkg } = this, WB = 'xl/workbook.xml';
    const sheets = wb.sheets.length ? wb.sheets : [], ids: string[] = [];
    pkg.rel('', 'officeDocument', WB); pkg.rel('', `${PKG}/relationships/metadata/core-properties`, 'docProps/core.xml'); pkg.rel('', 'extended-properties', 'docProps/app.xml');
    sheets.forEach((s, i) => { const path = `xl/worksheets/sheet${i + 1}.xml`; ids.push(pkg.rel(WB, 'worksheet', `worksheets/sheet${i + 1}.xml`)); pkg.add(path, this.sheet(s, i, path), CT + 'worksheet+xml'); });
    pkg.rel(WB, 'theme', 'theme/theme1.xml'); pkg.add('xl/theme/theme1.xml', themeXml(wb.meta.theme ?? DEFAULT_THEME), 'application/vnd.openxmlformats-officedocument.theme+xml');
    const names = this.names();
    pkg.rel(WB, 'styles', 'styles.xml'); pkg.add('xl/styles.xml', this.styles.xml(), CT + 'styles+xml');
    if (this.styles.hasCheckbox) {
      pkg.rel(WB, `${MS}/2022/11/relationships/FeaturePropertyBag`, 'featurePropertyBag/featurePropertyBag.xml');
      pkg.add('xl/featurePropertyBag/featurePropertyBag.xml', `${XML_HEAD}<FeaturePropertyBags xmlns="${MS}/spreadsheetml/2022/featurepropertybag"><bag type="Checkbox"/><bag type="XFControls"><bagId k="CellControl">0</bagId></bag><bag type="XFComplement"><bagId k="XFControls">1</bagId></bag><bag type="XFComplements" extRef="XFComplementsMapperExtRef"><a k="MappedFeaturePropertyBags"><bagId>2</bagId></a></bag></FeaturePropertyBags>`, 'application/vnd.ms-excel.featurepropertybag+xml');
    }
    if (this.sstXml.length) {
      pkg.rel(WB, 'sharedStrings', 'sharedStrings.xml');
      pkg.add('xl/sharedStrings.xml', encodeChunks([`${XML_HEAD}<sst xmlns="${MAIN}" count="${this.sstCount}" uniqueCount="${this.sstXml.length}">`, ...this.sstXml, '</sst>']), CT + 'sharedStrings+xml');
    }
    if (this.dynamic) {
      pkg.rel(WB, 'sheetMetadata', 'metadata.xml');
      pkg.add('xl/metadata.xml', `${XML_HEAD}<metadata xmlns="${MAIN}" xmlns:xda="${MS}/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`, CT + 'sheetMetadata+xml');
    }
    if (this.persons.size) {
      pkg.rel(WB, `${MS}/2017/10/relationships/person`, 'persons/person.xml');
      pkg.add('xl/persons/person.xml', `${XML_HEAD}<personList xmlns="${MS}/spreadsheetml/2018/threadedcomments" xmlns:x="${MAIN}">${[...this.persons].map(([n, id]) => `<person displayName="${esc(n || 'Author')}" id="${id}" userId="${esc(n || 'Author')}" providerId="None"/>`).join('')}</personList>`, 'application/vnd.ms-excel.person+xml');
    }
    let ext = '';
    for (const [name, b] of this.fw.books) {
      const p = `xl/externalLinks/externalLink${b.index}.xml`;
      ext += `<externalReference r:id="${pkg.rel(WB, 'externalLink', `externalLinks/externalLink${b.index}.xml`)}"/>`;
      const id = pkg.rel(p, 'externalLinkPath', uri(name), true);
      pkg.add(p, `${XML_HEAD}<externalLink xmlns="${MAIN}"><externalBook xmlns:r="${REL}" r:id="${id}">${b.sheets.size ? `<sheetNames>${[...b.sheets].map((n) => `<sheetName val="${escAttr(n)}"/>`).join('')}</sheetNames>` : ''}</externalBook></externalLink>`, CT + 'externalLink+xml');
    }
    const m = wb.meta, active = Math.max(0, this.active);
    if (m.design && isTheme(m.design)) this.payload.design = m.design;
    if (m.users.length) this.payload.users = m.users;
    if (m.protected && !this.password(m.protected, 'workbook')) this.payload.protected = m.protected;
    pkg.add(WB, `${XML_HEAD}<workbook xmlns="${MAIN}" xmlns:r="${REL}"><fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="22228"/><workbookPr defaultThemeVersion="166925"/>`
      + (m.protected ? `<workbookProtection${this.password(m.protected, 'workbook')} lockStructure="1"/>` : '')
      + `<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="15000"${active ? ` activeTab="${active}"` : ''}/></bookViews>`
      + `<sheets>${sheets.map((s, i) => `<sheet name="${escAttr(s.name)}" sheetId="${i + 1}"${s.meta.hidden ? ` state="${s.meta.hidden === 'very' ? 'veryHidden' : 'hidden'}"` : ''} r:id="${ids[i]}"/>`).join('')}</sheets>`
      + (ext ? `<externalReferences>${ext}</externalReferences>` : '') + (names ? `<definedNames>${names}</definedNames>` : '')
      + el('calcPr', { calcId: 191029, calcMode: m.calc.mode === 'manual' ? 'manual' : undefined, fullCalcOnLoad: 1, iterate: m.calc.iterate || undefined, iterateCount: m.calc.maxIterations, iterateDelta: m.calc.maxChange }) + '</workbook>', CT + 'sheet.main+xml');
    this.custom(WB);
    const pr = m.props ?? {}, date = (t: string, v?: string) => { const d = v ? new Date(v) : null; return d && Number.isFinite(d.getTime()) ? `<dcterms:${t} xsi:type="dcterms:W3CDTF">${d.toISOString()}</dcterms:${t}>` : ''; };
    pkg.add('docProps/core.xml', `${XML_HEAD}<cp:coreProperties xmlns:cp="${PKG}/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">${pr.title ? `<dc:title>${esc(pr.title)}</dc:title>` : ''}${pr.author ? `<dc:creator>${esc(pr.author)}</dc:creator>` : ''}${date('created', pr.created)}${date('modified', pr.modified)}</cp:coreProperties>`, 'application/vnd.openxmlformats-package.core-properties+xml');
    pkg.add('docProps/app.xml', `${XML_HEAD}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>${APP_NAME}</Application></Properties>`, 'application/vnd.openxmlformats-officedocument.extended-properties+xml');
    return pkg.zip();
  }
  /** Workbook extras as a custom XML part; Excel carries it along untouched. */
  private custom(WB: string) {
    const p = this.payload;
    const used = p.design || p.users || p.names || p.protected || p.sheets.some((s) => Object.keys(s).length > 1);
    if (!used) return;
    const json = JSON.stringify(p).replace(/[\ufffe\uffff]/g, (c) => '\\u' + c.charCodeAt(0).toString(16));
    this.pkg.rel(WB, 'customXml', '../customXml/item1.xml');
    this.pkg.add('customXml/item1.xml', `${XML_HEAD}<workbook xmlns="${PAYLOAD_NS}">${json.replace(/[&<>]/g, (c) => (c === '&' ? '&amp;' : c === '<' ? '&lt;' : '&gt;'))}</workbook>`);
    this.pkg.rel('customXml/item1.xml', 'customXmlProps', 'itemProps1.xml');
    this.pkg.add('customXml/itemProps1.xml', `${XML_HEAD}<ds:datastoreItem ds:itemID="{7B0C5F0E-6E0B-4C53-9D0A-1B7A5D3C2E41}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${PAYLOAD_NS}"/></ds:schemaRefs></ds:datastoreItem>`, 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml');
  }
  /** Password attributes for an imported hash; our own digests are not computed the way Excel checks them. */
  private password(p: { hash?: string; salt?: string }, prefix: '' | 'workbook'): string {
    if (!p.hash || !isImportedHash(p.hash)) return '';
    const n = (k: string) => (prefix ? prefix + k[0].toUpperCase() + k.slice(1) : k);
    if (p.hash.length === 4) return ` ${n('password')}="${p.hash.toUpperCase()}"`;
    const [alg, spin, ...h] = p.hash.split(':');
    return attrs({ [n('algorithmName')]: alg, [n('hashValue')]: h.join(':'), [n('saltValue')]: p.salt ?? '', [n('spinCount')]: spin });
  }
  private names(): string {
    const { wb } = this, out: [string, number, string][] = [], seen = new Set<string>(), skipped: NonNullable<Payload['names']> = [];
    const add = (name: string, scope: number | undefined, body: string, extra = '') => {
      const k = name.toLowerCase() + '|' + (scope ?? '');
      if (seen.has(k)) return;
      seen.add(k);
      out.push([name, scope ?? -1, `<definedName name="${esc(name)}"${scope !== undefined ? ` localSheetId="${scope}"` : ''}${extra}>${esc(body)}</definedName>`]);
    };
    wb.sheets.forEach((s, i) => {
      const q = quoteSheet(s.name) + '!', p = s.meta.print, f = s.meta.filter;
      const abs = (g: Range) => (g.r1 === g.r2 && g.c1 === g.c2 ? rangeName(g, true) + ':' + rangeName(g, true) : rangeName(g, true));
      if (f) add('_xlnm._FilterDatabase', i, q + abs(f.ref), ' hidden="1"');
      if (p?.area) add('_xlnm.Print_Area', i, [p.area, ...(p.areas ?? [])].map((g) => q + rangeName(g, true)).join(','));
      const t = [p?.titleCols && `${q}$${colName(p.titleCols[0])}:$${colName(p.titleCols[1])}`, p?.titleRows && `${q}$${p.titleRows[0] + 1}:$${p.titleRows[1] + 1}`].filter(Boolean);
      if (t.length) add('_xlnm.Print_Titles', i, t.join(','));
    });
    for (const n of wb.meta.names) {
      const at = n.scope === undefined ? -1 : wb.sheets.findIndex((s) => s.id === n.scope), scope = at < 0 ? undefined : at;
      const body = this.fw.text(n.ref, scope === undefined ? null : wb.sheets[scope]);
      if (body === null || !validName(n.name) || (n.scope !== undefined && at < 0)) skipped.push({ ...n, scope }); else add(n.name, scope, body, attrs({ comment: n.comment?.slice(0, 255), hidden: n.hidden || undefined }));
    }
    if (skipped.length) this.payload.names = skipped;
    return out.sort((a, b) => (a[0].toLowerCase() < b[0].toLowerCase() ? -1 : a[0].toLowerCase() > b[0].toLowerCase() ? 1 : a[1] - b[1])).map((x) => x[2]).join('');
  }

  // ---- worksheets ------------------------------------------------------------------------------------------------
  private sheet(s: Sheet, index: number, path: string): Uint8Array {
    const { wb, styles, fw } = this, m = s.meta, sp: SheetPayload = { name: s.name };
    this.payload.sheets.push(sp);
    const out = new Out();
    // cells whose stored text is dictated by the table around them
    const forced = new Map<number, string>(), typed: { ref: Range; nf: (string | undefined)[]; check: boolean[] }[] = [];
    const tables = m.tables.filter((t) => t.ref.r2 - t.ref.r1 >= +t.header + +t.totals && t.columns.length === t.ref.c2 - t.ref.c1 + 1);
    for (const t of m.tables) {
      const d = { ...t.ref, r1: t.ref.r1 + +t.header, r2: t.ref.r2 - +t.totals }, nf = t.columns.map((c) => fieldFormat(c.type, c.options)), check = t.columns.map((c) => c.type === 'checkbox');
      if (nf.some(Boolean) || check.some(Boolean)) typed.push({ ref: d, nf, check });
    }
    for (const t of tables) if (t.header) columnNames(t).forEach((n, i) => forced.set(t.ref.r1 * MAX_COLS + t.ref.c1 + i, n));
    const links: string[] = [], notes: [number, number, string | undefined, CommentThread | undefined][] = [];

    // rows
    const extra = [...s.rowInfo.keys()].filter((r) => !s.rows[r]).sort((a, b) => a - b);
    const body = new Out(); let r1 = -1, r2 = -1, c1 = MAX_COLS, c2 = -1, lvR = 0;
    const cell = (x: Cell, r: number, c: number, row: DimInfo | undefined): string => {
      const ref = `<c r="${colName(c)}${r + 1}"`;
      let v: Scalar = x.v, st = -1, vis = false;
      const e = x.x;
      if (typed.length) for (const t of typed) if (inRange(t.ref, r, c)) { const i = c - t.ref.c1; if (t.nf[i] && !wb.styles.get(x.s).nf) st = styles.xfTyped(x.s, t.nf[i]!); else if (t.check[i] && (typeof v === 'boolean' || v === null)) st = styles.xf(x.s, true); break; }
      if (st < 0) st = styles.xf(x.s, !!e?.checkbox && (typeof v === 'boolean' || v === null));
      const sa = st || row?.s || s.colInfo.get(c)?.s ? ` s="${st}"` : '';
      const force = forced.size ? forced.get(r * MAX_COLS + c) : undefined;
      if (e) {
        const keep: Partial<CellExtra> = {};
        if (e.link) { if (!this.link(e.link, r, c, path, links)) keep.link = e.link; }
        if (e.note || e.thread?.entries.length) notes.push([r, c, e.note, e.thread?.entries.length ? e.thread : undefined]);
        if (e.note && e.thread?.entries.length) keep.note = e.note;
        if (e.rid) keep.rid = e.rid; if (e.links) keep.links = e.links;
        if (e.checkbox && typeof v !== 'boolean' && v !== null) keep.checkbox = true;
        if (e.files) { keep.files = e.files; if (v === null && e.files.length) { v = e.files.map((f) => f.name).join(', ').slice(0, MAX_TEXT); vis = true; } }
        if (Object.keys(keep).length) (sp.x ??= []).push([r, c, keep, vis ? String(v) : displayText(s, r, c), vis]);
      }
      if (force !== undefined && !(e?.rich?.length && x.v === force && !x.f && force.length <= MAX_TEXT)) return `${ref}${sa} t="s"><v>${this.str(force)}</v></c>`;
      let f = '', cm = '';
      if (x.f) {
        const p = fw.cell(x.f, s, r, c), n = x.node?.spill;
        if (p.ok) {
          const cse = x.f.cse, g = cse ?? n;
          if (cse || p.dyn) { f = `<f t="array" ref="${rangeName({ r1: r, c1: c, r2: Math.min(MAX_ROWS, r + (g?.rows ?? 1)) - 1, c2: Math.min(MAX_COLS, c + (g?.cols ?? 1)) - 1 })}">${esc(p.text)}</f>`; if (!cse) { cm = ' cm="1"'; this.dynamic = true; } }
          else f = `<f>${esc(p.text)}</f>`;
        } else (sp.fx ??= []).push([r, c, wb.formulaText(s, r, c)!.slice(1)]);
      }
      switch (typeof v) {
        case 'number': return Number.isFinite(v) ? `${ref}${sa}${cm}>${f}<v>${v}</v></c>` : `${ref}${sa} t="e"${cm}>${f}<v>#NUM!</v></c>`;
        case 'boolean': return `${ref}${sa} t="b"${cm}>${f}<v>${v ? 1 : 0}</v></c>`;
        case 'string': {
          if (v.length > MAX_TEXT) { (sp.long ??= []).push([r, c, v]); v = v.slice(0, MAX_TEXT); }
          if (f) return `${ref}${sa} t="str"${cm}>${f}<v>${escText(v)}</v></c>`;
          const rich = e?.rich;
          return `${ref}${sa} t="s"><v>${rich?.length && rich.map((q) => q.text).join('') === v ? this.rich(rich, wb.styles.get(x.s)) : this.str(v)}</v></c>`;
        }
        default:
          if (v instanceof CellError) {
            if (FILE_ERRORS.has(v.code)) return `${ref}${sa} t="e"${cm}>${f}<v>${v.code}</v></c>`;
            (sp.errs ??= []).push([r, c, v.code]);
            return v.code === '#CIRC!' ? `${ref}${sa}${cm}>${f}<v>0</v></c>` : `${ref}${sa} t="e"${cm}>${f}<v>#VALUE!</v></c>`;
          }
          return f ? `${ref}${sa}${cm}>${f}</c>` : `${ref}${sa}/>`;
      }
    };
    const rowTag = (r: number, d: DimInfo | undefined, cells: string) => {
      if (!d && !cells) return;
      let a = '';
      if (d) {
        if (d.s) a += ` s="${styles.xf(d.s)}" customFormat="1"`;
        if (d.size !== undefined) a += ` ht="${Math.min(409.5, d.size * 0.75)}"${d.fixed ? ' customHeight="1"' : ''}`;
        if (d.hidden || d.filtered) a += ' hidden="1"';
        if (d.level) { a += ` outlineLevel="${Math.min(7, d.level)}"`; lvR = Math.max(lvR, Math.min(7, d.level)); }
        if (d.collapsed) a += ' collapsed="1"';
      }
      body.add(cells ? `<row r="${r + 1}"${a}>${cells}</row>` : `<row r="${r + 1}"${a}/>`);
    };
    const headers = new Map<number, number>();
    for (const t of tables) if (t.header) headers.set(t.ref.r1, Math.max(headers.get(t.ref.r1) ?? 0, t.ref.c2 + 1));
    let xi = 0;
    for (let r = 0, R = Math.max(s.rows.length, ...[...headers.keys()].map((h) => h + 1)); r < R; r++) {
      const row = s.rows[r] ?? (headers.has(r) ? [] : undefined);
      if (!row) continue;
      for (; xi < extra.length && extra[xi] <= r; xi++) if (extra[xi] < r) rowTag(extra[xi], s.rowInfo.get(extra[xi]), '');
      const d = s.rowInfo.get(r);
      let cells = '';
      for (let c = 0, C = Math.max(row.length, headers.get(r) ?? 0); c < C; c++) {
        // the header of a table may never have been typed into a cell
        const x = row[c] ?? (headers.size && forced.has(r * MAX_COLS + c) ? { v: null, s: s.styleId(r, c) } : undefined);
        if (!x) continue;
        cells += cell(x, r, c, d);
        if (c < c1) c1 = c;
        if (c > c2) c2 = c;
      }
      if (cells) { if (r1 < 0) r1 = r; r2 = r; }
      rowTag(r, d, cells);
    }
    for (; xi < extra.length; xi++) rowTag(extra[xi], s.rowInfo.get(extra[xi]), '');

    // columns
    let cols = '', lvC = 0; const cs = [...s.colInfo].sort((a, b) => a[0] - b[0]);
    for (let i = 0; i < cs.length;) {
      const [c, d] = cs[i]; let j = i + 1;
      const same = (a: DimInfo, b: DimInfo) => a.size === b.size && !!a.hidden === !!b.hidden && a.s === b.s && a.level === b.level && !!a.collapsed === !!b.collapsed;
      while (j < cs.length && cs[j][0] === c + (j - i) && same(cs[j][1], d)) j++;
      lvC = Math.max(lvC, Math.min(7, d.level ?? 0));
      cols += el('col', { min: c + 1, max: c + (j - i), width: Math.min(255, pxToColWidth(d.size ?? m.defaultColWidth)), style: d.s ? styles.xf(d.s) : undefined, hidden: d.hidden || undefined, customWidth: d.size !== undefined || m.defaultColWidth !== 64 || undefined, outlineLevel: d.level ? Math.min(7, d.level) : undefined, collapsed: d.collapsed || undefined });
      i = j;
    }

    const pr = m.print ?? {}, fit = pr.fitWidth !== undefined || pr.fitHeight !== undefined, active = m.filter && Object.keys(m.filter.cols).length > 0;
    const outline = m.summaryBelow === false || m.summaryRight === false ? el('outlinePr', { summaryBelow: m.summaryBelow === false ? 0 : undefined, summaryRight: m.summaryRight === false ? 0 : undefined }) : '';
    const spr = styles.color('tabColor', m.tabColor) + outline + (fit ? '<pageSetUpPr fitToPage="1"/>' : '');
    out.add(`${XML_HEAD}<worksheet xmlns="${MAIN}" xmlns:r="${REL}">` + (spr || active ? `<sheetPr${active ? ' filterMode="1"' : ''}${spr ? `>${spr}</sheetPr>` : '/>'}` : ''));
    out.add(`<dimension ref="${r1 < 0 ? 'A1' : rangeName({ r1, c1, r2, c2 })}"/>`);
    const fz = m.freeze, isActive = index === this.active, pane = fz.r && fz.c ? 'bottomRight' : fz.r ? 'bottomLeft' : 'topRight';
    const zoom = Math.max(10, Math.min(400, Math.round(m.zoom * 100)));
    out.add(`<sheetViews>${el('sheetView', { showFormulas: m.showFormulas || undefined, showGridLines: m.gridlines ? undefined : 0, showRowColHeaders: m.headings ? undefined : 0, showZeros: m.showZeros === false ? 0 : undefined, rightToLeft: m.rtl || undefined, tabSelected: isActive || undefined, zoomScale: zoom === 100 ? undefined : zoom, zoomScaleNormal: zoom === 100 ? undefined : zoom, workbookViewId: 0 },
      fz.r || fz.c ? el('pane', { xSplit: fz.c || undefined, ySplit: fz.r || undefined, topLeftCell: cellName(fz.r, fz.c), activePane: pane, state: 'frozen' }) + el('selection', { pane }) : '')}</sheetViews>`);
    out.add(el('sheetFormatPr', { defaultColWidth: m.defaultColWidth !== 64 ? pxToColWidth(m.defaultColWidth) : undefined, defaultRowHeight: m.defaultRowHeight * 0.75, customHeight: m.defaultRowHeight !== 20 || undefined, outlineLevelRow: lvR || undefined, outlineLevelCol: lvC || undefined }));
    if (cols) out.add(`<cols>${cols}</cols>`);
    out.add('<sheetData>'); out.append(body); out.add('</sheetData>');
    if (m.protection) out.add(this.protection(s, sp));
    if (m.filter) { out.add(this.autoFilter(m.filter, m.filter.ref)); if (this.lossyFilter(m.filter)) sp.filter = m.filter; }
    const merges: Range[] = [];
    for (const g of m.merges) if ((g.r1 !== g.r2 || g.c1 !== g.c2) && !tables.some((t) => intersects(t.ref, g)) && !(m.merges.length < 3000 && merges.some((q) => intersects(q, g)))) merges.push(g);
    if (merges.length) out.add(`<mergeCells count="${merges.length}">${merges.map((g) => `<mergeCell ref="${sqref([g])}"/>`).join('')}</mergeCells>`);
    const cfExt = this.condFormats(s, sp, out);
    this.validations(s, sp, out);
    if (links.length) out.add(`<hyperlinks>${links.join('')}</hyperlinks>`);
    if (pr.gridlines || pr.headings || pr.centerH || pr.centerV) out.add(el('printOptions', { horizontalCentered: pr.centerH || undefined, verticalCentered: pr.centerV || undefined, headings: pr.headings || undefined, gridLines: pr.gridlines || undefined }));
    if (m.print) {
      const g = pr.margins ?? { l: 0.7, r: 0.7, t: 0.75, b: 0.75 };
      out.add(el('pageMargins', { left: g.l, right: g.r, top: g.t, bottom: g.b, header: g.header ?? 0.3, footer: g.footer ?? 0.3 }));
      if (pr.paper || pr.scale || fit || pr.orientation || pr.over || pr.blackWhite || pr.firstPage !== undefined) out.add(el('pageSetup', { paperSize: pr.paper, scale: pr.scale ? Math.max(10, Math.min(400, Math.round(pr.scale))) : undefined, firstPageNumber: pr.firstPage, fitToWidth: fit ? pr.fitWidth ?? 0 : undefined, fitToHeight: fit ? pr.fitHeight ?? 0 : undefined, pageOrder: pr.over ? 'overThenDown' : undefined, orientation: pr.orientation, blackAndWhite: pr.blackWhite || undefined, useFirstPageNumber: pr.firstPage !== undefined || undefined }));
      const hf = (t: string, v?: string) => (v ? `<${t}>${escText(v.slice(0, 255))}</${t}>` : '');
      if (pr.header || pr.footer || pr.first || pr.even) out.add(`<headerFooter${attrs({ differentOddEven: !!pr.even || undefined, differentFirst: !!pr.first || undefined })}>${hf('oddHeader', pr.header)}${hf('oddFooter', pr.footer)}${hf('evenHeader', pr.even?.header)}${hf('evenFooter', pr.even?.footer)}${hf('firstHeader', pr.first?.header)}${hf('firstFooter', pr.first?.footer)}</headerFooter>`);
      const brk = (tag: string, l: number[] | undefined, max: number) => { const br = [...new Set(l ?? [])].filter((b) => b > 0).sort((a, b) => a - b).slice(0, 1026); if (br.length) out.add(`<${tag} count="${br.length}" manualBreakCount="${br.length}">${br.map((b) => `<brk id="${b}" max="${max}" man="1"/>`).join('')}</${tag}>`); };
      brk('rowBreaks', pr.breaks, MAX_COLS - 1); brk('colBreaks', pr.colBreaks, MAX_ROWS - 1);
    }
    if (m.drawings.length) this.drawings(s, sp, path, out);
    if (notes.length) this.comments(s, notes, path, out);
    const back = m.background; if (back) { const im = (back.strength ?? 0.25) >= 0.99 ? this.image(back.src) : {}; if (im.path) out.add(`<picture r:id="${this.pkg.rel(path, 'image', '../' + im.path.slice(3))}"/>`); else sp.background = back; } // Excel shows such pictures at full strength only
    this.tables(s, tables, sp, path, out);
    const sparks = this.sparklines(s);
    if (cfExt || sparks) out.add(`<extLst>${cfExt}${sparks}</extLst>`);
    out.add('</worksheet>');
    if (m.pivots.length) sp.pivots = m.pivots;
    return out.bytes();
  }
  private link(l: NonNullable<CellExtra['link']>, r: number, c: number, path: string, links: string[]): boolean {
    const u = l.url.trim(), tip = l.tip ? ` tooltip="${escAttr(l.tip.slice(0, 255))}"` : '';
    if (!u || links.length >= 65000) return false;
    if (u[0] === '#') { links.push(`<hyperlink ref="${cellName(r, c)}" location="${escAttr(u.slice(1))}"${tip}/>`); return true; }
    const t = uri(u);
    if (t.length > 2079 || !t) return false;
    links.push(`<hyperlink ref="${cellName(r, c)}" r:id="${this.pkg.rel(path, 'hyperlink', t, true)}"${tip}/>`);
    return true;
  }
  private protection(s: Sheet, sp: SheetPayload): string {
    const p = s.meta.protection!, a = p.allow ?? {}, on = (v: boolean | undefined) => (v ? 0 : undefined);
    if (p.hash && !isImportedHash(p.hash)) sp.protection = p;
    return `<sheetProtection${this.password(p, '')}${attrs({ sheet: 1, objects: a.objects ? undefined : 1, scenarios: 1, formatCells: on(a.formatCells), formatColumns: on(a.formatCols), formatRows: on(a.formatRows), insertColumns: on(a.insertCols), insertRows: on(a.insertRows), insertHyperlinks: on(a.insertLinks),
      deleteColumns: on(a.deleteCols), deleteRows: on(a.deleteRows), selectLockedCells: a.selectLocked === false ? 1 : undefined, sort: on(a.sort), autoFilter: on(a.filter), pivotTables: on(a.pivot), selectUnlockedCells: a.selectUnlocked === false ? 1 : undefined })}/>`;
  }

  // ---- filters ---------------------------------------------------------------------------------------------------
  private autoFilter(f: AutoFilter, ref: Range): string {
    const cols = Object.keys(f.cols).map(Number).filter((k) => k <= ref.c2 - ref.c1).sort((a, b) => a - b).map((k) => { const b = this.columnFilter(f.cols[k]); return b ? `<filterColumn colId="${k}">${b}</filterColumn>` : ''; }).join('');
    const sort = this.sortState(f, ref);
    return `<autoFilter ref="${rangeName(ref)}"${cols || sort ? `>${cols}${sort}</autoFilter>` : '/>'}`;
  }
  private sortState(f: AutoFilter, ref: Range): string {
    if (!f.sort?.length || ref.r2 <= ref.r1) return '';
    const g = { ...ref, r1: ref.r1 + 1 };
    const l = f.sort.filter((k) => k.col >= ref.c1 && k.col <= ref.c2).slice(0, 64).map((k) => el('sortCondition', { descending: k.desc || undefined, sortBy: k.by === 'bg' ? 'cellColor' : k.by === 'font' ? 'fontColor' : undefined, ref: rangeName({ ...g, c1: k.col, c2: k.col }), customList: k.list ? escList(k.list) : undefined, dxfId: k.by === 'bg' || k.by === 'font' ? this.styles.colorDxf(k.color ?? null, k.by === 'font') : undefined }));
    return l.length ? `<sortState ref="${rangeName(g)}">${l.join('')}</sortState>` : '';
  }
  private columnFilter(f: ColumnFilter): string {
    if (f.values) return `<filters${f.values.includes('') ? ' blank="1"' : ''}>${f.values.filter(Boolean).map((v) => `<filter val="${escAttr(v)}"/>`).join('')}</filters>`;
    if (f.top) return el('top10', { top: f.top.bottom ? 0 : undefined, percent: f.top.percent || undefined, val: f.top.n });
    if (f.average) return `<dynamicFilter type="${f.average === 'above' ? 'aboveAverage' : 'belowAverage'}"/>`;
    if (f.color) return el('colorFilter', { dxfId: this.styles.colorDxf(f.color.color, f.color.kind === 'font'), cellColor: f.color.kind === 'font' ? 0 : undefined });
    const cs = f.conditions ?? [];
    if (cs.length === 1) {
      const d = ({ today: 'today', thisWeek: 'thisWeek', thisMonth: 'thisMonth', thisYear: 'thisYear' } as Record<string, string>)[cs[0].op];
      if (d) return `<dynamicFilter type="${d}"/>`;
      if (cs[0].op === 'empty') return '<filters blank="1"/>';
      if (cs[0].op === 'isAnyOf' && cs[0].values?.length) return this.columnFilter({ values: cs[0].values });
    }
    const list = cs.flatMap(custom), and = cs.length > 1 ? f.join !== 'or' : true;
    if (!list.length || list.length > 2 || list.includes(null)) return '';
    return `<customFilters${and && list.length > 1 ? ' and="1"' : ''}>${list.map((x) => el('customFilter', { operator: x![0] === 'equal' ? undefined : x![0], val: x![1] })).join('')}</customFilters>`;
  }
  /** Whether the native form of a filter loses part of its definition. */
  private lossyFilter(f: AutoFilter): boolean {
    return Object.values(f.cols).some((c) => {
      const kinds = +!!c.values + +!!c.top + +!!c.average + +!!c.color + +!!c.conditions?.length;
      return kinds > 1 || !!c.conditions?.some((x) => !['eq', 'ne', 'gt', 'gte', 'lt', 'lte', 'contains', 'notContains', 'begins', 'ends', 'empty', 'notEmpty', 'today', 'thisWeek', 'thisMonth', 'thisYear'].includes(x.op) || typeof x.value === 'boolean') || (c.conditions?.length ?? 0) > 2;
    });
  }

  // ---- conditional formatting and validation -----------------------------------------------------------------------
  private condFormats(s: Sheet, sp: SheetPayload, out: Out): string {
    let ext = ''; const groups = new Map<string, string>();
    s.meta.cf.forEach((r, i) => {
      if (!r.ranges[0]) return;
      const g = corner(r.ranges), f = (t: string) => this.fw.text(t, s, g.r1, g.c1), x = this.cfRule(anchorRule(s.wb, r, r.ranges[0], g), i + 1, f, cellName(g.r1, g.c1));
      if (!x) { (sp.cf ??= []).push([i, r]); return; }
      if (x.xml) groups.set(sqref(r.ranges), (groups.get(sqref(r.ranges)) ?? '') + x.xml);
      if (x.ext) ext += `<x14:conditionalFormatting xmlns:xm="${XM}">${x.ext}<xm:sqref>${sqref(r.ranges)}</xm:sqref></x14:conditionalFormatting>`;
    });
    for (const [ref, b] of groups) out.add(`<conditionalFormatting sqref="${ref}">${b}</conditionalFormatting>`);
    return ext ? `<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}"><x14:conditionalFormattings>${ext}</x14:conditionalFormattings></ext>` : '';
  }
  private cfRule(r: CfRule, priority: number, f: (t: string) => string | null, a1: string): { xml?: string; ext?: string } | null {
    const rule = (type: string, a: Parameters<typeof attrs>[0] = {}, body = '') => ({ xml: el('cfRule', { type, dxfId: this.styles.dxf(r.style), priority, stopIfTrue: r.stop || undefined, ...a }, body) });
    const fx = (t: string) => `<formula>${esc(t)}</formula>`;
    const point = (p: CfPoint, tag = 'cfvo', x14 = false): string | null => {
      const v = p.value === undefined ? undefined : typeof p.value === 'number' || Number.isFinite(+p.value) && p.value !== '' ? String(p.value) : f(p.value);
      if (v === null || (v === undefined && p.type !== 'min' && p.type !== 'max' && p.type !== 'auto')) return null;
      const type = p.type === 'auto' ? (x14 ? undefined : 'min') : p.type;
      if (!x14) return el(tag, { type, val: p.type === 'min' || p.type === 'max' || p.type === 'auto' ? undefined : v, gte: p.gte === false ? 0 : undefined });
      return el(tag, { type, gte: p.gte === false ? 0 : undefined }, p.type === 'min' || p.type === 'max' ? '' : `<xm:f>${esc(v ?? '')}</xm:f>`);
    };
    switch (r.type) {
      case 'cell': {
        const a = f(r.f1), two = r.op === 'between' || r.op === 'notBetween', b = two ? f(r.f2 ?? r.f1) : '';
        if (a === null || b === null) return null;
        return rule('cellIs', { operator: ({ gt: 'greaterThan', gte: 'greaterThanOrEqual', lt: 'lessThan', lte: 'lessThanOrEqual', eq: 'equal', ne: 'notEqual', between: 'between', notBetween: 'notBetween' } as const)[r.op] }, fx(a) + (two ? fx(b) : ''));
      }
      case 'text': {
        const q = `"${r.text.replace(/"/g, '""')}"`;
        const [type, op, t] = r.op === 'contains' ? ['containsText', 'containsText', `NOT(ISERROR(SEARCH(${q},${a1})))`] : r.op === 'notContains' ? ['notContainsText', 'notContains', `ISERROR(SEARCH(${q},${a1}))`]
          : r.op === 'begins' ? ['beginsWith', 'beginsWith', `LEFT(${a1},LEN(${q}))=${q}`] : ['endsWith', 'endsWith', `RIGHT(${a1},LEN(${q}))=${q}`];
        return rule(type, { operator: op, text: r.text }, fx(t));
      }
      case 'date': {
        const d = `FLOOR(${a1},1)`, wk = `TODAY()-ROUNDDOWN(${a1},0)`;
        const t: Record<string, string> = {
          yesterday: `${d}=TODAY()-1`, today: `${d}=TODAY()`, tomorrow: `${d}=TODAY()+1`, last7Days: `AND(TODAY()-${d}<=6,${d}<=TODAY())`,
          lastWeek: `AND(${wk}>=(WEEKDAY(TODAY())),${wk}<(WEEKDAY(TODAY())+7))`, thisWeek: `AND(${wk}<=WEEKDAY(TODAY())-1,ROUNDDOWN(${a1},0)-TODAY()<=7-WEEKDAY(TODAY()))`, nextWeek: `AND(ROUNDDOWN(${a1},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(${a1},0)-TODAY()<(15-WEEKDAY(TODAY())))`,
          lastMonth: `AND(MONTH(${a1})=MONTH(EDATE(TODAY(),0-1)),YEAR(${a1})=YEAR(EDATE(TODAY(),0-1)))`, thisMonth: `AND(MONTH(${a1})=MONTH(TODAY()),YEAR(${a1})=YEAR(TODAY()))`, nextMonth: `AND(MONTH(${a1})=MONTH(EDATE(TODAY(),0+1)),YEAR(${a1})=YEAR(EDATE(TODAY(),0+1)))`,
        };
        return rule('timePeriod', { timePeriod: r.period }, fx(t[r.period] ?? t.today));
      }
      case 'blank': return rule('containsBlanks', {}, fx(`LEN(TRIM(${a1}))=0`));
      case 'notBlank': return rule('notContainsBlanks', {}, fx(`LEN(TRIM(${a1}))>0`));
      case 'error': return rule('containsErrors', {}, fx(`ISERROR(${a1})`));
      case 'notError': return rule('notContainsErrors', {}, fx(`NOT(ISERROR(${a1}))`));
      case 'duplicate': return rule('duplicateValues');
      case 'unique': return rule('uniqueValues');
      case 'top': return rule('top10', { percent: r.percent || undefined, bottom: r.bottom || undefined, rank: Math.max(1, Math.min(1000, Math.round(r.n))) });
      case 'average': return rule('aboveAverage', { aboveAverage: r.op === 'below' || r.op === 'belowEq' ? 0 : undefined, equalAverage: r.op === 'aboveEq' || r.op === 'belowEq' ? 1 : undefined, stdDev: r.stdDev });
      case 'formula': { const t = f(r.formula); return t === null ? null : rule('expression', {}, fx(t)); }
      case 'scale': {
        const p = r.points.map((x) => point(x));
        if (p.includes(null) || p.length < 2 || p.length > 3) return null;
        return rule('colorScale', { dxfId: undefined }, `<colorScale>${p.join('')}${r.points.map((x) => this.styles.color('color', x.color ?? '#ffffff')).join('')}</colorScale>`);
      }
      case 'bar': {
        const lo = r.min ?? { type: 'auto' }, hi = r.max ?? { type: 'auto' }, a = point(lo), b = point(hi.type === 'auto' ? { type: 'max' } : hi);
        const x = (p: CfPoint, auto: string) => (p.type === 'auto' ? `<x14:cfvo type="${auto}"/>` : point(p, 'x14:cfvo', true)), c = x(lo, 'autoMin'), d = x(hi, 'autoMax');
        if (!a || !b || !c || !d) return null;
        const id = guid('cf' + r.id + priority), neg = this.styles.color('x14:negativeFillColor', r.negativeColor ?? '#ff0000');
        return {
          ...rule('dataBar', { dxfId: undefined }, `${el('dataBar', { showValue: r.showValue === false ? 0 : undefined }, a + b + this.styles.color('color', r.color))}<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${X14}"><x14:id>${id}</x14:id></ext></extLst>`),
          ext: `<x14:cfRule type="dataBar" id="${id}">${el('x14:dataBar', { minLength: 0, maxLength: 100, gradient: r.gradient === false ? 0 : undefined, showValue: r.showValue === false ? 0 : undefined }, `${c}${d}${neg}<x14:axisColor rgb="FF000000"/>`)}</x14:cfRule>`,
        };
      }
      case 'icons': {
        const known = ICONS.has(r.set) || ICONS_X14.has(r.set), set = known ? r.set : '3TrafficLights1', n = +set[0] || 3, x14 = ICONS_X14.has(set);
        const pts = r.points?.length === n ? r.points : defaultIconPoints(n).map((value): CfPoint => ({ type: 'percent', value }));
        const p = pts.map((q) => point(q, x14 ? 'x14:cfvo' : 'cfvo', x14));
        if (p.includes(null)) return null;
        const a = { iconSet: set, showValue: r.showValue === false ? 0 : undefined, reverse: r.reverse || undefined };
        if (x14) return { ext: `<x14:cfRule${attrs({ type: 'iconSet', priority, stopIfTrue: r.stop || undefined, id: guid('cf' + r.id + priority) })}>${el('x14:iconSet', a, p.join(''))}</x14:cfRule>` };
        return rule('iconSet', { dxfId: undefined }, el('iconSet', a, p.join('')));
      }
    }
  }
  private validations(s: Sheet, sp: SheetPayload, out: Out) {
    const l: string[] = [];
    s.meta.dv.forEach((v0, i) => {
      if (!v0.ranges[0]) return;
      const g = corner(v0.ranges), v = anchorRule(s.wb, v0, v0.ranges[0], g);
      const lit = (t: string | undefined) => (t === undefined || t === '' ? undefined : /^"/.test(t) && v.type === 'list' ? (t.length <= 257 ? t : null) : this.fw.text(t, s, g.r1, g.c1));
      const two = v.op === 'between' || v.op === 'notBetween' || (!v.op && v.type !== 'list' && v.type !== 'custom' && v.type !== 'any'), a = v.type === 'any' ? undefined : lit(v.f1), b = two ? lit(v.f2) : undefined;
      if (a === null || b === null || (v.type !== 'any' && a === undefined)) { (sp.dv ??= []).push([i, v0]); return; }
      l.push(el('dataValidation', {
        type: v.type === 'any' ? undefined : v.type === 'length' ? 'textLength' : v.type, errorStyle: v.errorStyle && v.errorStyle !== 'stop' ? v.errorStyle : undefined,
        operator: v.op && v.op !== 'between' ? ({ gt: 'greaterThan', gte: 'greaterThanOrEqual', lt: 'lessThan', lte: 'lessThanOrEqual', eq: 'equal', ne: 'notEqual', notBetween: 'notBetween' } as const)[v.op] : undefined,
        allowBlank: v.allowBlank || undefined, showDropDown: v.type === 'list' && v.dropdown === false ? 1 : undefined, showInputMessage: v.showPrompt !== false || undefined, showErrorMessage: v.showError !== false || undefined,
      }).slice(0, -2) + (v.errorTitle ? ` errorTitle="${escAttr(v.errorTitle.slice(0, 32))}"` : '') + (v.error ? ` error="${escAttr(v.error.slice(0, 255))}"` : '') + (v.promptTitle ? ` promptTitle="${escAttr(v.promptTitle.slice(0, 32))}"` : '') + (v.prompt ? ` prompt="${escAttr(v.prompt.slice(0, 255))}"` : '')
        + ` sqref="${sqref(v.ranges)}"${a === undefined ? '/>' : `><formula1>${esc(a)}</formula1>${b !== undefined ? `<formula2>${esc(b)}</formula2>` : ''}</dataValidation>`}`);
    });
    if (l.length) out.add(`<dataValidations count="${l.length}">${l.join('')}</dataValidations>`);
  }

  // ---- tables ----------------------------------------------------------------------------------------------------
  private tables(s: Sheet, native: Table[], sp: SheetPayload, path: string, out: Out) {
    let parts = '';
    for (const t of native) {
      const id = ++this.n.table, names = columnNames(t), p = `xl/tables/table${id}.xml`, d1 = t.ref.r1 + +t.header, body = { ...t.ref, r2: t.ref.r2 - +t.totals };
      const fn = { none: undefined, average: 'average', count: 'count', countNums: 'countNums', max: 'max', min: 'min', sum: 'sum', stdDev: 'stdDev', var: 'var', custom: 'custom' } as const;
      const cols = t.columns.map((c, i) => {
        const calc = c.formula ? this.fw.text(c.formula, s, d1, t.ref.c1 + i) : null;
        let tot = c.total ? fn[c.total] : undefined, tf = '';
        if (tot === 'custom') { const x = t.totals ? s.cell(t.ref.r2, t.ref.c1 + i)?.f : undefined, q = x && this.fw.print(x, s, t.ref.r2, t.ref.c1 + i); if (q?.ok) tf = `<totalsRowFormula>${esc(q.text)}</totalsRowFormula>`; else tot = undefined; }
        const a = ` id="${i + 1}" name="${escAttr(names[i])}"${tot ? ` totalsRowFunction="${tot}"` : ''}${!tot && c.totalLabel ? ` totalsRowLabel="${escAttr(c.totalLabel)}"` : ''}`;
        return calc || tf ? `<tableColumn${a}>${calc ? `<calculatedColumnFormula>${esc(calc)}</calculatedColumnFormula>` : ''}${tf}</tableColumn>` : `<tableColumn${a}/>`;
      }).join('');
      this.pkg.add(p, `${XML_HEAD}<table xmlns="${MAIN}"${attrs({ id, name: t.name, displayName: t.name, ref: rangeName(t.ref), headerRowCount: t.header ? undefined : 0, totalsRowCount: t.totals ? 1 : undefined, totalsRowShown: t.totals ? undefined : 0 })}>`
        + (t.header && t.filter ? this.autoFilter({ ...t.filter, sort: undefined }, body) + (t.filter.sort ? this.sortState(t.filter, body) : '') : '') + `<tableColumns count="${t.columns.length}">${cols}</tableColumns>`
        + el('tableStyleInfo', { name: t.style || undefined, showFirstColumn: !!t.firstCol, showLastColumn: !!t.lastCol, showRowStripes: t.banded !== false, showColumnStripes: !!t.bandedCols }) + '</table>', CT + 'table+xml');
      parts += `<tablePart r:id="${this.pkg.rel(path, 'table', `../tables/table${id}.xml`)}"/>`;
    }
    if (parts) out.add(`<tableParts count="${native.length}">${parts}</tableParts>`);
    const sliced = new Set(s.wb.sheets.flatMap((q) => q.meta.drawings.map((d) => (d.kind === 'slicer' ? d.slicer.table : undefined))));
    for (const t of s.meta.tables) {
      const ok = native.includes(t), lossy = !!t.filter && this.lossyFilter(t.filter);
      if (ok && !t.views && !lossy && !sliced.has(t.id) && t.columns.every((c) => !c.type && !c.options && !c.description)) continue;
      (sp.tables ??= []).push({ id: t.id, name: t.name, columns: t.columns.map(({ id, name, type, options, description }) => ({ id, name, type, options, description })), views: t.views, filter: lossy ? t.filter : undefined, native: ok, table: ok ? undefined : t });
    }
  }

  // ---- comments ----------------------------------------------------------------------------------------------------
  private person(name: string): string { let g = this.persons.get(name); if (!g) this.persons.set(name, (g = guid('person ' + name))); return g; }
  private comments(s: Sheet, list: [number, number, string | undefined, CommentThread | undefined][], path: string, out: Out) {
    const k = ++this.n.comments, authors = new Pool(), shapes: string[] = []; let body = '', threaded = '';
    const blocks = Math.floor(list.length / 1024) + 1, first = this.n.vmlBlock; this.n.vmlBlock += blocks;
    list.forEach(([r, c, note, thread], i) => {
      const ref = cellName(r, c); let text = note ?? '', author = '', uidAttr = '';
      if (thread) {
        const ids = thread.entries.map((e, j) => guid(e.id || `${s.name}!${ref}#${j}`)), root = ids[0];
        author = 'tc=' + root; uidAttr = ` xr:uid="${root}"`;
        text = '[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\n' + thread.entries.map((e, j) => `${j ? 'Reply' : 'Comment'}:\n    ${e.text}`).join('\n');
        thread.entries.forEach((e, j) => {
          const d = new Date(e.at), at = Number.isFinite(d.getTime()) ? d.toISOString().slice(0, -1) : '2000-01-01T00:00:00.000';
          threaded += `<threadedComment ref="${ref}" dT="${at}" personId="${this.person(e.author)}" id="${ids[j]}"${j ? ` parentId="${root}"` : thread.resolved ? ' done="1"' : ''}><text>${escText(e.text)}</text></threadedComment>`;
        });
      }
      body += `<comment ref="${ref}" authorId="${authors.add(author)}" shapeId="0"${uidAttr}><text><r><rPr><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/></rPr><t xml:space="preserve">${escText(text.slice(0, MAX_TEXT))}</t></r></text></comment>`;
      const c0 = Math.min(c + 1, MAX_COLS - 3), r0 = Math.max(0, Math.min(r - 1, MAX_ROWS - 12)), h = Math.min(10, 3 + Math.ceil(text.length / 25) + (text.match(/\n/g)?.length ?? 0));
      shapes.push(`<v:shape id="_x0000_s${first * 1024 + 1 + i}" type="#_x0000_t202" style="position:absolute;margin-left:60pt;margin-top:1.5pt;width:108pt;height:60pt;z-index:${i + 1};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${c0}, 15, ${r0}, 10, ${c0 + 2}, 31, ${r0 + h}, 1</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${r}</x:Row><x:Column>${c}</x:Column></x:ClientData></v:shape>`);
    });
    const { pkg } = this;
    pkg.ext('vml', 'application/vnd.openxmlformats-officedocument.vmlDrawing');
    out.add(`<legacyDrawing r:id="${pkg.rel(path, 'vmlDrawing', `../drawings/vmlDrawing${k}.vml`)}"/>`);
    pkg.add(`xl/drawings/vmlDrawing${k}.vml`, `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${Array.from({ length: blocks }, (_, i) => first + i).join(',')}"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${shapes.join('')}</xml>`);
    pkg.rel(path, 'comments', `../comments${k}.xml`);
    const xr = threaded ? ` xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr" xmlns:xr="${MS}/spreadsheetml/2014/revision"` : '';
    pkg.add(`xl/comments${k}.xml`, `${XML_HEAD}<comments xmlns="${MAIN}"${xr}><authors>${authors.list.map((a) => `<author>${escText(a)}</author>`).join('')}</authors><commentList>${body}</commentList></comments>`, CT + 'comments+xml');
    if (threaded) {
      const t = ++this.threads;
      pkg.rel(path, `${MS}/2017/10/relationships/threadedComment`, `../threadedComments/threadedComment${t}.xml`);
      pkg.add(`xl/threadedComments/threadedComment${t}.xml`, `${XML_HEAD}<ThreadedComments xmlns="${MS}/spreadsheetml/2018/threadedcomments" xmlns:x="${MAIN}">${threaded}</ThreadedComments>`, 'application/vnd.ms-excel.threadedcomments+xml');
    }
  }

  // ---- drawings ------------------------------------------------------------------------------------------------------
  private image(src: string): { path?: string; url?: string; svg?: boolean } {
    const m = /^data:([^;,]*)([^,]*),/.exec(src);
    if (!m) return /^(?:https?|file):/i.test(src) ? { url: src } : {};
    const known = this.media.get(src);
    if (known) return { path: known, svg: known.endsWith('.svg') };
    const ext = ({ 'image/png': 'png', 'image/jpeg': 'jpeg', 'image/jpg': 'jpeg', 'image/gif': 'gif', 'image/bmp': 'bmp', 'image/svg+xml': 'svg', 'image/webp': 'webp', 'image/tiff': 'tiff', 'image/x-emf': 'emf', 'image/x-wmf': 'wmf' } as Record<string, string>)[m[1].toLowerCase()];
    if (!ext) return {};
    let bytes: Uint8Array;
    try { const d = src.slice(m[0].length); bytes = /;base64/i.test(m[2]) ? fromBase64(decodeURIComponent(d)) : strToU8(decodeURIComponent(d)); } catch { return {}; }
    this.pkg.ext(ext, ext === 'svg' ? 'image/svg+xml' : ext === 'emf' ? 'image/x-emf' : ext === 'wmf' ? 'image/x-wmf' : 'image/' + ext);
    const path = `xl/media/image${this.media.size + 1}.${ext}`;
    this.media.set(src, path);
    this.pkg.add(path, bytes);
    return { path, svg: ext === 'svg' };
  }
  private drawings(s: Sheet, sp: SheetPayload, path: string, out: Out) {
    const k = ++this.n.drawing, own = `xl/drawings/drawing${k}.xml`, { pkg } = this, X = s.colGeom, Y = s.rowGeom; let body = '', id = 1;
    const list = s.meta.drawings.slice().sort((a, b) => (a.z ?? 0) - (b.z ?? 0));
    const emu = (px: number) => Math.round(px * EMU);
    for (const [i, d] of list.entries()) {
      const a = d.anchor, x0 = X.offset(a.c) + a.dx, y0 = Y.offset(a.r) + a.dy, x1 = x0 + Math.max(1, a.w), y1 = y0 + Math.max(1, a.h);
      const at = (g: typeof X, p: number, max: number) => { const n = Math.max(0, Math.min(max - 1, g.indexAt(p))); return [n, emu(Math.max(0, p - g.offset(n)))]; };
      const rot = d.kind === 'image' || d.kind === 'shape' ? (((d.rot ?? 0) % 360) + 360) % 360 : 0, side = rot && Math.round(rot / 90 - 1e-9) % 2 ? (x1 - x0 - (y1 - y0)) / 2 : 0; // an object lying on its side is anchored that way
      const from = side ? [...at(X, x0 + side, MAX_COLS), ...at(Y, Math.max(0, y0 - side), MAX_ROWS)] : a.dx < X.size(a.c) && a.dy < Y.size(a.r) ? [a.c, emu(a.dx), a.r, emu(a.dy)] : [...at(X, x0, MAX_COLS), ...at(Y, y0, MAX_ROWS)], to = [...at(X, x1 - side, MAX_COLS), ...at(Y, y1 + side, MAX_ROWS)];
      const pt = (t: string, p: number[]) => `<xdr:${t}><xdr:col>${p[0]}</xdr:col><xdr:colOff>${p[1]}</xdr:colOff><xdr:row>${p[2]}</xdr:row><xdr:rowOff>${p[3]}</xdr:rowOff></xdr:${t}>`;
      const name = (dflt: string) => `<xdr:cNvPr id="${++id}" name="${esc(d.name || `${dflt} ${id - 1}`)}"${d.alt ? ` descr="${esc(d.alt)}"` : ''}${d.link ? `><a:hlinkClick xmlns:r="${REL}" r:id="${pkg.rel(own, 'hyperlink', d.link[0] === '#' ? d.link : uri(d.link), d.link[0] !== '#')}"/></xdr:cNvPr>` : '/>'}`;
      const xfrm = `<a:xfrm${attrs({ rot: rot ? Math.round(rot * 60000) : undefined, flipH: d.flipH || undefined, flipV: d.flipV || undefined })}><a:off x="${emu(x0)}" y="${emu(y0)}"/><a:ext cx="${emu(x1 - x0)}" cy="${emu(y1 - y0)}"/></a:xfrm>`;
      let lost = false;
      const obj = d.kind === 'chart' ? this.chart(d, s, own, name) : d.kind === 'image' ? this.picture(d, own, name, xfrm, () => { lost = true; (sp.drawings ??= []).push([i, d]); }) : this.shape(d.kind === 'slicer' ? slicerBox(s.wb, d) : d, name, xfrm);
      if (d.kind !== 'image') (sp.drawings ??= []).push([i, d]); else if (d.z !== undefined && !lost) (sp.drawings ??= []).push([i, { ...d, src: '' }]);
      body += `<xdr:twoCellAnchor editAs="oneCell">${pt('from', from)}${pt('to', to)}${obj}<xdr:clientData/></xdr:twoCellAnchor>`;
    }
    out.add(`<drawing r:id="${pkg.rel(path, 'drawing', `../drawings/drawing${k}.xml`)}"/>`);
    pkg.add(own, `${XML_HEAD}<xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}">${body}</xdr:wsDr>`, 'application/vnd.openxmlformats-officedocument.drawing+xml');
  }
  private chart(d: Extract<Drawing, { kind: 'chart' }>, s: Sheet, own: string, name: (x: string) => string): string {
    const n = ++this.n.chart, p = `xl/charts/chart${n}.xml`;
    this.pkg.add(p, chartXml(d.chart, this.wb, s, this.fw), 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml');
    return `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>${name('Chart')}<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${REL}" r:id="${this.pkg.rel(own, 'chart', `../charts/chart${n}.xml`)}"/></a:graphicData></a:graphic></xdr:graphicFrame>`;
  }
  private picture(d: Extract<Drawing, { kind: 'image' }>, own: string, name: (x: string) => string, xfrm: string, keep: () => void): string {
    const m = this.image(d.src), up = (p: string) => '../' + p.slice(3); let blip: string;
    const blank = () => this.image('data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==').path!;
    if (m.path && !m.svg) blip = `<a:blip xmlns:r="${REL}" r:embed="${this.pkg.rel(own, 'image', up(m.path))}"/>`;
    else if (m.path) blip = `<a:blip xmlns:r="${REL}" r:embed="${this.pkg.rel(own, 'image', up(blank()))}"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="${MS}/drawing/2016/SVG/main" r:embed="${this.pkg.rel(own, 'image', up(m.path))}"/></a:ext></a:extLst></a:blip>`;
    else if (m.url) blip = `<a:blip xmlns:r="${REL}" r:link="${this.pkg.rel(own, 'image', uri(m.url), true)}"/>`;
    else { keep(); blip = `<a:blip xmlns:r="${REL}" r:embed="${this.pkg.rel(own, 'image', up(blank()))}"/>`; }
    return `<xdr:pic><xdr:nvPicPr>${name('Picture')}<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill>${blip}${d.crop ? `<a:srcRect${attrs({ l: Math.round(d.crop[0] * 1e5) || undefined, t: Math.round(d.crop[1] * 1e5) || undefined, r: Math.round(d.crop[2] * 1e5) || undefined, b: Math.round(d.crop[3] * 1e5) || undefined })}/>` : ''}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`;
  }
  private shape(d: Extract<Drawing, { kind: 'shape' }>, name: (x: string) => string, xfrm: string): string {
    const th = this.wb.meta.theme ?? DEFAULT_THEME, solid = (c: string | undefined) => { const h = c && hexColor(resolveColor(c, th)); return h ? `<a:solidFill><a:srgbClr val="${h.slice(1).toUpperCase()}"/></a:solidFill>` : ''; };
    const line = d.shape === 'line' || d.shape === 'arrow', text = d.shape === 'text', st = d.style ?? {};
    const stroke = solid(d.stroke) || (text ? '' : solid(line ? '#4472c4' : '#2f528f'));
    const ln = stroke ? `<a:ln w="${Math.round((d.strokeWidth ?? 1) * 12700)}">${stroke}${d.shape === 'arrow' ? '<a:tailEnd type="triangle"/>' : ''}</a:ln>` : '<a:ln><a:noFill/></a:ln>';
    if (line) return `<xdr:cxnSp macro=""><xdr:nvCxnSpPr>${name('Connector')}<xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr>${xfrm}<a:prstGeom prst="${d.shape === 'line' ? 'line' : 'straightConnector1'}"><a:avLst/></a:prstGeom>${ln}</xdr:spPr></xdr:cxnSp>`;
    const rpr = `lang="en-US" sz="${Math.round((st.size ?? 11) * 100)}"${st.bold ? ' b="1"' : ''}${st.italic ? ' i="1"' : ''}${st.underline ? ' u="sng"' : ''}`, color = solid(st.color ?? (text || d.fill === undefined ? '#000000' : undefined)) || solid('#000000');
    const body = d.text ? d.text.split('\n').map((t) => `<a:p><a:pPr algn="${st.align === 'center' ? 'ctr' : st.align === 'right' ? 'r' : st.align || text ? 'l' : 'ctr'}"/>${t ? `<a:r><a:rPr ${rpr}>${color}<a:latin typeface="${esc(st.font ?? '+mn-lt')}"/></a:rPr><a:t>${esc(t)}</a:t></a:r>` : ''}</a:p>`).join('') : '<a:p><a:endParaRPr lang="en-US"/></a:p>';
    return `<xdr:sp macro="" textlink=""><xdr:nvSpPr>${name(text ? 'TextBox' : 'Shape')}<xdr:cNvSpPr${text ? ' txBox="1"' : ''}/></xdr:nvSpPr><xdr:spPr>${xfrm}<a:prstGeom prst="${text ? 'rect' : d.shape}"><a:avLst/></a:prstGeom>${solid(d.fill) || '<a:noFill/>'}${ln}</xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" wrap="square" rtlCol="0" anchor="${st.valign === 'top' || (text && !st.valign) ? 't' : st.valign === 'bottom' ? 'b' : 'ctr'}"/><a:lstStyle/>${body}</xdr:txBody></xdr:sp>`;
  }
  private sparklines(s: Sheet): string {
    const g = s.meta.sparklines.map((k) => {
      const f = this.fw.text(k.data, s, 0, 0);
      if (!f) return '';
      const c = (t: string, v: string | undefined) => this.styles.color('x14:' + t, v), base = k.color ?? '#376092', neg = k.negativeColor ?? '#d00000';
      return `<x14:sparklineGroup${attrs({ type: k.type === 'winLoss' ? 'stacked' : k.type === 'column' ? 'column' : undefined, displayEmptyCellsAs: 'gap', markers: k.markers || undefined, high: k.high || undefined, low: k.low || undefined, first: k.first || undefined, last: k.last || undefined, negative: k.negative || undefined })}>`
        + c('colorSeries', base) + c('colorNegative', neg) + c('colorAxis', '#000000') + c('colorMarkers', base) + c('colorFirst', neg) + c('colorLast', neg) + c('colorHigh', neg) + c('colorLow', neg)
        + `<x14:sparklines><x14:sparkline><xm:f>${esc(/!/.test(f) ? f : quoteSheet(s.name) + '!' + f)}</xm:f><xm:sqref>${cellName(k.r, k.c)}</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>`;
    }).join('');
    return g ? `<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="${XM}">${g}</x14:sparklineGroups></ext>` : '';
  }
}
/** The model has no typed slot for the active sheet yet; honoured when present. */
export const activeId = (wb: Workbook): number | undefined => (wb.meta as { active?: number }).active;
const escList = (l: string[]) => l.map((x) => x.replace(/,/g, ' ')).join(',').slice(0, 255);
function custom(c: FilterCondition): ([string, string] | null)[] {
  const raw = c.value === null || c.value === undefined ? '' : String(c.value);
  switch (c.op) {
    case 'eq': return [raw === '' ? ['equal', ' '] : ['equal', raw]];
    case 'ne': return [raw === '' ? ['notEqual', ' '] : ['notEqual', raw]];
    case 'empty': return [['equal', ' ']];
    case 'notEmpty': return [['notEqual', ' ']];
    case 'gt': case 'after': return [['greaterThan', raw]];
    case 'gte': return [['greaterThanOrEqual', raw]];
    case 'lt': case 'before': return [['lessThan', raw]];
    case 'lte': return [['lessThanOrEqual', raw]];
    case 'between': return [['greaterThanOrEqual', raw], ['lessThanOrEqual', String(c.value2 ?? '')]];
    case 'contains': return [['equal', `*${raw}*`]];
    case 'notContains': return [['notEqual', `*${raw}*`]];
    case 'begins': return [['equal', `${raw}*`]];
    case 'ends': return [['equal', `*${raw}`]];
    default: return [null];
  }
}

/** Accumulates text and encodes it in slices, so parts may exceed the maximum string length. */
class Out {
  private buf: string[] = []; private len = 0; private done: Uint8Array[] = [];
  add(s: string) { this.buf.push(s); this.len += s.length; if (this.len > 4e6) this.flush(); }
  append(o: Out) { this.flush(); o.flush(); this.done.push(...o.done); }
  private flush() { if (this.buf.length) { this.done.push(encoder.encode(this.buf.join(''))); this.buf = []; this.len = 0; } }
  bytes(): Uint8Array {
    this.flush();
    if (this.done.length === 1) return this.done[0];
    let n = 0;
    for (const d of this.done) n += d.length;
    const out = new Uint8Array(n);
    n = 0;
    for (const d of this.done) { out.set(d, n); n += d.length; }
    return out;
  }
}
/** Other programs show a slicer as a box that lists what it lets through. */
const slicerBox = (wb: Workbook, d: Extract<Drawing, { kind: 'slicer' }>): Extract<Drawing, { kind: 'shape' }> => {
  const st = slicerState(wb, d.slicer), on = st?.items.filter((x) => x.on).map((x) => x.label || '(blank)') ?? [];
  return { id: d.id, anchor: d.anchor, name: d.name, z: d.z, alt: d.alt, kind: 'shape', shape: 'rect', fill: '#ffffff', stroke: '#b9c0c6', text: `${d.slicer.title || st?.name || d.slicer.field}\n${st?.filtered ? on.slice(0, 50).join('\n') : 'All'}` };
};
const encoder = new TextEncoder();
const encodeChunks = (l: string[]) => { const o = new Out(); for (const s of l) o.add(s); return o.bytes(); };

/** Serialise a workbook to an .xlsx file. */
export function writeXlsx(wb: Workbook): Uint8Array { return new Writer(wb).run(); }
