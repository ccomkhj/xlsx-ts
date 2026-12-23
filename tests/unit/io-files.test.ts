import { readFileSync } from 'node:fs';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { displayText } from '../../src/core/display.js';
import { filePasswordHash, legacyPasswordHash, verifyFilePassword } from '../../src/core/io/password.js';
import { readXlsx } from '../../src/core/io/xlsxRead.js';
import { writeXlsx } from '../../src/core/io/xlsxWrite.js';
import { Workbook } from '../../src/core/workbook.js';
import { meta as setMeta, put, R, richBook } from '../fixtures/rich.js';
import { book, formula, get } from './helpers.js';
import { edit } from './io-roundtrip.helpers.js';

const load = (n: string) => readXlsx(readFileSync(new URL(`../fixtures/${n}.xlsx`, import.meta.url)));
const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
/** Minimal hand-written package. */
function mini(sheet: string, more: Record<string, string> = {}, wbExtra = '') {
  const p: Record<string, string> = {
    '_rels/.rels': '<Relationships><Relationship Id="r1" Type="http://x/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    'xl/workbook.xml': `<workbook ${NS} xmlns:r="r"><sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets>${wbExtra}</workbook>`,
    'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="r1" Type="http://x/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
    'xl/worksheets/sheet1.xml': `<worksheet ${NS}>${sheet}</worksheet>`, ...more,
  };
  return zipSync(Object.fromEntries(Object.entries(p).map(([k, v]) => [k, strToU8(v)])));
}

describe('files from other writers', () => {
  it('XlsxWriter', () => {
    const wb = load('xlsxwriter'), [m, d, c, t, cs] = wb.sheets;
    expect(wb.sheets.map((s) => s.name)).toEqual(['Main', 'Data', 'Charts', 'Tables', 'CS']);
    expect([get(wb, 'A5'), get(wb, 'D5'), get(wb, 'E3'), get(wb, 'F1'), get(wb, 'F2'), get(wb, 'F3')]).toEqual([6, 5, 6, 2, 3, 15]);
    expect([formula(wb, 'D1'), formula(wb, 'F1'), formula(wb, 'F3')]).toEqual(['=SEQUENCE(5)', '=LET(a,1,a+1)', '=SUM(D1#)']);
    expect(m.cell(0, 4)!.f!.cse).toEqual({ rows: 3, cols: 1 });
    expect(displayText(m, 1, 0)).toBe('2024-02-29');
    expect(m.cell(2, 0)!.x!.rich!.map((r) => r.text)).toEqual(['plain ', 'bold', ' ital']);
    expect(m.cell(7, 0)!.x!.link).toEqual({ url: 'https://example.com/x?y=1#z', tip: 'tip' });
    expect(m.cell(0, 1)!.x!.note).toBe('Hello');
    expect(m.cell(9, 1)!.x!.checkbox).toBe(true);
    expect(m.cell(11, 1)!.x!.files).toMatchObject([{ type: 'image/png' }]);
    expect(m.meta).toMatchObject({ freeze: { r: 1, c: 2 }, zoom: 1.5, tabColor: '#00ff00', merges: [R('A14:C15')], protection: { hash: legacyPasswordHash('pw'), allow: { sort: true } }, print: { orientation: 'landscape', paper: 9, titleRows: [0, 0], breaks: [10] } });
    expect(m.meta.dv.map((v) => [v.type, v.f1])).toEqual([['list', '"a,b,c"'], ['whole', '1'], ['list', 'Data!$A$1:$A$5']]);
    expect(d.meta.cf.map((r) => r.type)).toEqual(['scale', 'bar', 'bar', 'icons', 'text', 'cell', 'formula', 'top']);
    expect(d.meta.sparklines).toHaveLength(2);
    expect(get(wb, 'H1', d)).toBe(15);
    expect(c.meta.drawings.map((x) => x.kind === 'chart' && x.chart.type)).toEqual(['column', 'columnStacked', 'column100', 'bar', 'line', 'areaStacked', 'pie', 'doughnut', 'scatter', 'scatterLine', 'radarFilled', 'combo']);
    expect(cs.meta.drawings).toHaveLength(1);
    expect(t.meta.tables[0]).toMatchObject({ name: 'Sales', totals: true, style: 'TableStyleLight11' });
    expect(formula(wb, 'D2', t)).toBe('=[@Qty]*[@Price]');
    expect([21, 22, 23].map((r) => !!t.rowInfo.get(r)?.filtered)).toEqual([true, false, true]);
  });
  it('openpyxl: formulas without cached values are calculated', () => {
    const wb = load('openpyxl');
    expect(['A4', 'A5', 'A6', 'A7'].map((a) => get(wb, a))).toEqual([2, 4, 'hi!', 'y']);
    expect(wb.styles.get(wb.sheets[0].cell(0, 0)!.s)).toMatchObject({ font: 'Arial', size: 14, bold: true, color: '#112233', bg: '#aabbcc', align: 'center', valign: 'middle', rotate: -45, wrap: true });
    expect(wb.sheets[1].meta.hidden).toBe(true);
  });
  it('1904 dates are shifted, plain numbers and times are not', () => {
    const wb = load('date1904');
    expect([displayText(wb.sheets[0], 0, 0).slice(0, 10), get(wb, 'A2'), get(wb, 'A3')]).toEqual(['2020-01-01', 5, 0.25]);
  });
});

describe('reading details', () => {
  it('shares one compiled formula per shared group', () => {
    const wb = readXlsx(mini('<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>2</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>4</v></c></row><row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/></c></row></sheetData>'));
    expect(['B1', 'B2', 'B3'].map((a) => [formula(wb, a), get(wb, a)])).toEqual([['=A1*2', 2], ['=A2*2', 4], ['=A3*2', 6]]);
    expect(wb.sheets[0].cell(0, 1)!.f).toBe(wb.sheets[0].cell(2, 1)!.f);
  });
  it('tolerates cells and rows without references, inline strings and ISO dates', () => {
    const wb = readXlsx(mini('<sheetData><row><c><v>1</v></c><c t="inlineStr"><is><t>in</t></is></c><c t="str"><v>s</v></c></row><row><c t="d"><v>2020-01-01</v></c><c t="b"><v>1</v></c><c t="e"><v>#REF!</v></c></row></sheetData>'));
    expect(['A1', 'B1', 'C1', 'A2', 'B2', 'C2'].map((a) => get(wb, a))).toEqual([1, 'in', 's', 43831, true, '#REF!']);
  });
  it('does not confuse fill copies: absolute parts, names and distances stay apart', () => {
    const cell = (r: number, f: string) => `<row r="${r}"><c r="B${r}"><f>${f}</f></c></row>`;
    const wb = readXlsx(mini(`<sheetData><row r="1"><c r="A1"><v>1</v></c></row>${cell(2, 'A1+$A$1')}${cell(3, 'A2+$A$1')}${cell(4, 'A2+$A$1')}${cell(5, 'XFE1')}${cell(6, 'XFE2')}</sheetData>`));
    expect([2, 3, 4, 5, 6].map((r) => formula(wb, 'B' + r))).toEqual(['=A1+$A$1', '=A2+$A$1', '=A2+$A$1', '=XFE1', '=XFE2']);
  });
  it('keeps cached results of formulas it cannot calculate', () => {
    const wb = readXlsx(mini('<sheetData><row r="1"><c r="A1"><f>NOSUCHFN(1)</f><v>42</v></c><c r="B1"><f>A1+1</f><v>43</v></c><c r="C1"><f>)(bad</f><v>7</v></c></row></sheetData>', {}, '<calcPr fullCalcOnLoad="1"/>'));
    expect([get(wb, 'A1'), get(wb, 'B1'), get(wb, 'C1')]).toEqual([42, 43, 7]);
  });
  it('keeps references to other workbooks with their cached values', () => {
    const a = readXlsx(mini('<sheetData><row r="1"><c r="A1"><f>[1]Rates!$B$2*2</f><v>8</v></c></row></sheetData>', { 'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="r1" Type="http://x/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="r2" Type="http://x/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>', 'xl/externalLinks/externalLink1.xml': '<externalLink xmlns:r="r"><externalBook r:id="r1"/></externalLink>', 'xl/externalLinks/_rels/externalLink1.xml.rels': '<Relationships><Relationship Id="r1" Type="http://x/externalLinkPath" Target="file:///C:/dir/My%20Book.xlsx" TargetMode="External"/></Relationships>' }, '<externalReferences><externalReference r:id="r2"/></externalReferences><calcPr fullCalcOnLoad="1"/>'));
    const b = readXlsx(writeXlsx(a));
    for (const w of [a, b]) expect([get(w, 'A1'), formula(w, 'A1')]).toEqual([8, "='[My Book.xlsx]Rates'!$B$2*2"]);
  });
  it('skips broken parts and hostile names', () => {
    const wb = readXlsx(mini('<sheetData><row r="1"><c r="A1" t="s"><v>99</v></c><c r="B1"><v>5</v></c><c r="ZZZZ1"><v>1</v></c></row><row r="99999999"><c r="A99999999"><v>1</v></c></row></sheetData><mergeCells><mergeCell ref="nope"/><mergeCell ref="A1:B2"/></mergeCells>', { 'xl/styles.xml': '<styleSheet><fonts><font', '__proto__': 'x', 'xl/sharedStrings.xml': '&&&<', 'xl/theme/theme1.xml': '' }, '<definedNames><definedName name="__proto__">1</definedName><definedName name="ok">S!$B$1</definedName></definedNames>'));
    expect(get(wb, 'B1')).toBe(5);
    expect(wb.sheets[0].meta.merges).toEqual([R('A1:B2')]);
    expect(({} as any).x).toBeUndefined();
  });
  it('every truncation of a file either opens or fails with a clear message', () => {
    const f = writeXlsx(richBook());
    for (let n = 0; n < f.length; n += Math.ceil(f.length / 60)) { try { readXlsx(f.slice(0, n)); } catch (e) { expect((e as Error).message).toMatch(/not an|damaged|empty|not support/); } }
  });
  it('survives any single damaged part', () => {
    const f = writeXlsx(richBook()); let names: string[] = [];
    edit(f, (p) => { names = Object.keys(p); });
    for (const n of names) if (!/^(\[Content|_rels|xl\/workbook\.xml|xl\/_rels)/.test(n)) for (const bad of ['<a><b c="', '<x/>']) expect(readXlsx(edit(f, (p) => { p[n] = bad; })).sheets).toHaveLength(7);
  });
  it('explains files it cannot open', () => {
    const ole = new Uint8Array(600); ole.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    expect(() => readXlsx(ole)).toThrow(/\.xls/);
    const enc = ole.slice(); [...'EncryptedPackage'].forEach((c, i) => { enc[100 + 2 * i] = c.charCodeAt(0); });
    expect(() => readXlsx(enc)).toThrow(/password/);
    expect(() => readXlsx(strToU8('a,b,c'))).toThrow(/not an \.xlsx/);
    expect(() => readXlsx(new Uint8Array())).toThrow(/empty/);
    expect(() => readXlsx(zipSync({ 'a.txt': strToU8('x') }))).toThrow(/not an Excel workbook/);
  });
  it('refuses zip bombs by declared size', () => {
    const f = mini('<sheetData/>'), v = new DataView(f.buffer, f.byteOffset, f.length);
    for (let i = 0; i < f.length - 4; i++) if (v.getUint32(i, true) === 0x02014b50) { v.setUint16(i + 10, 0, true); v.setUint32(i + 24, 0x7fffffff, true); break; }
    expect(() => readXlsx(f)).toThrow(/too large/);
  });
});

describe('writing details', () => {
  it('formulas survive with prefixes in the file', () => {
    let xml = '';
    edit(writeXlsx(book({ A1: '=XLOOKUP(1,B1:B3,C1:C3)', A2: '=LET(x,1,x)', A3: '=SUM(1,2)' })), (p) => { xml = p['xl/worksheets/sheet1.xml']; });
    expect(xml).toContain('_xlfn.XLOOKUP(1,B1:B3,C1:C3)'); expect(xml).toContain('_xlfn.LET(_xlpm.x,1,_xlpm.x)'); expect(xml).toContain('<f>SUM(1,2)</f>');
  });
  it('keeps text longer than a cell may hold', () => {
    const wb = new Workbook(), long = 'x'.repeat(40000); put(wb, wb.sheets[0], 'A1', long);
    const f = writeXlsx(wb); let xml = ''; edit(f, (p) => { xml = p['xl/sharedStrings.xml']; });
    expect(/<t>(x+)<\/t>/.exec(xml)![1].length).toBe(32767);
    expect(get(readXlsx(f), 'A1')).toBe(long);
  });
  it('keeps errors the format does not know', () => {
    const wb = book({ A1: '=SEQUENCE(3)', A2: 5 });
    expect(get(wb, 'A1')).toBe('#SPILL!'); expect(get(readXlsx(writeXlsx(wb)), 'A1')).toBe('#SPILL!');
  });
  it('attachments follow rows moved by another program and are dropped when their cell is gone', () => {
    const wb = new Workbook(), s = wb.sheets[0], files = [{ id: 'a', name: 'pic.png', type: 'image/png', size: 1, url: 'https://e.com/p.png' }];
    put(wb, s, 'A3', null, undefined, { files }); put(wb, s, 'A1', 'head');
    const move = (to: string) => readXlsx(edit(writeXlsx(wb), (p) => { p['docProps/app.xml'] = '<Properties><Application>Microsoft Excel</Application></Properties>'; p['xl/worksheets/sheet1.xml'] = p['xl/worksheets/sheet1.xml'].replace('<row r="3">', '<row r="7">').replace('"A3"', to); }));
    expect(move('"A7"').sheets[0].cell(6, 0)).toMatchObject({ v: null, x: { files } });
    expect(move('"D7"').sheets[0].cell(6, 3)).toMatchObject({ v: 'pic.png' });
  });
  it('keeps passwords from files and checks them', async () => {
    const salt = 'AAECAwQFBgcICQoLDA0ODw==', hash = '8qGENqxD0KbzKk6wRIm5YGlbO/cPd43Z/WZggOPGfad0KZdgJDjviAv9PK3VmSTLhKVuMiVgnelsI1DtE+s1SA==';
    expect(await filePasswordHash('Pässw0rd', salt, 'SHA-512', 1000)).toBe(`SHA-512:1000:${hash}`);
    const p = { hash: `SHA-512:1000:${hash}`, salt, allow: { selectLocked: true, selectUnlocked: true } };
    expect([await verifyFilePassword('Pässw0rd', p), await verifyFilePassword('nope', p)]).toEqual([true, false]);
    const wb = new Workbook(); setMeta(wb, wb.sheets[0], 'protection', p);
    expect(readXlsx(writeXlsx(wb)).sheets[0].meta.protection).toEqual(p);
  });
  it('writes only legal link targets', () => {
    const wb = new Workbook(), urls = ['www.a.com', 'https://a.com/x y[1]?q="é"#a#b', 'http://[::1]:80/p[0]', 'https://a.com/100%', 'file:///C:\\dir\\f.txt'];
    urls.forEach((url, i) => put(wb, wb.sheets[0], 'A' + (i + 1), 'x', undefined, { link: { url } }));
    let xml = ''; edit(writeXlsx(wb), (p) => { xml = p['xl/worksheets/_rels/sheet1.xml.rels']; });
    expect([...xml.matchAll(/Target="([^"]*)"/g)].map((m) => m[1])).toEqual(['http://www.a.com', 'https://a.com/x%20y%5B1%5D?q=%22%C3%A9%22#a%23b', 'http://[::1]:80/p%5B0%5D', 'https://a.com/100%25', 'file:///C:%5Cdir%5Cf.txt']);
  });
  it('strange text never makes invalid XML', () => {
    const bad = '\u0001\ud800<&"\'\n\t]]>\uffff_x0001_', wb = new Workbook(), s = wb.sheets[0];
    put(wb, s, 'A1', bad, undefined, { note: bad }); setMeta(wb, s, 'print', { header: bad });
    const b = readXlsx(writeXlsx(wb)).sheets[0], want = bad.replace('\ud800', '\ufffd');
    expect([b.value(0, 0), b.cell(0, 0)!.x!.note, b.meta.print!.header]).toEqual([want, want, want]);
  });
  it('keeps names that Excel would take for a cell out of the native list', () => {
    const wb = new Workbook(); wb.transact('n', () => wb.setWb('names', [{ name: 'Good', ref: '1' }, { name: 'AB12', ref: '2' }, { name: 'R1C1', ref: '3' }]));
    const f = writeXlsx(wb); let xml = ''; edit(f, (p) => { xml = p['xl/workbook.xml']; });
    expect([...xml.matchAll(/definedName name="([^"]*)"/g)].map((m) => m[1])).toEqual(['Good']);
    expect(readXlsx(f).meta.names.map((n) => n.name)).toEqual(['Good', 'AB12', 'R1C1']);
  });
  it('an empty workbook is valid', () => expect(readXlsx(writeXlsx(new Workbook())).sheets).toHaveLength(1));
});
