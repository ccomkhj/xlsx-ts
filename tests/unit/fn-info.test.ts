import { describe, expect, it } from 'vitest';
import { Workbook } from '../../src/core/workbook.js';
import { listFunctions } from '../../src/core/formula/registry.js';
import { book, ev } from './helpers.js';
const cases = (l: [string, unknown][], wb?: Workbook) => it.each(l)('%s', (f, v) => expect(ev(f, wb)).toEqual(v));
describe('information', () => {
  const wb = book({ A1: 1, A2: 'x', A4: '=A1', A5: '=1/0', A6: -5 });
  const st = wb.styles as any; void st;
  wb.addSheet('S2');
  cases([
    ['=ISBLANK(A3)', true], ['=ISBLANK("")', false], ['=ISBLANK(A1:A3)', [[false], [false], [true]]], ['=ISERR(#N/A)', false], ['=ISERR(A5)', true], ['=ISERROR(#N/A)', true], ['=ISNA(#N/A)', true], ['=ISNA(1)', false], ['=ISLOGICAL(TRUE)', true], ['=ISNUMBER("1")', false], ['=ISNUMBER(4)', true], ['=ISTEXT("a")', true], ['=ISNONTEXT(A3)', true], ['=ISEVEN(-2)', true], ['=ISEVEN(2.9)', true], ['=ISODD(-1)', true], ['=ISEVEN(A3)', true], ['=ISEVEN("x")', '#VALUE!'], ['=ISEVEN(TRUE)', '#VALUE!'],
    ['=ISREF(A1)', true], ['=ISREF(1)', false], ['=ISFORMULA(A4)', true], ['=ISFORMULA(A1)', false], ['=ISFORMULA(1)', '#VALUE!'], ['=NA()', '#N/A'], ['=N(7)', 7], ['=N("7")', 0], ['=N(TRUE)', 1], ['=N(A2)', 0], ['=N(#REF!)', '#REF!'],
    ['=ERROR.TYPE(#NULL!)', 1], ['=ERROR.TYPE(A5)', 2], ['=ERROR.TYPE(#N/A)', 7], ['=ERROR.TYPE(#CALC!)', 14], ['=ERROR.TYPE(1)', '#N/A'], ['=TYPE(1)', 1], ['=TYPE("a")', 2], ['=TYPE(TRUE)', 4], ['=TYPE(A5)', 16], ['=TYPE({1,2})', 64], ['=TYPE(A1:A2)', 64], ['=TYPE(A3)', 1], ['=TYPE(LAMBDA(x,x))', 128],
    ['=SHEET()', 1], ['=SHEET("S2")', 2], ['=SHEET(\'S2\'!A1)', 2], ['=SHEET("zz")', '#N/A'], ['=SHEETS()', 2], ['=SHEETS(A1)', 1], ['=SHEETS(Sheet1:S2!A1)', 2],
    ['=CELL("address",B3)', '$B$3'], ['=CELL("address",\'S2\'!B3)', "'S2'!$B$3"], ['=CELL("row",A20)', 20], ['=CELL("col",C1)', 3], ['=CELL("type",A1)', 'v'], ['=CELL("type",A2)', 'l'], ['=CELL("type",A3)', 'b'], ['=CELL("contents",A2)', 'x'], ['=CELL("format",A1)', 'G'], ['=CELL("protect",A1)', 1], ['=CELL("prefix",A2)', "'"], ['=CELL("nope",A1)', '#VALUE!'], ['=MID(CELL("filename",A1),FIND("]",CELL("filename",A1))+1,99)', 'Sheet1'],
    ['=INFO("recalc")', 'Automatic'], ['=INFO("numfile")', 2], ['=INFO("x")', '#VALUE!'],
  ], wb);
});
describe('web', () => cases([
  ['=ENCODEURL("http://a.b/April report.xlsx")', 'http%3A%2F%2Fa.b%2FApril%20report.xlsx'], ['=ENCODEURL("a-b_c.d~e")', 'a-b_c.d~e'], ['=ENCODEURL("é(1)")', '%C3%A9%281%29'],
  ['=FILTERXML("<t><s>a</s><s>12</s></t>","//s")', [['a'], [12]]], ['=FILTERXML("<t><s>a</s><s>12</s></t>","//s[2]")', [[12]]], ['=FILTERXML("<t><s>a</s><s>12</s></t>","//s[last()]")', [[12]]], ['=FILTERXML("<t><s id=\'q\'>a</s><s>b&amp;c</s></t>","/t/s[@id=\'q\']/@id")', [['q']]], ['=FILTERXML("<t><s>a</s><s>1</s><s>2</s></t>","//s[.*0=0]")', [[1], [2]]], ['=FILTERXML("<t><s>ab</s><s>cb</s></t>","//s[contains(.,\'a\')]")', [['ab']]], ['=FILTERXML("<t><s>ab</s></t>","//x")', '#VALUE!'], ['=FILTERXML("<t><s>ab</t>","//s")', '#VALUE!'],
  ['=FILTERXML("<t><s>a</s><s>b</s><s>a</s></t>","//s[not(preceding::*=.)]")', [['a'], ['b']]], ['=FILTERXML("<t><s>a</s><s>b</s></t>","//s[following-sibling::*]")', [['a']]], ['=FILTERXML("<t><s>a</s><s>b</s></t>","count(//s)")', 2], ['=FILTERXML("<t><s>a</s><s>b</s></t>","//s[position()<2]")', [['a']]],
]));
it('every function has a signature and description', () => { for (const f of listFunctions()) { expect(f.desc.length, f.name).toBeGreaterThan(8); expect(f.max).toBeGreaterThanOrEqual(f.min); } });
