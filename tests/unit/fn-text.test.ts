import { describe, expect, it } from 'vitest';
import { getLocale } from '../../src/core/locale.js';
import { Workbook } from '../../src/core/workbook.js';
import { book, ev } from './helpers.js';

const cases = (l: [string, unknown][], wb?: Workbook) => it.each(l)('%s', (f, v) => expect(ev(f, wb)).toEqual(v));
describe('characters', () => cases([
  ['=CHAR(65)', 'A'], ['=CHAR(128)', '€'], ['=CHAR(0)', '#VALUE!'], ['=CHAR(256)', '#VALUE!'], ['=CODE("A")', 65], ['=CODE("€uro")', 128], ['=CODE("")', '#VALUE!'], ['=CODE("Ж")', 63],
  ['=UNICHAR(128512)', '😀'], ['=UNICODE("😀")', 128512], ['=UNICHAR(0)', '#VALUE!'], ['=UNICHAR(55296)', '#N/A'], ['=UNICODE("")', '#VALUE!'],
  ['=CLEAN(CHAR(9)&"Monthly report"&CHAR(10))', 'Monthly report'], ['=TRIM("  First   Quarter  Earnings ")', 'First Quarter Earnings'], ['=LEN(TRIM(CHAR(160)&"a"))', 2],
  ['=PROPER("this is a TITLE")', 'This Is A Title'], ['=PROPER("2-way street")', '2-Way Street'], ['=PROPER("76BudGet")', '76Budget'], ['=PROPER("2-cent\'s worth")', "2-Cent'S Worth"], ['=PROPER("o\'NEIL éa")', "O'Neil Éa"],
  ['=UPPER("straße")', 'STRAßE'], ['=LOWER("E. E. Cummings")', 'e. e. cummings'], ['=EXACT("a","A")', false], ['=EXACT("Word","Word")', true], ['=REPT("*-",3)', '*-*-*-'], ['=REPT("a",-1)', '#VALUE!'], ['=REPT("ab",20000)', '#VALUE!'],
  ['=T("Rainfall")', 'Rainfall'], ['=T(19)', ''], ['=T(TRUE)', ''], ['=T(#N/A)', '#N/A'],
]));
describe('slicing', () => cases([
  ['=LEFT("Sale Price",4)', 'Sale'], ['=LEFT("Sweden")', 'S'], ['=LEFT("abc",0)', ''], ['=LEFT("abc",-1)', '#VALUE!'], ['=LEFT("abc",99)', 'abc'], ['=LEFT(12345,2)', '12'], ['=LEFT(TRUE,2)', 'TR'],
  ['=RIGHT("Sale Price",5)', 'Price'], ['=RIGHT("abc",0)', ''], ['=RIGHT("abc")', 'c'], ['=MID("Fluid Flow",1,5)', 'Fluid'], ['=MID("Fluid Flow",7,20)', 'Flow'], ['=MID("Fluid Flow",20,5)', ''], ['=MID("abc",0,1)', '#VALUE!'], ['=MID("abc",1,-1)', '#VALUE!'],
  ['=LEFT({"abc","xyz"},{1;2})', [['a', 'x'], ['ab', 'xy']]], ['=LEN("a😀")', 3], ['=LENB("日本")', 2],
  ['=REPLACE("abcdefghijk",6,5,"*")', 'abcde*k'], ['=REPLACE("2009",3,2,"10")', '2010'], ['=REPLACE("abc",1,0,"x")', 'xabc'], ['=REPLACE("abc",10,1,"x")', 'abcx'],
  ['=SUBSTITUTE("Sales Data","Sales","Cost")', 'Cost Data'], ['=SUBSTITUTE("Quarter 1, 2011","1","2",3)', 'Quarter 1, 2012'], ['=SUBSTITUTE("aaa","a","b",4)', 'aaa'], ['=SUBSTITUTE("abc","","x")', 'abc'], ['=SUBSTITUTE("aaa","A","b")', 'aaa'], ['=SUBSTITUTE("aaa","a","b",0)', '#VALUE!'],
]));
describe('searching', () => cases([
  ['=FIND("M","Miriam McGovern")', 1], ['=FIND("m","Miriam McGovern")', 6], ['=FIND("M","Miriam McGovern",3)', 8], ['=FIND("","abc")', 1], ['=FIND("","abc",4)', 4], ['=FIND("a","abc",0)', '#VALUE!'], ['=FIND("z","abc")', '#VALUE!'], ['=FIND("a","abc",5)', '#VALUE!'],
  ['=SEARCH("e","Statements",6)', 7], ['=SEARCH("margin","Profit Margin")', 8], ['=SEARCH("m*n","Profit Margin")', 8], ['=SEARCH("~*","a*b")', 2], ['=SEARCH("?","abc",2)', 2], ['=SEARCH("~?","what?")', 5], ['=SEARCH("(","f(x)")', 2],
  ['=FINDB("b","abc")', 2], ['=SEARCHB("B","abc")', 2],
]));
describe('byte functions in a double-byte locale', () => {
  const wb = new Workbook({ locale: getLocale('ja-JP') });
  cases([['=LENB("日本a")', 5], ['=LEFTB("日本a",3)', '日 '], ['=LEFTB("日本a",4)', '日本'], ['=RIGHTB("日本a",3)', '本a'], ['=MIDB("日本a",3,2)', '本'], ['=FINDB("本","日本a")', 3], ['=REPLACEB("日本a",1,2,"x")', 'x本a'], ['=LENB("ｱ")', 1]], wb);
});
describe('joining and splitting', () => {
  const wb = book({ A1: 'a', A3: 'c', B1: 1, B2: true, B3: 'd' });
  cases([
    ['=CONCAT("a",1,TRUE,A1:B3)', 'a1TRUEa1TRUEcd'], ['=CONCATENATE("a",1,"b")', 'a1b'], ['=TEXTJOIN(", ",TRUE,A1:A3)', 'a, c'], ['=TEXTJOIN(", ",FALSE,A1:A3)', 'a, , c'], ['=TEXTJOIN({"-","/"},TRUE,1,2,3,4)', '1-2/3-4'],
    ['=TEXTJOIN(",",,A:A)', 'a,c'], ['=TEXTJOIN(",",TRUE,#N/A)', '#N/A'], ['=TEXTJOIN(",",TRUE,"")', ''], ['=CONCAT(#DIV/0!)', '#DIV/0!'], ['=TEXTJOIN(",",TRUE,REPT("a",20000),REPT("b",20000))', '#VALUE!'],
  ], wb);
  cases([
    ['=TEXTBEFORE("Little Red Riding Hood\'s red hood","Red")', 'Little '], ['=TEXTBEFORE("Little Red Riding Hood\'s red hood","red",2)', '#N/A'], ['=TEXTBEFORE("Little Red Riding Hood\'s red hood","red",-2)', '#N/A'], ['=TEXTBEFORE("Little Red Riding Hood\'s red hood","red",2,1)', "Little Red Riding Hood's "],
    ['=TEXTAFTER("Red riding hood\'s red hood","hood")', "'s red hood"], ['=TEXTAFTER("a-b-c","-",2)', 'c'], ['=TEXTAFTER("a-b-c","-",-1)', 'c'], ['=TEXTBEFORE("a-b-c","-",-1)', 'a-b'], ['=TEXTAFTER("abc","")', 'abc'], ['=TEXTBEFORE("abc","")', ''], ['=TEXTBEFORE("abc","",-1)', 'abc'], ['=TEXTAFTER("abc","",-1)', ''],
    ['=TEXTBEFORE("abc","-",1,0,1)', 'abc'], ['=TEXTAFTER("abc","-",1,0,1)', ''], ['=TEXTBEFORE("abc","-",,,,"none")', 'none'], ['=TEXTBEFORE("abc","-",0)', '#VALUE!'], ['=TEXTBEFORE("abc","b",5)', '#VALUE!'], ['=TEXTBEFORE("a,b;c",{",",";"},2)', 'a,b'], ['=TEXTAFTER({"a-1","b-2"},"-")', [['1', '2']]],
    ['=TEXTSPLIT("a,b,c",",")', [['a', 'b', 'c']]], ['=TEXTSPLIT("a,b;c",",",";")', [['a', 'b'], ['c', '#N/A']]], ['=TEXTSPLIT("a,b;c",",",";",,,"-")', [['a', 'b'], ['c', '-']]], ['=TEXTSPLIT("a,,b",",")', [['a', '', 'b']]], ['=TEXTSPLIT("a,,b",",",,TRUE)', [['a', 'b']]],
    ['=TEXTSPLIT("Do. Or do not.",{"."," "},,TRUE)', [['Do', 'Or', 'do', 'not']]], ['=TEXTSPLIT("a;b",,";")', [['a'], ['b']]], ['=TEXTSPLIT("1x2X3","x",,,1)', [['1', '2', '3']]], ['=TEXTSPLIT("a","")', '#VALUE!'],
  ]);
});
describe('conversion', () => {
  cases([
    ['=TEXT(1234.567,"$#,##0.00")', '$1,234.57'], ['=TEXT("5","0.0")', '5.0'], ['=TEXT("abc","0.0")', 'abc'], ['=TEXT(TRUE,"0")', 'TRUE'], ['=TEXT(5,"")', ''], ['=TEXT(45000,"yyyy-mm-dd")', '2023-03-15'], ['=TEXT(-1,"yyyy")', '#VALUE!'], ['=TEXT(0.285,"0.0%")', '28.5%'], ['=TEXT(1/3,"# ?/?")', ' 1/3'], ['=TEXT(1234567898,"[<=9999999]###-####;(###) ###-####")', '(123) 456-7898'], ['=TEXT(5,0)', '0'.replace('0', '5')],
    ['=VALUE("$1,000")', 1000], ['=VALUE("16:48:00")', 0.7], ['=VALUE("")', '#VALUE!'], ['=VALUE("abc")', '#VALUE!'], ['=VALUE(TRUE)', '#VALUE!'], ['=VALUE("50%")', 0.5], ['=VALUE(CHAR(160)&"5")', '#VALUE!'], ['=VALUE("1/1/2024")', 45292], ['=VALUE(" 12 ")', 12],
    ['=NUMBERVALUE("2.500,27",",",".")', 2500.27], ['=NUMBERVALUE("3.5%")', 0.035], ['=NUMBERVALUE("9%%")', 0.0009], ['=NUMBERVALUE("")', 0], ['=NUMBERVALUE(" 1 2 3 ")', 123], ['=NUMBERVALUE("1.2.3")', '#VALUE!'], ['=NUMBERVALUE("1.2,3")', '#VALUE!'], ['=NUMBERVALUE("abc")', '#VALUE!'],
    ['=DOLLAR(1234.567,2)', '$1,234.57'], ['=DOLLAR(1234.567,-2)', '$1,200'], ['=DOLLAR(-1234.567,-2)', '($1,200)'], ['=DOLLAR(-0.123,4)', '($0.1230)'], ['=DOLLAR(99.888)', '$99.89'],
    ['=FIXED(1234.567,1)', '1,234.6'], ['=FIXED(1234.567,-1)', '1,230'], ['=FIXED(-1234.567,-1,TRUE)', '-1230'], ['=FIXED(44.332)', '44.33'], ['=FIXED(-0.001)', '0.00'], ['=FIXED(1.005,2)', '1.01'],
    ['=VALUETOTEXT("a""b",1)', '"a""b"'], ['=VALUETOTEXT(1.5)', '1.5'], ['=VALUETOTEXT(#N/A)', '#N/A'], ['=ARRAYTOTEXT({1,"a";TRUE,#N/A})', '1, a, TRUE, #N/A'], ['=ARRAYTOTEXT({1,"a";TRUE,#N/A},1)', '{1,"a";TRUE,#N/A}'], ['=ARRAYTOTEXT({1},2)', '#VALUE!'],
    ['=BAHTTEXT(1234)', 'หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน'], ['=BAHTTEXT(21.25)', 'ยี่สิบเอ็ดบาทยี่สิบห้าสตางค์'], ['=BAHTTEXT(0)', 'ศูนย์บาทถ้วน'], ['=BAHTTEXT(-11)', 'ลบสิบเอ็ดบาทถ้วน'], ['=BAHTTEXT(1000001)', 'หนึ่งล้านหนึ่งบาทถ้วน'],
    ['=ASC("ＡＢＣ１２　ガパア")', 'ABC12 ｶﾞﾊﾟｱ'], ['=DBCS("ABC12 ｶﾞﾊﾟｱ")', 'ＡＢＣ１２　ガパア'], ['=JIS("ﾝ")', 'ン'], ['=ASC("ン゛")', 'ﾝﾞ'],
  ]);
});
describe('regular expressions', () => cases([
  ['=REGEXTEST("alfalfa","a")', true], ['=REGEXTEST("alfalfa","[A-Z]")', false], ['=REGEXTEST("ABC","abc",1)', true], ['=REGEXTEST("ABC","(?i)abc")', true], ['=REGEXTEST("a","(")', '#VALUE!'], ['=REGEXTEST("a_b","\\_")', true], ['=REGEXTEST("a1","[[:alpha:]][[:digit:]]")', true],
  ['=REGEXEXTRACT("DylanWilliams","[A-Z][a-z]+")', 'Dylan'], ['=REGEXEXTRACT("DylanWilliams","[A-Z][a-z]+",1)', [['Dylan', 'Williams']]], ['=REGEXEXTRACT("DylanWilliams","([A-Z][a-z]+)([A-Z][a-z]+)",2)', [['Dylan', 'Williams']]], ['=REGEXEXTRACT("abc","\\d")', '#N/A'],
  ['=REGEXREPLACE("SoniaBrown","([A-Z][a-z]+)([A-Z][a-z]+)","$2, $1")', 'Brown, Sonia'], ['=REGEXREPLACE("(378) 555-4195","[0-9]+-","***-")', '(378) ***-4195'], ['=REGEXREPLACE("a-a-a","a","x",2)', 'a-x-a'], ['=REGEXREPLACE("a-a-a","a","x",-1)', 'a-a-x'], ['=REGEXREPLACE("a-a","a","x",5)', 'a-a'], ['=REGEXREPLACE("abc","(?P<m>b)","[${m}]")', 'a[b]c'],
  ['=REGEXEXTRACT("x{1}","\\{\\d\\}")', '{1}'], ['=REGEXTEST("é","^\\p{L}$")', true], ['=REGEXREPLACE("a  b","\\h++"," ")', 'a b'],
]));
