import { describe, it } from 'vitest';
import { ev } from './helpers.js';
import { near } from './near.js';

const table = (rows: [string, unknown][], tol = 1e-12) => it.each(rows)('%s', (f, v) => near(ev(f), v, tol));

describe('bases and bits', () => {
  table([
    ['=BIN2DEC(1100100)', 100], ['=BIN2DEC(1111111111)', -1], ['=BIN2HEX(11111011,4)', '00FB'], ['=BIN2HEX(1111111111)', 'FFFFFFFFFF'], ['=BIN2OCT(1001,3)', '011'], ['=DEC2BIN(9,4)', '1001'], ['=DEC2BIN(-100)', '1110011100'], ['=DEC2BIN(512)', '#NUM!'], ['=DEC2BIN(9,3)', '#NUM!'],
    ['=DEC2HEX(100,4)', '0064'], ['=DEC2HEX(-54)', 'FFFFFFFFCA'], ['=DEC2HEX(64,1)', '#NUM!'], ['=DEC2OCT(58,3)', '072'], ['=DEC2OCT(-100)', '7777777634'], ['=HEX2BIN("F",8)', '00001111'], ['=HEX2BIN("FFFFFFFFFF")', '1111111111'], ['=HEX2DEC("A5")', 165], ['=HEX2DEC("FFFFFFFF5B")', -165], ['=HEX2OCT("3B4E")', '35516'], ['=OCT2BIN(3,3)', '011'], ['=OCT2DEC(7777777533)', -165], ['=OCT2HEX(100,4)', '0040'], ['=BIN2DEC(2)', '#NUM!'], ['=DEC2BIN(TRUE)', '#VALUE!'],
    ['=BITAND(13,25)', 9], ['=BITOR(23,10)', 31], ['=BITXOR(5,3)', 6], ['=BITLSHIFT(4,2)', 16], ['=BITRSHIFT(13,2)', 3], ['=BITXOR(2^47,2^47+1)', 1], ['=BITAND(1.5,1)', '#NUM!'], ['=BITLSHIFT(1,48)', '#NUM!'], ['=DELTA(5,4)', 0], ['=DELTA(0.5,0.5)', 1], ['=GESTEP(-4,-5)', 1], ['=GESTEP(-1)', 0],
  ]);
});
describe('special functions', () => {
  table([
    ['=ERF(0.745)', 0.707928920095934], ['=ERF(1)', 0.842700792949715], ['=ERF(0,1)', 0.842700792949715], ['=ERFC(1)', 0.157299207050285], ['=ERFC.PRECISE(10)', 2.08848758376254e-45], ['=ERF(5,6)', 1.53743827469132e-12],
    ['=BESSELI(1.5,1)', 0.981666428577908], ['=BESSELJ(1.9,2)', 0.329925727692387], ['=BESSELK(1.5,1)', 0.277387800456844], ['=BESSELY(2.5,1)', 0.145918137966786], ['=BESSELJ(-1.9,1)', -0.581157072713434], ['=BESSELK(0,1)', '#NUM!'], ['=BESSELJ(1,-1)', '#NUM!'],
  ], 1e-10);
});
describe('complex numbers', () => {
  table([
    ['=COMPLEX(3,4)', '3+4i'], ['=COMPLEX(3,4,"j")', '3+4j'], ['=COMPLEX(0,1)', 'i'], ['=COMPLEX(1,0)', '1'], ['=COMPLEX(1,-1)', '1-i'], ['=COMPLEX(1,1,"I")', '#VALUE!'], ['=IMABS("5+12i")', 13], ['=IMAGINARY("3+4i")', 4], ['=IMAGINARY("0-j")', -1], ['=IMAGINARY(4)', 0], ['=IMARGUMENT("3+4i")', 0.927295218001612], ['=IMARGUMENT(0)', '#DIV/0!'], ['=IMCONJUGATE("3+4i")', '3-4i'],
    ['=IMCOS("1+i")', '0.833730025131149-0.988897705762865i'], ['=IMDIV("-238+240i","10+24i")', '5+12i'], ['=IMEXP("1+i")', '1.46869393991589+2.28735528717884i'], ['=IMLN("3+4i")', '1.6094379124341+0.927295218001612i'], ['=IMLOG10("3+4i")', '0.698970004336019+0.402719196273373i'], ['=IMLOG2("3+4i")', '2.32192809488736+1.33780421245098i'],
    ['=IMPOWER("2+3i",3)', '-46+9i'], ['=IMPRODUCT("3+4i","5-3i")', '27+11i'], ['=IMPRODUCT("1+2i",30)', '30+60i'], ['=IMREAL("6-9i")', 6], ['=IMSIN("4+3i")', '-7.61923172032141-6.548120040911i'], ['=IMSQRT("1+i")', '1.09868411346781+0.455089860562227i'], ['=IMSQRT(-1)', 'i'], ['=IMSUB("13+4i","5+3i")', '8+i'], ['=IMSUM("3+4i","5-3i")', '8+i'], ['=IMSUM("3+4i","5-3j")', '#VALUE!'],
    ['=IMTAN("4+3i")', '0.00490825806749606+1.00070953606723i'], ['=IMABS("i4")', '#NUM!'], ['=IMABS("3+4")', '#NUM!'], ['=IMDIV("1+i",0)', '#NUM!'],
  ]);
});
describe('CONVERT', () => {
  table([
    ['=CONVERT(1,"lbm","kg")', 0.45359237], ['=CONVERT(68,"F","C")', 20], ['=CONVERT(2.5,"ft","sec")', '#N/A'], ['=CONVERT(CONVERT(100,"ft","m"),"ft","m")', 9.290304], ['=CONVERT(1,"mi","km")', 1.609344], ['=CONVERT(1,"gal","l")', 3.785411784], ['=CONVERT(1,"kibyte","bit")', 8192], ['=CONVERT(1,"km2","m2")', 1e6], ['=CONVERT(1,"cm3","ml")', 1], ['=CONVERT(1,"ft^2","in^2")', 144],
    ['=CONVERT(-40,"C","F")', -40], ['=CONVERT(0,"K","C")', -273.15], ['=CONVERT(1,"dag","g")', 10], ['=CONVERT(1,"day","hr")', 24], ['=CONVERT(1,"m","M")', '#N/A'], ['=CONVERT(1,"kft","m")', '#N/A'], ['=CONVERT(1,"mph","km/h")', 1.609344], ['=CONVERT(1,"Mibyte","kibyte")', 1024], ['=CONVERT(1,"atm","kPa")', 101.325],
  ]);
});
