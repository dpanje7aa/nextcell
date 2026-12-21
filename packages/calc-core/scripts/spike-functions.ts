/**
 * Milestone 1 spike: probe the engine with ~100 PM-relevant functions and print
 * a supported / wrong / unsupported / error matrix. Writes FUNCTION-COVERAGE.md.
 *
 * Expected values come from two independent sources, never from the engine:
 *  - "doc":  the worked example in Microsoft's Excel function documentation
 *            (rounded there, so compared with a looser tolerance);
 *  - "calc": computed in this script with plain JavaScript.
 *  - "any":  only checks that the function exists and returns a non-error.
 * Run: pnpm --filter @app/calc-core spike
 */
import { writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { ironCalcFactory } from '../src/engine/ironcalc.js';

type Expect = number | string | boolean | { err: string } | { any: true } | { between: [number, number] };
interface Case { fn: string; formula: string; expect: Expect; src: 'doc' | 'calc' | 'any'; tol?: number; spill?: Expect[] }

const serial = (y: number, m: number, d: number) => (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000;
const x = [3, 7, 1, 9, 4, 6, 2, 8, 5, 10];
const y = [2.5, 6.1, 1.2, 8.8, 4.4, 5.9, 2.2, 7.5, 5.1, 9.7];
const cat = ['a', 'b', 'a', 'c', 'b', 'a', 'c', 'b', 'a', 'c'];
const mean = (a: number[]) => a.reduce((s, v) => s + v, 0) / a.length;
const ss = (a: number[]) => { const m = mean(a); return a.reduce((s, v) => s + (v - m) ** 2, 0); };
const cov = (a: number[], b: number[]) => { const ma = mean(a), mb = mean(b); return a.reduce((s, v, i) => s + (v - ma) * (b[i]! - mb), 0); };
const n = x.length;
const slope = cov(x, y) / ss(x);
const intercept = mean(y) - slope * mean(x);
const correl = cov(x, y) / Math.sqrt(ss(x) * ss(y));
const sorted = [...x].sort((a, b) => a - b);
const pctInc = (arr: number[], p: number) => { const h = (arr.length - 1) * p; const lo = Math.floor(h); return arr[lo]! + (h - lo) * (arr[lo + 1]! - arr[lo]!); };
const pctExc = (arr: number[], p: number) => { const h = (arr.length + 1) * p - 1; const lo = Math.floor(h); return arr[lo]! + (h - lo) * (arr[lo + 1]! - arr[lo]!); };
const sd = Math.sqrt(ss(x) / (n - 1));
const skew = (n / ((n - 1) * (n - 2))) * x.reduce((s, v) => s + ((v - mean(x)) / sd) ** 3, 0);
const kurt = ((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3))) * x.reduce((s, v) => s + ((v - mean(x)) / sd) ** 4, 0) - (3 * (n - 1) ** 2) / ((n - 2) * (n - 3));
const geomean = Math.exp(mean(x.map(Math.log)));
const sumIf = (pred: (i: number) => boolean) => x.reduce((s, v, i) => (pred(i) ? s + v : s), 0);

const mirr = (v: number[], fin: number, re: number) => {
  const k = v.length;
  const pvNeg = v.reduce((s, c, i) => (c < 0 ? s + c / Math.pow(1 + fin, i) : s), 0);
  const fvPos = v.reduce((s, c, i) => (c > 0 ? s + c * Math.pow(1 + re, k - 1 - i) : s), 0);
  return Math.pow(-fvPos / pvNeg, 1 / (k - 1)) - 1;
};
// Doc examples are printed rounded: accept any value that rounds to the printed digits.
const decimalsOf = (v: number) => { const m = String(v).match(/\.(\d+)$/); return m ? m[1]!.length : 0; };

const D = 'Data!';
const cases: Case[] = [
  // Aggregation & conditional
  { fn: 'SUM', formula: `SUM(${D}A1:A10)`, expect: 55, src: 'calc' },
  { fn: 'AVERAGE', formula: `AVERAGE(${D}A1:A10)`, expect: 5.5, src: 'calc' },
  { fn: 'MIN', formula: `MIN(${D}A1:A10)`, expect: 1, src: 'calc' },
  { fn: 'MAX', formula: `MAX(${D}A1:A10)`, expect: 10, src: 'calc' },
  { fn: 'COUNT', formula: `COUNT(${D}A1:C10)`, expect: 20, src: 'calc' },
  { fn: 'COUNTA', formula: `COUNTA(${D}C1:C10)`, expect: 10, src: 'calc' },
  { fn: 'COUNTBLANK', formula: `COUNTBLANK(${D}K1:K3)`, expect: 3, src: 'calc' },
  { fn: 'SUMPRODUCT', formula: `SUMPRODUCT(${D}A1:A10,${D}B1:B10)`, expect: x.reduce((s, v, i) => s + v * y[i]!, 0), src: 'calc' },
  { fn: 'SUMPRODUCT (boolean mask)', formula: `SUMPRODUCT((${D}C1:C10="a")*${D}A1:A10)`, expect: 15, src: 'calc' },
  { fn: 'SUMIF', formula: `SUMIF(${D}C1:C10,"a",${D}A1:A10)`, expect: 15, src: 'calc' },
  { fn: 'SUMIFS', formula: `SUMIFS(${D}A1:A10,${D}C1:C10,"a",${D}B1:B10,">2")`, expect: sumIf((i) => cat[i] === 'a' && y[i]! > 2), src: 'calc' },
  { fn: 'COUNTIF', formula: `COUNTIF(${D}C1:C10,"b")`, expect: 3, src: 'calc' },
  { fn: 'COUNTIFS', formula: `COUNTIFS(${D}C1:C10,"a",${D}A1:A10,">2")`, expect: 3, src: 'calc' },
  { fn: 'AVERAGEIF', formula: `AVERAGEIF(${D}C1:C10,"c",${D}A1:A10)`, expect: 7, src: 'calc' },
  { fn: 'AVERAGEIFS', formula: `AVERAGEIFS(${D}A1:A10,${D}C1:C10,"c",${D}A1:A10,">2")`, expect: 9.5, src: 'calc' },
  { fn: 'MAXIFS', formula: `MAXIFS(${D}A1:A10,${D}C1:C10,"b")`, expect: 8, src: 'calc' },
  { fn: 'MINIFS', formula: `MINIFS(${D}A1:A10,${D}C1:C10,"b")`, expect: 4, src: 'calc' },
  { fn: 'SUBTOTAL', formula: `SUBTOTAL(9,${D}A1:A10)`, expect: 55, src: 'calc' },
  { fn: 'AGGREGATE', formula: `AGGREGATE(9,6,${D}A1:A10)`, expect: 55, src: 'calc' },
  { fn: 'PRODUCT', formula: `PRODUCT(${D}A1:A3)`, expect: 21, src: 'calc' },
  { fn: 'SUMSQ', formula: 'SUMSQ(3,4)', expect: 25, src: 'calc' },
  { fn: 'array arithmetic', formula: `SUM(${D}A1:A10*${D}B1:B10)`, expect: x.reduce((s, v, i) => s + v * y[i]!, 0), src: 'calc' },
  // Statistics
  { fn: 'MEDIAN', formula: `MEDIAN(${D}A1:A10)`, expect: 5.5, src: 'calc' },
  { fn: 'STDEV.S', formula: `STDEV.S(${D}A1:A10)`, expect: sd, src: 'calc' },
  { fn: 'STDEV.P', formula: `STDEV.P(${D}A1:A10)`, expect: Math.sqrt(ss(x) / n), src: 'calc' },
  { fn: 'STDEV', formula: `STDEV(${D}A1:A10)`, expect: sd, src: 'calc' },
  { fn: 'VAR.S', formula: `VAR.S(${D}A1:A10)`, expect: ss(x) / (n - 1), src: 'calc' },
  { fn: 'VAR.P', formula: `VAR.P(${D}A1:A10)`, expect: ss(x) / n, src: 'calc' },
  { fn: 'CORREL', formula: `CORREL(${D}A1:A10,${D}B1:B10)`, expect: correl, src: 'calc' },
  { fn: 'PEARSON', formula: `PEARSON(${D}A1:A10,${D}B1:B10)`, expect: correl, src: 'calc' },
  { fn: 'RSQ', formula: `RSQ(${D}B1:B10,${D}A1:A10)`, expect: correl * correl, src: 'calc' },
  { fn: 'COVARIANCE.S', formula: `COVARIANCE.S(${D}A1:A10,${D}B1:B10)`, expect: cov(x, y) / (n - 1), src: 'calc' },
  { fn: 'COVARIANCE.P', formula: `COVARIANCE.P(${D}A1:A10,${D}B1:B10)`, expect: cov(x, y) / n, src: 'calc' },
  { fn: 'SLOPE', formula: `SLOPE(${D}B1:B10,${D}A1:A10)`, expect: slope, src: 'calc' },
  { fn: 'INTERCEPT', formula: `INTERCEPT(${D}B1:B10,${D}A1:A10)`, expect: intercept, src: 'calc' },
  { fn: 'FORECAST.LINEAR', formula: `FORECAST.LINEAR(12,${D}B1:B10,${D}A1:A10)`, expect: intercept + slope * 12, src: 'calc' },
  { fn: 'LINEST', formula: `INDEX(LINEST(${D}B1:B10,${D}A1:A10),1)`, expect: slope, src: 'calc' },
  { fn: 'PERCENTILE.INC', formula: `PERCENTILE.INC(${D}A1:A10,0.3)`, expect: pctInc(sorted, 0.3), src: 'calc' },
  { fn: 'PERCENTILE.EXC', formula: `PERCENTILE.EXC(${D}A1:A10,0.3)`, expect: pctExc(sorted, 0.3), src: 'calc' },
  { fn: 'QUARTILE.INC', formula: `QUARTILE.INC(${D}A1:A10,1)`, expect: pctInc(sorted, 0.25), src: 'calc' },
  { fn: 'RANK.EQ', formula: `RANK.EQ(7,${D}A1:A10)`, expect: 4, src: 'calc' },
  { fn: 'PERCENTRANK.INC', formula: `PERCENTRANK.INC(${D}A1:A10,4)`, expect: 0.333, src: 'calc' },
  { fn: 'LARGE', formula: `LARGE(${D}A1:A10,2)`, expect: 9, src: 'calc' },
  { fn: 'SMALL', formula: `SMALL(${D}A1:A10,3)`, expect: 3, src: 'calc' },
  { fn: 'GEOMEAN', formula: `GEOMEAN(${D}A1:A10)`, expect: geomean, src: 'calc' },
  { fn: 'SKEW', formula: `SKEW(${D}A1:A10)`, expect: skew, src: 'calc' },
  { fn: 'KURT', formula: `KURT(${D}A1:A10)`, expect: kurt, src: 'calc' },
  { fn: 'NORM.S.DIST', formula: 'NORM.S.DIST(1,TRUE)', expect: 0.841344746, src: 'doc', tol: 1e-8 },
  { fn: 'NORM.S.INV', formula: 'NORM.S.INV(0.908789)', expect: 1.3333347, src: 'doc', tol: 1e-6 },
  { fn: 'NORM.DIST', formula: 'NORM.DIST(42,40,1.5,TRUE)', expect: 0.9087888, src: 'doc', tol: 1e-6 },
  { fn: 'NORM.INV', formula: 'NORM.INV(0.908789,40,1.5)', expect: 42.000002, src: 'doc', tol: 1e-6 },
  // Lookup & reference
  { fn: 'VLOOKUP', formula: `VLOOKUP("k3",${D}G1:H5,2,FALSE)`, expect: 30, src: 'calc' },
  { fn: 'HLOOKUP', formula: 'HLOOKUP(3,{1,2,3;10,20,30},2,FALSE)', expect: 30, src: 'calc' },
  { fn: 'INDEX', formula: `INDEX(${D}H1:H5,4)`, expect: 40, src: 'calc' },
  { fn: 'MATCH', formula: `MATCH("k4",${D}G1:G5,0)`, expect: 4, src: 'calc' },
  { fn: 'INDEX/MATCH', formula: `INDEX(${D}H1:H5,MATCH("k2",${D}G1:G5,0))`, expect: 20, src: 'calc' },
  { fn: 'XLOOKUP', formula: `XLOOKUP("k2",${D}G1:G5,${D}H1:H5)`, expect: 20, src: 'calc' },
  { fn: 'XLOOKUP (not found)', formula: `XLOOKUP("zz",${D}G1:G5,${D}H1:H5,"none")`, expect: 'none', src: 'calc' },
  { fn: 'XMATCH', formula: `XMATCH("k5",${D}G1:G5)`, expect: 5, src: 'calc' },
  { fn: 'LOOKUP', formula: 'LOOKUP(3,{1,2,3},{"a","b","c"})', expect: 'c', src: 'calc' },
  { fn: 'CHOOSE', formula: 'CHOOSE(2,"x","y","z")', expect: 'y', src: 'calc' },
  { fn: 'OFFSET', formula: `OFFSET(${D}A1,2,1)`, expect: 1.2, src: 'calc' },
  { fn: 'INDIRECT', formula: 'INDIRECT("Data!A4")', expect: 9, src: 'calc' },
  { fn: 'ROW', formula: `ROW(${D}A7)`, expect: 7, src: 'calc' },
  { fn: 'COLUMN', formula: `COLUMN(${D}C1)`, expect: 3, src: 'calc' },
  { fn: 'ROWS', formula: `ROWS(${D}A1:A10)`, expect: 10, src: 'calc' },
  { fn: 'COLUMNS', formula: `COLUMNS(${D}A1:C10)`, expect: 3, src: 'calc' },
  { fn: 'TRANSPOSE', formula: `INDEX(TRANSPOSE(${D}A1:A10),1,2)`, expect: 7, src: 'calc' },
  { fn: 'FILTER', formula: `FILTER(${D}A1:A10,${D}C1:C10="c")`, expect: 9, src: 'calc', spill: [9, 2, 10] },
  { fn: 'SORT', formula: `SORT(${D}A1:A10)`, expect: 1, src: 'calc', spill: [1, 2, 3] },
  { fn: 'UNIQUE', formula: `ROWS(UNIQUE(${D}C1:C10))`, expect: 3, src: 'calc' },
  { fn: 'SEQUENCE', formula: 'SUM(SEQUENCE(4))', expect: 10, src: 'calc' },
  { fn: 'VSTACK', formula: 'INDEX(VSTACK({1;2},{3;4}),3)', expect: 3, src: 'calc' },
  // Logical & information
  { fn: 'IF', formula: 'IF(2>1,"y","n")', expect: 'y', src: 'calc' },
  { fn: 'IFS', formula: 'IFS(1>2,"a",TRUE,"b")', expect: 'b', src: 'calc' },
  { fn: 'SWITCH', formula: 'SWITCH(2,1,"a",2,"b")', expect: 'b', src: 'calc' },
  { fn: 'AND/OR/NOT/XOR', formula: 'AND(OR(FALSE,TRUE),NOT(FALSE),XOR(TRUE,FALSE))', expect: true, src: 'calc' },
  { fn: 'IFERROR', formula: 'IFERROR(1/0,"err")', expect: 'err', src: 'calc' },
  { fn: 'IFNA', formula: 'IFNA(NA(),"na")', expect: 'na', src: 'calc' },
  { fn: 'ISNUMBER/ISERROR/ISBLANK', formula: `AND(ISNUMBER(1),ISERROR(1/0),ISBLANK(${D}K1),ISTEXT("a"))`, expect: true, src: 'calc' },
  { fn: 'LET', formula: 'LET(x,2,y,3,x*y)', expect: 6, src: 'calc' },
  { fn: 'LAMBDA', formula: 'LAMBDA(x,x+1)(2)', expect: 3, src: 'calc' },
  { fn: 'errors propagate', formula: '1/0', expect: { err: '#DIV/0!' }, src: 'calc' },
  // Math
  { fn: 'ROUND', formula: 'ROUND(2.345,2)', expect: 2.35, src: 'doc' },
  { fn: 'ROUNDUP', formula: 'ROUNDUP(3.14159,3)', expect: 3.142, src: 'doc' },
  { fn: 'ROUNDDOWN', formula: 'ROUNDDOWN(-3.14159,1)', expect: -3.1, src: 'doc' },
  { fn: 'MROUND', formula: 'MROUND(10,3)', expect: 9, src: 'doc' },
  { fn: 'CEILING.MATH', formula: 'CEILING.MATH(4.3)', expect: 5, src: 'doc' },
  { fn: 'FLOOR.MATH', formula: 'FLOOR.MATH(-4.3)', expect: -5, src: 'doc' },
  { fn: 'INT', formula: 'INT(-8.9)', expect: -9, src: 'doc' },
  { fn: 'TRUNC', formula: 'TRUNC(-8.9)', expect: -8, src: 'doc' },
  { fn: 'MOD', formula: 'MOD(-3,2)', expect: 1, src: 'doc' },
  { fn: 'SQRT/POWER/ABS', formula: 'SQRT(16)+POWER(2,10)+ABS(-1)', expect: 1029, src: 'calc' },
  { fn: 'EXP/LN/LOG/LOG10', formula: 'LN(EXP(2))+LOG(8,2)+LOG10(1000)', expect: 8, src: 'calc' },
  { fn: 'SIGN', formula: 'SIGN(-4)', expect: -1, src: 'calc' },
  { fn: 'RAND', formula: 'RAND()', expect: { between: [0, 1] }, src: 'calc' },
  { fn: 'RANDBETWEEN', formula: 'RANDBETWEEN(1,6)', expect: { between: [1, 6] }, src: 'calc' },
  { fn: 'MMULT', formula: 'INDEX(MMULT({1,2;3,4},{5;6}),2)', expect: 39, src: 'calc' },
  // Dates
  { fn: 'DATE', formula: 'DATE(2024,2,29)', expect: serial(2024, 2, 29), src: 'calc' },
  { fn: 'EOMONTH', formula: 'EOMONTH(DATE(2024,1,15),1)', expect: serial(2024, 2, 29), src: 'calc' },
  { fn: 'EDATE', formula: 'EDATE(DATE(2024,1,31),1)', expect: serial(2024, 2, 29), src: 'calc' },
  { fn: 'YEAR/MONTH/DAY', formula: 'YEAR(45351)*10000+MONTH(45351)*100+DAY(45351)', expect: 20240229, src: 'calc' },
  { fn: 'WEEKDAY', formula: 'WEEKDAY(DATE(2024,2,29))', expect: 5, src: 'calc' },
  { fn: 'NETWORKDAYS', formula: 'NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,31))', expect: 23, src: 'calc' },
  { fn: 'WORKDAY', formula: 'WORKDAY(DATE(2024,1,5),1)', expect: serial(2024, 1, 8), src: 'calc' },
  { fn: 'YEARFRAC', formula: 'YEARFRAC(DATE(2012,1,1),DATE(2012,7,30))', expect: 0.58055556, src: 'doc', tol: 1e-8 },
  { fn: 'DATEDIF', formula: 'DATEDIF(DATE(2001,1,1),DATE(2003,1,1),"Y")', expect: 2, src: 'doc' },
  { fn: 'DAYS', formula: 'DAYS(DATE(2021,3,15),DATE(2021,2,1))', expect: 42, src: 'doc' },
  { fn: 'DATEVALUE', formula: 'DATEVALUE("8/22/2011")', expect: 40777, src: 'doc' },
  { fn: 'TODAY', formula: 'TODAY()', expect: { between: [45000, 80000] }, src: 'calc' },
  { fn: 'NOW', formula: 'NOW()', expect: { between: [45000, 80000] }, src: 'calc' },
  // Text
  { fn: 'CONCAT', formula: 'CONCAT("a","b",1)', expect: 'ab1', src: 'calc' },
  { fn: 'CONCATENATE', formula: 'CONCATENATE("a","b")', expect: 'ab', src: 'calc' },
  { fn: 'TEXTJOIN', formula: 'TEXTJOIN(",",TRUE,"a","","b")', expect: 'a,b', src: 'calc' },
  { fn: 'LEFT/RIGHT/MID', formula: 'LEFT("abcdef",2)&MID("abcdef",3,2)&RIGHT("abcdef",2)', expect: 'abcdef', src: 'calc' },
  { fn: 'LEN', formula: 'LEN("hello")', expect: 5, src: 'calc' },
  { fn: 'UPPER/LOWER/PROPER', formula: 'UPPER("a")&LOWER("B")&PROPER("cd ef")', expect: 'AbCd Ef', src: 'calc' },
  { fn: 'TRIM', formula: 'TRIM("  a  b ")', expect: 'a b', src: 'calc' },
  { fn: 'SUBSTITUTE', formula: 'SUBSTITUTE("a-b-c","-","+")', expect: 'a+b+c', src: 'calc' },
  { fn: 'FIND/SEARCH', formula: 'FIND("c","abc")*10+SEARCH("B","abc")', expect: 32, src: 'calc' },
  { fn: 'VALUE', formula: 'VALUE("1.5")', expect: 1.5, src: 'calc' },
  { fn: 'TEXT (number)', formula: 'TEXT(1234.567,"#,##0.00")', expect: '1,234.57', src: 'calc' },
  { fn: 'TEXT (date)', formula: 'TEXT(45351,"yyyy-mm-dd")', expect: '2024-02-29', src: 'calc' },
  { fn: 'REPT', formula: 'REPT("ab",3)', expect: 'ababab', src: 'calc' },
  { fn: 'EXACT', formula: 'EXACT("a","A")', expect: false, src: 'calc' },
  { fn: 'TEXTBEFORE', formula: 'TEXTBEFORE("a-b","-")', expect: 'a', src: 'calc' },
  // Finance (Microsoft documentation examples)
  { fn: 'NPV', formula: 'NPV(0.1,-10000,3000,4200,6800)', expect: 1188.443412, src: 'doc', tol: 1e-9 },
  { fn: 'XNPV', formula: `XNPV(0.09,${D}E1:E5,${D}F1:F5)`, expect: 2086.647602, src: 'doc', tol: 1e-9 },
  { fn: 'XIRR', formula: `XIRR(${D}E1:E5,${D}F1:F5)`, expect: 0.373362535, src: 'doc', tol: 1e-8 },
  { fn: 'IRR', formula: `IRR(${D}I1:I5)`, expect: -0.021244848, src: 'doc', tol: 1e-7 },
  { fn: 'IRR (6 periods)', formula: `IRR(${D}I1:I6)`, expect: 0.086630948, src: 'doc', tol: 1e-8 },
  { fn: 'MIRR', formula: `MIRR(${D}J1:J6,0.1,0.12)`, expect: mirr([-120000, 39000, 30000, 21000, 37000, 46000], 0.1, 0.12), src: 'calc' },
  { fn: 'PMT', formula: 'PMT(0.08/12,10,10000)', expect: -1037.032089, src: 'doc', tol: 1e-9 },
  { fn: 'IPMT', formula: 'IPMT(0.1/12,1,36,8000)', expect: -66.66666667, src: 'doc', tol: 1e-9 },
  { fn: 'PPMT', formula: 'PPMT(0.1/12,1,24,2000)', expect: -75.62318601, src: 'doc', tol: 1e-9 },
  { fn: 'PV', formula: 'PV(0.08/12,240,500,,0)', expect: -59777.14585, src: 'doc', tol: 1e-9 },
  { fn: 'FV', formula: 'FV(0.06/12,10,-200,-500,1)', expect: 2581.403374, src: 'doc', tol: 1e-9 },
  { fn: 'NPER', formula: 'NPER(0.01,-100,-1000,10000,1)', expect: 59.67386567, src: 'doc', tol: 1e-9 },
  { fn: 'RATE', formula: 'RATE(48,-200,8000)', expect: 0.007701472, src: 'doc', tol: 1e-8 },
  { fn: 'EFFECT', formula: 'EFFECT(0.0525,4)', expect: 0.053542667, src: 'doc', tol: 1e-8 },
  { fn: 'NOMINAL', formula: 'NOMINAL(0.053543,4)', expect: 4 * (Math.pow(1.053543, 1 / 4) - 1), src: 'calc', tol: 1e-14 },
  { fn: 'CUMIPMT', formula: 'CUMIPMT(0.09/12,360,125000,13,24,0)', expect: -11135.23213, src: 'doc', tol: 1e-9 },
  { fn: 'CUMPRINC', formula: 'CUMPRINC(0.09/12,360,125000,13,24,0)', expect: -934.1071234, src: 'doc', tol: 1e-9 },
  { fn: 'SLN', formula: 'SLN(30000,7500,10)', expect: 2250, src: 'doc' },
  { fn: 'DB', formula: 'DB(1000000,100000,6,1,7)', expect: 186083.3333, src: 'doc', tol: 1e-9 },
  { fn: 'DDB', formula: 'DDB(2400,300,3650,1)', expect: 1.315068493, src: 'doc', tol: 1e-9 },
  { fn: 'PRICE', formula: 'PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)', expect: 94.63436162, src: 'doc', tol: 1e-9 },
  { fn: 'YIELD', formula: 'YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,95.04287,100,2,0)', expect: 0.065, src: 'doc', tol: 1e-6 },
  { fn: 'DURATION', formula: 'DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)', expect: 10.9191453, src: 'doc', tol: 1e-8 },
  { fn: 'MDURATION', formula: 'MDURATION(DATE(2008,1,1),DATE(2016,1,1),0.08,0.09,2,1)', expect: 5.73567, src: 'doc', tol: 1e-5 },
  { fn: 'ACCRINT', formula: 'ACCRINT(DATE(2008,3,1),DATE(2008,8,31),DATE(2008,5,1),0.1,1000,2,0)', expect: 16.666667, src: 'doc', tol: 1e-7 },
  { fn: 'TBILLPRICE', formula: 'TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),0.09)', expect: 98.45, src: 'doc', tol: 1e-9 },
  { fn: 'DISC', formula: 'DISC(DATE(2018,1,25),DATE(2018,6,15),97.975,100,1)', expect: 0.052420213, src: 'doc', tol: 1e-8 },
  { fn: 'PDURATION', formula: 'PDURATION(0.025,2000,2200)', expect: 3.859866163, src: 'doc', tol: 1e-9 },
  { fn: 'RRI', formula: 'RRI(96,10000,11000)', expect: 0.0009933, src: 'doc', tol: 1e-4 },
  { fn: 'FVSCHEDULE', formula: 'FVSCHEDULE(1,{0.09,0.11,0.1})', expect: 1.33089, src: 'doc', tol: 1e-9 },
  { fn: 'COUPNCD', formula: 'COUPNCD(DATE(2011,1,25),DATE(2011,11,15),2,1)', expect: serial(2011, 5, 15), src: 'doc' },
  { fn: 'ODDFPRICE', formula: 'ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,1)', expect: 113.597717, src: 'doc', tol: 1e-7 },
  // Existence-only probes (value NOT verified): does the engine know the function at all?
  ...([
    ['VDB', 'VDB(2400,300,10,0,1)'], ['AMORLINC', 'AMORLINC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)'],
    ['YIELDMAT', 'YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2007,11,8),0.0625,100.0123,0)'],
    ['PRICEDISC', 'PRICEDISC(DATE(2008,2,16),DATE(2008,3,1),0.0525,100,2)'], ['YIELDDISC', 'YIELDDISC(DATE(2008,2,16),DATE(2008,3,1),99.795,100,2)'],
    ['TBILLYIELD', 'TBILLYIELD(DATE(2008,3,31),DATE(2008,6,1),98.45)'], ['COUPDAYBS', 'COUPDAYBS(DATE(2011,1,25),DATE(2011,11,15),2,1)'],
    ['ODDLPRICE', 'ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,0.0405,100,2,0)'],
    ['TREND', `INDEX(TREND(${D}B1:B10,${D}A1:A10),1)`], ['GROWTH', `INDEX(GROWTH(${D}B1:B10,${D}A1:A10),1)`],
    ['LOGEST', `INDEX(LOGEST(${D}B1:B10,${D}A1:A10),1)`], ['FREQUENCY', `INDEX(FREQUENCY(${D}A1:A10,{3,6}),1)`],
    ['T.TEST', `T.TEST(${D}A1:A10,${D}B1:B10,2,1)`], ['T.DIST', 'T.DIST(1.5,10,TRUE)'], ['T.INV.2T', 'T.INV.2T(0.05,10)'],
    ['CONFIDENCE.NORM', 'CONFIDENCE.NORM(0.05,2.5,50)'], ['BINOM.DIST', 'BINOM.DIST(6,10,0.5,FALSE)'], ['LOGNORM.DIST', 'LOGNORM.DIST(4,3.5,1.2,TRUE)'],
    ['EXPON.DIST', 'EXPON.DIST(0.2,10,TRUE)'], ['CHISQ.DIST', 'CHISQ.DIST(0.5,1,TRUE)'], ['NORMSDIST (legacy)', 'NORMSDIST(1)'],
    ['STDEVP (legacy)', `STDEVP(${D}A1:A10)`], ['RANK (legacy)', `RANK(7,${D}A1:A10)`], ['PERCENTILE (legacy)', `PERCENTILE(${D}A1:A10,0.5)`],
    ['AVERAGEA', `AVERAGEA(${D}A1:A10)`], ['MODE.SNGL', 'MODE.SNGL(1,2,2,3)'], ['RANK.AVG', `RANK.AVG(7,${D}A1:A10)`],
    ['DSUM', 'DSUM({"k","v";"a",1;"b",2},"v",{"k";"a"})'], ['GETPIVOTDATA', `GETPIVOTDATA("v",${D}A1)`], ['CELL', `CELL("row",${D}A3)`],
    ['N / T', 'N(5)&T("x")'], ['NUMBERVALUE', 'NUMBERVALUE("1.234,5",",",".")'], ['FORMULATEXT', 'FORMULATEXT(A1)'], ['ISFORMULA', 'ISFORMULA(A1)'],
    ['HYPERLINK', 'HYPERLINK("https://example.com","x")'], ['TEXTSPLIT', 'INDEX(TEXTSPLIT("a,b",","),2)'], ['TAKE', 'INDEX(TAKE({1;2;3},2),2)'],
    ['DROP', 'INDEX(DROP({1;2;3},1),1)'], ['CHOOSECOLS', 'INDEX(CHOOSECOLS({1,2,3},2),1)'], ['BYROW', 'INDEX(BYROW({1,2;3,4},LAMBDA(r,SUM(r))),2)'],
    ['MAP', 'INDEX(MAP({1;2},LAMBDA(v,v*2)),2)'], ['REDUCE', 'REDUCE(0,{1,2,3},LAMBDA(a,v,a+v))'], ['SCAN', 'INDEX(SCAN(0,{1,2,3},LAMBDA(a,v,a+v)),3)'],
    ['MAKEARRAY', 'INDEX(MAKEARRAY(2,2,LAMBDA(r,c,r*c)),2,2)'], ['ISOWEEKNUM', 'ISOWEEKNUM(DATE(2024,2,29))'], ['WEEKNUM', 'WEEKNUM(DATE(2024,2,29))'],
    ['DAYS360', 'DAYS360(DATE(2011,1,30),DATE(2011,12,31))'], ['CONVERT', 'CONVERT(1,"lbm","kg")'], ['DOLLAR', 'DOLLAR(1234.567,2)'],
    ['FIXED', 'FIXED(1234.567,1)'], ['WEBSERVICE (external)', 'WEBSERVICE("https://example.com")'], ['STOCKHISTORY (external)', 'STOCKHISTORY("MSFT",DATE(2024,1,2))'],
    ['CUBEVALUE (external)', 'CUBEVALUE("x","y")'], ['RTD (external)', 'RTD("a","","b")'], ['ROUND to negative digits', 'ROUND(1234.5,-2)'],
  ] as Array<[string, string]>).map(([fn, formula]): Case => ({ fn, formula, expect: { any: true }, src: 'any' })),
];

function setupData(e: ReturnType<typeof ironCalcFactory.blank>) {
  e.addSheet('Data');
  const d = e.sheetIndex('Data');
  x.forEach((v, i) => e.setNumber(d, i + 1, 1, v));
  y.forEach((v, i) => e.setNumber(d, i + 1, 2, v));
  cat.forEach((v, i) => e.setText(d, i + 1, 3, v));
  [-10000, 2750, 4250, 3250, 2750].forEach((v, i) => e.setNumber(d, i + 1, 5, v));
  [serial(2008, 1, 1), serial(2008, 3, 1), serial(2008, 10, 30), serial(2009, 2, 15), serial(2009, 4, 1)].forEach((v, i) => e.setNumber(d, i + 1, 6, v));
  ['k1', 'k2', 'k3', 'k4', 'k5'].forEach((v, i) => e.setText(d, i + 1, 7, v));
  [10, 20, 30, 40, 50].forEach((v, i) => e.setNumber(d, i + 1, 8, v));
  [-70000, 12000, 15000, 18000, 21000, 26000].forEach((v, i) => e.setNumber(d, i + 1, 9, v));
  [-120000, 39000, 30000, 21000, 37000, 46000].forEach((v, i) => e.setNumber(d, i + 1, 10, v));
}

type Status = 'supported' | 'present' | 'wrong' | 'unsupported' | 'error';
function check(got: { type: string; value: unknown }, exp: Expect, tol: number, src = 'calc'): boolean {
  if (typeof exp === 'number') {
    if (got.type !== 'number') return false;
    const g = got.value as number;
    if (src === 'doc') {
      // printed value has d decimals; allow half a unit in the last place (+ float slack)
      const half = 0.5 * Math.pow(10, -decimalsOf(exp));
      if (Math.abs(g - exp) <= half * (1 + 1e-9) + 1e-15) return true;
    }
    return Math.abs(g - exp) <= Math.max(tol * Math.abs(exp), 1e-12);
  }
  if (typeof exp === 'string') return got.type === 'string' && got.value === exp;
  if (typeof exp === 'boolean') return got.type === 'boolean' && got.value === exp;
  if ('err' in exp) return got.type === 'error' && got.value === exp.err;
  if ('between' in exp) return got.type === 'number' && (got.value as number) >= exp.between[0] && (got.value as number) <= exp.between[1];
  return got.type !== 'error';
}

const e = ironCalcFactory.blank();
setupData(e);
const p = 0; // first sheet is the probe sheet; each case gets its own row, column A
cases.forEach((c, i) => e.setInput(p, i + 1, 1, '=' + c.formula));
e.evaluate();

const rows: Array<{ c: Case; status: Status; got: string }> = [];
cases.forEach((c, i) => {
  const got = e.getValue(p, i + 1, 1);
  const tol = c.tol ?? (c.src === 'doc' ? 1e-9 : 1e-12);
  let ok = check(got, c.expect, tol, c.src);
  if (ok && c.spill) {
    ok = c.spill.every((s, k) => check(e.getValue(p, i + 1 + k, 1), s, tol));
  }
  let status: Status;
  if (ok && c.src === 'any') status = 'present';
  else if (ok) status = 'supported';
  else if (got.type === 'error' && got.value === '#NAME?') status = 'unsupported';
  else if (got.type === 'error' && !(typeof c.expect === 'object' && 'err' in c.expect)) status = 'error';
  else status = 'wrong';
  rows.push({ c, status, got: got.type === 'empty' ? '(empty)' : String(got.value) });
});
// Spill results may overlap following rows; re-probe spilling cases in isolation.
for (const r of rows) {
  if (!r.c.spill) continue;
  const iso = ironCalcFactory.blank();
  setupData(iso);
  iso.setInput(0, 1, 1, '=' + r.c.formula);
  iso.evaluate();
  const got = iso.getValue(0, 1, 1);
  const ok = check(got, r.c.expect, 1e-12) && r.c.spill.every((s, k) => check(iso.getValue(0, 1 + k, 1), s, 1e-12));
  r.status = ok ? 'supported' : got.value === '#NAME?' ? 'unsupported' : got.type === 'error' ? 'error' : 'wrong';
  r.got = [0, 1, 2].map((k) => String(iso.getValue(0, 1 + k, 1).value)).join(', ');
}

const fmtExp = (v: Expect) => (typeof v === 'object' ? JSON.stringify(v) : JSON.stringify(v));
const counts: Record<Status, number> = { supported: 0, present: 0, wrong: 0, unsupported: 0, error: 0 };
for (const r of rows) counts[r.status]++;
const lines: string[] = [];
lines.push(`| Function | Formula | Expected (source) | Engine result | Status |`);
lines.push(`|---|---|---|---|---|`);
for (const r of rows) {
  lines.push(`| ${r.c.fn} | \`=${r.c.formula.replace(/\|/g, '\\|')}\` | ${fmtExp(r.c.expect)} (${r.c.src}) | ${r.got.replace(/\|/g, '\\|')} | ${r.status === 'supported' ? 'supported' : '**' + r.status + '**'} |`);
}
console.log(lines.join('\n'));
console.log(`\nTotal ${rows.length}: supported ${counts.supported}, present-unverified ${counts.present}, wrong ${counts.wrong}, unsupported ${counts.unsupported}, error ${counts.error}`);

const here = dirname(fileURLToPath(import.meta.url));
const md = `# Function coverage: IronCalc ${'0.9.1'} (via @ironcalc/nodejs)

Generated by \`pnpm --filter @app/calc-core spike\` (scripts/spike-functions.ts) on ${new Date().toISOString().slice(0, 10)}.

Expected values are independent of the engine: **doc** = the worked example in Microsoft's Excel
documentation (rounded there, so compared at the tolerance shown in the script), **calc** = computed
in plain JavaScript in the script. Status: **supported** = matches; **wrong** = returns a value that
differs; **unsupported** = \`#NAME?\` (function unknown to the engine); **error** = returns an
unexpected error value; **present** = existence-only probe (\`any\`): the engine knows the function and returned a non-error,
but the value was not checked.

**Summary: ${rows.length} probes: ${counts.supported} supported (value verified), ${counts.present} present (existence only, value not verified), ${counts.wrong} wrong, ${counts.unsupported} unsupported, ${counts.error} error.**

${lines.join('\n')}
`;
writeFileSync(join(here, '..', 'FUNCTION-COVERAGE.md'), md);
e.close();
process.exit(0);
