import { describe, expect, it } from 'vitest';
import { analyzeFormula } from '../src/formula/analyze.js';
import { functionNames, parseFormula } from '../src/formula/parser.js';
import { normaliseDialect } from '../src/formula/rewrite.js';
import { shiftFormula, tokenize } from '../src/formula/tokenizer.js';

describe('formula tokenizer / parser', () => {
  it('parses references, sheet prefixes and names', () => {
    const t = tokenize("SUM('My Sheet'!A1:B2,Sheet2!$C$3,Rate)+[1]Ext!A1");
    const refs = t.filter((x) => x.type === 'ref');
    expect(refs.map((r) => r.prefix?.sheet)).toEqual(['My Sheet', 'Sheet2', 'Ext']);
    expect(refs[2]!.prefix?.external).toBe('1');
    expect(t.find((x) => x.type === 'name')?.raw).toBe('Rate');
  });

  it('distinguishes cell refs from names and functions', () => {
    const t = tokenize('LOG10(TAX2019)+Rate_2+A:A+3:5');
    expect(t[0]!.type).toBe('func');
    expect(t.filter((x) => x.type === 'ref').map((x) => x.ref!.kind)).toEqual(['cell', 'cols', 'rows']);
    expect(t.filter((x) => x.type === 'name').map((x) => x.raw)).toEqual(['Rate_2']);
  });

  it('applies Excel operator precedence (-2^2 = 4, 2+3*4 = 14)', () => {
    const n = parseFormula('-2^2');
    expect(n.type).toBe('binary');
    const m = parseFormula('2+3*4');
    expect(m.type === 'binary' && m.op).toBe('+');
  });

  it('strips _xlfn prefixes and collects function names', () => {
    expect([...functionNames(parseFormula('_xlfn.STDEV.S(A1:A3)+_xlfn._xlws.FILTER(A1:A3,B1:B3)+IF(1,2)'))].sort()).toEqual(['FILTER', 'IF', 'STDEV.S']);
  });

  it('translates shared formulas like Excel (relative parts move, absolute stay)', () => {
    expect(shiftFormula('Inputs!B5*2+$A$1+A$1+$A1', 2, 1)).toBe('Inputs!C7*2+$A$1+B$1+$A3');
    expect(shiftFormula('SUM(A:A)+1:1', 1, 1)).toBe('SUM(B:B)+2:2');
    expect(shiftFormula('A1', -1, 0)).toBe('#REF!');
  });

  it('converts _xlfn.SINGLE / ANCHORARRAY to @ and #', () => {
    expect(normaliseDialect('_xlfn.SINGLE(A1:A3)+SUM(_xlfn.ANCHORARRAY(C1))')).toBe('@A1:A3+SUM(C1#)');
  });

  it('marks OFFSET/INDIRECT dynamic and NOW volatile; resolves names', () => {
    const ctx = { sheetNames: ['S1', 'S2'], names: [{ name: 'Rate', refersTo: 'S2!$B$1', scope: null }], tables: [] };
    const a = analyzeFormula('OFFSET(A1,1,1)+Rate+NOW()', 0, ctx);
    expect(a.dynamic).toBe(true);
    expect(a.volatile).toBe(true);
    expect(a.areas).toContainEqual({ sheet: 1, r1: 1, c1: 2, r2: 1, c2: 2 });
  });
});
