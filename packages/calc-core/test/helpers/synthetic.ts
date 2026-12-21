/**
 * Specifications of the SYNTHETIC fixtures. Cached values are computed here by
 * hand (plain JavaScript arithmetic), not by any spreadsheet engine.
 */
import { buildVbaProject } from './vba-builder.js';
import type { SynthCell, SynthWorkbook } from './xlsx-builder.js';

export const MODEL = (() => {
  const rate = 0.08, years = 5, principal = 10000;
  const flows = [100, 200, 300, 400, 500];
  const fvCalc = principal * Math.pow(1 + rate, years);
  const total = flows.reduce((a, b) => a + b, 0);
  const r = rate / 12, n = years * 12, g = Math.pow(1 + r, n);
  const pmt = -(r * (-principal * g)) / (g - 1);
  return { rate, years, principal, flows, fvCalc, total, interest: total * rate, pmt, doubled: flows.map((x) => x * 2) };
})();

export interface ModelOptions {
  /** Overwrite the cached value of one formula cell, e.g. { sheet: 'Calc', ref: 'A2', v: 1501 } */
  corruptFormula?: { sheet: string; ref: string; v: number };
  /** Overwrite one input constant, e.g. { sheet: 'Inputs', ref: 'B3', v: 20000 } */
  corruptInput?: { sheet: string; ref: string; v: number };
}

export function modelWorkbook(opts: ModelOptions = {}): SynthWorkbook {
  const m = MODEL;
  const inputs: SynthCell[] = [
    { ref: 'A1', v: 'Rate' }, { ref: 'B1', v: m.rate },
    { ref: 'A2', v: 'Years' }, { ref: 'B2', v: m.years },
    { ref: 'A3', v: 'Principal' }, { ref: 'B3', v: m.principal },
    ...m.flows.flatMap((x, i): SynthCell[] => [{ ref: `A${5 + i}`, v: `Flow ${i + 1}` }, { ref: `B${5 + i}`, v: x }]),
  ];
  const calc: SynthCell[] = [
    { ref: 'A1', f: 'Inputs!B3*(1+Inputs!B1)^Inputs!B2', v: m.fvCalc },
    { ref: 'A2', f: 'SUM(Inputs!B5:B9)', v: m.total },
    { ref: 'A3', f: 'A2*Rate', v: m.interest },
    { ref: 'B1', f: 'Inputs!B5*2', shared: { si: 0, ref: 'B1:B5' }, v: m.doubled[0] },
    { ref: 'B2', shared: { si: 0 }, v: m.doubled[1] },
    { ref: 'B3', shared: { si: 0 }, v: m.doubled[2] },
    { ref: 'B4', shared: { si: 0 }, v: m.doubled[3] },
    { ref: 'B5', shared: { si: 0 }, v: m.doubled[4] },
    { ref: 'C1', f: 'IF(A2>1000,"big","small")', v: 'big' },
    { ref: 'C2', f: 'A2>1000', v: true },
    { ref: 'C3', f: '1/0', v: { error: '#DIV/0!' } },
    { ref: 'C4', f: 'IFERROR(C3,0)', v: 0 },
    { ref: 'C5', f: 'PMT(Inputs!B1/12,Inputs!B2*12,-Inputs!B3)', v: m.pmt },
    { ref: 'C6', f: 'VLOOKUP(2,Table!A1:B3,2,FALSE)', v: 'two' },
  ];
  const report: SynthCell[] = [
    { ref: 'A1', f: 'Calc!A1+Calc!A3', v: m.fvCalc + m.interest },
    { ref: 'A2', f: 'ROUND(Calc!C5,2)', v: Math.round(m.pmt * 100) / 100 },
    { ref: 'A3', f: 'Calc!B5/Total', v: m.doubled[4]! / m.total },
    { ref: 'A4', f: '"Total: "&Calc!A2', v: `Total: ${m.total}` },
    { ref: 'A5', f: 'SUMPRODUCT(Calc!B1:B5,Inputs!B5:B9)', v: m.flows.reduce((s, x) => s + 2 * x * x, 0) },
    { ref: 'A6', f: 'AVERAGE(Calc!B1:B5)', v: m.doubled.reduce((a, b) => a + b, 0) / 5 },
    { ref: 'A7', f: 'MAX(Calc!B1:B5)-MIN(Calc!B1:B5)', v: 800 },
    { ref: 'A8', f: 'IF(A3>0.5,Calc!C6,"no")', v: 'two' },
    { ref: 'A9', f: 'COUNTIF(Inputs!B5:B9,">250")', v: 3 },
    { ref: 'A10', f: 'INDEX(Inputs!B5:B9,MATCH(300,Inputs!B5:B9,0))', v: 300 },
  ];
  const table: SynthCell[] = [
    { ref: 'A1', v: 1 }, { ref: 'B1', v: 'one' },
    { ref: 'A2', v: 2 }, { ref: 'B2', v: 'two' },
    { ref: 'A3', v: 3 }, { ref: 'B3', v: 'three' },
  ];
  const sheets = { Inputs: inputs, Calc: calc, Report: report, Table: table };
  for (const c of [opts.corruptFormula, opts.corruptInput]) {
    if (!c) continue;
    const cell = sheets[c.sheet as keyof typeof sheets].find((x) => x.ref === c.ref);
    if (!cell) throw new Error(`no cell ${c.sheet}!${c.ref}`);
    cell.v = c.v;
  }
  return {
    sheets: Object.entries(sheets).map(([name, cells]) => ({ name, cells })),
    names: [{ name: 'Rate', refersTo: 'Inputs!$B$1' }, { name: 'Total', refersTo: 'Calc!$A$2' }],
  };
}

/** One cell per parity status. */
export function statusWorkbook(): SynthWorkbook {
  return {
    sheets: [{
      name: 'Sheet1',
      cells: [
        { ref: 'A1', v: 5 },
        { ref: 'A2', f: 'NOW()', v: 46000.5 }, // volatile
        { ref: 'A3', f: 'A2+1', v: 46001.5 }, // volatile (propagated)
        { ref: 'A4', f: '[1]Data!A1*2', v: 14 }, // external-link
        { ref: 'A5', f: '_xlfn.STOCKHISTORY("MSFT",1)', v: { error: '#BUSY!' } }, // unsupported-fn
        { ref: 'A6', f: 'A1*3' }, // no-cache
        { ref: 'A7', f: 'OFFSET(A1,0,0)', v: 5 }, // volatile (dynamic)
        { ref: 'A8', f: 'A1*2', v: 10 }, // match
        { ref: 'A9', f: '_xludf.MYUDF(A1)+1', v: 6 }, // unsupported-fn (unregistered UDF)
        { ref: 'A10', f: 'A8+A9', v: 16 }, // mismatch caused upstream by the unsupported cell
      ],
    }],
    externalLinks: [{ target: 'other-book.xlsx', sheet: 'Data', cells: { A1: 7 } }],
  };
}

export const UDF_VBA = {
  module1: [
    'Public Function AddTax(x)',
    '    AddTax = x * Helper()',
    'End Function',
    '',
    'Private Function Helper()',
    '    Helper = 1.2',
    'End Function',
    '',
    'Sub RefreshAll()',
    '    Application.CalculateFull',
    'End Sub',
  ].join('\n'),
  module2: [
    'Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long',
    '',
    'Sub EmailReport()',
    '    Dim o As Object',
    '    Set o = CreateObject("Outlook.Application")',
    '    o.CreateItem(0).Send',
    'End Sub',
    '',
    'Public Function Ticks()',
    '    Ticks = GetTickCount()',
    'End Function',
    '',
    'Public Function ReadConfig(p)',
    '    Open p For Input As #1',
    '    Line Input #1, ReadConfig',
    '    Close #1',
    'End Function',
    '',
    'Sub Rebuild()',
    "    ' calls an external procedure, so it is external too",
    '    EmailReport',
    'End Sub',
  ].join('\n'),
  thisWorkbook: ['Private Sub Workbook_Open()', '    Sheet1.Range("A1").Value = 100', 'End Sub'].join('\n'),
};

export function udfWorkbook(): SynthWorkbook {
  return {
    sheets: [{
      name: 'Sheet1',
      cells: [
        { ref: 'A1', v: 100 },
        { ref: 'B1', f: 'AddTax(A1)', v: 120 },
        { ref: 'C1', f: 'B1+AddTax(A1*2)+5', v: 365 },
        { ref: 'D1', f: 'SUM(B1:C1)', v: 485 },
        { ref: 'E1', f: 'A1*2', v: 200 },
      ],
    }],
    vbaProject: buildVbaProject([
      { name: 'ThisWorkbook', type: 'document', source: UDF_VBA.thisWorkbook },
      { name: 'Module1', type: 'standard', source: UDF_VBA.module1 },
      { name: 'Module2', type: 'standard', source: UDF_VBA.module2 },
    ]),
  };
}

/** Circular reference resolved by iterative calculation: interest depends on the average balance. */
export function circularWorkbook(): SynthWorkbook {
  // B3 = interest = rate * (opening + closing)/2 ; B4 = closing = opening + interest
  // => interest = rate * (2*opening + interest)/2 => interest = rate*opening / (1 - rate/2)
  const opening = 1000, rate = 0.1;
  const interest = (rate * opening) / (1 - rate / 2);
  return {
    iterate: true,
    sheets: [{
      name: 'Loan',
      cells: [
        { ref: 'A1', v: 'Opening' }, { ref: 'B1', v: opening },
        { ref: 'A2', v: 'Rate' }, { ref: 'B2', v: rate },
        { ref: 'A3', v: 'Interest' }, { ref: 'B3', f: 'B2*(B1+B4)/2', v: interest },
        { ref: 'A4', v: 'Closing' }, { ref: 'B4', f: 'B1+B3', v: opening + interest },
        { ref: 'B5', f: 'B4*2', v: (opening + interest) * 2 },
      ],
    }],
  };
}
