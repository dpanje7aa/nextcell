import { execFileSync, spawnSync } from 'node:child_process';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { createCalcCore } from '../src/index.js';
import { formatCell } from '../src/refs.js';
import { numbersMatch } from '../src/values.js';
import { readXlsx } from '../src/xlsx/reader.js';
import { fx, tempDir } from './helpers/paths.js';

const core = createCalcCore();
const dir = tempDir();

interface PyOut {
  cells: Array<{ sheet: string; ref: string; type: string; value: unknown }>;
  unsupported: Array<{ sheet: string; ref: string; reason: string }>;
}

function runPython(script: string, name: string, args: string[] = []): PyOut {
  const file = join(dir, `${name}.py`);
  writeFileSync(file, script);
  // -I: isolated mode, no user site-packages or environment; standard library only
  return JSON.parse(execFileSync('python3', ['-I', file, ...args], { maxBuffer: 1 << 28 }).toString());
}

/** Compare the exported script against EXCEL's cached values for every cell whose parity status is 'match'. */
async function checkAgainstExcel(parts: string[]) {
  const file = fx(...parts);
  const wb = await core.loadWorkbook(file);
  const report = wb.parityReport();
  const notMatch = new Set(report.issues.map((i) => `${i.sheet}!${i.ref}`));
  const out = runPython(wb.exportPython(), parts.at(-1)!.replace(/\W/g, '_'));
  const py = new Map(out.cells.map((c) => [`${c.sheet}!${c.ref}`, c]));
  const unsupported = new Set(out.unsupported.map((c) => `${c.sheet}!${c.ref}`));
  const raw = readXlsx(file);
  let compared = 0, wrong = 0, unsup = 0;
  const examples: string[] = [];
  for (const s of raw.sheets) {
    for (const c of s.cells.values()) {
      const key = `${s.name}!${formatCell(c.row, c.col)}`;
      // Array formula cells (top-left and the rest of the range) are parity cells too; the
      // export must report them as unsupported, never as a value.
      if (!(c.formula || c.inArrayOf) || notMatch.has(key) || !c.cached) continue;
      const p = py.get(key);
      if (!p) { if (unsupported.has(key)) unsup++; else wrong++; continue; }
      compared++;
      const cached = c.cached;
      const same = p.type === cached.type && (cached.type === 'number' ? numbersMatch(p.value as number, cached.value as number) : p.value === cached.value);
      if (!same) { wrong++; if (examples.length < 5) examples.push(`${key} excel=${JSON.stringify(cached.value)} py=${JSON.stringify(p.value)}`); }
    }
  }
  wb.close();
  return { matchCells: report.counts.match, compared, wrong, unsup, examples };
}

describe('Python export (milestone 8)', () => {
  it('python3 is available', () => {
    expect(spawnSync('python3', ['--version']).status).toBe(0);
  });

  it.each([
    ['damodaran', 'capstru.xlsx'],
    ['damodaran', 'fcffginzu.xlsx'],
    ['damodaran', 'fcffsimpleginzu.xlsx'],
    ['apache-poi', '57181.xlsm'],
    ['synthetic-model.xlsx'],
  ])('python3 -I reproduces Excel cached values on every match cell: %s %s', async (...parts) => {
    const p = parts.length === 1 ? ['synthetic', parts[0]!] : ['external', ...parts];
    const r = await checkAgainstExcel(p);
    console.log(`python export ${p.at(-1)}: compared=${r.compared} unsupported=${r.unsup} wrong=${r.wrong} of ${r.matchCells} match cells`);
    expect(r.examples).toEqual([]);
    expect(r.wrong).toBe(0);
    if (p[1] === 'damodaran' || p[0] === 'synthetic') expect(r.compared).toBe(r.matchCells);
    else expect(r.compared + r.unsup).toBe(r.matchCells);
  });

  it('the script is standalone: inputs can be overridden and dependents recompute', async () => {
    const wb = await core.loadWorkbook(fx('synthetic', 'synthetic-model.xlsx'));
    const script = wb.exportPython();
    expect(script).not.toMatch(/^\s*(import|from)\s+(?!(math|json|sys|decimal|datetime|threading|re|calendar|functools)\b)/m);
    const out = runPython(script, 'override', ['--set', 'Inputs!B5=1100']);
    const get = (s: string, r: string) => out.cells.find((c) => c.sheet === s && c.ref === r)?.value;
    expect(get('Calc', 'A2')).toBe(2500);
    expect(get('Report', 'A4')).toBe('Total: 2500');
    wb.close();
  });

  it('cells using functions the exporter cannot express are reported, not guessed', async () => {
    const wb = await core.loadWorkbook(fx('synthetic', 'synthetic-statuses.xlsx'));
    const out = runPython(wb.exportPython(), 'statuses');
    const unsup = new Map(out.unsupported.map((u) => [u.ref, u.reason]));
    expect(unsup.get('A2')).toMatch(/NOW|volatile/i);
    expect(unsup.get('A5')).toMatch(/STOCKHISTORY/);
    expect(unsup.get('A9')).toMatch(/MYUDF/i);
    expect(out.cells.find((c) => c.ref === 'A8')?.value).toBe(10);
    expect(out.cells.some((c) => c.ref === 'A10')).toBe(false); // downstream of an unsupported cell
    wb.close();
  });
});
