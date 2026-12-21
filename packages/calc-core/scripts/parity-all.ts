/**
 * Runs the parity report over every fixture and prints a summary table.
 * Usage: pnpm --filter @app/calc-core exec tsx scripts/parity-all.ts [filter] [--issues N]
 */
import { execSync } from 'node:child_process';
import { dirname, join, relative } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createCalcCore } from '../src/index.js';

const here = dirname(fileURLToPath(import.meta.url));
const root = join(here, '..', '..', '..', 'fixtures');
const filter = process.argv[2] && !process.argv[2].startsWith('--') ? process.argv[2] : '';
const nIssues = process.argv.includes('--issues') ? Number(process.argv[process.argv.indexOf('--issues') + 1]) : 0;
const files = execSync(`find "${root}" -name "*.xls[xm]"`).toString().trim().split('\n').filter((f) => f.includes(filter)).sort();
const core = createCalcCore();
let tot = 0, totMatch = 0;
for (const f of files) {
  const t = Date.now();
  try {
    const wb = await core.loadWorkbook(f);
    const rep = wb.parityReport();
    const c = rep.counts;
    tot += rep.totalFormulaCells;
    totMatch += c.match;
    const comparable = rep.totalFormulaCells;
    const pct = comparable ? ((100 * c.match) / comparable).toFixed(1) : '-';
    console.log(`${relative(root, f)}\tformulas=${rep.totalFormulaCells}\tmatch=${c.match} (${pct}%)\tmismatch=${c.mismatch}\tno-cache=${c['no-cache']}\tvolatile=${c.volatile}\tunsupported=${c['unsupported-fn']}\texternal=${c['external-link']}\troots=${rep.rootCauses?.length}\tunsupFns=${rep.unsupportedFunctions.join(',')}\t${Date.now() - t}ms`);
    if (nIssues) {
      const roots = rep.issues.filter((i) => i.status === 'mismatch' && !i.rootCause).slice(0, nIssues);
      for (const i of roots) console.log(`   ROOT ${i.sheet}!${i.ref} ${i.formula} cached=${JSON.stringify(i.cached)} computed=${JSON.stringify(i.computed)} ${i.detail ?? ''}`);
    }
    wb.close();
  } catch (e) {
    console.log(`${relative(root, f)}\tERROR ${(e as Error).stack}`);
  }
}
console.log(`TOTAL formulas=${tot} match=${totMatch}`);
