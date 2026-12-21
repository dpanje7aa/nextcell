/**
 * Writes the SYNTHETIC fixtures to fixtures/synthetic/. Their cached values are
 * hand-computed (see test/helpers/synthetic.ts), never produced by Excel.
 * Run: pnpm --filter @app/calc-core exec tsx scripts/make-synthetic-fixtures.ts
 */
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { circularWorkbook, modelWorkbook, statusWorkbook, udfWorkbook } from '../test/helpers/synthetic.js';
import { buildXlsx } from '../test/helpers/xlsx-builder.js';

const out = join(dirname(fileURLToPath(import.meta.url)), '..', '..', '..', 'fixtures', 'synthetic');
mkdirSync(out, { recursive: true });
const files: Record<string, Uint8Array> = {
  'synthetic-model.xlsx': buildXlsx(modelWorkbook()),
  'synthetic-model-corrupt-formula-cache.xlsx': buildXlsx(modelWorkbook({ corruptFormula: { sheet: 'Calc', ref: 'A2', v: 1501 } })),
  'synthetic-model-corrupt-input.xlsx': buildXlsx(modelWorkbook({ corruptInput: { sheet: 'Inputs', ref: 'B3', v: 20000 } })),
  'synthetic-statuses.xlsx': buildXlsx(statusWorkbook()),
  'synthetic-udf.xlsm': buildXlsx(udfWorkbook()),
  'synthetic-circular.xlsx': buildXlsx(circularWorkbook()),
};
for (const [name, bytes] of Object.entries(files)) {
  writeFileSync(join(out, name), bytes);
  console.log('wrote', name, bytes.length, 'bytes');
}
