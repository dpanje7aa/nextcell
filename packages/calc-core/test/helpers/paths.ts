import { mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

export const FIXTURES = join(dirname(fileURLToPath(import.meta.url)), '..', '..', '..', '..', 'fixtures');
export const fx = (...p: string[]) => join(FIXTURES, ...p);
export const tempDir = () => mkdtempSync(join(tmpdir(), 'calc-core-test-'));
