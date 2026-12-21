import { resolve } from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: { alias: { '@shared': resolve(import.meta.dirname, 'src/shared'), '@contract': resolve(import.meta.dirname, '../../packages/calc-core/src/contract.ts'), '@app/calc-core': resolve(import.meta.dirname, '../../packages/calc-core/src/index.ts') } },
  test: { include: ['test/unit/**/*.test.ts'], environment: 'node', testTimeout: 20000 },
});
