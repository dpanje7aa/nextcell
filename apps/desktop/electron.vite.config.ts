import { resolve } from 'node:path';
import { defineConfig } from 'electron-vite';
import react from '@vitejs/plugin-react';

export default defineConfig({
  main: {
    build: {
      // @app/calc-core stays external: the engine child process (coreWorker)
      // imports its built dist/ at runtime, which loads the native IronCalc addon.
      rollupOptions: {
        input: {
          index: resolve(import.meta.dirname, 'src/main/index.ts'),
          coreWorker: resolve(import.meta.dirname, 'src/main/core/worker.ts'),
        },
      },
    },
    resolve: {
      alias: {
        '@shared': resolve(import.meta.dirname, 'src/shared'),
        '@contract': resolve(import.meta.dirname, '../../packages/calc-core/src/contract.ts'),
      },
    },
  },
  preload: {
    build: {
      rollupOptions: {
        input: { index: resolve(import.meta.dirname, 'src/preload/index.ts') },
        output: { format: 'cjs', entryFileNames: '[name].cjs' },
      },
    },
    resolve: { alias: { '@shared': resolve(import.meta.dirname, 'src/shared'), '@contract': resolve(import.meta.dirname, '../../packages/calc-core/src/contract.ts') } },
  },
  renderer: {
    root: resolve(import.meta.dirname, 'src/renderer'),
    build: { rollupOptions: { input: { index: resolve(import.meta.dirname, 'src/renderer/index.html') } } },
    resolve: { alias: { '@shared': resolve(import.meta.dirname, 'src/shared'), '@contract': resolve(import.meta.dirname, '../../packages/calc-core/src/contract.ts') } },
    plugins: [react()],
  },
});
