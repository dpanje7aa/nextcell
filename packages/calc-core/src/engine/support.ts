import type { Engine, EngineFactory } from './engine.js';

/**
 * Asks the engine whether it knows a function, by evaluating =NAME() in a
 * scratch workbook: unknown functions evaluate to #NAME?, known ones to a value
 * or an argument-count error. Results are memoised per engine factory.
 */
const cache = new WeakMap<EngineFactory, Map<string, boolean>>();
const scratch = new WeakMap<EngineFactory, Engine>();

export function functionsSupported(factory: EngineFactory, names: Iterable<string>): Map<string, boolean> {
  let memo = cache.get(factory);
  if (!memo) cache.set(factory, (memo = new Map()));
  const todo = [...new Set(names)].filter((n) => !memo!.has(n));
  if (todo.length) {
    let e = scratch.get(factory);
    if (!e) scratch.set(factory, (e = factory.blank()));
    todo.forEach((n, i) => {
      // Names that are not valid identifiers can't be probed; treat as unsupported.
      if (!/^[A-Z_][A-Z0-9_.]*$/i.test(n)) return;
      e!.setInput(0, i + 1, 1, `=${n}()`);
    });
    e.evaluate();
    todo.forEach((n, i) => {
      if (!/^[A-Z_][A-Z0-9_.]*$/i.test(n)) { memo!.set(n, false); return; }
      const v = e!.getValue(0, i + 1, 1);
      memo!.set(n, !(v.type === 'error' && v.value === '#NAME?'));
      e!.clear(0, i + 1, 1);
    });
  }
  const out = new Map<string, boolean>();
  for (const n of names) out.set(n, memo.get(n) ?? false);
  return out;
}

/** Functions Excel evaluates that no in-process engine can (data tables, cube/RTD/web). */
export const ALWAYS_UNSUPPORTED = new Set(['TABLE', 'GETPIVOTDATA', 'CUBEVALUE', 'CUBEMEMBER', 'CUBESET', 'CUBERANKEDMEMBER', 'CUBEKPIMEMBER', 'CUBEMEMBERPROPERTY', 'CUBESETCOUNT', 'RTD', 'WEBSERVICE', 'STOCKHISTORY', 'FILTERXML', 'CALL', 'REGISTER.ID']);
