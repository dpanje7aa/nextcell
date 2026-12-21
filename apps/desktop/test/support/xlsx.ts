/** Test helper: rewrite text inside an xlsx (e.g. relabel a row) to simulate the file being changed. */
import { readFileSync, writeFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

export function rewriteXlsx(src: string, dest: string, part: string, edit: (xml: string) => string): void {
  const files = unzipSync(readFileSync(src));
  if (!files[part]) throw new Error(`${part} not in ${src}`);
  const before = strFromU8(files[part]);
  const after = edit(before);
  if (after === before) throw new Error(`edit changed nothing in ${part}`);
  files[part] = strToU8(after);
  writeFileSync(dest, zipSync(files));
}
