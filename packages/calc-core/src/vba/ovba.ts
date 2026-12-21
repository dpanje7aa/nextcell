/**
 * MS-OVBA: decompression (section 2.4.1) and the parts of the dir stream
 * (section 2.3.4.2) needed to locate module source code in vbaProject.bin.
 * Pure JavaScript; nothing in the project is executed.
 */
import { createRequire } from 'node:module';

type CfbModule = typeof import('cfb');
const require = createRequire(import.meta.url);
const CFB = require('cfb') as CfbModule;

export function decompress(data: Uint8Array, start = 0): Uint8Array {
  if (data[start] !== 0x01) throw new Error('Invalid MS-OVBA compressed container signature');
  const out: number[] = [];
  let pos = start + 1;
  while (pos < data.length) {
    if (pos + 2 > data.length) break;
    const header = data[pos]! | (data[pos + 1]! << 8);
    const chunkSize = (header & 0x0fff) + 3;
    const compressed = (header & 0x8000) !== 0;
    const chunkEnd = Math.min(pos + chunkSize, data.length);
    pos += 2;
    const chunkStart = out.length;
    if (!compressed) {
      for (let i = 0; i < 4096 && pos < data.length; i++) out.push(data[pos++]!);
      continue;
    }
    while (pos < chunkEnd) {
      const flags = data[pos++]!;
      for (let bit = 0; bit < 8 && pos < chunkEnd; bit++) {
        if ((flags & (1 << bit)) === 0) {
          out.push(data[pos++]!);
        } else {
          if (pos + 1 >= data.length) { pos = chunkEnd; break; }
          const token = data[pos]! | (data[pos + 1]! << 8);
          pos += 2;
          const difference = out.length - chunkStart;
          let bitCount = 4;
          while ((1 << bitCount) < difference) bitCount++;
          if (bitCount < 4) bitCount = 4;
          const lengthMask = 0xffff >> bitCount;
          const offsetMask = ~lengthMask & 0xffff;
          const length = (token & lengthMask) + 3;
          const offset = ((token & offsetMask) >> (16 - bitCount)) + 1;
          const copyFrom = out.length - offset;
          if (copyFrom < 0) throw new Error('Invalid MS-OVBA copy token');
          for (let i = 0; i < length; i++) out.push(out[copyFrom + i]!);
        }
      }
    }
    pos = chunkEnd;
  }
  return Uint8Array.from(out);
}

export interface DirModule {
  name: string;
  streamName: string;
  offset: number;
  /** 0x21 procedural (standard) module, 0x22 document/class/form module */
  type: 'procedural' | 'other';
  readonly?: boolean;
  private?: boolean;
}

export interface DirInfo {
  codePage: number;
  projectName: string;
  modules: DirModule[];
}

function decodeText(bytes: Uint8Array, codePage: number): string {
  const label = codePage === 65001 ? 'utf-8' : codePage === 1200 ? 'utf-16le' : `windows-${codePage}`;
  try {
    return new TextDecoder(label).decode(bytes);
  } catch {
    return new TextDecoder('latin1').decode(bytes);
  }
}

export function parseDirStream(dir: Uint8Array): DirInfo {
  const view = new DataView(dir.buffer, dir.byteOffset, dir.byteLength);
  let pos = 0;
  let codePage = 1252;
  let projectName = '';
  const modules: DirModule[] = [];
  let cur: Partial<DirModule> | null = null;
  while (pos + 6 <= dir.length) {
    const id = view.getUint16(pos, true);
    let size = view.getUint32(pos + 2, true);
    pos += 6;
    if (id === 0x0009) size = 6; // PROJECTVERSION: size field is 4 but 6 bytes follow
    const data = dir.subarray(pos, pos + size);
    pos += size;
    switch (id) {
      case 0x0003: codePage = data[0]! | (data[1]! << 8); break;
      case 0x0004: projectName = decodeText(data, codePage); break;
      case 0x0019: cur = { name: decodeText(data, codePage), type: 'procedural' }; break;
      case 0x0047: if (cur) cur.name = decodeText(data, 1200); break;
      case 0x001a: if (cur) cur.streamName = decodeText(data, codePage); break;
      case 0x0032: if (cur) cur.streamName = decodeText(data, 1200); break;
      case 0x0031: if (cur) cur.offset = view.getUint32(pos - size, true); break;
      case 0x0021: if (cur) cur.type = 'procedural'; break;
      case 0x0022: if (cur) cur.type = 'other'; break;
      case 0x0025: if (cur) cur.readonly = true; break;
      case 0x0028: if (cur) cur.private = true; break;
      case 0x002b:
        if (cur && cur.name !== undefined) {
          modules.push({ name: cur.name, streamName: cur.streamName ?? cur.name, offset: cur.offset ?? 0, type: cur.type ?? 'procedural', readonly: cur.readonly, private: cur.private });
        }
        cur = null;
        break;
      default: break;
    }
  }
  return { codePage, projectName, modules };
}

export interface ExtractedModule {
  name: string;
  streamName: string;
  type: 'procedural' | 'other';
  source: string;
}

export interface ExtractedProject {
  projectName: string;
  codePage: number;
  modules: ExtractedModule[];
  /** Raw PROJECT stream text (module kinds: Module=, Class=, BaseClass=, Document=). */
  projectStream: string;
}

/** Extract module sources from a vbaProject.bin (CFB) without executing anything. */
export function extractVbaProject(bin: Uint8Array): ExtractedProject {
  const cfb = CFB.read(bin, { type: 'array' as never });
  const entries = cfb.FullPaths.map((p, i) => ({ path: p, entry: cfb.FileIndex[i]! }));
  const findStream = (suffix: string) => {
    const lower = suffix.toLowerCase();
    return entries.find((e) => e.path.toLowerCase().endsWith('/' + lower) && e.entry.type === 2);
  };
  const dirEntry = findStream('VBA/dir');
  if (!dirEntry || !dirEntry.entry.content) throw new Error('vbaProject.bin has no VBA/dir stream');
  const dirInfo = parseDirStream(decompress(toU8(dirEntry.entry.content)));
  const vbaDirPath = dirEntry.path.slice(0, dirEntry.path.length - 'dir'.length);
  const modules: ExtractedModule[] = [];
  for (const m of dirInfo.modules) {
    const s = entries.find((e) => e.path.toLowerCase() === (vbaDirPath + m.streamName).toLowerCase() && e.entry.type === 2);
    let source = '';
    if (s?.entry.content) {
      try {
        source = decodeText(decompress(toU8(s.entry.content), m.offset), dirInfo.codePage);
      } catch (e) {
        source = `' calc-core: could not decompress module source: ${(e as Error).message}`;
      }
    }
    modules.push({ name: m.name, streamName: m.streamName, type: m.type, source: source.replace(/\r\n?/g, '\n') });
  }
  const proj = findStream('PROJECT');
  const projectStream = proj?.entry.content ? decodeText(toU8(proj.entry.content), dirInfo.codePage) : '';
  return { projectName: dirInfo.projectName, codePage: dirInfo.codePage, modules, projectStream };
}

function toU8(c: unknown): Uint8Array {
  if (c instanceof Uint8Array) return c;
  return Uint8Array.from(c as number[]);
}
