/**
 * Builds a minimal vbaProject.bin (MS-CFB + MS-OVBA) for synthetic test fixtures.
 * Compression uses literal tokens only, which is valid MS-OVBA.
 */
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const CFB = require('cfb') as typeof import('cfb');

export function compressLiteral(data: Uint8Array): Uint8Array {
  const out: number[] = [0x01];
  for (let start = 0; start < data.length || start === 0; start += 4096) {
    const chunk = data.subarray(start, Math.min(start + 4096, data.length));
    if (chunk.length > 3000) {
      // too long for an all-literal compressed chunk: store it uncompressed (must be 4096 bytes)
      if (chunk.length !== 4096) throw new Error('synthetic VBA source chunk too large');
      const header = (4096 + 2 - 3) | (0b011 << 12);
      out.push(header & 0xff, header >> 8, ...chunk);
      continue;
    }
    const body: number[] = [];
    for (let i = 0; i < chunk.length; i += 8) {
      body.push(0x00);
      for (let k = i; k < Math.min(i + 8, chunk.length); k++) body.push(chunk[k]!);
    }
    const size = body.length + 2;
    const header = ((size - 3) & 0x0fff) | (0b011 << 12) | 0x8000;
    out.push(header & 0xff, header >> 8, ...body);
    if (data.length === 0) break;
  }
  return Uint8Array.from(out);
}

function rec(id: number, data: Uint8Array): number[] {
  const out = [id & 0xff, id >> 8, data.length & 0xff, (data.length >> 8) & 0xff, (data.length >> 16) & 0xff, data.length >>> 24];
  return out.concat([...data]);
}
const latin1 = (s: string) => Uint8Array.from([...s].map((c) => c.charCodeAt(0) & 0xff));
const utf16 = (s: string) => {
  const out: number[] = [];
  for (const c of s) { const n = c.charCodeAt(0); out.push(n & 0xff, n >> 8); }
  return Uint8Array.from(out);
};
const u16 = (n: number) => Uint8Array.from([n & 0xff, n >> 8]);
const u32 = (n: number) => Uint8Array.from([n & 0xff, (n >> 8) & 0xff, (n >> 16) & 0xff, n >>> 24]);

export interface SynthModule {
  name: string;
  /** 'standard' = procedural module; 'document' = ThisWorkbook / sheet module */
  type: 'standard' | 'document';
  source: string;
}

export function buildVbaProject(modules: SynthModule[]): Uint8Array {
  const dir: number[] = [];
  dir.push(...rec(0x0001, u32(3)));
  dir.push(...rec(0x0002, u32(0x0409)));
  dir.push(...rec(0x0014, u32(0x0409)));
  dir.push(...rec(0x0003, u16(1252)));
  dir.push(...rec(0x0004, latin1('VBAProject')));
  dir.push(...rec(0x000f, u16(modules.length)));
  dir.push(...rec(0x0013, u16(0xffff)));
  for (const m of modules) {
    dir.push(...rec(0x0019, latin1(m.name)));
    dir.push(...rec(0x0047, utf16(m.name)));
    dir.push(...rec(0x001a, latin1(m.name)));
    dir.push(...rec(0x0032, utf16(m.name)));
    dir.push(...rec(0x0031, u32(0)));
    dir.push(...rec(m.type === 'standard' ? 0x0021 : 0x0022, new Uint8Array(0)));
    dir.push(...rec(0x002b, new Uint8Array(0)));
  }
  dir.push(...rec(0x0010, new Uint8Array(0)));

  const cfb = CFB.utils.cfb_new();
  CFB.utils.cfb_add(cfb, '/VBA/dir', compressLiteral(Uint8Array.from(dir)));
  for (const m of modules) {
    const header = `Attribute VB_Name = "${m.name}"\r\n` + (m.type === 'document' ? 'Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"\r\n' : '');
    CFB.utils.cfb_add(cfb, `/VBA/${m.name}`, compressLiteral(latin1(header + m.source.replace(/\r?\n/g, '\r\n'))));
  }
  const project = ['ID="{00000000-0000-0000-0000-000000000000}"']
    .concat(modules.map((m) => (m.type === 'standard' ? `Module=${m.name}` : `Document=${m.name}/&H00000000`)))
    .concat(['Name="VBAProject"', ''])
    .join('\r\n');
  CFB.utils.cfb_add(cfb, '/PROJECT', latin1(project));
  CFB.utils.cfb_add(cfb, '/VBA/_VBA_PROJECT', Uint8Array.from([0xcc, 0x61, 0xff, 0xff, 0x00, 0x00, 0x00]));
  const out = CFB.write(cfb, { type: 'array' as never }) as unknown as number[] | Uint8Array;
  return out instanceof Uint8Array ? out : Uint8Array.from(out);
}
