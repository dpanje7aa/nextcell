/**
 * VBA inventory: recover module source and classify every procedure as
 *  - udf:      a Function callable from cells (Public, standard module)
 *  - action:   a Sub / macro / event handler, or a helper not callable from cells
 *  - external: touches the world outside the workbook (CreateObject, Shell, files,
 *              network, Outlook, ADODB, Declare'd API calls, …) — never auto-shimmed.
 * Static text analysis only; nothing is executed.
 */
import type { CellAddress, VbaModule, VbaProcedure } from '../contract.js';
import { extractVbaProject } from './ovba.js';

const EXTERNAL_PATTERNS: Array<[RegExp, string]> = [
  [/\bCreateObject\s*\(/i, 'calls CreateObject'],
  [/\bGetObject\s*\(/i, 'calls GetObject'],
  [/\bShell\s*(\(|\s)/i, 'calls Shell'],
  [/\bShellExecute/i, 'calls ShellExecute'],
  [/Outlook\./i, 'uses Outlook'],
  [/\bADODB\b/i, 'uses ADODB (database access)'],
  [/\bDAO\./i, 'uses DAO (database access)'],
  [/\bScripting\.FileSystemObject\b|\bFileSystemObject\b/i, 'uses FileSystemObject (file access)'],
  [/\bOpen\s+.+\s+For\s+(Input|Output|Append|Binary|Random)\b/i, 'opens a file (Open … For)'],
  [/\b(Kill|FileCopy|MkDir|RmDir|ChDir|ChDrive)\b/i, 'changes files or folders'],
  [/\bDir\s*\$?\(/i, 'lists files (Dir)'],
  [/\bWorkbooks\.(Open|Add)\b|\bGetOpenFilename\b|\bGetSaveAsFilename\b/i, 'opens or creates workbooks/files'],
  [/\.SaveAs\b|\.SaveCopyAs\b|\bExportAsFixedFormat\b/i, 'writes files (SaveAs/Export)'],
  [/MSXML2|XMLHTTP|WinHttp|ServerXMLHTTP|URLDownloadToFile|InternetExplorer\.Application|\.QueryTables\.Add/i, 'network access'],
  [/\bSendKeys\b/i, 'sends keystrokes (SendKeys)'],
  [/\bEnviron\s*\$?\(/i, 'reads environment variables'],
  [/\bApplication\.Run\b/i, 'runs other macros dynamically (Application.Run)'],
  [/\bVBProject\b|\bVBComponents\b/i, 'modifies VBA code (VBProject)'],
  [/\bSaveSetting\b|\bGetSetting\b|\bDeleteSetting\b|\bRegistry\b/i, 'reads/writes the registry'],
];

const EVENT_HANDLER = /^(Workbook|Worksheet|Auto|Chart|UserForm|Class)_\w+$|_(Click|Change|Open|BeforeClose|Activate|Deactivate|Calculate|SelectionChange|Initialize|BeforeSave)$/i;

interface ParsedProc {
  name: string;
  kind: 'function' | 'sub';
  isPublic: boolean;
  body: string;
  header: string;
}

/** Join " _" line continuations and strip comments outside string literals. */
function logicalLines(src: string): string[] {
  const joined = src.replace(/[ \t]_[ \t]*\n/g, ' ');
  return joined.split('\n').map((line) => {
    if (/^\s*Rem(\s|$)/i.test(line)) return '';
    let inStr = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (ch === '"') inStr = !inStr;
      else if (!inStr && ch === "'") return line.slice(0, i);
    }
    return line;
  });
}

function parseProcedures(src: string): { procs: ParsedProc[]; declares: string[] } {
  const lines = logicalLines(src);
  const procs: ParsedProc[] = [];
  const declares: string[] = [];
  let cur: ParsedProc | null = null;
  const header = /^\s*(?:(Public|Private|Friend)\s+)?(?:Static\s+)?(Function|Sub|Property\s+(?:Get|Let|Set))\s+([A-Za-z_][A-Za-z0-9_]*)/i;
  for (const line of lines) {
    if (/^\s*Attribute\s+VB_/i.test(line)) continue;
    const d = /^\s*(?:Public\s+|Private\s+)?Declare\s+(?:PtrSafe\s+)?(?:Function|Sub)\s+([A-Za-z_][A-Za-z0-9_]*)/i.exec(line);
    if (d) { declares.push(d[1]!); continue; }
    const m = header.exec(line);
    if (m && !cur) {
      const kw = m[2]!.toLowerCase();
      cur = { name: m[3]!, kind: kw === 'sub' || kw.startsWith('property let') || kw.startsWith('property set') ? 'sub' : 'function', isPublic: (m[1] ?? 'Public').toLowerCase() !== 'private', body: '', header: line.trim() };
      continue;
    }
    if (cur && /^\s*End\s+(Function|Sub|Property)\b/i.test(line)) {
      procs.push(cur);
      cur = null;
      continue;
    }
    if (cur) cur.body += line + '\n';
  }
  if (cur) procs.push(cur);
  return { procs, declares };
}

function moduleKind(name: string, type: 'procedural' | 'other', projectStream: string, source: string): VbaModule['kind'] {
  if (type === 'procedural') return 'standard';
  // VB_Base identifies the host object: Workbook / Worksheet / Chart / UserForm
  const base = /Attribute\s+VB_Base\s*=\s*"0\{([0-9A-F-]+)\}/i.exec(source)?.[1]?.toUpperCase();
  if (base === '00020819-0000-0000-C000-000000000046') return 'workbook';
  if (base === '00020820-0000-0000-C000-000000000046' || base === '00020821-0000-0000-C000-000000000046') return 'sheet';
  const esc = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  if (new RegExp(`^BaseClass=${esc}\\s*$`, 'im').test(projectStream)) return 'form';
  const doc = new RegExp(`^Document=${esc}/`, 'im').exec(projectStream);
  if (doc) return /^ThisWorkbook$/i.test(name) ? 'workbook' : 'sheet';
  if (new RegExp(`^Class=${esc}\\s*$`, 'im').test(projectStream)) return 'class';
  return 'class';
}

export function vbaInventoryFromProject(bin: Uint8Array, formulaFunctions: Map<string, CellAddress[]>): VbaModule[] {
  const project = extractVbaProject(bin);
  const parsed = project.modules.map((m) => ({ m, kind: moduleKind(m.name, m.type, project.projectStream, m.source), ...parseProcedures(m.source) }));
  const allDeclares = new Set(parsed.flatMap((p) => p.declares.map((d) => d.toLowerCase())));

  // First pass: direct reasons
  const direct = new Map<string, string[]>();
  for (const p of parsed) {
    for (const proc of p.procs) {
      const reasons: string[] = [];
      for (const [re, why] of EXTERNAL_PATTERNS) if (re.test(proc.body)) reasons.push(why);
      for (const d of allDeclares) {
        if (new RegExp(`\\b${d}\\b`, 'i').test(proc.body)) reasons.push(`calls Declare'd API ${d}`);
      }
      direct.set(`${p.m.name}.${proc.name}`.toLowerCase(), reasons);
    }
  }
  // Propagate "external" through calls between procedures (fixpoint).
  const byName = new Map<string, string[]>(); // proc name -> keys
  for (const p of parsed) for (const proc of p.procs) {
    const l = byName.get(proc.name.toLowerCase()) ?? [];
    l.push(`${p.m.name}.${proc.name}`.toLowerCase());
    byName.set(proc.name.toLowerCase(), l);
  }
  const inherited = new Map<string, string[]>();
  let changed = true;
  for (let guard = 0; changed && guard < 50; guard++) {
    changed = false;
    for (const p of parsed) for (const proc of p.procs) {
      const key = `${p.m.name}.${proc.name}`.toLowerCase();
      if ((direct.get(key)?.length ?? 0) > 0 || inherited.has(key)) continue;
      for (const [name, keys] of byName) {
        if (name === proc.name.toLowerCase()) continue;
        if (!new RegExp(`\\b${name}\\b`, 'i').test(proc.body)) continue;
        const ext = keys.find((k) => (direct.get(k)?.length ?? 0) > 0 || inherited.has(k));
        if (ext) {
          inherited.set(key, [`calls ${name}, which is external`]);
          changed = true;
          break;
        }
      }
    }
  }

  return parsed.map(({ m, kind, procs }) => ({
    name: m.name,
    kind,
    source: m.source,
    procedures: procs.map((proc): VbaProcedure => {
      const key = `${m.name}.${proc.name}`.toLowerCase();
      const ext = [...(direct.get(key) ?? []), ...(inherited.get(key) ?? [])];
      const usedIn = proc.kind === 'function' ? formulaFunctions.get(proc.name.toUpperCase()) ?? [] : [];
      const reasons: string[] = [];
      let classification: VbaProcedure['classification'];
      if (ext.length) {
        classification = 'external';
        reasons.push(...ext);
        if (usedIn.length) reasons.push(`used in ${usedIn.length} cell formula(s) but cannot be reproduced offline`);
      } else if (proc.kind === 'function' && usedIn.length) {
        classification = 'udf';
        reasons.push(`Function used in ${usedIn.length} cell formula(s)`);
      } else if (proc.kind === 'function' && kind === 'standard' && proc.isPublic) {
        classification = 'udf';
        reasons.push('public Function in a standard module (callable from cells)', 'not used in any cell formula');
      } else if (proc.kind === 'function') {
        classification = 'action';
        reasons.push(kind === 'standard' ? 'private helper Function (not callable from cells)' : `helper Function in a ${kind} module (not callable from cells)`);
      } else {
        classification = 'action';
        reasons.push(EVENT_HANDLER.test(proc.name) ? 'event handler Sub' : 'Sub (macro)');
      }
      return { name: proc.name, kind: proc.kind, classification, reasons, usedIn };
    }),
  }));
}
