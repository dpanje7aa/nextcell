/**
 * Permission requests from ACP agents (session/request_permission), shown one
 * at a time in the app's dialog. Deny is the default; nothing is ever allowed
 * without the user. "Always allow" exists only for the app's own workbook
 * tools, and only for the current agent process.
 */
import { randomUUID } from 'node:crypto';
import type { AgentPermissionClosed, AgentPermissionRequest } from '@shared/agents';
import { TOOL_NAMES } from '../mcp/tools';

export type PermissionAnswer = { optionId: string; always?: boolean } | null;

export class PermissionBroker {
  private pending = new Map<string, { req: AgentPermissionRequest; resolve: (a: PermissionAnswer) => void }>();

  constructor(
    private notify: { added(req: AgentPermissionRequest): void; closed(ev: AgentPermissionClosed): void },
    private canAsk: () => boolean = () => true,
  ) {}

  ask(input: Omit<AgentPermissionRequest, 'id' | 'requestedAt'>): Promise<PermissionAnswer> {
    if (!this.canAsk()) return Promise.resolve(null);
    const req: AgentPermissionRequest = { ...input, id: randomUUID(), requestedAt: Date.now() };
    return new Promise((resolve) => {
      this.pending.set(req.id, { req, resolve });
      this.notify.added(req);
    });
  }

  /** optionId null = deny. An optionId the request did not offer is treated as deny. */
  respond(id: string, optionId: string | null): void {
    const p = this.pending.get(id);
    if (!p) return;
    this.pending.delete(id);
    const opt = optionId ? p.req.options.find((o) => o.optionId === optionId) : undefined;
    // "Always" is only honoured for workbook tools.
    if (opt && opt.kind === 'allow_always' && !p.req.workbookTool) p.resolve(null);
    else p.resolve(opt ? { optionId: opt.optionId, always: opt.kind === 'allow_always' } : null);
    this.notify.closed({ ids: [id], reason: 'answered' });
  }

  cancelAll(reason: AgentPermissionClosed['reason'] = 'run-stopped'): number {
    const all = [...this.pending.values()];
    this.pending.clear();
    for (const p of all) p.resolve(null);
    if (all.length) this.notify.closed({ ids: all.map((p) => p.req.id), reason });
    return all.length;
  }

  list(): AgentPermissionRequest[] {
    return [...this.pending.values()].map((p) => p.req);
  }
}

const WORKBOOK_PREFIX = /^(mcp__workbook__|workbook__|workbook[/:.]\s*)/i;
const SAFE_KINDS = new Set([undefined, null, '', 'other', 'read', 'search', 'think']);

/**
 * The app's own tool, as far as a permission request or tool call shows it:
 * the name (or title) names one of the workbook tools and the kind is not a
 * shell, edit, delete, move or fetch.
 */
export function workbookToolName(t: { name?: unknown; title?: unknown; kind?: unknown }): string | null {
  if (!SAFE_KINDS.has(t.kind as string | undefined)) return null;
  const candidates = [t.name, t.title].filter((x): x is string => typeof x === 'string');
  for (const raw of candidates) {
    const s = raw.trim();
    const stripped = s.replace(WORKBOOK_PREFIX, '');
    if ((TOOL_NAMES as readonly string[]).includes(stripped) && stripped !== s) return stripped;
    // Titles such as "read_range (workbook MCP Server)" or "workbook: read_range".
    if (/\bworkbook\b/i.test(s)) {
      const hit = (TOOL_NAMES as readonly string[]).find((n) => new RegExp(`(^|[^a-z_])${n}([^a-z_]|$)`).test(s));
      if (hit) return hit;
    }
  }
  return null;
}
