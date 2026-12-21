/**
 * Tolerant parser for `claude -p --output-format stream-json` NDJSON. The
 * shapes are undocumented and may drift, so every field access is defensive
 * and unknown events are ignored rather than fatal.
 */
import type { AgentEvent } from '@shared/ipc';

type Json = Record<string, unknown>;
const obj = (v: unknown): Json | undefined => (v && typeof v === 'object' && !Array.isArray(v) ? (v as Json) : undefined);
const str = (v: unknown): string | undefined => (typeof v === 'string' ? v : undefined);
const num = (v: unknown): number | undefined => (typeof v === 'number' && Number.isFinite(v) ? v : undefined);

/** Split a byte stream into lines; feed chunks, get complete lines back. */
export class LineSplitter {
  private buf = '';
  push(chunk: string): string[] {
    this.buf += chunk;
    const lines = this.buf.split('\n');
    this.buf = lines.pop() ?? '';
    return lines.filter((l) => l.trim().length > 0);
  }
  flush(): string[] {
    const rest = this.buf.trim();
    this.buf = '';
    return rest ? [rest] : [];
  }
}

function toolResultText(content: unknown): string {
  if (typeof content === 'string') return content;
  if (Array.isArray(content))
    return content
      .map((c) => {
        const o = obj(c);
        return o ? (str(o.text) ?? (o.type === 'image' ? '[image]' : '')) : String(c);
      })
      .join('\n');
  return '';
}

export function summarise(s: string, n = 240): string {
  // Tool results wrap workbook text in a <workbook_data note="..."> envelope; the envelope is not worth showing.
  const one = s.replace(/<\/?workbook_data[^>]*>/g, ' ').replace(/\s+/g, ' ').trim();
  return one.length > n ? `${one.slice(0, n - 1)}…` : one;
}

const MCP_PREFIX = /^mcp__workbook__/;

/** Stateful because tool_result events only carry the tool_use id. */
export class StreamNormaliser {
  private toolNames = new Map<string, string>();
  private currentMessageId = 'm0';
  private counter = 0;
  /** Message ids whose text has been streamed as deltas. */
  private streamed = new Set<string>();

  parseLine(line: string): AgentEvent[] {
    let ev: Json | undefined;
    try {
      ev = obj(JSON.parse(line));
    } catch {
      return [];
    }
    if (!ev) return [];
    return this.normalise(ev);
  }

  normalise(ev: Json): AgentEvent[] {
    const type = str(ev.type);
    const subtype = str(ev.subtype);
    switch (type) {
      case 'system': {
        if (subtype === 'init') {
          const servers = Array.isArray(ev.mcp_servers)
            ? ev.mcp_servers.map((s) => ({ name: str(obj(s)?.name) ?? '?', status: str(obj(s)?.status) ?? '?' }))
            : undefined;
          return [
            {
              kind: 'session',
              sessionId: str(ev.session_id) ?? '',
              model: str(ev.model),
              tools: Array.isArray(ev.tools) ? ev.tools.filter((t): t is string => typeof t === 'string') : undefined,
              mcpServers: servers,
            },
          ];
        }
        if (subtype === 'status') {
          const s = str(ev.status) ?? str(obj(ev.status)?.type);
          return s ? [{ kind: 'status', text: s }] : [];
        }
        if (subtype === 'api_retry' || subtype === 'retry') return [{ kind: 'status', text: 'Retrying API request…' }];
        return [];
      }
      case 'stream_event': {
        const e = obj(ev.event);
        if (!e) return [];
        if (e.type === 'message_start') {
          const id = str(obj(e.message)?.id);
          this.currentMessageId = id ?? `m${++this.counter}`;
          return [];
        }
        if (e.type === 'content_block_delta') {
          const d = obj(e.delta);
          if (d?.type === 'text_delta' && str(d.text)) {
            this.streamed.add(this.currentMessageId);
            return [{ kind: 'text-delta', messageId: this.currentMessageId, text: d.text as string }];
          }
        }
        return [];
      }
      case 'assistant': {
        const msg = obj(ev.message);
        const id = str(msg?.id) ?? this.currentMessageId;
        const content = Array.isArray(msg?.content) ? msg!.content : [];
        const out: AgentEvent[] = [];
        const texts: string[] = [];
        for (const block of content) {
          const b = obj(block);
          if (!b) continue;
          if (b.type === 'text' && str(b.text)) texts.push(b.text as string);
          if (b.type === 'tool_use') {
            const toolId = str(b.id) ?? `t${++this.counter}`;
            const name = (str(b.name) ?? 'tool').replace(MCP_PREFIX, '');
            this.toolNames.set(toolId, name);
            out.push({ kind: 'tool-start', id: toolId, name, input: b.input ?? {} });
          }
        }
        if (texts.length) out.unshift({ kind: 'text', messageId: id, text: texts.join('') });
        const err = str(ev.error);
        if (err) out.push(...this.classifyError(err, texts.join(' ')));
        return out;
      }
      case 'user': {
        const msg = obj(ev.message);
        const content = msg?.content;
        if (!Array.isArray(content)) return [];
        const out: AgentEvent[] = [];
        for (const block of content) {
          const b = obj(block);
          if (b?.type !== 'tool_result') continue;
          const id = str(b.tool_use_id) ?? '';
          const textOut = toolResultText(b.content);
          out.push({ kind: 'tool-end', id, name: this.toolNames.get(id), isError: b.is_error === true || /^Error:/.test(textOut), summary: summarise(textOut) });
        }
        return out;
      }
      case 'rate_limit_event': {
        const info = obj(ev.rate_limit_info) ?? ev;
        const status = str(info.status) ?? 'unknown';
        const resetsAt = num(info.resetsAt) ?? num(info.resets_at);
        const out: AgentEvent[] = [{ kind: 'rate-limit', status, resetsAt, detail: str(info.rateLimitType) ?? str(info.type) }];
        if (status === 'rejected') out.push({ kind: 'error', code: 'rate-limited', message: rateLimitMessage(resetsAt) });
        return out;
      }
      case 'result': {
        const denials = Array.isArray(ev.permission_denials) ? ev.permission_denials.length : 0;
        const isError = ev.is_error === true || (subtype !== undefined && subtype !== 'success');
        const resultText = str(ev.result);
        const out: AgentEvent[] = [
          {
            kind: 'result',
            isError,
            subtype: subtype ?? 'unknown',
            costUsd: num(ev.total_cost_usd),
            durationMs: num(ev.duration_ms),
            numTurns: num(ev.num_turns),
            permissionDenials: denials,
            text: resultText,
          },
        ];
        if (subtype === 'error_max_budget_usd') out.push({ kind: 'error', code: 'budget', message: 'The run stopped because it reached its spending limit.' });
        else if (isError) out.push(...this.classifyError(resultText ?? subtype ?? 'error', resultText ?? ''));
        return out;
      }
      default:
        return [];
    }
  }

  private classifyError(code: string, textHint: string): AgentEvent[] {
    const hay = `${code} ${textHint}`.toLowerCase();
    if (/rate.?limit|usage limit|limit reached|too many requests|429/.test(hay))
      return [{ kind: 'error', code: 'rate-limited', message: rateLimitMessage() }];
    if (/authentication|not logged in|invalid api key|please run \/login|oauth|401/.test(hay))
      return [{ kind: 'error', code: 'logged-out', message: LOGGED_OUT_MESSAGE }];
    return [{ kind: 'error', code: 'unknown', message: summarise(textHint || code, 300) }];
  }

  wasStreamed(messageId: string): boolean {
    return this.streamed.has(messageId);
  }
}

export const LOGGED_OUT_MESSAGE = 'Claude Code is not signed in. Open Terminal, run `claude`, then type /login. Come back and press Retry.';
export const CLI_MISSING_MESSAGE = 'Claude Code was not found. Install it from claude.com/claude-code (or set CLAUDE_BIN), then press Retry.';
export function rateLimitMessage(resetsAt?: number): string {
  if (resetsAt) {
    const ms = resetsAt > 1e12 ? resetsAt : resetsAt * 1000;
    const t = new Date(ms).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    return `You have hit your Claude usage limit. It resets at ${t}. Your dashboard is saved; resume then.`;
  }
  return 'You have hit your Claude usage limit. Your dashboard is saved; try again later.';
}
