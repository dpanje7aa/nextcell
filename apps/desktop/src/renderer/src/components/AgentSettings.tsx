/**
 * "Agents" settings: detected agents with status, the default agent, custom
 * ACP agents (env var names here, values in the macOS Keychain), Test
 * connection (handshake + session only, never a prompt), the per-workbook
 * override, the user's own skills, and the ACP registry (install commands
 * are shown, never run).
 */
import { useEffect, useState } from 'react';
import type { AgentInfo, AgentTestResult, CustomAgentInput } from '@shared/agents';
import { setState, useStore } from '../store';
import { chooseAgent, loadRunSettings } from './ChatPanel';
import './agent.css';

const STATUS_TEXT: Record<AgentInfo['status'], string> = {
  ready: 'Ready',
  'not-logged-in': 'Not signed in',
  'acp-unsupported': 'No ACP in this version',
  'not-installed': 'Not installed',
  unknown: 'Not checked',
};

function splitArgs(s: string): string[] {
  const out: string[] = [];
  const re = /"([^"]*)"|'([^']*)'|(\S+)/g;
  for (const m of s.matchAll(re)) out.push(m[1] ?? m[2] ?? m[3]);
  return out;
}

function TestResult({ r }: { r: AgentTestResult }) {
  return (
    <div className={`test ${r.ok ? '' : 'bad'}`} data-testid="agent-test-result">
      <b>{r.ok ? 'Test passed' : 'Test failed'}</b> · {new Date(r.at).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })} · {r.message}
      {r.agentInfo && (
        <div className="meta">
          {r.agentInfo.title ?? r.agentInfo.name} {r.agentInfo.version} · ACP v{r.protocolVersion}
          {r.capabilities && ` · ${[r.capabilities.mcpHttp ? 'HTTP MCP' : 'stdio MCP', r.capabilities.systemPrompt ? 'system prompt' : 'no system prompt', r.capabilities.resume ? 'resume' : r.capabilities.loadSession ? 'load session' : 'no resume'].join(', ')}`}
        </div>
      )}
    </div>
  );
}

function CustomForm({ initial, onDone }: { initial?: AgentInfo; onDone: () => void }) {
  const keychain = useStore((s) => s.catalog?.keychainAvailable ?? false);
  const [name, setName] = useState(initial?.name ?? '');
  const [command, setCommand] = useState(initial?.command ?? '');
  const [args, setArgs] = useState((initial?.args ?? []).join(' '));
  const [env, setEnv] = useState<{ name: string; value: string; stored: boolean }[]>((initial?.envNames ?? []).map((n) => ({ name: n, value: '', stored: initial?.envStored?.includes(n) ?? false })));
  const [error, setError] = useState<string | null>(null);
  const save = async () => {
    setError(null);
    const input: CustomAgentInput = {
      id: initial?.id,
      name,
      command,
      args: splitArgs(args),
      envNames: env.map((e) => e.name.trim()).filter(Boolean),
      envValues: Object.fromEntries(env.filter((e) => e.name.trim() && e.value !== '').map((e) => [e.name.trim(), e.value])),
    };
    try {
      setState({ catalog: await window.api.agentSaveCustom(input) });
      onDone();
    } catch (e) {
      setError((e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ''));
    }
  };
  return (
    <div className="agent-card" data-testid="custom-agent-form" style={{ display: 'block' }}>
      <div className="form-grid">
        <label htmlFor="ca-name">Name</label>
        <input id="ca-name" data-testid="custom-name" value={name} onChange={(e) => setName(e.target.value)} placeholder="My agent" />
        <label htmlFor="ca-cmd">Command</label>
        <input id="ca-cmd" data-testid="custom-command" value={command} onChange={(e) => setCommand(e.target.value)} placeholder="/opt/homebrew/bin/my-agent or my-agent" />
        <label htmlFor="ca-args">Arguments</label>
        <input id="ca-args" data-testid="custom-args" value={args} onChange={(e) => setArgs(e.target.value)} placeholder="acp" />
        <span>Environment</span>
        <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
          {env.map((e, i) => (
            <div className="env-row" key={i}>
              <input aria-label="Variable name" data-testid="custom-env-name" value={e.name} placeholder="NAME" onChange={(ev) => setEnv(env.map((x, j) => (j === i ? { ...x, name: ev.target.value } : x)))} />
              <input
                aria-label="Value (stored in the Keychain)"
                data-testid="custom-env-value"
                type="password"
                value={e.value}
                disabled={!keychain}
                placeholder={e.stored ? '•••••• stored in Keychain' : keychain ? 'value (Keychain)' : 'Keychain unavailable'}
                onChange={(ev) => setEnv(env.map((x, j) => (j === i ? { ...x, value: ev.target.value } : x)))}
              />
              <button className="btn" onClick={() => setEnv(env.filter((_, j) => j !== i))} title="Remove">
                ×
              </button>
            </div>
          ))}
          <div>
            <button className="btn" onClick={() => setEnv([...env, { name: '', value: '', stored: false }])} data-testid="custom-env-add">
              Add variable
            </button>
          </div>
          <span style={{ color: 'var(--muted)', fontSize: 11 }}>Names are saved in the app's settings; values only in the macOS Keychain (Electron safeStorage), never in a plain file.</span>
        </div>
      </div>
      {error && <p style={{ color: 'var(--neg)', fontSize: 12 }}>{error}</p>}
      <div className="modal-actions">
        <button className="btn" onClick={onDone}>
          Cancel
        </button>
        <button className="btn primary" onClick={() => void save()} data-testid="custom-save">
          Save agent
        </button>
      </div>
    </div>
  );
}

export function AgentSettings() {
  const open = useStore((s) => s.agentsOpen);
  const catalog = useStore((s) => s.catalog);
  const rs = useStore((s) => s.runSettings);
  const hasWorkbook = useStore((s) => Boolean(s.workbook));
  const [busy, setBusy] = useState<string | null>(null);
  const [editing, setEditing] = useState<AgentInfo | 'new' | null>(null);
  useEffect(() => {
    if (!open) return;
    void window.api.agentCatalog().then((c) => setState({ catalog: c }));
    void loadRunSettings();
    const esc = (e: KeyboardEvent) => e.key === 'Escape' && setState({ agentsOpen: false });
    window.addEventListener('keydown', esc);
    return () => window.removeEventListener('keydown', esc);
  }, [open]);
  if (!open) return null;
  const agents = catalog?.agents ?? [];
  const test = async (id: string) => {
    setBusy(id);
    try {
      await window.api.agentTest(id);
      setState({ catalog: await window.api.agentCatalog() });
    } finally {
      setBusy(null);
    }
  };
  const override = rs?.workbook.agentId;
  const userSkills = rs?.skills.filter((s) => s.source === 'user') ?? [];
  return (
    <div className="modal-back" onMouseDown={(e) => e.target === e.currentTarget && setState({ agentsOpen: false })}>
      <div className="modal agents" role="dialog" aria-modal="true" aria-labelledby="agents-title" data-testid="agents-settings-dialog">
        <div className="agents-head">
          <h3 id="agents-title">Agents</h3>
          <span className="sub">
            {catalog ? `Searched ${catalog.searchPath.split(':').length} folders on your login PATH · ${new Date(catalog.discoveredAt).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}` : 'Detecting…'}
          </span>
          <span style={{ flex: 1 }} />
          <button
            className="btn"
            data-testid="agents-rediscover"
            disabled={busy === 'discover'}
            onClick={async () => {
              setBusy('discover');
              try {
                setState({ catalog: await window.api.agentRediscover() });
              } finally {
                setBusy(null);
              }
            }}
          >
            {busy === 'discover' ? 'Searching…' : 'Search again'}
          </button>
          <button className="iconbtn" onClick={() => setState({ agentsOpen: false })} aria-label="Close" data-testid="agents-close">
            ×
          </button>
        </div>
        <div className="agents-body">
          <div className="agents-note">
            <b>Claude Code</b> (the default) runs your own signed-in <code>claude</code> with <b>only the workbook tools</b>: no shell, files or web. Other agents connect over the{' '}
            <b>Agent Client Protocol</b> and keep their own built-in tools, which NextCell cannot remove; NextCell gives them no file or terminal access, an empty working folder, a minimal environment, and asks you before every action they request (deny is the default). Sign-in always happens in the agent itself; NextCell never sees credentials.
          </div>
          {hasWorkbook && rs && (
            <div className="agents-note" data-testid="workbook-override">
              This workbook uses <b>{rs.agent?.name ?? rs.effective.agentId}</b>
              {override ? ' (chosen for this workbook).' : ' (the default).'}{' '}
              {override && (
                <button className="btn" style={{ height: 22 }} onClick={async () => setState({ runSettings: await window.api.agentClearWorkbookOverride() })} data-testid="clear-override">
                  Use the default for this workbook
                </button>
              )}
            </div>
          )}
          <section>
            <h4>On this Mac</h4>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
              {agents.map((a) => {
                const isDefault = catalog?.defaultAgentId === a.id;
                return (
                  <div key={a.id} className={`agent-card ${isDefault ? 'default' : ''}`} data-testid="agent-card" data-agent={a.id} data-status={a.status}>
                    <div className="t">
                      {a.name}
                      <span className={`status ${a.status}`}>{STATUS_TEXT[a.status]}</span>
                      <span className={`lock-badge ${a.lockedDown ? 'locked' : 'open'}`}>{a.lockedDown ? 'Workbook tools only' : 'Has its own tools'}</span>
                      {isDefault && <span className="tag">default</span>}
                      {a.source === 'custom' && <span className="tag">custom</span>}
                    </div>
                    <div className="meta">
                      {a.path ?? a.command ?? 'not found'}
                      {a.version ? ` · v${a.version}` : ''}
                      {a.backend === 'acp' && a.status !== 'not-installed' ? ` · starts as: ${[(a.command ?? a.path ?? '').split('/').pop(), ...(a.args ?? [])].join(' ')}` : ''}
                    </div>
                    <div className="detail">
                      {a.statusDetail && (/[.!?)]$/.test(a.statusDetail.trim()) ? a.statusDetail : `${a.statusDetail}.`)}
                      {a.status === 'not-logged-in' && a.loginHint && (
                        <>
                          {' '}
                          Sign in from Terminal: <code>{a.loginHint}</code>.
                        </>
                      )}{' '}
                      Data goes to: <b>{a.dataGoesTo}</b>.
                    </div>
                    <div className="acts">
                      {!isDefault && a.status !== 'not-installed' && a.status !== 'acp-unsupported' && (
                        <button className="btn" data-testid="agent-make-default" onClick={() => void chooseAgent(a, 'default')}>
                          Make default
                        </button>
                      )}
                      {a.status !== 'not-installed' && a.status !== 'acp-unsupported' && (
                        <button className="btn" data-testid="agent-test" disabled={busy === a.id} onClick={() => void test(a.id)} title="Handshake and session creation only; no prompt is sent">
                          {busy === a.id ? 'Testing…' : 'Test connection'}
                        </button>
                      )}
                      {a.source === 'custom' && (
                        <span style={{ display: 'flex', gap: 4 }}>
                          <button className="btn" onClick={() => setEditing(a)} data-testid="agent-edit">
                            Edit
                          </button>
                          <button className="btn" onClick={async () => setState({ catalog: await window.api.agentRemoveCustom(a.id) })} data-testid="agent-remove">
                            Remove
                          </button>
                        </span>
                      )}
                    </div>
                    {a.lastTest && <TestResult r={a.lastTest} />}
                  </div>
                );
              })}
              {editing ? (
                <CustomForm initial={editing === 'new' ? undefined : editing} onDone={() => setEditing(null)} />
              ) : (
                <div>
                  <button className="btn" onClick={() => setEditing('new')} data-testid="agent-add-custom">
                    Add a custom ACP agent…
                  </button>
                </div>
              )}
            </div>
          </section>
          {userSkills.length > 0 && rs && (
            <section data-testid="user-skills">
              <h4>Your skills</h4>
              <div className="skills-warn">
                Off by default. Allowing a skill only lets you switch it on per conversation (Skills button in the chat). A personal skill sees the workbook content you send; steps that need a shell, files or the web will not run because those tools stay disabled.
              </div>
              {userSkills.map((s) => (
                <label key={s.id} className="skill-row" title={s.path}>
                  <input type="checkbox" checked={rs.enabledUserSkills.includes(s.id)} onChange={async (e) => setState({ runSettings: await window.api.agentSetUserSkillEnabled(s.id, e.target.checked) })} />
                  <span className="nm">
                    {s.name}
                    {s.needsTools && <span className="tag warn">needs tools</span>}
                  </span>
                  <span className="ds">
                    {s.description || '(no description)'} · <code>{s.path}</code>
                  </span>
                </label>
              ))}
            </section>
          )}
          <section data-testid="agent-registry">
            <h4>
              Available to install · ACP registry{' '}
              <span style={{ textTransform: 'none', letterSpacing: 0, fontWeight: 400 }}>
                ({catalog?.registrySource === 'network' ? 'fetched now' : catalog?.registrySource === 'cache' ? 'cached copy' : catalog?.registrySource === 'bundled' ? 'copy bundled with NextCell, 2026-12-20' : 'unavailable'})
              </span>
            </h4>
            <p className="skills-note" style={{ marginTop: 0 }}>
              NextCell does not install anything. To add one, run its command in Terminal (or install the program it names), then press Search again.
            </p>
            <div className="reg-list">
              {(catalog?.registry ?? [])
                .filter((r) => !r.detected)
                .map((r) => (
                  <div key={r.id} className="reg-item" data-testid="registry-agent" data-agent={r.id}>
                    <span className="n">
                      {r.name} <span className="tag">{r.version}</span>
                    </span>
                    <span className="d" title={r.description}>
                      {r.description}
                    </span>
                    <code>{r.command}</code>
                  </div>
                ))}
            </div>
          </section>
        </div>
      </div>
    </div>
  );
}
