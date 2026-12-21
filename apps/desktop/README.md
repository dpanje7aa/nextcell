# NextCell desktop app

Electron + React app: drop an Excel workbook, Claude Code (the user's own `claude` CLI, spawned headless) builds a dashboard through the app's MCP tools, and every formula stays editable.

## Run

```sh
cd apps/desktop
pnpm install                      # if Electron's binary is missing: node node_modules/electron/install.js
pnpm build && pnpm start          # unpackaged; or `pnpm dev` for hot reload
```

Environment:

| Var | Effect |
| --- | --- |
| `CALC_CORE=real\|fake` | Unset or `real`: `@app/calc-core`. If it cannot be loaded, opening a workbook fails with a clear error and nothing is shown; there is no fallback. `fake`: tests only; serves canned data whatever the file, and the app shows a red **TEST DATA** banner. |
| `CLAUDE_BIN` | Path of the `claude` binary (default: `claude` on PATH plus `~/.local/bin`). `.mjs` paths run under Electron's node (used by tests). |
| `AGENT_AUTOSTART=0` | Do not start the agent automatically when a workbook opens. |
| `AGENT_BUDGET_USD` | `--max-budget-usd` per run (default 2). |
| `AGENT_MODEL` | Optional `--model`. |
| `AGENT_RAW_LOG` | Append the raw NDJSON stream to this file. |
| `APP_USER_DATA` | Override the userData folder (tests). |
| `AGENT_EXTRA_PATH` | Folders searched for agents before the login-shell PATH (tests). |
| `AGENT_REGISTRY_OFFLINE=1` | Do not fetch the ACP registry; use the cached or bundled copy (`resources/acp-registry-snapshot.json`). |
| `AGENT_SKILLS_HOME` | Home folder searched for the user's own skills (tests). |
| `OPEN_ON_LAUNCH` | Open this workbook at startup. |

The calc core never runs in the main process. Each open workbook gets its own engine process (`src/main/core/worker.ts`, an Electron utility process, built to `out/main/coreWorker.js`) that imports `@app/calc-core` from its built `dist/`. The main process talks to it through `src/main/core/remote.ts` (async, in order, with a watchdog on the call in progress). A native abort or out-of-memory in the engine rejects the pending calls with a readable message: on open, the previous workbook stays open; after open, the app returns to the drop zone and says to reopen.

Per-workbook state lives in `<userData>/workbooks/<hash of path>/`: `dashboard.json` (the spec), `source.json` (path and SHA-256 of the file contents the dashboard was built against), `session.json` (Claude session id, cost, content hash), `chat.jsonl` (normalised agent events). The MCP config with the per-launch bearer token is written there with mode 0600 only while a run is active.

If the file at a path has different contents than the saved dashboard was built against (or the dashboard predates content hashing), the app shows a "file has changed" banner, every bound tile shows the text labels next to its cells as the file is now, and the old Claude session is not resumed. **Rebuild with Claude** clears the dashboard (undoable) and starts a new session; **Keep this dashboard** records the new hash.

Trust markers:
- Workbook content reaching the agent is untrusted data: the system prompt says so, tool results wrap it in `<workbook_data>` with each workbook string JSON-quoted.
- Text Claude wrote (titles, captions, notes, chosen labels) is marked ✦ and notes say "Written by Claude · not from the workbook". The parity badge has no options; its status comes only from the app's parity report.
- Parity is checked once per file contents when the workbook opens, against the values saved in the file; edits afterwards are counted ("N cells edited since"), not re-checked.
- `set_cell` approvals are queued ("Request 1 of n"), nothing is focused by default, keys pressed before the dialog appeared are ignored, and every pending request is answered (cancelled) when the run stops, the workbook closes or the window closes.
- The CLI runs with `--setting-sources ''`, `--restricted`, `--strict-mcp-config`, `--tools ''` and `CLAUDE_CODE_DISABLE_CLAUDE_MDS=1`, `CLAUDE_CODE_DISABLE_AUTO_MEMORY=1`. (`--bare` is not used: it refuses subscription logins; `--safe-mode` also drops the `--mcp-config` server.)

## Agents (Claude Code or any ACP agent)

The agent window has a control row: **agent ▾ · model ▾ · effort ▾ · skills · settings**, and a badge that is always visible: **Workbook tools only** (Claude Code) or **This agent can also use its own tools on your Mac**, with where workbook content goes. Choices are saved per workbook (`<userData>/workbooks/<hash>/agent-settings.json`) over the app defaults (`<userData>/agents.json`); a model or effort change applies from the next message, and the saved session keeps resuming.

- **Discovery** (`src/main/agent/discovery.ts`): the login shell's PATH (`$SHELL -ilc`) plus `~/.local/bin`, Homebrew, `~/.npm-global/bin`, `~/.bun/bin`, etc. Known agents (`knownAgents.ts`: Claude Code, codex-acp, gemini, copilot, cursor-agent, opencode, goose, qwen, auggie, kiro, kimi, vibe, cline, droid, pi-acp) are probed with `--version` and `--help` (does this version have ACP?). The official ACP registry is listed as **available to install** with the command to run; nothing is ever installed. Custom agents: name, command, args, env var names; env values go only to the macOS Keychain (Electron `safeStorage`, `<userData>/agent-secrets.bin`, 0600) and never into a plain file. **Test connection** does `initialize` + `session/new` only, never a prompt.
- **Claude Code** (`claudeBackend.ts`, default): unchanged lockdown (below). The model list comes from the CLI itself (a stream-json `initialize` control request, no prompt, no cost); `--model` / `--effort` are passed per run; effort is dropped for models that do not support it.
- **ACP agents** (`acpBackend.ts`, protocol v1, types from `@agentclientprotocol/sdk` 2.15.0, own JSON-RPC transport): the client advertises no `fs` and no `terminal` capability; the agent runs in an empty folder (`<userData>/workbooks/<hash>/agent-sandbox`) with a minimal environment (PATH, HOME, USER, locale, TMPDIR plus the custom agent's own variables); the workbook MCP server is passed in `session/new` (HTTP with the bearer token, or `resources/mcp-stdio-bridge.mjs` for stdio-only agents). Our instructions go in `systemPrompt` (append) if the agent supports it, else prepended to the turn. Every `session/request_permission` is shown to the user; deny is the default (Escape/Enter), and "always" is offered only for the workbook tools and lasts until the agent restarts. The agent's own built-in tools cannot be removed by NextCell, so choosing such an agent asks once for confirmation. Model and thinking-level controls appear only if the agent advertises them (`configOptions`, `session/set_config_option`); other options such as permission "modes" are ignored. Sign-in errors (`-32000`) tell the user to sign in from Terminal; NextCell never handles credentials.
- **Skills** (`skills.ts`): three bundled skills in `resources/nextcell-skills` (standard plugin layout): `risk-dashboard`, `reconcile-holdings`, `audit-model`. The user's own skills (`~/.claude/skills`, `~/.agents/skills`, installed Claude Code plugins) are listed read-only, off by default, and must be allowed one by one in Agents settings. Chosen skills are sent as instructions (appended system prompt for Claude Code, system prompt or prepended text for ACP agents), not loaded as Claude Code skills: the CLI only exposes skills through its `Skill` tool, which `--disable-slash-commands` and `--tools ''` remove, and we keep both.

## Highlight to agent

- Dashboard: click a tile, Shift/Cmd-click to add, drag on empty space for a marquee, Esc to clear. Sheet views: drag across cells (Shift-click extends); the single-cell selection, formula bar and reference outlines work as before. Charts: click a series or point. Replies: select text, then **Quote in chat**.
- **Ask about this / Change this** (or Cmd+L) turns the selection into chips above the message box. On send, the main process builds a context block (`src/main/agent/selectionContext.ts`): component id, type, title, bindings and current values; ranges with up to 40 cells of values and formulas; capped at 12 items / 8,000 characters with what was left out counted; all of it wrapped as `<workbook_data>` like tool results. The chat shows the message and the chip labels, not the block.
- Component ids and `Sheet!A1` addresses in replies are links (scroll and pulse the tile, or open the sheet with the range selected). A tool call that changes a component pulses it.

## Tests

```sh
pnpm test          # vitest unit tests
pnpm typecheck
pnpm test:e2e      # build + Playwright (Electron): real calc core + fake CLI (CALC_CORE=fake only in the TEST DATA test)
pnpm test:live     # LIVE=1: real claude, real spend (≤ $2); CALC_CORE=real LIVE_WORKBOOK=<path> for another workbook
```

`test/fixtures/fake-acp-agent.mjs` is an ACP v1 agent that makes real workbook MCP calls, asks for a workbook tool and a shell command, reports model/effort, and echoes the component ids and ranges it was sent; it drives `test/unit/acp.test.ts` and `test/e2e/agents.spec.ts` (settings, controls, selection → context → clickable references). `test/unit/agents.test.ts` covers discovery against a temp PATH of stub programs, the Keychain-only secrets, skills and the context block; `test/unit/selection.test.ts` the renderer selection logic.

`test/fixtures/fake-claude.mjs` replays `recorded-build.ndjson` (or `FAKE_CLAUDE_RECORDING`) and makes real MCP calls for each `tool_use` (against the real core by default). `test/e2e/trust.spec.ts` covers the TEST DATA banner, no-fallback error, stale dashboards, the approval queue, Claude-text marking and parity caching. `test/scripts/mcp-auth-smoke.mjs` checks the HTTP + bearer MCP path against the real CLI (costs < $0.01 with haiku). `test/scripts/make-portfolio-xlsx.py` regenerates `test/fixtures/Portfolio.xlsx`; `test/scripts/make-abort-xlsx.py` writes `no-cellstyles.xlsx`, which makes IronCalc abort (used by `test/e2e/crash.spec.ts`). `test/e2e/real-workbooks.spec.ts` runs the Damodaran and Apache POI workbooks through the app with the real core.
