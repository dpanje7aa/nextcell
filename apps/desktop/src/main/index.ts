import { app, BrowserWindow, dialog, ipcMain, Menu, nativeTheme, shell } from 'electron';
import { mkdirSync } from 'node:fs';
import { createRequire } from 'node:module';
import { homedir } from 'node:os';
import { join } from 'node:path';
import type { AgentEvent, AgentStatus, PushChannel, RendererApi } from '@shared/ipc';
import { ConfirmQueue } from './confirmQueue';
import { createRemoteCore, OpenCancelledError } from './core/remote';
import { spawnUtilityEngine } from './core/electronSpawn';
import { AppSession } from './session';
import { createWorkbookMcpServer } from './mcp/tools';
import { mcpConfigFor, startMcpHttp, type McpHttpHandle } from './mcp/httpServer';
import { AgentSupervisor } from './agent/supervisor';
import { setupAgents } from './agent/wiring';

if (process.env.APP_USER_DATA) app.setPath('userData', process.env.APP_USER_DATA);
const dataDir = app.getPath('userData');
mkdirSync(dataDir, { recursive: true });

let win: BrowserWindow | null = null;
let session: AppSession;
let mcp: McpHttpHandle;
let agent: AgentSupervisor;
let agents: ReturnType<typeof setupAgents>;

function push(channel: PushChannel, payload: unknown): void {
  if (win && !win.isDestroyed()) win.webContents.send(`push:${channel}`, payload);
}

/** Approval requests from the agent (set_cell), answered in order; none is ever left hanging. */
const confirms = new ConfirmQueue(
  {
    added: (req) => {
      push('confirm', req);
      win?.focus();
    },
    closed: (ev) => push('confirm-closed', ev),
  },
  () => Boolean(win && !win.isDestroyed()),
);

/** Unsaved changes or an unreviewed draft: ask before they are dropped. true = go ahead. */
function confirmDiscard(action: string): boolean {
  // Tests that drive the app without dialogs opt out (NEXTCELL_CONFIRM_DISCARD=0).
  if (process.env.NEXTCELL_CONFIRM_DISCARD === '0') return true;
  const draft = session.draft?.changes.length ?? 0;
  if (!session.workbook || (!session.dirty && !draft)) return true;
  const what = [session.dirty ? 'changes that are not saved' : '', draft ? `${draft} unreviewed agent change set${draft === 1 ? '' : 's'}` : ''].filter(Boolean).join(' and ');
  const choice = dialog.showMessageBoxSync(win!, {
    type: 'warning',
    buttons: ['Cancel', `Discard and ${action}`],
    defaultId: 0,
    cancelId: 0,
    message: `${session.summary?.fileName ?? 'This workbook'} has ${what}.`,
    detail: 'They will be lost. To keep them, cancel and save first (File > Save, ⌘S).',
  });
  return choice === 1;
}

async function newWorkbook() {
  if (!confirmDiscard('create a new workbook')) return null;
  const summary = await session.newWorkbook();
  confirms.cancelAll('workbook-closed');
  agent.attach(session.workDir!, summary.contentHash);
  if (summary.coreNote) agent.emit('event', { kind: 'status', text: summary.coreNote });
  return summary;
}

async function saveCommit(choice: 'copy' | 'overwrite' | 'same') {
  const s = session.summary;
  if (!s) throw new Error('No workbook is open.');
  session.requireEditable();
  let target: string;
  if (choice === 'copy') {
    const res = await dialog.showSaveDialog(win!, {
      title: s.isNew ? 'Save workbook' : 'Save a copy',
      defaultPath: session.suggestedSavePath(homedir()),
      filters: [{ name: 'Excel workbook', extensions: ['xlsx'] }],
      properties: ['createDirectory', 'showOverwriteConfirmation'],
    });
    if (res.canceled || !res.filePath) return null;
    target = /\.xlsx$/i.test(res.filePath) ? res.filePath : `${res.filePath.replace(/\.(xlsm|xls|xlsb)$/i, '')}.xlsx`;
    return session.saveTo(target, { allowOriginal: target === s.path });
  }
  if (choice === 'overwrite') {
    const prep = await session.savePrepare();
    if (!prep.canOverwrite) throw new Error(prep.macroEnabled ? 'A macro-enabled workbook is never overwritten: save a macro-free copy instead.' : 'This workbook cannot be overwritten; save a copy.');
    return session.saveTo(s.path, { allowOriginal: true });
  }
  const prep = await session.savePrepare();
  if (!prep.ownPath) throw new Error('Choose "Save a copy" or "Overwrite original" first.');
  return session.saveTo(s.path);
}

/**
 * Resolves when the workbook can be edited (or is shown read-only for good: too large), and with
 * null when the user kept the current workbook or a later open/new workbook replaced this one.
 * The read-only preview appears earlier, through the 'workbook' push.
 */
async function openWorkbook(path: string) {
  if (!confirmDiscard('open another workbook')) return null;
  let shown = false;
  let summary;
  try {
    summary = await session.open(path, {
      onShown: () => {
        shown = true;
        // Requests about the previous workbook can no longer be answered meaningfully.
        confirms.cancelAll('workbook-closed');
        agent.attach(session.workDir!, session.contentHash ?? undefined);
      },
    });
  } catch (err) {
    if (err instanceof OpenCancelledError) return null;
    // The previous workbook is back on screen: so is its conversation.
    if (shown && session.workDir && session.workbook) agent.attach(session.workDir, session.contentHash ?? undefined);
    throw err;
  }
  if (summary.coreNote) agent.emit('event', { kind: 'status', text: summary.coreNote });
  const autostart = process.env.AGENT_AUTOSTART !== '0';
  if (autostart && !summary.readOnly && !summary.stale && session.spec!.components.length === 0 && !agent.status().canResume) void agent.start();
  return summary;
}

/** The agent and anything else that needs the calculation engine wait until the workbook has loaded. */
function requireLoaded(): void {
  const ro = session.summary?.readOnly;
  if (ro) throw new Error(ro.reason);
}

/** Cached parity reports name the builds that computed them; an upgrade recomputes. */
function cacheVersion(): string {
  let ironcalc = 'unknown';
  try {
    ironcalc = (createRequire(import.meta.url)('@ironcalc/nodejs/package.json') as { version: string }).version;
  } catch {
    /* unknown build: reports are still keyed by the app version */
  }
  return `nextcell ${app.getVersion()} / ironcalc ${ironcalc}`;
}

type Handlers = { [K in keyof RendererApi]?: (...args: never[]) => unknown };
const handlers: Handlers = {
  openDialog: async () => {
    const res = await dialog.showOpenDialog(win!, {
      title: 'Open workbook',
      properties: ['openFile'],
      filters: [{ name: 'Excel workbooks', extensions: ['xlsx', 'xlsm', 'xls', 'xlsb'] }],
    });
    if (res.canceled || !res.filePaths[0]) return null;
    return openWorkbook(res.filePaths[0]);
  },
  openPath: (path: string) => openWorkbook(path),
  getState: () => ({ workbook: session.summary, spec: session.spec, history: session.history(), agent: agent.status(), revision: session.revision, confirms: confirms.list(), loadStatus: session.loadStatus }),
  getCells: (sheet: string, range: string) => session.requireWorkbook().getCells(session.canonicalSheet(sheet), range),
  getCell: (sheet: string, ref: string) => session.requireWorkbook().getCell(session.canonicalSheet(sheet), ref),
  resolve: (ref: string) => {
    try {
      return session.resolve(ref);
    } catch {
      return null;
    }
  },
  setCell: (sheet: string, ref: string, input: string, opts?: { coalesce?: boolean }) => session.setCell(sheet, ref, input, { coalesce: opts?.coalesce === true }),
  bindingLabel: (ref: string) => session.bindingLabel(ref),
  resolveStale: async (choice: 'keep' | 'rebuild') => {
    if (choice !== 'keep' && choice !== 'rebuild') throw new Error('Unknown choice');
    if (choice === 'rebuild') requireLoaded();
    if (choice === 'rebuild') agent.stop();
    session.resolveStale(choice);
    // Either way the old conversation (about other file contents) is not resumed.
    agent.resetSession(session.contentHash ?? undefined);
    if (choice === 'rebuild') void agent.start();
  },
  trace: (sheet: string, ref: string, direction: 'precedents' | 'dependents') => {
    requireLoaded();
    const wb = session.requireWorkbook();
    const s = session.canonicalSheet(sheet);
    // Direct links only: the core's default is the full transitive closure.
    return direction === 'precedents' ? wb.precedents(s, ref, 1) : wb.dependents(s, ref, 1);
  },
  parityReport: () => session.parityReport(),
  workbookStyles: () => session.requireWorkbook().workbookStyles(),
  sheetLayout: (sheet: string) => session.requireWorkbook().sheetLayout(session.canonicalSheet(sheet)),
  getStyles: (sheet: string, range: string) => session.requireWorkbook().getStyles(session.canonicalSheet(sheet), range),
  formattingIssues: () => session.requireWorkbook().formattingIssues(),
  updateComponent: (id: string, patch: Record<string, unknown>) => {
    if (typeof id !== 'string' || !patch || typeof patch !== 'object' || Array.isArray(patch)) throw new Error('Invalid component update');
    return session.updateComponent(id, patch);
  },
  vbaInventory: () => {
    requireLoaded();
    return session.requireWorkbook().vbaInventory();
  },
  updateLayout: (layout) => session.updateLayout(layout as never),
  addComponent: (input) => session.addComponent(input as never, 'Add').component,
  removeComponent: (id: string) => session.removeComponent(id),
  undo: () => session.undo(),
  redo: () => session.redo(),
  agentStart: (prompt?: string) => {
    requireLoaded();
    return agent.start(prompt);
  },
  // (agentSend comes from the agent wiring, which checks the same.)
  agentStop: () => agent.stop(),
  agentHistory: () => agent.history(),
  // ---- building and saving
  newWorkbook: () => newWorkbook(),
  savePrepare: () => session.savePrepare(),
  saveCommit: (choice: 'copy' | 'overwrite' | 'same') => {
    if (choice !== 'copy' && choice !== 'overwrite' && choice !== 'same') throw new Error('Unknown save choice');
    return saveCommit(choice);
  },
  draftReview: () => session.draftReview(),
  draftAccept: (ids?: number[]) => session.acceptDraft(Array.isArray(ids) ? ids.map(Number) : undefined),
  draftDiscard: (ids?: number[]) => session.discardDraft(Array.isArray(ids) ? ids.map(Number) : undefined),
  setAutoAccept: (on: boolean) => session.setAutoAccept(on === true),
  sheetRange: (sheet: string, view?: 'draft') => {
    try {
      return session.sheetRange(sheet, view === 'draft' ? 'draft' : undefined);
    } catch {
      return null;
    }
  },
  draftCells: (sheet: string, range: string) => draftView().getCells(session.canonicalSheet(sheet, draftView()), range),
  draftStyles: (sheet: string, range: string) => draftView().getStyles(session.canonicalSheet(sheet, draftView()), range),
  draftLayout: (sheet: string) => draftView().sheetLayout(session.canonicalSheet(sheet, draftView())),
  draftWorkbookStyles: () => draftView().workbookStyles(),
};

/** Sheet views of the agent's draft (the accepted workbook when there is none). */
function draftView() {
  return session.draft?.wb ?? session.requireWorkbook();
}

/** Agent choice, settings, skills and highlight-to-agent (src/main/agent/wiring.ts). */
function addAgentHandlers(): void {
  Object.assign(handlers, agents.handlers(agent));
}

function registerIpc(): void {
  for (const [name, fn] of Object.entries(handlers)) {
    ipcMain.handle(`api:${name}`, async (_e, ...args: unknown[]) => (fn as (...a: unknown[]) => unknown)(...args));
  }
  ipcMain.on('api:respondConfirm', (_e, id: string, ok: boolean) => confirms.respond(String(id), ok === true));
  agents.registerRespond(ipcMain);
  ipcMain.on('api:setTheme', (_e, theme: 'light' | 'dark' | 'system') => {
    nativeTheme.themeSource = theme;
  });
}

function createWindow(): void {
  win = new BrowserWindow({
    width: 1480,
    height: 940,
    minWidth: 1024,
    minHeight: 680,
    show: false,
    title: 'NextCell',
    titleBarStyle: 'hiddenInset',
    trafficLightPosition: { x: 14, y: 14 },
    backgroundColor: nativeTheme.shouldUseDarkColors ? '#0f1115' : '#f6f7f9',
    webPreferences: {
      preload: join(__dirname, '../preload/index.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });
  win.once('ready-to-show', () => win?.show());
  // Unsaved changes or an unreviewed draft: confirm before the window (and the app) closes.
  win.on('close', (e) => {
    if (!confirmDiscard('close')) e.preventDefault();
  });
  win.on('closed', () => confirms.cancelAll('window-closed'));
  win.webContents.setWindowOpenHandler(({ url }) => {
    if (/^https?:/.test(url)) void shell.openExternal(url);
    return { action: 'deny' };
  });
  win.webContents.on('will-navigate', (e) => e.preventDefault());
  if (process.env.ELECTRON_RENDERER_URL) void win.loadURL(process.env.ELECTRON_RENDERER_URL);
  else void win.loadFile(join(__dirname, '../renderer/index.html'));
}

function buildMenu(): void {
  Menu.setApplicationMenu(
    Menu.buildFromTemplate([
      { role: 'appMenu' },
      {
        label: 'File',
        submenu: [
          { label: 'New Workbook', accelerator: 'CmdOrCtrl+N', click: () => push('file-command', 'new') },
          { label: 'Open Workbook…', accelerator: 'CmdOrCtrl+O', click: () => void handlers.openDialog!() },
          { type: 'separator' },
          { label: 'Save', accelerator: 'CmdOrCtrl+S', click: () => push('file-command', 'save') },
          { label: 'Save As…', accelerator: 'CmdOrCtrl+Shift+S', click: () => push('file-command', 'save-as') },
          { type: 'separator' },
          { role: 'close' },
        ],
      },
      { role: 'editMenu' },
      { role: 'viewMenu' },
      { role: 'windowMenu' },
    ]),
  );
}

app.whenReady().then(async () => {
  // Dock icon when running unpackaged (a packaged app takes it from resources/icon/icon.icns).
  if (process.platform === 'darwin' && !app.isPackaged) {
    try {
      app.dock?.setIcon(join(__dirname, '../../resources/icon/icon.png'));
    } catch {
      /* the icon is cosmetic */
    }
  }
  // The calc core runs in a child process per workbook (core/worker.ts), so a
  // native abort in the engine cannot take the app down.
  session = new AppSession(createRemoteCore(spawnUtilityEngine), dataDir, (req) => confirms.request(req), { cacheVersion: cacheVersion() });
  mcp = await startMcpHttp(() =>
    createWorkbookMcpServer(session, {
      onReport: () => {
        /* the report tool call itself is rendered as a card in the chat */
      },
    }),
  );
  // Packaged: resources are unpacked from the archive (asarUnpack) because agents open them by path.
  const resourcesDir = join(__dirname, '../../resources').replace(/app\.asar(?=[\\/])/, 'app.asar.unpacked');
  agents = setupAgents({
    dataDir,
    resourcesDir,
    push,
    focusWindow: () => win?.focus(),
    canAsk: () => Boolean(win && !win.isDestroyed()),
    session: () => session,
    mcp: () => ({ url: mcp.url, token: mcp.token }),
    mcpConfig: () => mcpConfigFor(mcp),
    budgetUsd: Number(process.env.AGENT_BUDGET_USD ?? 2),
    appVersion: app.getVersion(),
  });
  agent = new AgentSupervisor({
    mcpConfig: () => mcpConfigFor(mcp),
    mcpTransport: 'http',
    budgetUsd: Number(process.env.AGENT_BUDGET_USD ?? 2),
    resolve: () => agents.resolve(),
    peek: () => agents.peek(),
  });
  addAgentHandlers();
  void agents.manager.discover().then(() => agent.refresh());
  session.on('spec', (s) => push('spec', s));
  session.on('cells', (p) => push('cells', p));
  session.on('history', (h) => push('history', h));
  session.on('workbook', (w) => push('workbook', w));
  session.on('load-progress', (s) => push('load-progress', s));
  session.on('engine-error', (m) => {
    agent.stop();
    confirms.cancelAll('workbook-closed');
    push('engine-error', m);
  });
  agent.on('event', (e: AgentEvent) => push('agent-event', e));
  let lastState: AgentStatus['state'] = 'idle';
  agent.on('status', (s: AgentStatus) => {
    // A run that ends (stopped, finished, crashed) cannot use answers to its pending requests.
    const wasRunning = lastState === 'running' || lastState === 'starting';
    lastState = s.state;
    if (wasRunning && s.state !== 'running' && s.state !== 'starting') {
      confirms.cancelAll('run-stopped');
      agents.permissions.cancelAll('run-stopped');
    }
    push('agent-status', s);
  });

  // Test/diagnostic hooks reachable via Playwright's electronApp.evaluate.
  (globalThis as Record<string, unknown>).__app = { session, mcp, agent, openWorkbook, newWorkbook, saveCommit, confirms, agents, resourcesDir };

  registerIpc();
  buildMenu();
  createWindow();
  if (process.env.OPEN_ON_LAUNCH) {
    win!.webContents.once('did-finish-load', () => void openWorkbook(process.env.OPEN_ON_LAUNCH!).catch((e) => console.error(e)));
  }
});

app.on('window-all-closed', () => {
  confirms.cancelAll('window-closed');
  agent?.dispose();
  agents?.manager.disposeAll();
  void mcp?.close();
  app.quit();
});
