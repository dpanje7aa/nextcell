/**
 * Wires agent choice, settings, permissions and highlight-to-agent into the
 * main process: builds the AgentManager and the IPC handlers the renderer
 * calls. Kept out of index.ts so that file only gains a few lines.
 */
import { safeStorage, type IpcMain } from 'electron';
import { join } from 'node:path';
import type { AgentCatalog, AgentPermissionClosed, AgentPermissionRequest, CustomAgentInput, RunSettings, SelectionItem } from '@shared/agents';
import type { AgentSupervisor } from './supervisor';
import { AgentManager } from './manager';
import { PermissionBroker } from './permissions';
import { buildSelectionContext, withSelection } from './selectionContext';
import type { AppSession } from '../session';
import type { Encryptor } from './config';

export interface AgentWiringOptions {
  dataDir: string;
  resourcesDir: string;
  push(channel: 'agent-permission' | 'agent-permission-closed' | 'agent-catalog', payload: AgentPermissionRequest | AgentPermissionClosed | AgentCatalog): void;
  focusWindow(): void;
  canAsk(): boolean;
  session: () => AppSession;
  mcp: () => { url: string; token: string };
  mcpConfig: () => object;
  budgetUsd: number;
  appVersion: string;
}

/** macOS Keychain through Electron safeStorage; probed only when a value is stored or read. */
export const keychain: Encryptor = {
  available: () => {
    try {
      return safeStorage.isEncryptionAvailable();
    } catch {
      return false;
    }
  },
  encrypt: (s) => safeStorage.encryptString(s),
  decrypt: (b) => safeStorage.decryptString(b),
};

export function setupAgents(o: AgentWiringOptions) {
  const permissions = new PermissionBroker(
    {
      added: (req) => {
        o.push('agent-permission', req);
        o.focusWindow();
      },
      closed: (ev) => o.push('agent-permission-closed', ev),
    },
    o.canAsk,
  );
  const manager = new AgentManager({
    userData: o.dataDir,
    resourcesDir: o.resourcesDir,
    encryptor: keychain,
    permissions,
    mcp: o.mcp,
    mcpConfig: o.mcpConfig,
    budgetUsd: o.budgetUsd,
    workDir: () => o.session().workDir,
    appVersion: o.appVersion,
    offlineRegistry: process.env.AGENT_REGISTRY_OFFLINE === '1',
    home: process.env.AGENT_SKILLS_HOME || undefined,
    onCatalog: (c) => o.push('agent-catalog', c),
  });

  /** Highlight-to-agent: the selection goes in front of the message, wrapped as data. */
  async function send(agent: AgentSupervisor, text: string, context?: SelectionItem[]): Promise<void> {
    // The agent needs the calculation engine: not while the workbook loads, nor when it is too large.
    const ro = o.session().summary?.readOnly;
    if (ro) throw new Error(ro.reason);
    const t = String(text ?? '');
    const items = Array.isArray(context) ? context.slice(0, 50) : [];
    if (!items.length) return agent.start(t);
    const s = o.session();
    const block = await buildSelectionContext(
      {
        spec: () => s.spec,
        resolve: (ref) => s.resolve(ref),
        getCells: (sheet, range) => s.requireWorkbook().getCells(s.canonicalSheet(sheet), range),
      },
      items,
    );
    const labels = items.map((i) => String(i.label ?? '').slice(0, 60)).filter(Boolean);
    return agent.start(withSelection(block, t), `${t}\n— with ${labels.join(' · ')}`);
  }

  function handlers(agent: AgentSupervisor) {
    const view = async () => {
      const v = await manager.view();
      agent.refresh();
      return v;
    };
    return {
      agentSend: (text: string, context?: SelectionItem[]) => send(agent, text, context),
      agentCatalog: () => manager.discover(),
      agentRediscover: () => manager.discover({ refresh: true }),
      agentSaveCustom: (input: CustomAgentInput) => manager.saveCustom(input),
      agentRemoveCustom: (id: string) => manager.removeCustom(String(id)),
      agentSetDefault: async (id: string) => {
        manager.setRunSettings({ agentId: String(id) }, 'default');
        agent.refresh();
        return manager.getCatalog();
      },
      agentTest: (id: string) => manager.test(String(id), join(o.dataDir, 'agent-test-sandbox')),
      agentConfirmUnlocked: (id: string) => {
        manager.config.confirmUnlocked(String(id));
        o.push('agent-catalog', manager.getCatalog());
      },
      agentRunSettings: () => view(),
      agentSetRunSettings: (patch: RunSettings, scope: 'workbook' | 'default') => {
        manager.setRunSettings(patch ?? {}, scope === 'default' ? 'default' : 'workbook');
        return view();
      },
      agentClearWorkbookOverride: () => {
        manager.clearWorkbookOverride();
        return view();
      },
      agentSetUserSkillEnabled: (id: string, on: boolean) => {
        manager.config.setUserSkillEnabled(String(id), on === true);
        return view();
      },
    };
  }

  function registerRespond(ipcMain: IpcMain): void {
    ipcMain.on('api:respondPermission', (_e, id: string, optionId: string | null) => permissions.respond(String(id), typeof optionId === 'string' ? optionId : null));
  }

  return {
    manager,
    permissions,
    handlers,
    registerRespond,
    resolve: () => manager.discover().then(() => manager.resolve()),
    peek: () => manager.peek(),
  };
}
