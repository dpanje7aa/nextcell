import { contextBridge, ipcRenderer, webUtils } from 'electron';
import type { PushChannel, RendererApi } from '../shared/ipc';

const invoke =
  (name: string) =>
  (...args: unknown[]) =>
    ipcRenderer.invoke(`api:${name}`, ...args);

const methods = [
  'openDialog', 'openPath', 'getState', 'getCells', 'getCell', 'resolve', 'setCell', 'trace', 'parityReport', 'vbaInventory',
  'updateLayout', 'addComponent', 'removeComponent', 'undo', 'redo', 'agentStart', 'agentSend', 'agentStop', 'agentHistory',
  'bindingLabel', 'resolveStale', 'workbookStyles', 'sheetLayout', 'getStyles', 'formattingIssues', 'updateComponent',
  // Agent choice, settings and skills
  'agentCatalog', 'agentRediscover', 'agentSaveCustom', 'agentRemoveCustom', 'agentSetDefault', 'agentTest', 'agentConfirmUnlocked',
  'agentRunSettings', 'agentSetRunSettings', 'agentClearWorkbookOverride', 'agentSetUserSkillEnabled',
  // Building and saving
  'newWorkbook', 'savePrepare', 'saveCommit', 'draftReview', 'draftAccept', 'draftDiscard', 'setAutoAccept', 'sheetRange',
  'draftCells', 'draftStyles', 'draftLayout', 'draftWorkbookStyles',
] as const;

const api: Record<string, unknown> = Object.fromEntries(methods.map((m) => [m, invoke(m)]));
api.getPathForFile = (file: File) => webUtils.getPathForFile(file);
api.respondConfirm = (id: string, ok: boolean) => ipcRenderer.send('api:respondConfirm', id, ok);
api.respondPermission = (id: string, optionId: string | null) => ipcRenderer.send('api:respondPermission', id, optionId);
api.setTheme = (theme: string) => ipcRenderer.send('api:setTheme', theme);
api.on = (channel: PushChannel, cb: (payload: unknown) => void) => {
  const listener = (_e: unknown, payload: unknown) => cb(payload);
  ipcRenderer.on(`push:${channel}`, listener);
  return () => ipcRenderer.removeListener(`push:${channel}`, listener);
};

contextBridge.exposeInMainWorld('api', api as unknown as RendererApi);
