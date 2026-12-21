/**
 * Highlight-to-agent glue: Cmd+L adds the current selection (or text selected
 * in a reply) to the chat, Escape clears the selection, and a small floating
 * bar offers "Ask about this" / "Change this" whenever something is selected.
 */
import { useEffect } from 'react';
import { getState, setState, useStore } from '../store';
import { addChips, hasPicks, NO_PICKS, picksToItems, quoteItem } from '../lib/selection';
import { AgentSettings } from './AgentSettings';
import { PermissionDialog } from './PermissionDialog';
import { UnlockDialog, loadRunSettings } from './ChatPanel';

/** Put the current selection into the chat as chips and focus the message box. */
export function addSelectionToChat(hint?: string): boolean {
  const s = getState();
  const text = window.getSelection()?.toString().trim() ?? '';
  const inReply = text && (window.getSelection()?.anchorNode?.parentElement?.closest('.msg.assistant, .report') ?? null);
  const items = inReply ? [quoteItem(text)] : picksToItems(s.picks, s.spec?.components ?? []);
  if (!items.length) return false;
  setState((st) => ({
    chips: addChips(st.chips, items),
    rightTab: 'agent',
    focusComposer: st.focusComposer + 1,
    composerHint: hint ?? st.composerHint,
    picks: inReply ? st.picks : NO_PICKS,
  }));
  if (inReply) window.getSelection()?.removeAllRanges();
  return true;
}

export function SelectionLayer() {
  const picks = useStore((s) => s.picks);
  const spec = useStore((s) => s.spec);
  const hasWorkbook = useStore((s) => Boolean(s.workbook));
  useEffect(() => {
    const key = (e: KeyboardEvent) => {
      if (e.metaKey && !e.shiftKey && !e.altKey && e.key.toLowerCase() === 'l') {
        if (addSelectionToChat()) e.preventDefault();
        return;
      }
      if (e.key === 'Escape') {
        const el = e.target as HTMLElement;
        if (el.closest('input, textarea, select, .cm-editor, .modal')) return;
        if (hasPicks(getState().picks)) setState({ picks: NO_PICKS });
      }
    };
    window.addEventListener('keydown', key);
    return () => window.removeEventListener('keydown', key);
  }, []);
  if (!hasWorkbook || !hasPicks(picks)) return null;
  const items = picksToItems(picks, spec?.components ?? []);
  const what = items.length === 1 ? items[0].label : `${items.length} items: ${items.map((i) => i.label).join(', ')}`;
  return (
    <div className="sel-bar" data-testid="selection-bar" onMouseDown={(e) => e.stopPropagation()}>
      <span className="what" title={items.map((i) => i.label).join('\n')}>
        {what}
      </span>
      <button className="btn" data-testid="ask-about-this" onClick={() => addSelectionToChat('Ask about the selection…')}>
        Ask about this
      </button>
      <button className="btn primary" data-testid="change-this" onClick={() => addSelectionToChat('Describe the change, e.g. “make this a bar chart”…')}>
        Change this
      </button>
      <span className="kbd" title="Add the selection to the chat">
        ⌘L
      </span>
      <button className="iconbtn" aria-label="Clear selection" title="Clear selection (Esc)" onClick={() => setState({ picks: NO_PICKS })}>
        ×
      </button>
    </div>
  );
}

/**
 * Everything the agent layer mounts at the app root (one line in App.tsx):
 * selection bar, agents settings, permission and confirmation dialogs, and the
 * push listeners for the agent catalog and permission requests.
 */
export function AgentLayer() {
  const workbookId = useStore((s) => s.workbook?.id);
  useEffect(() => {
    const offs = [
      window.api.on('agent-permission', (req) => setState((s) => ({ permissions: s.permissions.some((p) => p.id === req.id) ? s.permissions : [...s.permissions, req] }))),
      window.api.on('agent-permission-closed', (ev) => setState((s) => ({ permissions: s.permissions.filter((p) => !ev.ids.includes(p.id)) }))),
      window.api.on('agent-catalog', (catalog) => {
        setState({ catalog });
        void loadRunSettings();
      }),
    ];
    void window.api.agentCatalog().then((catalog) => setState({ catalog }));
    return () => offs.forEach((o) => o());
  }, []);
  // A different workbook: drop the selection and chips that belonged to the last one.
  useEffect(() => {
    setState({ picks: NO_PICKS, chips: [], composerHint: null });
    void loadRunSettings();
  }, [workbookId]);
  return (
    <>
      <SelectionLayer />
      <AgentSettings />
      <PermissionDialog />
      <UnlockDialog />
    </>
  );
}
