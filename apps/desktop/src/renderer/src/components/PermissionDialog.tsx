/**
 * An ACP agent asks to run a tool. Deny is the default (Escape and Enter
 * deny); allowing needs a click after a short delay. "Always allow" is offered
 * only for the app's own workbook tools.
 */
import { useEffect, useRef, useState } from 'react';
import { setState, useStore } from '../store';
import './agent.css';

const ARM_MS = 400;

export function PermissionDialog() {
  const queue = useStore((s) => s.permissions);
  const req = queue[0];
  const shownAt = useRef(0);
  const [armed, setArmed] = useState(false);
  const answer = (id: string, optionId: string | null) => {
    window.api.respondPermission(id, optionId);
    setState((s) => ({ permissions: s.permissions.filter((p) => p.id !== id) }));
  };
  useEffect(() => {
    if (!req) return;
    shownAt.current = performance.now();
    setArmed(false);
    (document.activeElement as HTMLElement | null)?.blur?.();
    const t = setTimeout(() => setArmed(true), ARM_MS);
    const key = (e: KeyboardEvent) => {
      if (e.key === 'Escape' || e.key === 'Enter') {
        e.preventDefault();
        e.stopImmediatePropagation();
        answer(req.id, null);
      }
    };
    window.addEventListener('keydown', key, true);
    return () => {
      clearTimeout(t);
      window.removeEventListener('keydown', key, true);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [req?.id]);
  if (!req) return null;
  const allows = req.options.filter((o) => o.kind.startsWith('allow'));
  return (
    <div className="modal-back" style={{ zIndex: 110 }}>
      <div className="modal perm" role="alertdialog" aria-modal="true" aria-labelledby="perm-title" data-testid="permission-dialog" data-workbook-tool={req.workbookTool ? '1' : '0'}>
        <div className="confirm-top">
          <h3 id="perm-title" style={{ margin: 0 }}>
            {req.agentName} wants to {req.workbookTool ? 'use a workbook tool' : 'use one of its own tools'}
          </h3>
          <span className="confirm-count">{queue.length > 1 ? `Request 1 of ${queue.length}` : ''}</span>
        </div>
        <div className="perm-title" data-testid="permission-title">
          {req.title}
        </div>
        {!req.workbookTool && (
          <div className="perm-kind">
            This is not one of NextCell's workbook tools{req.kind ? ` (kind: ${req.kind})` : ''}. It runs inside {req.agentName}, on your Mac, outside NextCell's control.
          </div>
        )}
        {req.inputPreview && <div className="perm-input">{req.inputPreview}</div>}
        <p className="confirm-note">Escape or Enter denies. {req.workbookTool ? '“Always” applies to the workbook tools only, until the agent restarts.' : 'There is no “always allow” for tools outside the workbook.'}</p>
        <div className="modal-actions">
          <button className="btn" onClick={() => answer(req.id, null)} data-testid="permission-deny">
            Deny
          </button>
          {allows.map((o) => (
            <button
              key={o.optionId}
              className={`btn ${o.kind === 'allow_once' ? 'primary' : ''}`}
              data-testid={`permission-${o.kind}`}
              aria-disabled={!armed}
              onClick={(e) => {
                if (performance.now() - shownAt.current < ARM_MS || e.detail === 0) return;
                answer(req.id, o.optionId);
              }}
            >
              {o.kind === 'allow_always' ? 'Always allow workbook tools' : 'Allow once'}
            </button>
          ))}
        </div>
      </div>
    </div>
  );
}
