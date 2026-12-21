/**
 * Pending approval requests (the agent's set_cell). Every request is answered
 * exactly once: by the user, or by cancelAll() when the run stops, the
 * workbook closes or the window goes away. Requests are shown in arrival order.
 */
import { randomUUID } from 'node:crypto';
import type { ConfirmClosed, ConfirmRequest } from '@shared/ipc';

export type ConfirmInput = Omit<ConfirmRequest, 'id' | 'requestedAt'>;
export type ConfirmAnswer = 'allowed' | 'denied' | 'cancelled';

export class ConfirmQueue {
  private pending = new Map<string, { req: ConfirmRequest; resolve: (a: ConfirmAnswer) => void }>();

  constructor(
    private notify: {
      added(req: ConfirmRequest): void;
      closed(ev: ConfirmClosed): void;
    },
    /** False when there is nobody to ask (no window): requests are declined at once. */
    private canAsk: () => boolean = () => true,
  ) {}

  request(input: ConfirmInput): Promise<ConfirmAnswer> {
    if (!this.canAsk()) return Promise.resolve('cancelled');
    const req: ConfirmRequest = { ...input, id: randomUUID(), requestedAt: Date.now() };
    return new Promise((resolve) => {
      this.pending.set(req.id, { req, resolve });
      this.notify.added(req);
    });
  }

  /** The user's answer. Unknown or already-answered ids are ignored. */
  respond(id: string, ok: boolean): void {
    const p = this.pending.get(id);
    if (!p) return;
    this.pending.delete(id);
    p.resolve(ok === true ? 'allowed' : 'denied');
    this.notify.closed({ ids: [id], reason: ok === true ? 'allowed' : 'denied' });
  }

  /** Decline everything still waiting (run stopped, workbook closed). Returns how many. */
  cancelAll(reason: ConfirmClosed['reason']): number {
    const all = [...this.pending.values()];
    this.pending.clear();
    for (const p of all) p.resolve('cancelled');
    if (all.length) this.notify.closed({ ids: all.map((p) => p.req.id), reason });
    return all.length;
  }

  list(): ConfirmRequest[] {
    return [...this.pending.values()].map((p) => p.req);
  }

  get size(): number {
    return this.pending.size;
  }
}
