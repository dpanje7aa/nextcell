import { _electron as electron, type ElectronApplication, type Page } from '@playwright/test';
import { mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';

export const ROOT = resolve(import.meta.dirname, '../..');
export const FIXTURES = join(ROOT, 'test/fixtures');
export const WORKBOOK = join(FIXTURES, 'Portfolio.xlsx');
export const FAKE_CLAUDE = join(FIXTURES, 'fake-claude.mjs');

export interface Launched {
  app: ElectronApplication;
  page: Page;
  userData: string;
}

export function tempDir(prefix = 'nextcell-e2e-'): string {
  return mkdtempSync(join(tmpdir(), prefix));
}

export async function launch(opts: { userData?: string; env?: Record<string, string> } = {}): Promise<Launched> {
  const userData = opts.userData ?? tempDir();
  // PACKAGED_APP: path to the executable inside a packaged NextCell.app (see packaged.spec.ts).
  const packaged = process.env.PACKAGED_APP;
  const app = await electron.launch({
    ...(packaged ? { executablePath: packaged } : {}),
    args: packaged ? [] : [join(ROOT, 'out/main/index.js')],
    cwd: ROOT,
    env: {
      ...(process.env as Record<string, string>),
      // The real engine by default. A test opts into the fake (canned data, TEST DATA banner) explicitly.
      CALC_CORE: 'real',
      APP_USER_DATA: userData,
      AGENT_AUTOSTART: '0',
      // Never reach the real CLI from tests unless a test overrides this.
      CLAUDE_BIN: FAKE_CLAUDE,
      // No "unsaved changes" prompts when tests open another file or quit.
      NEXTCELL_CONFIRM_DISCARD: '0',
      ...opts.env,
    },
  });
  const page = await app.firstWindow();
  await page.waitForSelector('[data-testid="app"]');
  return { app, page, userData };
}

export async function openWorkbook(page: Page, path = WORKBOOK): Promise<void> {
  await page.evaluate((p) => window.api.openPath(p), path);
  await page.waitForSelector('[data-testid="view-tabs"]');
}

/** Load a dashboard spec through the session's validated API (main process). */
export async function loadSpec(app: ElectronApplication, spec: unknown): Promise<void> {
  await app.evaluate((_e, s) => {
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const session = (globalThis as any).__app.session;
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const sp = s as any;
    for (const c of sp.components) {
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      const r = sp.layout.find((l: any) => l.id === c.id);
      session.addComponent({ ...c, rect: r ? { x: r.x, y: r.y, w: r.w, h: r.h } : undefined });
    }
    session.setTitle(sp.title);
  }, spec);
}

export async function mcpEndpoint(app: ElectronApplication): Promise<{ url: string; token: string }> {
  return app.evaluate(() => {
    const m = (globalThis as unknown as { __app: { mcp: { url: string; token: string } } }).__app.mcp;
    return { url: m.url, token: m.token };
  });
}
