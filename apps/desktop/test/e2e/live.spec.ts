/**
 * M7 live run: the user's real `claude` CLI, real subscription, budget $2.
 * Gated behind LIVE=1. Records the raw NDJSON stream as a fixture.
 */
import { test, expect } from '@playwright/test';
import { existsSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { FIXTURES, launch, openWorkbook, ROOT } from './helpers';

test.skip(process.env.LIVE !== '1', 'live run only with LIVE=1');
test.setTimeout(20 * 60_000);

test('M7: live Claude Code builds a dashboard through the MCP tools', async () => {
  const core = process.env.CALC_CORE ?? 'fake';
  // LIVE_WORKBOOK=<path> runs on another workbook; outputs get its name as a tag.
  const workbook = process.env.LIVE_WORKBOOK;
  const tag = `${core === 'real' ? '-real' : ''}${workbook ? `-${basename(workbook).replace(/\.[^.]+$/, '')}` : ''}`;
  const raw = join(FIXTURES, `recorded-live${tag}.ndjson`);
  if (existsSync(raw)) rmSync(raw);
  const { app, page } = await launch({
    env: { CLAUDE_BIN: '', AGENT_AUTOSTART: '1', AGENT_BUDGET_USD: '2', AGENT_RAW_LOG: raw, CALC_CORE: core },
  });
  await openWorkbook(page, workbook);
  await expect(page.getByTestId('agent-state')).toHaveText(/running|starting/, { timeout: 30_000 });
  await expect(page.getByTestId('chat-result').or(page.getByTestId('agent-error'))).toBeVisible({ timeout: 18 * 60_000 });
  await page.waitForTimeout(1500);
  const state = await page.evaluate(() => window.api.getState());
  const history = await page.evaluate(() => window.api.agentHistory());
  const result = history.filter((e) => e.kind === 'result').at(-1) as { costUsd?: number; permissionDenials: number; isError: boolean; numTurns?: number; durationMs?: number } | undefined;
  const tools = history.filter((e) => e.kind === 'tool-start').map((e) => (e as { name: string }).name);
  const toolErrors = history.filter((e) => e.kind === 'tool-end' && (e as { isError: boolean }).isError).length;
  const summary = {
    components: state.spec!.components.map((c) => `${c.id}:${c.type}:${c.title}`),
    costUsd: result?.costUsd,
    permissionDenials: result?.permissionDenials,
    isError: result?.isError,
    numTurns: result?.numTurns,
    durationMs: result?.durationMs,
    tools,
    toolErrors,
    errors: history.filter((e) => e.kind === 'error'),
    // Size of every tool result the model received (from the raw stream).
    toolResultChars: toolResultSizes(raw),
  };
  writeFileSync(join(ROOT, `screenshots/live-run${tag}.json`), JSON.stringify(summary, null, 2));
  console.log(JSON.stringify(summary, null, 2));
  for (const theme of ['light', 'dark'] as const) {
    if ((await page.evaluate(() => document.documentElement.dataset.theme)) !== theme) await page.getByTestId('theme-toggle').click();
    await page.waitForTimeout(700);
    await page.screenshot({ path: join(ROOT, `screenshots/live${tag}-dashboard-${theme}.png`) });
  }
  expect(result).toBeDefined();
  expect(result!.permissionDenials).toBe(0);
  expect(state.spec!.components.length).toBeGreaterThanOrEqual(4);
  // Every component rendered without a binding error.
  await expect(page.locator('.card-error')).toHaveCount(0);
  await app.close();
});

function toolResultSizes(rawPath: string): { tool: string; chars: number }[] {
  if (!existsSync(rawPath)) return [];
  const names = new Map<string, string>();
  const out: { tool: string; chars: number }[] = [];
  for (const line of readFileSync(rawPath, 'utf8').split('\n')) {
    if (!line.trim()) continue;
    let ev: { type?: string; message?: { content?: unknown } };
    try {
      ev = JSON.parse(line);
    } catch {
      continue;
    }
    const content = Array.isArray(ev.message?.content) ? (ev.message!.content as Record<string, unknown>[]) : [];
    for (const c of content) {
      if (c.type === 'tool_use') names.set(String(c.id), String(c.name).replace(/^mcp__workbook__/, ''));
      if (c.type === 'tool_result') out.push({ tool: names.get(String(c.tool_use_id)) ?? '?', chars: JSON.stringify(c.content ?? '').length });
    }
  }
  return out;
}
