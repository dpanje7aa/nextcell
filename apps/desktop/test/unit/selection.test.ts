/** Highlight-to-agent selection store logic (renderer, pure). */
import { describe, expect, it } from 'vitest';
import type { ComponentSpec } from '@shared/spec';
import { addChips, changedComponent, componentLabel, hasPicks, intersects, NO_PICKS, pickComponent, pickComponents, picksToItems, quoteItem, rangeLabel, splitRefs } from '../../src/renderer/src/lib/selection';

const comps = [
  { id: 'kpi_nav', type: 'kpi', title: 'NAV', binding: 'S!B2', options: {} },
  { id: 'chart_rev', type: 'chart', title: '', binding: 'S!A1:C9', options: {} },
  { id: 'kpi_nav_2', type: 'kpi', title: 'A very long title that goes on and on past forty characters', binding: 'S!B3', options: {} },
] as unknown as ComponentSpec[];

describe('selection picks', () => {
  it('click selects one, shift/cmd-click toggles, marquee adds', () => {
    let p = pickComponent(NO_PICKS, 'kpi_nav', false);
    expect(p.components).toEqual(['kpi_nav']);
    p = pickComponent(p, 'chart_rev', true);
    expect(p.components).toEqual(['kpi_nav', 'chart_rev']);
    p = pickComponent(p, 'kpi_nav', true);
    expect(p.components).toEqual(['chart_rev']);
    p = { ...p, range: { sheet: 'S', range: 'A1:B2' } };
    expect(pickComponent(p, 'kpi_nav', false)).toEqual({ components: ['kpi_nav'], range: null, chart: null });
    expect(pickComponents(p, ['chart_rev', 'kpi_nav'], true)).toMatchObject({ components: ['chart_rev', 'kpi_nav'], range: { sheet: 'S' } });
    expect(pickComponents(p, ['kpi_nav'], false)).toEqual({ components: ['kpi_nav'], range: null, chart: null });
    expect(hasPicks(NO_PICKS)).toBe(false);
    expect(hasPicks(p)).toBe(true);
    expect(intersects({ left: 0, top: 0, right: 10, bottom: 10 }, { left: 9, top: 9, right: 20, bottom: 20 })).toBe(true);
    expect(intersects({ left: 0, top: 0, right: 10, bottom: 10 }, { left: 10, top: 0, right: 20, bottom: 10 })).toBe(false);
  });

  it('turns picks into chips with readable labels, deduped and capped', () => {
    const items = picksToItems(
      { components: ['kpi_nav', 'chart_rev', 'kpi_nav_2', 'gone'], range: { sheet: 'Input sheet', range: 'B11:C20' }, chart: { kind: 'chart-point', componentId: 'chart_rev', seriesIndex: 0, seriesName: 'Revenue', dataIndex: 2, category: '2027', value: '1.2', label: 'Revenue · 2027' } },
      comps,
    );
    expect(items.map((i) => i.label)).toEqual(['NAV', 'A very long title that goes on and on p…', 'gone', "'Input sheet'!B11:C20", 'Revenue · 2027']);
    expect(componentLabel(comps[1], 'chart_rev')).toBe('chart chart_rev');
    expect(rangeLabel('Inputs', 'A1')).toBe('Inputs!A1');
    expect(rangeLabel("Bob's", 'A1')).toBe("'Bob''s'!A1");
    const chips = addChips([], items);
    expect(addChips(chips, items)).toHaveLength(items.length);
    expect(addChips([], Array.from({ length: 20 }, (_, i) => quoteItem(`q${i}`)))).toHaveLength(12);
    expect(quoteItem('  some   long text from the agent reply here  ')).toEqual({ kind: 'quote', text: 'some long text from the agent reply here', label: '“some long text from the age…”' });
  });
});

describe('references in agent replies', () => {
  const ids = comps.map((c) => c.id);
  const sheets = ['Inputs', 'Input sheet', 'DCF'];

  it('links known component ids and cell ranges, nothing else', () => {
    const parts = splitRefs("I changed kpi_nav and kpi_nav_2, see 'Input sheet'!B11:C20 and Inputs!$B$3; DCF!A1. Not kpi_navx, not Other!A1.", ids, sheets);
    const links = parts.filter((p) => 'component' in p || 'sheet' in p);
    expect(links).toEqual([
      { text: 'kpi_nav', component: 'kpi_nav' },
      { text: 'kpi_nav_2', component: 'kpi_nav_2' },
      { text: "'Input sheet'!B11:C20", sheet: 'Input sheet', range: 'B11:C20' },
      { text: 'Inputs!$B$3', sheet: 'Inputs', range: 'B3' },
      { text: 'DCF!A1', sheet: 'DCF', range: 'A1' },
    ]);
    expect(parts.map((p) => p.text).join('')).toBe("I changed kpi_nav and kpi_nav_2, see 'Input sheet'!B11:C20 and Inputs!$B$3; DCF!A1. Not kpi_navx, not Other!A1.");
    expect(splitRefs('plain', [], [])).toEqual([{ text: 'plain' }]);
    expect(splitRefs('inputs!b3', [], sheets)).toEqual([{ text: 'inputs!b3' }]);
  });

  it('finds the component a tool call changed', () => {
    expect(changedComponent('update_component', { id: 'kpi_nav' })).toBe('kpi_nav');
    expect(changedComponent('move_component', { id: 'x' })).toBe('x');
    expect(changedComponent('add_component', {}, 'Added chart_3 (chart) at row 4')).toBe('chart_3');
    expect(changedComponent('remove_component', { id: 'x' })).toBeNull();
    expect(changedComponent('read_range', { sheet: 'S' })).toBeNull();
  });
});
