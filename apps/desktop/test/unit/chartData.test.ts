import { describe, expect, it } from 'vitest';
import type { CellData } from '@contract';
import { chartData, firstColumnIsLabels } from '../../src/renderer/src/lib/chartData';

const n = (value: number, formatted = String(value)): CellData => ({ ref: 'A1', type: 'number', value, formatted });
const s = (value: string): CellData => ({ ref: 'A1', type: 'string', value, formatted: value });
const e: CellData = { ref: 'A1', type: 'empty', value: null, formatted: '' };

describe('chart label column', () => {
  it('Damodaran cash-flow block: blank header, periods 1..3 then "Terminal year" are labels, not a series', () => {
    const cells = [
      [e, s('Revenues'), s('EBIT')],
      [n(1), n(22853.67, '$22,853.67'), n(3213.95, '$3,213.95')],
      [n(2), n(23996.35, '$23,996.35'), n(3374.64, '$3,374.64')],
      [n(3), n(25196.17, '$25,196.17'), n(3543.37, '$3,543.37')],
      [s('Terminal year'), n(36634.4, '$36,634.40'), n(5151.95, '$5,151.95')],
    ];
    const d = chartData(cells, 'columns', true);
    expect(d.categories).toEqual(['1', '2', '3', 'Terminal year']);
    expect(d.series.map((x) => x.name)).toEqual(['Revenues', 'EBIT']);
    expect(d.series[0].fmt).toBe('currency');
  });
  it('year columns are labels even with a header', () => {
    expect(firstColumnIsLabels([s('Year'), s('Sales')], [[n(2024), n(5.5)], [n(2025), n(6.1)], [n(2026), n(7)]])).toBe(true);
  });
  it('a numeric first column with its own header is a series', () => {
    const cells = [[s('Cost'), s('Price')], [n(3.5), n(10)], [n(2.25), n(12)], [n(7), n(9)]];
    const d = chartData(cells, 'columns', true);
    expect(d.categories).toEqual(['1', '2', '3']);
    expect(d.series.map((x) => x.name)).toEqual(['Cost', 'Price']);
  });
  it('a single column is never consumed as labels', () => {
    expect(chartData([[s('Ret')], [n(1)], [n(2)]], 'columns', true).series).toHaveLength(1);
  });
});
