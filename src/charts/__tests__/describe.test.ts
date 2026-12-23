import { describe, expect, it } from 'vitest';
import { DEFAULT_LOCALIZATION, resolveLocalization } from '../../i18n/messages.js';
import type { ChartData } from '../data.js';
import { chartTitle, describeChart, describePoint, describeSparkline } from '../describe.js';

const en = DEFAULT_LOCALIZATION;
const tr = resolveLocalization('tr', null);
const EUR = { type: 'currency', currencySymbol: '€', decimals: 0 } as const;
const DATA: ChartData = {
  categories: ['Q1', 'Q2', 'Q3'],
  categoryName: 'Quarter',
  series: [{ name: 'Revenue', values: [800, 950, 1200], format: EUR }, { name: 'Cost', values: [500, null, 400], format: EUR, errors: { 1: '#N/A' } }],
};

describe('a chart in words', () => {
  it('says what it is, its range, extremes and directions', () => {
    expect(describeChart(DATA, { type: 'line' }, en)).toBe(
      'Line chart, 2 series: Revenue, Cost, 3 points each. Values from €400 to €1,200. Highest: Q3, Revenue, €1,200. Lowest: Q3, Cost, €400. ' +
        'Revenue rises from €800 to €1,200. Cost falls from €500 to €400. 1 value is an error.'
    );
  });

  it('says it in Turkish', () => {
    const text = describeChart(DATA, { type: 'column', stacking: 'stacked' }, tr);
    expect(text).toContain('Yığılmış sütun grafiği, 2 seri');
    expect(text).toContain('€1.200');
  });

  it('gives shares of a pie', () => {
    const pie: ChartData = { categories: ['A', 'B', 'C'], series: [{ name: 'X', values: [50, 30, 20] }] };
    expect(describeChart(pie, { type: 'pie' }, en)).toContain('Largest: A 50%, B 30%, C 20%.');
    expect(describePoint(pie, { type: 'pie' }, 0, 1, en)).toBe('B: 30, 30%, 2 of 3');
  });

  it('says what is left out, and that there is nothing', () => {
    expect(describeChart(DATA, { type: 'line' }, en, { series: 2, points: 0 })).toMatch(/2 series and 0 points are left out/);
    expect(describeChart({ categories: [], series: [] }, { type: 'line' }, en)).toBe('There is nothing to draw. Choose data with numbers.');
  });

  it('names points, gaps and errors', () => {
    expect(describePoint(DATA, { type: 'line' }, 0, 1, en)).toBe('Q2, Revenue: €950, 2 of 3');
    expect(describePoint(DATA, { type: 'line' }, 1, 1, en)).toBe('Q2, Cost: error #N/A, 2 of 3');
  });

  it('has a name without a title', () => {
    expect(chartTitle(DATA, { type: 'line' }, en)).toBe('Line chart');
    expect(chartTitle({ ...DATA, series: DATA.series.slice(0, 1) }, { type: 'line' }, en)).toBe('Revenue');
    expect(chartTitle(DATA, { type: 'line', title: 'Year' }, en)).toBe('Year');
  });

  it('says a sparkline', () => {
    expect(describeSparkline([3, null, 9, 1], 'line', String, en)).toBe('Sparkline, 3 points, from 3 to 1, highest 9, lowest 1');
    expect(describeSparkline([3, -1, 2], 'winLoss', String, en)).toBe('Sparkline, 3 points: 2 positive, 1 negative');
    expect(describeSparkline([null], 'line', String, en)).toBe('Sparkline without numbers');
  });
});
