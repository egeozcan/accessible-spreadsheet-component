import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import type { ChartType } from '../../types.js';
import { CHART_TYPES } from '../chart.js';
import type { ChartData } from '../data.js';
import { type ChartOptions, layoutChart } from '../geometry.js';
import { extremeOf, movePoint } from '../navigate.js';
import { roundStep, trendOf, valueScale } from '../scale.js';
import { SPARK_BOX, sparkline } from '../spark-geometry.js';

const chartData = (...values: Array<Array<number | null>>): ChartData => ({
  categories: Array.from({ length: Math.max(...values.map((v) => v.length)) }, (_, i) => `C${i + 1}`),
  series: values.map((v, i) => ({ name: `S${i + 1}`, values: v })),
});
const SIZE = { width: 480, height: 240 };
const draw = (data: ChartData, options: ChartOptions) => layoutChart(data, options, SIZE, null);
/** Without the tiniest: rounding eats differences that no chart shows. */
const finite = fc.double({ min: -1e12, max: 1e12, noNaN: true }).map((v) => (Math.abs(v) < 1e-9 ? 0 : v));

describe('value axes', () => {
  it('steps by 1, 2, 2.5 or 5', () => {
    expect([0.3, 7, 1200, 2.2].map(roundStep)).toEqual([0.5, 10, 2000, 2.5]);
  });

  it('covers its values with ascending ticks', () => {
    fc.assert(
      fc.property(finite, finite, fc.boolean(), (a, b, zero) => {
        const [low, high] = [Math.min(a, b), Math.max(a, b)];
        const scale = valueScale(low, high, { zero });
        // At 1e12 the values themselves are 1e-4 apart
        const slack = Math.max((scale.max - scale.min) * 1e-6, Math.max(Math.abs(low), Math.abs(high)) * Number.EPSILON * 2);
        expect(scale.min).toBeLessThanOrEqual(low + slack);
        expect(scale.max).toBeGreaterThanOrEqual(high - slack);
        expect(scale.max).toBeGreaterThan(scale.min);
        for (let i = 1; i < scale.ticks.length; i++) expect(scale.ticks[i]).toBeGreaterThan(scale.ticks[i - 1]);
        if (zero) expect(scale.min <= 0 && scale.max >= 0).toBe(true);
      })
    );
  });

  it('has different ticks for large values close together', () => {
    const { ticks } = valueScale(-999999999998.8398, -999999999998.8394);
    expect(new Set(ticks).size).toBe(ticks.length);
    expect(valueScale(999999999999.9958, 999999999999.996)).toMatchObject({ min: 999999999999, max: 1000000000000 });
  });

  it('keeps the bounds it is given', () => {
    expect(valueScale(0, 100, { min: 13, max: 87 })).toMatchObject({ min: 13, max: 87 });
    expect(valueScale(5, 6, { min: 90 }).max).toBeGreaterThan(90);
  });

  it('fits a trendline', () => {
    expect(trendOf([0, 1, 2, 3], [1, 3, null, 7])).toEqual({ slope: 2, intercept: 1 });
    expect(trendOf([1], [1])).toBeNull();
  });
});

describe('drawing', () => {
  it.each(CHART_TYPES)('draws a %s chart whose points are all inside it', (type) => {
    fc.assert(
      fc.property(fc.array(fc.array(fc.option(finite, { nil: null }), { minLength: 1, maxLength: 12 }), { minLength: 1, maxLength: 4 }), fc.constantFrom(undefined, 'stacked' as const, 'percent' as const), (values, stacking) => {
        const data = chartData(...values);
        const drawn = draw(data, { type, stacking });
        for (const mark of drawn.marks) expect(mark.d).not.toMatch(/NaN|Infinity|undefined/);
        for (const s of drawn.series) {
          data.categories.forEach((_, p) => {
            const at = drawn.locate(s, p);
            if (!at) return;
            expect(at.x).toBeGreaterThanOrEqual(-1);
            expect(at.x).toBeLessThanOrEqual(SIZE.width + 1);
            expect(at.y).toBeGreaterThanOrEqual(-1);
            expect(at.y).toBeLessThanOrEqual(SIZE.height + 1);
          });
        }
      }),
      { numRuns: 60 }
    );
  });

  it.each(['column', 'bar', 'line', 'area', 'scatter', 'pie'] as ChartType[])('finds the point of a %s chart under the pointer where it says it is', (type) => {
    const data = chartData([3, 5, 2, 4], ...(type === 'pie' ? [] : [[8, 9, 12, 10]]));
    const drawn = draw(data, { type });
    for (const series of drawn.series) for (let point = 0; point < 4; point++) {
      const at = drawn.locate(series, point)!;
      expect(drawn.nearest(at.x, at.y)).toEqual({ series, point });
    }
  });

  it('puts columns higher for more, and bars further', () => {
    const data = chartData([1, 5]);
    const columns = draw(data, { type: 'column' });
    expect(columns.locate(0, 1)!.y).toBeLessThan(columns.locate(0, 0)!.y);
    const bars = draw(data, { type: 'bar' });
    expect(bars.locate(0, 1)!.x).toBeGreaterThan(bars.locate(0, 0)!.x);
    // The first category is on top, as it is read
    expect(bars.locate(0, 0)!.y).toBeLessThan(bars.locate(0, 1)!.y);
  });

  it('stacks to 100%', () => {
    const drawn = draw(chartData([1, 1], [3, 1]), { type: 'column', stacking: 'percent' });
    expect(drawn.texts.filter((t) => t.kind === 'tick').map((t) => t.text)).toContain('100%');
    expect(drawn.locate(1, 0)!.y).toBeCloseTo(drawn.locate(1, 1)!.y);
  });

  it('has a legend for several series only', () => {
    expect(draw(chartData([1, 2]), { type: 'column' }).legend).toEqual([]);
    expect(draw(chartData([1, 2], [2, 3]), { type: 'column' }).legend.map((l) => l.name)).toEqual(['S1', 'S2']);
    expect(draw(chartData([1, 2], [2, 3]), { type: 'column', legend: 'none' }).legend).toEqual([]);
  });

  it('draws no more than the pixels it has', () => {
    const many = Array.from({ length: 50_000 }, (_, i) => Math.sin(i / 100));
    const drawn = draw(chartData(many), { type: 'line' });
    expect(drawn.marks.reduce((n, m) => n + m.d.length, 0)).toBeLessThan(100_000);
    // Reached all the same
    expect(drawn.locate(0, 49_999)).not.toBeNull();
  });
});

describe('moving through the points', () => {
  const data = chartData([3, null, 9, 1], [1, 1, 1, 1], [2, 2, 2, 2]);
  const shown = [0, 1, 2];

  it('goes along a series, over gaps, and stops at its ends', () => {
    expect(movePoint({ series: 0, point: 0 }, 'ArrowRight', data, shown)).toEqual({ series: 0, point: 1 });
    expect(movePoint({ series: 0, point: 3 }, 'ArrowRight', data, shown)).toEqual({ series: 0, point: 3 });
    expect(movePoint({ series: 0, point: 2 }, 'Home', data, shown)).toEqual({ series: 0, point: 0 });
  });

  it('goes from series to series at the same category', () => {
    expect(movePoint({ series: 0, point: 2 }, 'ArrowDown', data, shown)).toEqual({ series: 1, point: 2 });
    expect(movePoint({ series: 0, point: 2 }, 'ArrowDown', data, [0, 2])).toEqual({ series: 2, point: 2 });
  });

  it('goes to the extremes', () => {
    expect(movePoint({ series: 0, point: 0 }, 'h', data, shown)).toEqual({ series: 0, point: 2 });
    expect(movePoint({ series: 0, point: 0 }, 'L', data, shown)).toEqual({ series: 0, point: 3 });
    expect(extremeOf([null], 'high')).toBeNull();
  });

  it('never leaves the data, and leaves other keys alone', () => {
    const key = fc.constantFrom('ArrowRight', 'ArrowLeft', 'ArrowUp', 'ArrowDown', 'Home', 'End', 'PageUp', 'PageDown', 'h', 'l');
    fc.assert(
      fc.property(fc.array(key, { maxLength: 40 }), (keys) => {
        let at = { series: 0, point: 0 };
        for (const k of keys) at = movePoint(at, k, data, shown)!;
        expect(shown).toContain(at.series);
        expect(at.point >= 0 && at.point < 4).toBe(true);
      })
    );
    expect(movePoint({ series: 0, point: 0 }, 'Tab', data, shown)).toBeNull();
  });
});

describe('sparklines', () => {
  it('draws inside its box', () => {
    fc.assert(
      fc.property(fc.array(fc.option(finite, { nil: null }), { maxLength: 30 }), fc.constantFrom('line' as const, 'column' as const, 'winLoss' as const), (values, type) => {
        const { d, negative } = sparkline(values, type, true);
        for (const [, x, y] of (d + negative).matchAll(/[ML](-?[\d.]+) (-?[\d.]+)/g)) {
          expect(Number(x)).toBeGreaterThanOrEqual(-0.5);
          expect(Number(x)).toBeLessThanOrEqual(SPARK_BOX.width + 0.5);
          expect(Number(y)).toBeGreaterThanOrEqual(-0.5);
          expect(Number(y)).toBeLessThanOrEqual(SPARK_BOX.height + 0.5);
        }
      })
    );
  });

  it('keeps gaps and marks what stands alone', () => {
    const { d, points } = sparkline([1, null, 2, 3], 'line', false);
    expect(d.match(/M/g)).toHaveLength(2);
    expect(points).toHaveLength(1);
  });

  it('draws what is below 0 apart', () => {
    const { d, negative } = sparkline([1, -1, 2], 'winLoss', false);
    expect([d.match(/M/g)?.length, negative.match(/M/g)?.length]).toEqual([2, 1]);
  });
});
