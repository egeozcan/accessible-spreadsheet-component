import { describe, expect, it } from 'vitest';
import fc from 'fast-check';
import { AxisLayout, AxisMemo, type AxisLines, type HiddenLines } from '../axis-layout.js';

/** What `AxisLayout` answers, worked out line by line. */
class NaiveAxis {
  readonly hidden: boolean[];
  readonly sizes: number[];
  constructor(private readonly _lines: AxisLines) {
    const { count, size, sizes, preview, hidden = [] } = _lines;
    this.hidden = Array.from({ length: count }, (_, i) =>
      hidden.some((h) => (Array.isArray(h) ? h.some(([a, b]) => i >= a && i <= b) : ((h as Set<number> | undefined)?.has(i) ?? false)))
    );
    if (this.hidden.every(Boolean)) this.hidden[0] = false;
    this.sizes = this.hidden.map((h, i) => (h ? 0 : preview?.lines.includes(i) ? preview.size : (sizes?.get(i) ?? size)));
  }
  get visible(): number[] {
    return this.hidden.flatMap((h, i) => (h ? [] : [i]));
  }
  start(i: number): number {
    return this.sizes.slice(0, Math.max(0, Math.min(i, this._lines.count))).reduce((a, b) => a + b, 0);
  }
  at(px: number): number {
    const starting = this.visible.filter((i) => this.start(i) <= px);
    return starting[starting.length - 1] ?? this.visible[0];
  }
  next(i: number, dir: 1 | -1): number {
    for (let n = i + dir; n >= 0 && n < this._lines.count; n += dir) if (!this.hidden[n]) return n;
    return -1;
  }
}

const previewArb = (line: fc.Arbitrary<number>): fc.Arbitrary<{ lines: readonly number[]; size: number }> =>
  fc.record({ lines: fc.array(line, { maxLength: 6 }), size: fc.integer({ min: 1, max: 60 }) });

const linesArb: fc.Arbitrary<AxisLines> = fc.integer({ min: 1, max: 40 }).chain((count) => {
  const line = fc.integer({ min: 0, max: count + 3 });
  const ranges = fc.array(fc.tuple(line, fc.integer({ min: 0, max: 8 })).map(([from, n]) => [from, from + n] as const), { maxLength: 5 });
  const set = fc.array(line, { maxLength: 25 }).map((all) => new Set(all));
  return fc.record(
    {
      count: fc.constant(count),
      size: fc.integer({ min: 1, max: 40 }),
      sizes: fc.array(fc.tuple(line, fc.integer({ min: 1, max: 60 })), { maxLength: 12 }).map((all) => new Map(all)),
      preview: fc.option(previewArb(line), { nil: null }),
      hidden: fc.array(fc.oneof<fc.Arbitrary<HiddenLines | undefined>[]>(ranges, set, fc.constant(undefined)), { maxLength: 3 }),
    },
    { requiredKeys: ['count', 'size'] }
  );
});

describe('AxisLayout', () => {
  it('answers as an array of all lines does', () => {
    fc.assert(
      fc.property(linesArb, (lines) => {
        const axis = new AxisLayout(lines);
        const naive = new NaiveAxis(lines);
        const { count } = lines;
        const { visible } = naive;
        expect(axis.visibleCount).toBe(visible.length);
        expect(axis.total).toBe(naive.start(count));
        for (let i = 0; i < count; i++) {
          expect(axis.isHidden(i)).toBe(naive.hidden[i]);
          expect(axis.size(i)).toBe(naive.sizes[i]);
          expect(axis.next(i, 1)).toBe(naive.next(i, 1));
          expect(axis.next(i, -1)).toBe(naive.next(i, -1));
          const after = naive.next(i, 1);
          const before = naive.next(i, -1);
          expect(axis.nearest(i)).toBe(!naive.hidden[i] ? i : after >= 0 ? after : before);
          const within = visible.filter((v) => v >= i - 2 && v <= i + 1);
          expect(axis.nearestIn(i, i - 2, i + 1)).toBe(within.find((v) => v >= i) ?? within.pop() ?? -1);
          expect(axis.toward(i, -1)).toBe(!naive.hidden[i] ? i : before >= 0 ? before : after);
          expect(axis.visibleBetween(i, count + 2)).toEqual(visible.filter((v) => v >= i));
          expect(axis.visibleBetween(-1, i)).toEqual(visible.filter((v) => v <= i));
        }
        for (let i = -1; i <= count + 1; i++) {
          expect(axis.start(i)).toBe(naive.start(i));
          expect(axis.visibleIndex(i)).toBe(visible.filter((v) => v < i).length);
          const { defaults, px } = axis.before(i);
          expect(defaults * lines.size + px).toBe(naive.start(i));
        }
        visible.forEach((line, index) => expect(axis.visibleAt(index)).toBe(line));
        for (let px = -3; px <= axis.total + 5; px += 1.5) {
          expect(axis.at(px)).toBe(naive.at(px));
          expect(axis.countBefore(px)).toBe(px <= 0 ? 0 : visible.filter((v) => naive.start(v) < px).length);
        }
        // The runs are the whole axis, in order
        let next = 0;
        for (const run of axis.runs()) {
          expect(run.from).toBe(next);
          for (let i = 0; i < run.count; i++, next++) {
            expect(naive.hidden[next]).toBe(run.hidden);
            expect(run.size ?? lines.size).toBe(naive.sizes[next]);
          }
        }
        expect(next).toBe(count);
      }),
      { numRuns: 300 }
    );
  });

  it('finds the line that starts at its own start, with fractional sizes', () => {
    fc.assert(
      fc.property(fc.double({ min: 5, max: 200, noNaN: true }), fc.integer({ min: 0, max: 5000 }), (size, i) => {
        const axis = new AxisLayout({ count: 5001, size, sizes: new Map([[7, size / 3]]), hidden: [[[20, 30]]] });
        const line = axis.nearest(i);
        expect(axis.at(axis.start(line))).toBe(line);
        expect(axis.countBefore(axis.start(line))).toBe(axis.visibleIndex(line));
      })
    );
  });

  it('shows the first line of an axis that is hidden as a whole', () => {
    const axis = new AxisLayout({ count: 5, size: 10, hidden: [[[0, 1]], new Set([2, 3, 4])] });
    expect(axis.visibleBetween(0, 4)).toEqual([0]);
    expect(axis.total).toBe(10);
    expect(new AxisLayout({ count: 1, size: 10, hidden: [[[0, 0]]] }).isHidden(0)).toBe(false);
  });

  it('keeps only what differs from the default', () => {
    const axis = new AxisLayout({ count: 1_000_000, size: 28, sizes: new Map([[10, 50]]), hidden: [[[100, 999_998]]] });
    expect(axis.runs()).toHaveLength(5);
    expect(axis.start(999_999)).toBe(99 * 28 + 50);
    expect(axis.visibleCount).toBe(101);
    expect(axis.at(1e9)).toBe(999_999);
  });

  it('is made again only when something it is made of changed', () => {
    const memo = new AxisMemo();
    const sizes = new Map([[1, 5]]);
    const hidden = new Set([3]);
    const lines = (size = 10): AxisLines => ({ count: 9, size, sizes, hidden: [hidden] });
    const first = memo.get(lines());
    expect(memo.get(lines())).toBe(first);
    expect(memo.get(lines(11))).not.toBe(first);
    const second = memo.get(lines(), 1);
    expect(second).not.toBe(first);
    sizes.set(2, 7);
    expect(memo.get(lines(), 1)).toBe(second);
    expect(memo.get(lines(), 2).size(2)).toBe(7);
  });
});
