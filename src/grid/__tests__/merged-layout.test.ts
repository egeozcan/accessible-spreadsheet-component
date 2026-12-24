import { describe, expect, it } from 'vitest';
import fc from 'fast-check';
import type { CellData, SelectionRange, SheetMerge } from '../../types.js';
import { MergeIndex } from '../../merges/merge.js';
import { AxisLayout, type AxisLines } from '../axis-layout.js';
import { borderGrid } from '../cell-borders.js';
import { linesToRender, mergedEdges, mergedInRow, mergedStyles } from '../merged-layout.js';
import { type Pane, isLineInView, placeOf, scrollToShow, spanSize } from '../window.js';

const range = (r1: number, c1: number, r2: number, c2: number): SelectionRange => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });
const pane = (size: number, header: number, lines: Partial<AxisLines> = {}, rest: Partial<Pane> = {}): Pane => ({
  axis: new AxisLayout({ count: 200, size, ...lines }),
  scroll: 0,
  view: 300,
  initial: 300,
  header,
  frozen: 0,
  ...rest,
});
const rowPane = (lines?: Partial<AxisLines>, rest?: Partial<Pane>) => pane(28, 28, lines, rest);
const colPane = (lines?: Partial<AxisLines>, rest?: Partial<Pane>) => pane(100, 50, lines, rest);
const index = (rows: Pane, cols: Pane, ...ranges: SelectionRange[]) =>
  new MergeIndex(ranges.map((r, i): SheetMerge => ({ id: `m${i}`, range: r })), { rows: rows.axis, cols: cols.axis });

describe('the size of merged cells', () => {
  it('is that of their visible lines', () => {
    const rows = rowPane({ sizes: new Map([[1, 40]]), hidden: [new Set([2])] });
    const cols = colPane({ sizes: new Map([[0, 60]]) });
    const merge = index(rows, cols, range(0, 0, 3, 1)).mergeAt({ row: 0, col: 0 })!;
    expect(mergedStyles(rows, cols, merge)).toEqual({ width: '160px', height: `${28 + 40 + 28}px`, 'margin-bottom': '-68px' });
  });

  it('shrinks over the frozen line as they are scrolled away, down to the frozen part', () => {
    const at = (scroll: number) => spanSize(rowPane({}, { frozen: 2, scroll }), 1, 5);
    expect([at(0), at(28), at(100), at(1000)]).toEqual([140, 112, 40, 28]);
    // Wholly frozen, or not at all
    expect(spanSize(rowPane({}, { frozen: 2, scroll: 50 }), 0, 1)).toBe(56);
    expect(spanSize(rowPane({}, { frozen: 2, scroll: 50 }), 2, 3)).toBe(56);
  });

  it('never lies over a cell that is scrolled to its place', () => {
    fc.assert(
      fc.property(fc.nat(4), fc.nat(6), fc.nat(1500), fc.integer({ min: 1, max: 5 }), (first, more, scroll, frozen) => {
        const p = rowPane({}, { frozen, scroll });
        fc.pre(first < frozen);
        const last = first + more;
        const bottom = p.header + p.axis.start(first) + spanSize(p, first, last);
        const next = placeOf(p, last + 1);
        // The next row starts where it ends, or under the frozen rows
        expect(bottom <= Math.max(next.start, p.header + p.axis.start(frozen))).toBe(true);
      })
    );
  });

  it('is cut where a cell that only its column freezes slides under the frozen rows', () => {
    const rows = rowPane({}, { frozen: 1, scroll: 40 });
    const cols = colPane({}, { frozen: 1 });
    const merge = index(rows, cols, range(2, 0, 4, 1)).mergeAt({ row: 2, col: 0 })!;
    expect(mergedStyles(rows, cols, merge)['clip-path']).toBe('inset(12px 0 0 0)');
  });
});

it('counts as in view while any of its lines is', () => {
  const p = rowPane({}, { scroll: 280 });
  expect(isLineInView(p, 2)).toBe(false);
  expect(isLineInView(p, 2, 9)).toBe(false);
  expect(isLineInView(p, 2, 10)).toBe(true);
  // Shown as a whole
  expect(scrollToShow(p, 17, 20)).toBe(21 * 28 - 272);
});

describe('linesToRender()', () => {
  it('adds the line a merge is shown on, wherever that is, and nothing without merges', () => {
    const rows = rowPane({}, { scroll: 100 * 28 });
    const cols = colPane();
    const active = { row: 100, col: 0 };
    const none = linesToRender(rows, cols, [active], index(rows, cols));
    expect(none.rows[0]).toBe(95);
    const long = linesToRender(rows, cols, [active], index(rows, cols, range(3, 1, 99, 1), range(10, 1, 11, 2), range(20, 150, 100, 151)));
    // Neither one that ends above nor one beside the view
    expect(long.rows.filter((row) => !none.rows.includes(row))).toEqual([3]);
    expect(long.cols).toEqual(none.cols);
  });

  it('leaves hidden lines out, also those with a merge that is hidden as a whole', () => {
    const hidden = { hidden: [new Set([2, 4, 5])] };
    for (const rest of [{}, { frozen: 6 }]) {
      const [rows, cols] = [rowPane(hidden, rest), colPane(hidden, rest)];
      const plain = linesToRender(rows, cols, [], index(rows, cols));
      expect([plain.rows.slice(0, 4), plain.cols.slice(0, 4)]).toEqual([[0, 1, 3, 6], [0, 1, 3, 6]]);
      // In a hidden row, in two, in a hidden column, in two
      const merges = index(rows, cols, range(2, 6, 2, 7), range(4, 0, 5, 3), range(6, 2, 7, 2), range(8, 4, 9, 5));
      expect(linesToRender(rows, cols, [], merges)).toEqual(plain);
    }
  });
});

it('fits only to the text of cells merged within one row', () => {
  const [rows, cols] = [rowPane(), colPane()];
  const merges = index(rows, cols, range(0, 0, 0, 2), range(1, 0, 2, 0));
  const at = (row: number, col: number) => mergedInRow(merges.mergeAt({ row, col })!, row, col);
  expect([at(0, 0), at(0, 1), at(1, 0), at(2, 0)]).toEqual([true, false, false, false]);
});

it('has the lines of the cells along its outline, of the neighbours too', () => {
  const [rows, cols] = [rowPane(), colPane()];
  const cell = (borders: object): CellData => ({ rawValue: '', displayValue: '', type: 'text', format: { borders } });
  const data = new Map<string, CellData>([
    ['1:2', cell({ right: { style: 'thick' } })],
    ['2:1', cell({ top: { style: 'thin' } })],
    // Inside, where nothing is seen of it
    ['0:1', cell({ bottom: { style: 'double' }, right: { style: 'double' }, top: { style: 'dashed' } })],
  ]);
  const merge = index(rows, cols, range(0, 0, 1, 2)).mergeAt({ row: 0, col: 0 })!;
  const edges = mergedEdges(merge, borderGrid(data, rows.axis, cols.axis)!, rows.axis, cols.axis)!;
  expect(edges).toMatchObject({ right: { style: 'thick' }, bottom: { style: 'thin' }, top: { style: 'dashed' } });
  expect(edges.left).toBeUndefined();
});
