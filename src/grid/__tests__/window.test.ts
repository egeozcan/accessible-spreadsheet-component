import { describe, expect, it } from 'vitest';
import fc from 'fast-check';
import { AxisLayout, type AxisLines } from '../axis-layout.js';
import {
  type Pane,
  canFreeze,
  frozenSize,
  gridTemplateColumns,
  isLineInView,
  layoutWithGaps,
  pageStep,
  pageWithin,
  notePlace,
  placeOf,
  popupStyle,
  renderedLines,
  scrollAfterResize,
  scrollToShow,
  stickyLeft,
  stickyTop,
} from '../window.js';

const pane = (lines: Partial<AxisLines> = {}, rest: Partial<Pane> = {}): Pane => ({
  axis: new AxisLayout({ count: 100, size: 28, ...lines }),
  scroll: 0,
  view: 280,
  initial: 420,
  header: 28,
  frozen: 0,
  ...rest,
});

const paneArb: fc.Arbitrary<Pane> = fc.integer({ min: 2, max: 80 }).chain((count) =>
  fc
    .record({
      sizes: fc.array(fc.tuple(fc.integer({ min: 0, max: count - 1 }), fc.integer({ min: 5, max: 120 })), { maxLength: 8 }),
      hidden: fc.array(fc.integer({ min: 1, max: count - 1 }), { maxLength: 20 }),
      frozen: fc.integer({ min: 0, max: Math.min(3, count - 1) }),
      view: fc.integer({ min: 200, max: 600 }),
      at: fc.double({ min: 0, max: 1, noNaN: true }),
    })
    .map(({ sizes, hidden, frozen, view, at }) => {
      const axis = new AxisLayout({ count, size: 28, sizes: new Map(sizes), hidden: [new Set(hidden)] });
      return { axis, scroll: Math.round(Math.max(0, axis.total + 28 - view) * at), view, initial: 420, header: 28, frozen };
    })
);

describe('grid window', () => {
  it('renders every line in view, the frozen ones and the extras, and no hidden one', () => {
    fc.assert(
      fc.property(paneArb, fc.integer({ min: 0, max: 79 }), (p, extra) => {
        const lines = renderedLines(p, [Math.min(extra, p.axis.count - 1)]);
        const rendered = new Set(lines);
        expect(lines).toEqual([...rendered].sort((a, b) => a - b));
        for (let i = 0; i < p.axis.count; i++) {
          if (p.axis.isHidden(i)) expect(rendered.has(i)).toBe(false);
          else if (isLineInView(p, i) && p.axis.start(i) < p.view + p.scroll) expect(rendered.has(i)).toBe(true);
        }
        if (!p.axis.isHidden(Math.min(extra, p.axis.count - 1))) expect(rendered.has(Math.min(extra, p.axis.count - 1))).toBe(true);
      })
    );
  });

  it('renders rows as many as fit and five more, before the grid has a size too', () => {
    expect(renderedLines(pane({}, { view: 0 }), [])).toHaveLength(20);
    expect(renderedLines(pane({ size: 100 }, { view: 0, initial: 800 }), [], true)).toHaveLength(14);
    expect(renderedLines(pane({}, { scroll: 28 * 50 }), [3])).toEqual([3, ...Array.from({ length: 20 }, (_, i) => 45 + i)]);
    // Only frozen lines that start inside the view are always there
    expect(renderedLines(pane({ count: 1000 }, { frozen: 900, scroll: 28 * 950 }), []).filter((i) => i < 900)).toHaveLength(10);
  });

  it('scrolls a line into view, clear of the header and the frozen lines, and no further', () => {
    fc.assert(
      fc.property(paneArb, fc.integer({ min: 0, max: 79 }), (p, i) => {
        const line = p.axis.nearest(Math.min(i, p.axis.count - 1));
        const scroll = scrollToShow(p, line);
        const after = { ...p, scroll };
        if (line < p.frozen) {
          expect(scroll).toBe(p.scroll);
          return;
        }
        const { start, size, covered } = placeOf(after, line);
        const room = p.view - p.header - frozenSize(p);
        if (size <= room) {
          expect(covered).toBe(0);
          expect(start + size).toBeLessThanOrEqual(p.view);
          expect(isLineInView(after, line)).toBe(true);
        }
        // Shown already: it stays where it is, also when it is larger than the view
        expect(scrollToShow(after, line)).toBe(scroll);
      })
    );
  });

  it('stops where a row starts when rows snap, with the line in view', () => {
    // 262 px to scroll in, which is not a number of rows
    const show = (line: number, scroll = 0, rest: Partial<Pane> = {}) => scrollToShow(pane({}, { scroll, view: 290, ...rest }), line, line, true);
    expect(show(50)).toBe(42 * 28);
    expect(scrollToShow(pane({}, { view: 290 }), 50)).toBe(51 * 28 - 262);
    expect(show(50, 45 * 28)).toBe(45 * 28);
    expect(show(20, 45 * 28)).toBe(20 * 28);
    expect(show(50, 0, { frozen: 2 })).toBe(42 * 28);
    // Room for less than two rows: the line itself comes first
    expect(show(50, 0, { view: 70 })).toBe(50 * 28);
  });

  it('leaves a line larger than the view alone while it takes up most of it', () => {
    // 252 px to scroll in; the row goes from 140 to 740
    const rows = { sizes: new Map([[5, 600]]) };
    const show = (scroll: number) => scrollToShow(pane(rows, { scroll }), 5);
    expect(show(0)).toBe(140);
    expect(show(140)).toBe(140);
    expect(show(400)).toBe(400);
    expect(show(600)).toBe(600);
    expect(show(700)).toBe(140);
    expect(show(900)).toBe(140);
  });

  it('pages through a line larger than the view, and then on', () => {
    const page = (scroll: number, dir: 1 | -1, line = 5) => pageWithin(pane({ sizes: new Map([[5, 600]]) }, { scroll }), line, dir);
    expect(page(140, 1)).toBe(392);
    expect(page(392, 1)).toBe(488);
    expect(page(488, 1)).toBeNull();
    expect(page(488, -1)).toBe(236);
    expect(page(236, -1)).toBe(140);
    expect(page(140, -1)).toBeNull();
    // Out of view, or a line that fits
    expect(page(900, -1)).toBeNull();
    expect(page(0, 1, 2)).toBeNull();
  });

  it('keeps what is at the start of the view there when lines get other sizes', () => {
    const after = (sizes: Array<[number, number]>, rest: Partial<Pane>) => {
      const lines = { count: 100, size: 28, sizes: new Map(sizes) };
      return scrollAfterResize(pane({}, rest), new AxisLayout(lines));
    };
    expect(after([[2, 100]], { scroll: 280 })).toBe(280 + 72);
    expect(after([[2, 100]], { scroll: 290 })).toBe(290 + 72);
    // At or after the first line in view, or at the very start: nothing moves
    expect(after([[10, 100]], { scroll: 280 })).toBe(280);
    expect(after([[0, 100]], { scroll: 0 })).toBe(0);
    // A frozen line that grows covers more
    expect(after([[0, 100]], { scroll: 280, frozen: 1 })).toBe(280);
  });

  it('freezes lines only when two more, or half of the view, can be scrolled', () => {
    expect(canFreeze(pane(), 7)).toBe(true);
    expect(canFreeze(pane(), 8)).toBe(false);
    expect(canFreeze(pane({ sizes: new Map([[0, 200]]) }), 1)).toBe(false);
    // Two rows of 60 after them
    const tall = { sizes: new Map([[5, 60], [6, 60]]) };
    expect(canFreeze(pane(tall), 5)).toBe(false);
    expect(canFreeze(pane(tall), 4)).toBe(true);
    // Rows larger than the view never fit: half of it is enough
    expect(canFreeze(pane({ sizes: new Map([[1, 900]]) }), 1)).toBe(true);
    // Hidden rows take no room
    expect(canFreeze(pane({ hidden: [[[0, 9]]] }), 12)).toBe(true);
  });

  it('pages by what fits, whatever the heights', () => {
    // 280 px, 28 of them the header: 9 rows
    expect(pageStep(pane(), 20, 1)).toBe(9);
    expect(pageStep(pane(), 20, -1)).toBe(9);
    expect(pageStep(pane({}, { frozen: 2 }), 20, 1)).toBe(7);
    expect(pageStep(pane({}, { view: 40 }), 20, 1)).toBe(1);
    expect(pageStep(pane({ sizes: new Map([[22, 140]]) }), 20, 1)).toBe(5);
    expect(pageStep(pane({ hidden: [[[21, 40]]] }), 20, 1)).toBe(9);
  });

  it('says how much of a line the header and the frozen lines cover', () => {
    const p = pane({}, { frozen: 2, scroll: 40 });
    expect(placeOf(p, 1)).toEqual({ start: 56, size: 28, covered: 0 });
    expect(placeOf(p, 2)).toEqual({ start: 44, size: 28, covered: 40 });
    expect(placeOf(p, 5).covered).toBe(0);
  });

  it('puts a note where it leaves a row free', () => {
    const p = pane();
    expect([0, 3, 4, 8].map((row) => notePlace(p, row))).toEqual([{ bottom: '4px' }, { bottom: '4px' }, { top: '4px' }, { top: '4px' }]);
    expect(notePlace(pane({}, { view: 0 }), 8)).toEqual({ bottom: '4px' });
  });

  it('keeps a popup inside the view', () => {
    const cols = pane({ size: 100 }, { view: 500, header: 50 });
    expect(popupStyle(pane(), cols, 0, 0)).toEqual({ top: '56px', left: '50px', width: '260px', 'max-height': '220px' });
    expect(popupStyle(pane(), cols, 8, 4)).toEqual({ top: '76px', left: '236px', width: '260px', 'max-height': '200px' });
    // Before the grid has a size
    expect(popupStyle(pane({}, { view: 0 }), { ...cols, view: 0 }, 1, 1)).toEqual({ top: '84px', left: '150px', width: '260px' });
  });

  it('writes lines of the default size as the CSS variable', () => {
    const cols = new AxisLayout({ count: 8, size: 100, sizes: new Map([[2, 60], [3, 60], [6, 90]]) });
    expect(gridTemplateColumns(cols)).toBe(
      'var(--_row-header-width) repeat(2, var(--_cell-width)) 60px 60px repeat(2, var(--_cell-width)) 90px var(--_cell-width)'
    );
    expect(stickyLeft(cols, 4)).toBe('calc(var(--_row-header-width) + 120px + 2 * var(--_cell-width))');
    expect(stickyTop(new AxisLayout({ count: 9, size: 28, hidden: [new Set([1])] }), 3)).toBe('calc(var(--_cell-height) * 3)');
    expect(stickyTop(new AxisLayout({ count: 9, size: 28, sizes: new Map([[0, 50]]) }), 1)).toBe('calc(var(--_cell-height) * 1 + 50px)');
  });

  it('puts a spacer where lines are left out', () => {
    expect(layoutWithGaps([2, 3, 6], 9, (i) => `${i}`, (start, n) => `${start}+${n}`)).toEqual(['0+2', '2', '3', '4+2', '6', '7+2']);
  });
});
