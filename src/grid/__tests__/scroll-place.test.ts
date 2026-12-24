import { describe, expect, it } from 'vitest';
import { ScrollPlace } from '../scroll-place.js';

/** A grid whose element, as in a browser, scrolls nowhere and says 0 while it has no size. */
function setup() {
  let height = 500;
  let at = 0;
  const element = {
    style: { scrollSnapType: '' },
    scrollLeft: 0,
    get clientHeight() { return height; },
    get scrollTop() { return height ? at : 0; },
    set scrollTop(top: number) { if (height) at = Math.min(top, 9000); },
  };
  const grid = { element: element as unknown as HTMLElement, updateComplete: Promise.resolve(), top: 0, left: 0, updates: 0, shows: 0, requestUpdate() { this.updates++; }, showActive() { this.shows++; } };
  const place = new ScrollPlace(grid);
  const resize = (to: number) => {
    height = to;
    place.resized();
  };
  place.resized();
  return { grid, element, place, resize, settled: () => new Promise((done) => setTimeout(done)) };
}

describe('where the grid is scrolled to', () => {
  it('is kept within what there is, and rows snap again after', async () => {
    const { grid, element, place, settled } = setup();
    place.to(99999, 0);
    expect(element.style.scrollSnapType).toBe('none');
    await settled();
    expect([grid.top, element.scrollTop, element.style.scrollSnapType]).toEqual([9000, 9000, '']);
  });

  it('is not read from an element without a size, and is the same once it has one', async () => {
    const { grid, element, place, resize, settled } = setup();
    place.to(700, 0);
    await settled();
    resize(0);
    expect([place.isKnown, place.position]).toEqual([false, { top: 700, left: 0 }]);
    resize(500);
    await settled();
    expect([place.isKnown, grid.top, element.scrollTop, grid.updates, grid.shows]).toEqual([true, 700, 700, 1, 0]);
  });

  it('is gone to later when it was asked for without a size', async () => {
    const { grid, element, place, resize, settled } = setup();
    place.to(700, 0);
    resize(0);
    await settled();
    place.to(3000, 0);
    place.shown();
    await settled();
    expect([grid.top, element.style.scrollSnapType]).toEqual([3000, '']);
    resize(400);
    await settled();
    expect([element.scrollTop, element.style.scrollSnapType, grid.shows]).toEqual([3000, '', 1]);
  });

  it('is not known out of the document until it has a size again', async () => {
    const { grid, element, place, resize, settled } = setup();
    place.to(700, 0);
    await settled();
    place.left();
    element.scrollTop = 0; // A browser forgets it
    expect(place.position.top).toBe(700);
    resize(500);
    await settled();
    expect([grid.top, element.scrollTop]).toEqual([700, 700]);
  });
});
