import { describe, expect, it } from 'vitest';
import { beside } from '../beside.js';

const cell = (left: number, top: number) => ({ left, top, width: 80, height: 28 });
const px = (text: string | undefined) => (text === undefined ? NaN : parseFloat(text));

describe('beside()', () => {
  it('goes to the right of a cell, else to its left, else under or over it', () => {
    expect(beside(cell(100, 50), 200, 100, { width: 600, height: 400 })).toMatchObject({ left: '186px', top: '50px', width: '200px' });
    expect(beside(cell(400, 50), 200, 100, { width: 600, height: 400 })).toMatchObject({ left: '194px', top: '50px' });
    expect(beside(cell(120, 50), 240, 100, { width: 320, height: 400 })).toMatchObject({ left: '76px', top: '84px' });
    expect(beside(cell(120, 350), 240, 100, { width: 320, height: 400 })).toMatchObject({ bottom: '56px', 'max-height': '340px' });
  });

  it('is never over the cell, and in the view', () => {
    const view = { width: 320, height: 300 };
    for (let left = 0; left < 300; left += 20) {
      for (let top = 28; top < 300; top += 20) {
        const c = cell(left, top);
        const box = beside(c, 240, 90, view);
        const x = px(box.left);
        const width = px(box.width);
        expect(x >= 0 && x + width <= view.width, JSON.stringify([c, box])).toBe(true);
        const apart = x >= left + 80 || x + width <= left || (box.top ? px(box.top) >= top + 28 : view.height - px(box.bottom) <= top);
        expect(apart, JSON.stringify([c, box])).toBe(true);
      }
    }
  });

  it('is from the top of the view on where it would be too low beside the cell', () => {
    const view = { width: 320, height: 256 };
    expect(px(beside(cell(60, 90), 320, 300, view)['max-height'])).toBeLessThan(140);
    expect(beside(cell(60, 90), 320, 300, view, 180)).toEqual({ left: '4px', top: '4px', width: '312px', 'max-height': '248px' });
    // Not for a box that needs no more than there is
    expect(beside(cell(60, 90), 320, 60, view, 180)).toMatchObject({ top: '124px' });
  });

  it('is at the right while the view has no size yet', () => {
    expect(beside(cell(0, 0), 200, 100, { width: 0, height: 0 })).toEqual({ left: '86px', top: '0px', width: '200px' });
  });
});
