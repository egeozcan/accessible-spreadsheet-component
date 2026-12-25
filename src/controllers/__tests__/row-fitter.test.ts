// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { CellData, GridData } from '../../types.js';
import { type FitSheet, RowFitter } from '../row-fitter.js';

/** What the browser would say: 16px a line of 10 characters, in the width given; the text beside takes some. */
const LINE = 16;
let layout = true;
let measured: string[] = [];

beforeEach(() => {
  layout = true;
  measured = [];
  document.body.innerHTML = '<div id="probe"></div>';
  vi.spyOn(HTMLElement.prototype, 'offsetHeight', 'get').mockImplementation(function (this: HTMLElement) {
    const text = this.querySelector('.cell-text')?.textContent ?? '';
    measured.push(text);
    const beside = parseFloat((this.firstElementChild as HTMLElement).style.flex.split(' ')[2] ?? '0') || 0;
    return layout ? Math.ceil((text.length * 10) / (parseFloat(this.style.width) - beside)) * LINE : 0;
  });
});
afterEach(() => vi.restoreAllMocks());

const wrapped = (rawValue: string, more: Partial<CellData> = {}): CellData => ({ rawValue, displayValue: rawValue, type: 'text', format: { wrap: true }, ...more });

function setUp(cells: Record<string, CellData>, width = 100) {
  const data: GridData = new Map(Object.entries(cells));
  const state = { width, beside: 0 };
  const sheet: FitSheet = {
    id: {},
    data,
    height: 28,
    cell: (_row, col, stored) => (col === 9 ? null : { text: stored.displayValue, width: state.width, classes: '', styles: {}, beside: state.beside }),
  };
  const fitter = new RowFitter(() => document.querySelector<HTMLElement>('#probe'));
  const heights = () => Object.fromEntries(fitter.heights(sheet.id));
  const write = (key: string, cell: CellData | null) => {
    if (cell) data.set(key, cell);
    else data.delete(key);
    fitter.invalidate(sheet, [key]);
  };
  return { fitter, sheet, state, heights, write };
}
const LONG = 'x'.repeat(35);

describe('RowFitter', () => {
  it('makes drawn rows as tall as their tallest cell, and leaves the others', () => {
    const { fitter, sheet, heights } = setUp({
      '0:0': wrapped('short'), '1:0': wrapped(LONG), '1:1': wrapped('x'.repeat(55)), '2:0': { ...wrapped(LONG), format: {} }, '3:9': wrapped(LONG), '8:0': wrapped(LONG),
    });
    expect(fitter.fit(sheet, [0, 1, 2, 3])).toBe(true);
    expect(heights()).toEqual({ 1: 6 * LINE + 2 });
    expect(fitter.fit(sheet, [0, 1, 2, 3])).toBe(false);
    expect(fitter.fit(sheet, [7, 8])).toBe(true);
    // What is scrolled away keeps its height
    expect(heights()).toEqual({ 1: 98, 8: 66 });
    // Measured once each, and nothing of it is left
    expect(measured).toHaveLength(3);
    expect(document.querySelector('#probe')!.children).toHaveLength(0);
  });

  it('gives heights set by hand precedence', () => {
    const { fitter, sheet } = setUp({ '1:0': wrapped(LONG), '2:0': wrapped(LONG) });
    fitter.fit(sheet, [1, 2]);
    const own = new Map([[2, 20], [5, 40]]);
    expect(Object.fromEntries(fitter.sizes(sheet.id, own))).toEqual({ 1: 66, 2: 20, 5: 40 });
    expect(fitter.sizes(sheet.id, own)).toBe(fitter.sizes(sheet.id, own));
  });

  it('fits again when a text, a format or the width changes', () => {
    const { fitter, sheet, state, heights, write } = setUp({ '1:0': wrapped(LONG), '6:0': wrapped(LONG) });
    fitter.fit(sheet, [1]);
    fitter.fit(sheet, [6]);
    write('1:0', wrapped('x'.repeat(45)));
    fitter.fit(sheet, [1]);
    expect(heights()).toEqual({ 1: 82, 6: 66 });
    write('1:0', { ...wrapped(LONG), format: {} });
    // Out of view it is as if it had not been fitted yet
    write('6:0', wrapped('x'.repeat(95)));
    expect(fitter.fit(sheet, [1])).toBe(true);
    expect(heights()).toEqual({});
    expect(fitter.hasTall(sheet)).toBe(true);
    write('6:0', null);
    expect(fitter.hasTall(sheet)).toBe(false);
    write('1:0', wrapped(LONG));
    state.width = 50;
    fitter.fit(sheet, [1]);
    expect(heights()).toEqual({ 1: 7 * LINE + 2 });
    state.beside = 20;
    fitter.fit(sheet, [1]);
    expect(heights()).toEqual({ 1: 12 * LINE + 2 });
  });

  it('forgets everything with the font, and asks again once there is a layout', () => {
    const { fitter, sheet, heights } = setUp({ '1:0': wrapped(LONG) });
    fitter.fit(sheet, [1]);
    layout = false;
    fitter.reset();
    expect(fitter.fit(sheet, [1])).toBe(false);
    expect(fitter.unmet).toBe(true);
    expect(heights()).toEqual({ 1: 66 });
    layout = true;
    fitter.reset();
    expect(fitter.unmet).toBe(false);
    fitter.fit(sheet, [1]);
    expect(measured).toHaveLength(3);
    // Another sheet, or a change that can be anywhere
    sheet.data.clear();
    fitter.invalidate(null);
    expect(fitter.fit(sheet, [1])).toBe(true);
    expect(heights()).toEqual({});
  });
});
