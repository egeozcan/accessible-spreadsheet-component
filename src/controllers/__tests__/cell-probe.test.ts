// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { GridData } from '../../types.js';
import type { Y11nSpreadsheet } from '../../y11n-spreadsheet.js';
import '../../y11n-spreadsheet.js';
import { CellProbe } from '../cell-probe.js';

/** A layout is done when a size is read after the DOM changed: reads in between are free. */
function countLayouts(perChar: number) {
  let dirty = true;
  const counts = { layouts: 0 };
  const change = <K extends 'append' | 'remove' | 'replaceChildren'>(name: K) => {
    const original = Element.prototype[name] as (...args: unknown[]) => void;
    vi.spyOn(Element.prototype, name).mockImplementation(function (this: Element, ...args: unknown[]) {
      if (this.isConnected || name === 'remove') dirty = true;
      return original.apply(this, args);
    } as never);
  };
  for (const name of ['append', 'remove', 'replaceChildren'] as const) change(name);
  vi.spyOn(HTMLElement.prototype, 'offsetWidth', 'get').mockImplementation(function (this: HTMLElement) {
    if (dirty) counts.layouts++;
    dirty = false;
    return (this.textContent ?? '').length * perChar;
  });
  return counts;
}

afterEach(() => {
  vi.restoreAllMocks();
  document.body.innerHTML = '';
});

describe('CellProbe before there is an element', () => {
  let root: HTMLElement | null;
  let changed: ReturnType<typeof vi.fn<() => void>>;
  let probe: CellProbe;

  beforeEach(() => {
    root = null;
    changed = vi.fn<() => void>();
    probe = new CellProbe(() => root, changed);
  });

  const connect = () => {
    root = document.body.appendChild(document.createElement('div'));
    probe.connect();
  };

  it('takes texts as fitting, and draws nothing again when they do', () => {
    const counts = countLayouts(10);
    expect(probe.surelyFits('123', 40)).toBe(true);
    expect(probe.surelyFits('12345', 60, { bold: true })).toBe(true);
    connect();
    expect(changed).not.toHaveBeenCalled();
    expect(counts.layouts).toBe(1);
  });

  it('has it drawn again when one may not', () => {
    countLayouts(10);
    expect(probe.surelyFits('123', 40)).toBe(true);
    expect(probe.surelyFits('12345', 40)).toBe(true);
    connect();
    expect(changed).toHaveBeenCalledTimes(1);
    expect(probe.surelyFits('12345', 40)).toBe(false);
  });

  it.each([
    ['a text with other characters', () => probe.surelyFits('١٢', 100)],
    ['a width', () => probe.width('1')],
    ['a background', () => probe.background('')],
  ])('has it drawn again after %s was asked for', (_what, ask) => {
    countLayouts(10);
    ask();
    connect();
    expect(changed).toHaveBeenCalledTimes(1);
  });
});

describe('a grid of plain values', () => {
  const data: GridData = new Map(Array.from({ length: 200 }, (_, i) => [`${i}:0`, { rawValue: String(i), displayValue: String(i), type: 'number' }]));

  it('is measured in one layout and drawn once', async () => {
    const counts = countLayouts(5);
    const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
    const render = vi.spyOn(el as unknown as { render(): unknown }, 'render');
    el.setData(data);
    document.body.appendChild(el);
    await el.updateComplete;
    await el.updateComplete;
    expect(render).toHaveBeenCalledTimes(1);
    expect(counts.layouts).toBe(1);
    // Moving on needs none
    el.focus();
    el.renderRoot.querySelector('[data-key="0:0"]')!.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowDown', bubbles: true, composed: true }));
    await el.updateComplete;
    expect(counts.layouts).toBe(1);
  });
});
