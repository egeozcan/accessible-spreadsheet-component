// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { render } from 'lit';
import { LostEdit } from '../lost-edit.js';

const press = (lost: LostEdit, key: string, init: KeyboardEventInit = {}) => lost.takes(new KeyboardEvent('keydown', { key, cancelable: true, ...init }));

afterEach(() => vi.restoreAllMocks());

describe('LostEdit', () => {
  it('takes what belongs to a text, and nothing before an edit is lost', () => {
    const lost = new LostEdit(String, () => {}, () => {});
    expect(press(lost, 'a')).toBe(false);
    lost.begin();
    const keys: Array<[string, KeyboardEventInit?]> = [['a'], [' '], [' ', { shiftKey: true }], ['Backspace'], ['Delete'], ['v', { ctrlKey: true }], ['Z', { metaKey: true }], ['Enter', { altKey: true }], ['Process']];
    for (const [key, init] of keys) expect([key, press(lost, key, init)]).toEqual([key, true]);
    expect(press(lost, 'Shift')).toBe(false);
    expect(press(lost, 'b')).toBe(true);
  });

  it('ends with a key meant for the grid; one that ends a text does no more', () => {
    for (const [key, taken] of [['ArrowDown', false], ['F2', false], ['Home', false], ['Enter', true], ['Tab', true], ['Escape', true]] as const) {
      const lost = new LostEdit(String, () => {}, () => {});
      lost.begin();
      expect([key, press(lost, key)]).toEqual([key, taken]);
      expect([key, press(lost, 'a')]).toEqual([key, false]);
    }
  });

  it('says it again to someone who types on after a pause', () => {
    let now = 0;
    vi.spyOn(performance, 'now').mockImplementation(() => now);
    const again = vi.fn();
    const lost = new LostEdit(String, again, () => {});
    lost.begin();
    for (const at of [100, 300, 500]) {
      now = at;
      press(lost, 'a');
    }
    expect(again).not.toHaveBeenCalled();
    now = 2500;
    press(lost, 'a');
    now = 2600;
    press(lost, 'b');
    expect(again).toHaveBeenCalledTimes(1);
  });

  it('shows why as long as the keys are ignored, and not to screen readers, which have heard it', () => {
    const page = document.createElement('div');
    let lost: LostEdit;
    const draw = vi.fn(() => render(lost.render({ top: '4px' }), page));
    lost = new LostEdit((message) => `${message}. Ignored`, () => {}, draw);
    const note = () => page.querySelector<HTMLElement>('.ls-lost-note');
    expect(lost.said('Before')).toBe('Before');
    expect(draw).not.toHaveBeenCalled();
    lost.begin();
    lost.said('Row 3 is gone');
    expect([note()!.textContent, note()!.getAttribute('aria-hidden'), note()!.style.top]).toEqual(['Row 3 is gone. Ignored', 'true', '4px']);
    press(lost, 'a');
    expect(note()).not.toBeNull();
    press(lost, 'ArrowDown');
    expect(note()).toBeNull();
    lost.begin();
    lost.said('Again');
    lost.end();
    expect(note()).toBeNull();
  });
});
