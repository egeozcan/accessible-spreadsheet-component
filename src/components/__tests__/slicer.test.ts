// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import '../y11n-slicer.js';
import type { SlicerSelectDetail, Y11nSlicer } from '../y11n-slicer.js';

const items = (...texts: string[]) => texts.map((text) => ({ key: `k${text}`, text, hasRows: text !== 'Izmir' }));

async function mount(props: Partial<Y11nSlicer> = {}): Promise<{ el: Y11nSlicer; chosen: SlicerSelectDetail[] }> {
  const el = document.createElement('y11n-slicer');
  Object.assign(el, { slicerTitle: 'City', items: items('Ankara', 'Bursa', 'Izmir'), ...props });
  document.body.append(el);
  await el.updateComplete;
  const chosen: SlicerSelectDetail[] = [];
  el.addEventListener('slicer-select', (e) => chosen.push((e as CustomEvent<SlicerSelectDetail>).detail));
  return { el, chosen };
}

const all = (el: Y11nSlicer, selector: string) => [...el.shadowRoot!.querySelectorAll<HTMLElement>(selector)];
const one = (el: Y11nSlicer, selector: string) => all(el, selector)[0];
const focused = (el: Y11nSlicer) => el.shadowRoot!.activeElement as HTMLElement | null;
const name = (option: HTMLElement | null) => option?.querySelector('.text')?.textContent;

async function key(el: Y11nSlicer, k: string, init: KeyboardEventInit = {}): Promise<KeyboardEvent> {
  const event = new KeyboardEvent('keydown', { key: k, bubbles: true, composed: true, cancelable: true, ...init });
  focused(el)!.dispatchEvent(event);
  for (let i = 0; i < 3; i++) await el.updateComplete;
  return event;
}

async function start(el: Y11nSlicer): Promise<void> {
  el.focus();
  for (let i = 0; i < 3; i++) await el.updateComplete;
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('<y11n-slicer>', () => {
  it('is a labelled group with a heading and a list of values to choose several of', async () => {
    const { el } = await mount({ selected: new Set(['kBursa']) });
    expect(one(el, '[role="group"]').getAttribute('aria-label')).toBe('Slicer City');
    expect(one(el, 'h2').textContent).toBe('City');
    expect(one(el, '[role="listbox"]').getAttribute('aria-multiselectable')).toBe('true');
    expect(all(el, '[role="option"]').map((o) => [name(o), o.getAttribute('aria-selected'), o.getAttribute('aria-posinset')])).toEqual([
      ['Ankara', 'false', '1'],
      ['Bursa', 'true', '2'],
      ['Izmir', 'false', '3'],
    ]);
    expect(all(el, '[role="option"]')[2].textContent).toContain('no rows');
    expect(all(el, '[tabindex="0"]').map(name)).toEqual(['Bursa']);
  });

  it('moves with the arrows, Home, End and letters, and chooses with Space, Enter and Ctrl', async () => {
    const { el, chosen } = await mount();
    await start(el);
    expect(name(focused(el))).toBe('Ankara');
    await key(el, 'ArrowDown');
    expect(name(focused(el))).toBe('Bursa');
    await key(el, 'End');
    await key(el, 'ArrowDown');
    expect(name(focused(el))).toBe('Izmir');
    await key(el, 'b');
    expect(name(focused(el))).toBe('Bursa');
    await key(el, ' ');
    await key(el, 'Enter');
    await key(el, ' ', { ctrlKey: true });
    await key(el, 'a', { ctrlKey: true });
    expect(chosen).toEqual([
      { key: 'kBursa', toggle: false },
      { key: 'kBursa', toggle: false },
      { key: 'kBursa', toggle: true },
      { key: null, toggle: false },
    ]);
    el.several = true;
    await key(el, ' ');
    expect(chosen[4]).toEqual({ key: 'kBursa', toggle: true });
    expect((await key(el, 'Escape')).defaultPrevented).toBe(false);
  });

  it('goes left and right with values side by side, and keeps the column going down', async () => {
    const { el } = await mount({ items: items('1', '2', '3', '4', '5'), columns: 2 });
    await start(el);
    await key(el, 'ArrowRight');
    await key(el, 'ArrowDown');
    expect(name(focused(el))).toBe('4');
    await key(el, 'ArrowDown');
    expect(name(focused(el))).toBe('4');
    await key(el, 'ArrowLeft');
    expect(name(focused(el))).toBe('3');
  });

  it('keeps the focus on a value when the others change, and near it when it is gone', async () => {
    const { el } = await mount();
    await start(el);
    await key(el, 'ArrowDown');
    el.items = items('Bursa', 'Ankara', 'Izmir');
    await el.updateComplete;
    expect(name(focused(el))).toBe('Bursa');
    el.items = items('Ankara', 'Izmir');
    for (let i = 0; i < 4; i++) await el.updateComplete;
    expect(name(focused(el))).toBe('Ankara');
  });

  it('draws a part of a long list, always with the one to come back to, and searches it', async () => {
    const { el } = await mount({ items: items(...Array.from({ length: 500 }, (_, i) => `Item ${i + 1}`)) });
    const options = all(el, '[role="option"]');
    expect(options.length).toBeLessThan(60);
    expect(options[0].getAttribute('aria-setsize')).toBe('500');
    await start(el);
    await key(el, 'End');
    expect(name(focused(el))).toBe('Item 500');
    expect(focused(el)!.getAttribute('aria-posinset')).toBe('500');
    const search = one(el, 'input') as HTMLInputElement;
    search.focus();
    search.value = 'item 49';
    search.dispatchEvent(new Event('input'));
    await el.updateComplete;
    expect(all(el, '[role="option"]').map(name)).toEqual(['Item 49', ...Array.from({ length: 10 }, (_, i) => `Item ${490 + i}`)]);
    search.value = 'zzz';
    search.dispatchEvent(new Event('input'));
    await el.updateComplete;
    expect(one(el, '.problem').textContent).toBe('No matching values');
    expect((await key(el, 'Escape')).defaultPrevented).toBe(true);
    expect(search.value).toBe('');
    expect(all(el, '[role="option"]').length).toBeGreaterThan(5);
    expect((await key(el, 'Escape')).defaultPrevented).toBe(false);
  });

  it('says why there is nothing to choose, and offers to remove it', async () => {
    const { el } = await mount({ problem: 'Sales was deleted' });
    const actions: string[] = [];
    el.addEventListener('slicer-action', (e) => actions.push((e as CustomEvent<{ id: string }>).detail.id));
    expect(one(el, '[role="listbox"]')).toBeUndefined();
    expect(one(el, '.problem').textContent).toBe('Sales was deleted');
    // It is offered once, and nothing that needs the values
    expect(all(el, 'button').map((b) => b.textContent)).toEqual(['Remove slicer']);
    el.focus();
    expect(focused(el)!.textContent).toBe('Remove slicer');
    focused(el)!.click();
    expect(actions).toEqual(['delete']);
    el.fixed = true;
    await el.updateComplete;
    expect(all(el, 'button')).toEqual([]);
    el.focus();
    expect(focused(el)!.textContent).toBe('Sales was deleted');
  });

  it('keeps the focus when what it filters goes', async () => {
    const { el } = await mount();
    one(el, '[data-action="settings"]').focus();
    el.problem = 'Sales was deleted';
    el.items = [];
    for (let i = 0; i < 3; i++) await el.updateComplete;
    expect(focused(el)!.textContent).toBe('Remove slicer');
  });
});
