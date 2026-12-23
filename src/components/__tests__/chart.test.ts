// @vitest-environment jsdom
/** `<y11n-chart>` on a page of its own. */
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { ChartData } from '../../charts/data.js';
import '../y11n-chart.js';
import type { Y11nChart } from '../y11n-chart.js';

const DATA: ChartData = {
  categories: ['A', 'B', 'C'],
  series: [{ name: 'One', values: [1.5, 3, 2] }, { name: 'Two', values: [4, null, 1] }],
};

async function mount(set: Partial<Y11nChart> = {}): Promise<Y11nChart> {
  const el = document.createElement('y11n-chart');
  Object.assign(el, { data: DATA, options: { type: 'column', title: 'Numbers' }, ...set });
  document.body.appendChild(el);
  await el.updateComplete;
  return el;
}

const $ = <T extends Element = HTMLElement>(el: Y11nChart, selector: string) => el.shadowRoot!.querySelector<T>(selector)!;
async function key(el: Y11nChart, name: string, init: KeyboardEventInit = {}): Promise<KeyboardEvent> {
  const e = new KeyboardEvent('keydown', { key: name, bubbles: true, composed: true, cancelable: true, ...init });
  (el.shadowRoot!.activeElement ?? $(el, '.plot')).dispatchEvent(e);
  await el.updateComplete;
  return e;
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('<y11n-chart>', () => {
  it('has a name, a description and a heading', async () => {
    const el = await mount({ options: { type: 'column', title: 'Numbers', alt: 'One beats two' }, headingLevel: 2 });
    expect($(el, 'figure').getAttribute('aria-labelledby')).toBe('title');
    expect($(el, '#title')).toMatchObject({ textContent: 'Numbers' });
    expect($(el, '#title').getAttribute('aria-level')).toBe('2');
    expect([...el.shadowRoot!.querySelectorAll('p')].map((p) => p.textContent)).toEqual(['One beats two', expect.stringMatching(/^Column chart, 2 series: One, Two, 3 points each\./)]);
    // The drawing says nothing itself
    expect($(el, '.plot > svg').getAttribute('aria-hidden')).toBe('true');
  });

  it('moves the focus between two stand-ins, only one of which is read', async () => {
    const el = await mount();
    el.focus();
    expect(el.shadowRoot!.activeElement).toBe($(el, '.plot'));
    for (const [press, label] of [['ArrowRight', 'A, One: 1.5, 1 of 3'], ['End', 'C, One: 2, 3 of 3'], ['ArrowDown', 'C, Two: 1, 3 of 3'], ['ArrowLeft', 'B, Two: no value, 2 of 3']]) {
      await key(el, press);
      expect(el.shadowRoot!.activeElement!.getAttribute('aria-label')).toBe(label);
      expect(el.shadowRoot!.querySelectorAll('.point:not([aria-hidden])')).toHaveLength(1);
    }
    // One stop for Tab, wherever the focus is
    expect(el.shadowRoot!.querySelectorAll('.plot[tabindex="0"], .point[tabindex="0"]')).toHaveLength(0);
    expect($(el, '.tip').textContent).toContain('no value');
  });

  it('leaves keys that are not its own to the page', async () => {
    const el = await mount();
    el.focus();
    expect((await key(el, 'Tab')).defaultPrevented).toBe(false);
    expect((await key(el, 'ArrowRight', { altKey: true })).defaultPrevented).toBe(false);
    expect((await key(el, 'x')).defaultPrevented).toBe(false);
  });

  it('shows the same values as a table and keeps the focus', async () => {
    const el = await mount();
    el.focus();
    await key(el, 't');
    expect(el.shadowRoot!.activeElement).toBe($(el, '.table'));
    const rows = [...el.shadowRoot!.querySelectorAll('tr')].map((tr) => [...tr.children].map((c) => c.textContent));
    expect(rows).toEqual([['Category', 'One', 'Two'], ['A', '1.5', '4'], ['B', '3', 'no value'], ['C', '2', '1']]);
    $(el, '[data-action="view"]').click();
    await el.updateComplete;
    expect($(el, '.plot')).not.toBeNull();
  });

  it('pages a long table', async () => {
    const el = await mount({ view: 'table', data: { categories: Array.from({ length: 1200 }, (_, i) => `#${i + 1}`), series: [{ name: 'S', values: Array(1200).fill(1) }] } });
    const size = el.shadowRoot!.querySelectorAll('tbody tr').length;
    expect(size).toBeLessThan(1200);
    el.shadowRoot!.querySelectorAll<HTMLElement>('.pages button')[1].click();
    await el.updateComplete;
    expect($(el, 'tbody th').textContent).toBe(`#${size + 1}`);
  });

  it('fires what a point and an action are for', async () => {
    const el = await mount({ pointSelect: true, actions: [{ id: 'edit', label: 'Edit', icon: 'M0 0' }] });
    const [selected, acted, left] = [vi.fn(), vi.fn(), vi.fn()];
    el.addEventListener('chart-point-select', (e) => selected((e as CustomEvent).detail));
    el.addEventListener('chart-action', (e) => acted((e as CustomEvent).detail));
    el.addEventListener('chart-leave', left);
    el.focus();
    await key(el, 'ArrowRight');
    await key(el, 'Enter');
    expect(selected).toHaveBeenCalledWith({ series: 0, point: 0 });
    $(el, '[data-action="edit"]').click();
    expect(acted).toHaveBeenCalledWith({ id: 'edit' });
    $(el, '.plot').focus();
    await key(el, 'Escape');
    expect(left).toHaveBeenCalledTimes(1);
  });

  it('follows its data: a point that is gone is let go', async () => {
    const el = await mount();
    el.focus();
    await key(el, 'End');
    el.data = { categories: ['A'], series: [{ name: 'One', values: [1] }] };
    await el.updateComplete;
    $(el, '.plot').focus();
    await key(el, 'ArrowRight');
    expect(el.shadowRoot!.activeElement!.getAttribute('aria-label')).toBe('A: 1, 1 of 1');
  });

  it('speaks the language it is given', async () => {
    const el = await mount({ locale: 'tr' });
    expect($(el, 'figure').lang).toBe('tr-TR');
    expect($(el, '.plot').getAttribute('aria-roledescription')).not.toBe('interactive chart');
    el.focus();
    await key(el, 'ArrowRight');
    expect(el.shadowRoot!.activeElement!.getAttribute('aria-label')).toContain('1,5');
    el.locale = 'en';
    await el.updateComplete;
    expect($(el, 'p').textContent).toMatch(/^Column chart/);
  });

  it('says that there is nothing to draw', async () => {
    const el = await mount({ data: { categories: ['A'], series: [{ name: 'One', values: [null] }] } });
    expect($(el, '.problem').textContent).toBe('There is nothing to draw. Choose data with numbers.');
    expect($(el, '.plot')).toBeNull();
  });

  it('shows the values at the pointer until Escape', async () => {
    const el = await mount();
    const plot = $(el, '.plot');
    vi.spyOn(plot, 'getBoundingClientRect').mockReturnValue(DOMRect.fromRect({ x: 0, y: 0, width: 480, height: 240 }));
    plot.dispatchEvent(new MouseEvent('pointermove', { clientX: 250, clientY: 120, bubbles: true }));
    await el.updateComplete;
    expect($(el, '.tip')).not.toBeNull();
    window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }));
    await el.updateComplete;
    expect($(el, '.tip')).toBeNull();
  });
});
