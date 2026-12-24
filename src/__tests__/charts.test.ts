// @vitest-environment jsdom
/** Charts and sparklines in the grid: the layer, the keyboard, what is said, the dialogs, undo, protection. */
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { Y11nChart } from '../components/y11n-chart.js';
import type { Y11nChartDialog } from '../components/y11n-chart-dialog.js';
import type { Y11nSparklineDialog } from '../components/y11n-sparkline-dialog.js';
import type { BeforeChartChangeDetail } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { cellEl, go, mount, openDialog, press, range, said, status, thereAndBack, type } from './object-helpers.js';

const SALES = {
  '0:0': 'Quarter', '0:1': 'Revenue', '0:2': 'Cost',
  '1:0': 'Q1', '1:1': '8', '1:2': '5',
  '2:0': 'Q2', '2:1': '9', '2:2': '6',
  '3:0': 'Q3', '3:1': '7', '3:2': '6',
};

const wait = (ms = 0) => new Promise((r) => setTimeout(r, ms));

async function chartEl(el: Y11nSpreadsheet, id: string): Promise<Y11nChart> {
  const find = () => el.shadowRoot!.querySelector<Y11nChart>(`[data-chart="${id}"] y11n-chart`);
  for (let i = 0; i < 100 && !find(); i++) await wait(10);
  const found = find()!;
  await found.updateComplete;
  return found;
}

const inner = (chart: Y11nChart, selector: string) => chart.shadowRoot!.querySelector<HTMLElement>(selector)!;
const focused = (chart: Y11nChart) => chart.shadowRoot!.activeElement as HTMLElement | null;

async function pressIn(target: HTMLElement, el: Y11nSpreadsheet, name: string): Promise<void> {
  target.dispatchEvent(new KeyboardEvent('keydown', { key: name, bubbles: true, composed: true, cancelable: true }));
  await el.updateComplete;
}

async function key(chart: Y11nChart, name: string, init: KeyboardEventInit = {}): Promise<void> {
  (focused(chart) ?? inner(chart, '.plot')).dispatchEvent(new KeyboardEvent('keydown', { key: name, bubbles: true, composed: true, cancelable: true, ...init }));
  await chart.updateComplete;
}

async function focusChart(el: Y11nSpreadsheet, id: string): Promise<Y11nChart> {
  expect(el.focusChart(id)).toBe(true);
  const chart = await chartEl(el, id);
  for (let i = 0; i < 100 && !focused(chart); i++) await wait(5);
  await el.updateComplete;
  return chart;
}

async function withChart(options = {}): Promise<{ el: Y11nSpreadsheet; id: string; chart: Y11nChart }> {
  const el = await mount(SALES);
  const id = el.addChart({ source: '$A$1:$C$4', title: 'Sales', cell: { row: 5, col: 1 }, ...options });
  await el.updateComplete;
  return { el, id, chart: await chartEl(el, id) };
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('charts on a sheet', () => {
  it('stores a chart with its defaults, changes and removes it, and undoes it all', async () => {
    const el = await mount(SALES);
    const before = el.getWorkbook();
    const id = el.addChart({ source: 'A1:C4', type: 'line' });
    expect(el.getCharts()).toMatchObject([{ id, type: 'line', source: '=A1:C4', seriesIn: 'auto', headers: 'auto', legend: 'auto', dataLabels: false, anchor: { row: 0, col: 4, width: 480, height: 288 } }]);
    expect(el.updateChart(id, { title: 'Sales', cell: { row: 9, col: 0 } })).toBe(true);
    expect(el.getCharts()[0]).toMatchObject({ title: 'Sales', anchor: { row: 9, col: 0 } });
    expect(el.updateChart('nope', {})).toBe(false);
    expect(el.removeChart(id)).toBe(true);
    expect(el.removeChart(id)).toBe(false);
    await thereAndBack(el, before);
  });

  it('takes the data around the active cell, and refuses what is no chart', async () => {
    const el = await mount(SALES);
    await go(el, 2, 1);
    el.addChart();
    expect(el.getCharts()[0].source).toBe('=Sheet1!$A$1:$C$4');
    expect(() => el.addChart({ type: 'radar' as never })).toThrow(RangeError);
    expect(() => el.addChart({ width: 5 })).toThrow(RangeError);
    expect(el.getCharts()).toHaveLength(1);
  });

  it('does not put a chart on top of another', async () => {
    const el = await mount(SALES);
    await go(el, 0, 0);
    el.addChart();
    el.addChart();
    const [a, b] = el.getCharts().map((c) => c.anchor);
    expect(`${a.row}:${a.col}`).not.toBe(`${b.row}:${b.col}`);
  });

  it('draws what its cells hold, and follows them', async () => {
    const { el, chart } = await withChart();
    expect(chart.data!.series.map((s) => s.values)).toEqual([[8, 9, 7], [5, 6, 6]]);
    const drawing = chart.data;
    await type(el, 10, 7, 'elsewhere');
    expect(chart.data).toBe(drawing);
    await type(el, 1, 1, '80');
    expect(chart.data!.series[0].values[0]).toBe(80);
    expect(inner(chart, '.description').textContent).toContain('Highest: Q1, Revenue, 80.');
  });

  it('is reached with Alt+Shift+J, one after the other, and says that there are none', async () => {
    const el = await mount(SALES);
    await press(el, 'J', { altKey: true, shiftKey: true, code: 'KeyJ' });
    expect(said(el)).toBe('There are no charts or slicers on this sheet');
    const lower = el.addChart({ source: 'A1:C4', cell: { row: 9, col: 0 } });
    const upper = el.addChart({ source: 'A1:C4', cell: { row: 1, col: 4 } });
    for (const id of [upper, lower, upper]) {
      await press(el, 'J', { altKey: true, shiftKey: true, code: 'KeyJ' });
      const chart = await chartEl(el, id);
      for (let i = 0; i < 100 && !focused(chart); i++) await wait(5);
      expect(focused(chart)?.className).toBe('plot');
    }
  });

  it('reads points one by one, and goes to the cell of one', async () => {
    const { el, id } = await withChart();
    const chart = await focusChart(el, id);
    expect(inner(chart, '.plot').getAttribute('role')).toBe('application');
    await key(chart, 'ArrowRight');
    expect(focused(chart)!.getAttribute('aria-label')).toBe('Q1, Revenue: 8, 1 of 3');
    const first = focused(chart);
    await key(chart, 'ArrowDown');
    expect(focused(chart)!.getAttribute('aria-label')).toBe('Q1, Cost: 5, 1 of 3');
    // The focus really moved, so a screen reader reads it
    expect(focused(chart)).not.toBe(first);
    await key(chart, 'h');
    expect(focused(chart)!.getAttribute('aria-label')).toBe('Q2, Cost: 6, 2 of 3');
    await key(chart, 'Enter');
    await el.updateComplete;
    expect((el as never as { _selection: { activeCell: unknown } })._selection.activeCell).toEqual({ row: 2, col: 2 });
    expect(el.shadowRoot!.activeElement).toBe(cellEl(el, '2:2'));
  });

  it('leaves with Escape: the point, then the chart', async () => {
    const { el, id } = await withChart();
    const chart = await focusChart(el, id);
    await key(chart, 'ArrowRight');
    await key(chart, 'Escape');
    expect(focused(chart)!.className).toBe('plot');
    await key(chart, 'Escape');
    expect((el.shadowRoot!.activeElement as HTMLElement).dataset.key).toBe('0:0');
  });

  it('says that a cell is behind a chart, and how many charts a sheet has', async () => {
    const { el } = await withChart();
    await go(el, 6, 2);
    expect(status(el)).toContain('behind the chart Sales');
    el.addSheet('Empty');
    el.activateSheet('Empty');
    await el.updateComplete;
    await press(el, 'PageUp', { ctrlKey: true });
    expect(el.activeSheet).toBe('Sheet1');
    const all = [...el.shadowRoot!.querySelectorAll('[role="log"], [role="status"]')].map((r) => r.textContent).join(' ');
    expect(all).toContain('1 chart on this sheet. Alt+Shift+J goes to it.');
  });

  it('moves and resizes with the keyboard; Escape puts it back', async () => {
    const { el, id } = await withChart();
    const chart = await focusChart(el, id);
    inner(chart, '[data-action="move"]').focus();
    inner(chart, '[data-action="move"]').click();
    await el.updateComplete;
    // Arrow keys reach the page only from an element of role application; what it says is on screen too
    const mode = () => el.shadowRoot!.querySelector<HTMLElement>('.ls-chart-mode');
    await vi.waitFor(() => expect(el.shadowRoot!.activeElement).toBe(mode()));
    expect(mode()!.getAttribute('role')).toBe('application');
    expect(mode()!.textContent).toBe('Moving Sales. Arrow keys move it by a cell, Enter keeps, Escape cancels');
    expect(mode()!.getAttribute('aria-label')).toBe(mode()!.textContent);
    await pressIn(mode()!, el, 'ArrowRight');
    await pressIn(mode()!, el, 'ArrowDown');
    await el.updateComplete;
    expect(said(el)).toBe('At C7');
    expect(el.getCharts()[0].anchor).toMatchObject({ row: 5, col: 1 });
    // Space keeps it as Enter does
    await pressIn(mode()!, el, ' ');
    expect(el.getCharts()[0].anchor).toMatchObject({ row: 6, col: 2, dx: 0, dy: 0 });
    await el.updateComplete;
    expect(mode()).toBeNull();
    expect(said(el)).toBe('Kept at C7');
    expect(chart.shadowRoot!.activeElement).toBe(inner(chart, '[data-action="move"]'));

    inner(chart, '[data-action="size"]').click();
    await vi.waitFor(() => expect(el.shadowRoot!.activeElement).toBe(mode()));
    await pressIn(mode()!, el, 'ArrowRight');
    await pressIn(mode()!, el, 'Escape');
    await el.updateComplete;
    expect(said(el)).toBe('Cancelled');
    expect(el.getCharts()[0].anchor.width).toBe(480);
    // One step of undo for the whole move
    expect(el.undo()).toBe(true);
    expect(el.getCharts()[0].anchor).toMatchObject({ row: 5, col: 1 });
    await el.updateComplete;
    expect(said(el)).toBe('Undone: Sales chart');
    expect(el.shadowRoot!.activeElement).toBe(chart);
  });

  it('moves with the pointer once it went far enough', async () => {
    const { el, id, chart } = await withChart();
    const box = el.shadowRoot!.querySelector<HTMLElement>(`[data-chart="${id}"]`)!;
    const at = (name: string, clientX: number, clientY: number, target: Element = box) =>
      target.dispatchEvent(new MouseEvent(name, { clientX, clientY, button: 0, bubbles: true, composed: true, cancelable: true }));
    at('pointerdown', 100, 100, inner(chart, '.head'));
    at('pointermove', 102, 101);
    at('pointerup', 102, 101);
    expect(el.getCharts()[0].anchor).toMatchObject({ row: 5, col: 1, dx: 0, dy: 0 });
    at('pointerdown', 100, 100, inner(chart, '.head'));
    at('pointermove', 110, 107);
    at('pointerup', 110, 107);
    expect(el.getCharts()[0].anchor).toMatchObject({ row: 5, col: 1, dx: 10, dy: 7 });
    at('pointerdown', 0, 0, box.querySelector('.ls-chart-corner')!);
    at('pointermove', 60, -20);
    at('pointerup', 60, -20);
    expect(el.getCharts()[0].anchor).toMatchObject({ width: 540, height: 268 });
  });

  it('undoes from inside a chart', async () => {
    const { el, id } = await withChart();
    el.updateChart(id, { title: 'Other' });
    const chart = await focusChart(el, id);
    await key(chart, 'z', { ctrlKey: true });
    expect(el.getCharts()[0].title).toBe('Sales');
  });

  it('gives the focus back to the cells when its chart is deleted', async () => {
    const { el, id } = await withChart();
    const chart = await focusChart(el, id);
    inner(chart, '[data-action="delete"]').click();
    await el.updateComplete;
    expect(el.getCharts()).toEqual([]);
    expect(said(el)).toBe('Chart Sales deleted');
    expect((el.shadowRoot!.activeElement as HTMLElement).dataset.key).toBe('0:0');
  });

  it('follows its data and its place through rows and columns', async () => {
    const { el } = await withChart();
    el.insertRows(0, 2);
    el.insertColumns(0, 1);
    expect(el.getCharts()[0]).toMatchObject({ source: '=$B$3:$D$6', anchor: { row: 7, col: 2 } });
  });

  it('shows why it can’t be drawn', async () => {
    const { el, id, chart } = await withChart();
    el.updateChart(id, { source: 'Nowhere!A1:B2' });
    await el.updateComplete;
    await chart.updateComplete;
    expect(inner(chart, '.problem').textContent).toBe('The data of the chart gives #REF!. Change its data to draw it.');
    // Still there to be reached and changed
    expect(inner(chart, '[data-action="edit"]')).not.toBeNull();
  });

  it('can be looked at but not changed on a protected or read-only sheet', async () => {
    const { el, id, chart } = await withChart();
    el.setSheetProtection('Sheet1', {});
    await el.updateComplete;
    await chart.updateComplete;
    expect(chart.shadowRoot!.querySelectorAll('.buttons button')).toHaveLength(1);
    expect(el.isCommandAllowed('chart')).toBe(false);
    expect(await el.openChartDialog()).toBe(false);
    expect(el.focusChart(id)).toBe(true);
    el.setSheetProtection('Sheet1', null);
    el.readOnly = true;
    await el.updateComplete;
    expect(el.isCommandAllowed('chart')).toBe(false);
  });

  it('asks before a user changes one', async () => {
    const { el, id, chart } = await withChart();
    const asked: BeforeChartChangeDetail[] = [];
    el.addEventListener('before-chart-change', (e) => {
      asked.push((e as CustomEvent<BeforeChartChangeDetail>).detail);
      e.preventDefault();
    });
    inner(chart, '[data-action="delete"]').click();
    expect(asked).toEqual([{ action: 'remove', list: 'charts', sheet: 'Sheet1', id }]);
    expect(el.getCharts()).toHaveLength(1);
  });

  it('is proposed, not made, while others edit too', async () => {
    const { el, id, chart } = await withChart();
    el.collaborative = true;
    await el.updateComplete;
    const seen = vi.fn();
    el.addEventListener('operation', (e) => seen((e as CustomEvent).detail));
    inner(chart, '[data-action="delete"]').click();
    const [tx] = seen.mock.calls.map(([d]) => d.transaction ?? d);
    expect(tx.ops).toEqual([{ type: 'removeObject', sheet: expect.any(String), list: 'charts', id }]);
  });
});

describe('the chart dialog', () => {
  const field = (d: Y11nChartDialog, id: string) => d.shadowRoot!.querySelector<HTMLInputElement>(`#${id}`)!;
  async function set(d: Y11nChartDialog, id: string, value: string): Promise<void> {
    const input = field(d, id);
    input.value = value;
    input.dispatchEvent(new Event(input.tagName === 'SELECT' ? 'change' : 'input', { bubbles: true }));
    await d.updateComplete;
  }
  async function submit(el: Y11nSpreadsheet, d: Y11nChartDialog): Promise<void> {
    field(d, 'chart-save').click();
    await d.updateComplete;
    await el.updateComplete;
  }

  it('creates a chart from the data around the active cell, and focuses it', async () => {
    const el = await mount(SALES);
    await go(el, 1, 1);
    void el.openChartDialog();
    const d = await openDialog<Y11nChartDialog>(el, 'y11n-chart-dialog');
    expect(d.shadowRoot!.querySelector('.dialog')!.getAttribute('aria-modal')).toBe('true');
    expect(field(d, 'chart-source').value).toBe('Sheet1!$A$1:$C$4');
    const line = d.shadowRoot!.querySelector<HTMLInputElement>('input[type="radio"][value="line"]')!;
    line.click();
    await d.updateComplete;
    await set(d, 'chart-title', 'Sales');
    await set(d, 'chart-alt', 'Revenue beat cost');
    await submit(el, d);
    expect(el.shadowRoot!.querySelector('y11n-chart-dialog')).toBeNull();
    expect(el.getCharts()).toMatchObject([{ type: 'line', title: 'Sales', alt: 'Revenue beat cost', source: '=Sheet1!$A$1:$C$4' }]);
    expect(said(el)).toBe('Chart Sales added at E1');
    const chart = await chartEl(el, el.getCharts()[0].id);
    for (let i = 0; i < 100 && !focused(chart); i++) await wait(5);
    expect(focused(chart)?.className).toBe('plot');
  });

  it('says in words what it will draw', async () => {
    const el = await mount(SALES);
    void el.openChartDialog();
    const d = await openDialog<Y11nChartDialog>(el, 'y11n-chart-dialog');
    await wait(5);
    await d.updateComplete;
    expect(d.shadowRoot!.querySelector('.preview')!.textContent).toContain('Column chart, 2 series: Revenue, Cost, 3 points each.');
    expect(d.shadowRoot!.querySelector('y11n-chart')!.hasAttribute('inert')).toBe(true);
  });

  it('points at what is wrong when it is saved', async () => {
    const el = await mount(SALES);
    void el.openChartDialog();
    const d = await openDialog<Y11nChartDialog>(el, 'y11n-chart-dialog');
    await set(d, 'chart-source', '12');
    await submit(el, d);
    expect(el.getCharts()).toEqual([]);
    expect(field(d, 'chart-source').getAttribute('aria-invalid')).toBe('true');
    expect(d.shadowRoot!.activeElement).toBe(field(d, 'chart-source'));
    await set(d, 'chart-source', 'A1:C4');
    field(d, 'chart-place').click();
    await d.updateComplete;
    await set(d, 'chart-width', 'wide');
    await submit(el, d);
    expect(el.getCharts()).toEqual([]);
    expect(field(d, 'chart-cell').getAttribute('aria-invalid')).toBe('true');
  });

  it('changes axes and series, and keeps the rest', async () => {
    const { el, id } = await withChart({ type: 'combo' });
    void el.openChartDialog(id);
    const d = await openDialog<Y11nChartDialog>(el, 'y11n-chart-dialog');
    field(d, 'chart-axes').click();
    field(d, 'chart-series').click();
    await d.updateComplete;
    await set(d, 'chart-value-title', 'EUR');
    await set(d, 'chart-value-max', '20');
    await set(d, 'chart-series-1-type', 'line');
    await set(d, 'chart-series-1-axis', 'secondary');
    await submit(el, d);
    expect(el.getCharts()[0]).toMatchObject({ id, title: 'Sales', axes: { value: { title: 'EUR', max: 20 } }, series: [null, { type: 'line', axis: 'secondary' }], anchor: { row: 5, col: 1 } });
    expect(el.undo()).toBe(true);
    expect(el.getCharts()[0].axes).toBeUndefined();
  });

  it('reads and writes numbers and formulas in the reader’s language', async () => {
    const { el, id } = await withChart({ axes: { value: { max: 12.5 } } });
    el.locale = 'tr';
    await el.updateComplete;
    void el.openChartDialog(id);
    const d = await openDialog<Y11nChartDialog>(el, 'y11n-chart-dialog');
    field(d, 'chart-axes').click();
    await d.updateComplete;
    expect(field(d, 'chart-value-max').value).toBe('12,5');
    await set(d, 'chart-value-max', '13,5');
    await set(d, 'chart-source', 'SORT(A1:C4;2)');
    await submit(el, d);
    expect(el.getCharts()[0]).toMatchObject({ axes: { value: { max: 13.5 } }, source: '=SORT(A1:C4,2)' });
  });
});

describe('sparklines', () => {
  const svg = (el: Y11nSpreadsheet, key: string) => cellEl(el, key).querySelector('svg.ls-sparkline');

  it('draws one in each cell from the data beside it, and says it', async () => {
    const el = await mount(SALES);
    const before = el.getWorkbook();
    const id = el.addSparklines({ range: range(1, 3, 3, 3), source: 'B2:C2' });
    await el.updateComplete;
    expect(el.getSparklines()).toEqual([{ id, range: range(1, 3, 3, 3), source: '=B2:C2', type: 'line', markers: false, axis: 'own' }]);
    expect([1, 2, 3].every((r) => svg(el, `${r}:3`))).toBe(true);
    await go(el, 3, 3);
    expect(status(el)).toContain('Sparkline, 2 points, from 7 to 6, highest 7, lowest 6');
    expect(cellEl(el, '3:3').textContent).toContain('Sparkline, 2 points, from 7 to 6');
    await type(el, 3, 1, '1');
    await go(el, 3, 3);
    expect(status(el)).toContain('from 1 to 6');
    await thereAndBack(el, before);
  });

  it('leaves gaps for empty cells', async () => {
    const el = await mount({ '0:0': '3', '0:2': '5' });
    el.addSparklines({ range: range(0, 4, 0, 4), source: 'A1:C1' });
    await el.updateComplete;
    await go(el, 0, 4);
    expect(status(el)).toContain('Sparkline, 2 points, from 3 to 5, highest 5, lowest 3');
  });

  it('replaces those it is put over, and removes some of a group', async () => {
    const el = await mount(SALES);
    el.addSparklines({ range: range(1, 3, 3, 3), source: 'B2:C2' });
    el.addSparklines({ range: range(2, 3, 2, 3), source: 'B3:C3', type: 'column' });
    expect(el.getSparklines().map((s) => s.range)).toHaveLength(3);
    expect(el.removeSparklines(range(1, 3, 1, 3))).toBe(true);
    await el.updateComplete;
    expect(svg(el, '1:3')).toBeNull();
    expect(svg(el, '3:3')).not.toBeNull();
    // Still of its own row
    expect(el.getSparklines().find((s) => s.range.start.row === 3)!.source).toBe('=B4:C4');
  });

  it('is made and changed in a dialog that starts from the selection', async () => {
    const el = await mount(SALES);
    await go(el, 0, 0, 3, 2);
    void el.openSparklineDialog();
    let d = await openDialog<Y11nSparklineDialog>(el, 'y11n-sparkline-dialog');
    const value = (id: string) => d.shadowRoot!.querySelector<HTMLInputElement>(`#sparkline-${id}`)!;
    expect([value('source').value, value('range').value]).toEqual(['B2:C2', 'D2:D4']);
    value('save').click();
    await el.updateComplete;
    expect(said(el)).toBe('Sparklines added in D2:D4');
    await go(el, 2, 3);
    void el.openSparklineDialog();
    d = await openDialog<Y11nSparklineDialog>(el, 'y11n-sparkline-dialog');
    value('type').value = 'column';
    value('type').dispatchEvent(new Event('change', { bubbles: true }));
    await d.updateComplete;
    value('save').click();
    await el.updateComplete;
    expect(el.getSparklines()).toMatchObject([{ type: 'column', range: range(1, 3, 3, 3) }]);
  });
});

describe('a chart whose data goes while the focus is on its points', () => {
  it('keeps the focus, on its first button', async () => {
    const { el, id } = await withChart();
    const chart = await focusChart(el, id);
    expect(focused(chart)?.classList.contains('plot')).toBe(true);
    el.updateChart(id, { source: '=#REF!' });
    await el.updateComplete;
    await chart.updateComplete;
    await wait();
    expect(inner(chart, '.plot')).toBeNull();
    expect(focused(chart)).toBe(inner(chart, 'button'));
  });

  it('gives it to the grid when it has none', async () => {
    const { el, id } = await withChart();
    const chart = await focusChart(el, id);
    el.setSheetProtection(el.activeSheet, {});
    el.updateChart(id, { source: '=#REF!' });
    await el.updateComplete;
    await chart.updateComplete;
    await wait();
    await el.updateComplete;
    expect(el.shadowRoot!.activeElement?.getAttribute('role')).toBe('gridcell');
  });
});
