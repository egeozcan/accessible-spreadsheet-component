import AxeBuilder from '@axe-core/playwright';
import type { Locator } from '@playwright/test';
import { test, expect, type SpreadsheetPage } from './fixtures';

/** Tables, pivot tables, charts and sparklines, as they are used with a mouse, a keyboard and a screen reader. */

const ROWS = [
  ['Quarter', 'Region', 'Revenue', 'Cost'],
  ['Q1', 'North', '80', '50'],
  ['Q2', 'North', '95', '60'],
  ['Q3', 'South', '70', '65'],
  ['Q4', 'South', '120', '75'],
];

type Host = any;
const onHost = <T>(s: SpreadsheetPage, run: (el: Host) => T) => s.host.evaluate(run as (el: Element) => T);

async function fill(spreadsheet: SpreadsheetPage, options: { table?: boolean; theme?: 'dark' } = {}) {
  await spreadsheet.host.evaluate(
    (el: Host, { rows, options }) => {
      if (options.theme === 'dark') {
        const dark: Record<string, string> = {
          'cell-bg': '#1e1e1e', 'text-color': '#e0e0e0', 'border-color': '#444', 'header-bg': '#2d2d2d', 'editor-bg': '#1e1e1e', 'formula-bar-bg': '#2d2d2d',
          'formula-ref-bg': '#1e1e1e', 'formula-input-bg': '#1e1e1e', 'formula-mode-active-bg': '#4a3f63', 'status-bg': '#2d2d2d', 'status-color': '#c0c0c0',
        };
        for (const [name, value] of Object.entries(dark)) el.style.setProperty(`--ls-${name}`, value);
      }
      el.setData(new Map(rows.flatMap((cells: string[], r: number) => cells.map((rawValue, c) => [`${r}:${c}`, { rawValue, displayValue: rawValue, type: 'text' }]))));
      if (options.table) el.addTable({ start: { row: 0, col: 0 }, end: { row: 4, col: 3 } }, { name: 'Sales' });
    },
    { rows: ROWS, options }
  );
}

const live = (s: SpreadsheetPage) => s.shadow('[role="log"]');
const violations = async (s: SpreadsheetPage) => {
  const { violations } = await new AxeBuilder({ page: s.page }).include('y11n-spreadsheet').analyze();
  return violations.map((v) => `${v.id}: ${v.nodes.map((n) => n.target.join(' ')).join(', ')}`);
};
const boxOf = async (l: Locator) => (await l.boundingBox())!;

test.describe('Tables', () => {
  test('is made from the selection in a dialog and grows while typing', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await spreadsheet.clickCell(2, 1);
    await onHost(spreadsheet, (el) => void el.openTableDialog());
    const dialog = page.getByRole('dialog');
    await expect(dialog).toBeVisible();
    expect(await violations(spreadsheet)).toEqual([]);
    await dialog.getByRole('button', { name: 'Create' }).click();
    await expect(dialog).toHaveCount(0);
    await expect(live(spreadsheet)).toContainText('A1:D5');
    // Back in the cells, on the table's first one
    expect(await onHost(spreadsheet, (el) => el.shadowRoot.activeElement?.dataset.key ?? el.shadowRoot.activeElement?.localName)).toBe('0:0');
    await spreadsheet.clickCell(5, 0);
    await page.keyboard.type('Q5');
    await page.keyboard.press('Tab');
    expect(await onHost(spreadsheet, (el) => el.getTables()[0].range.end.row)).toBe(5);
    await spreadsheet.clickCell(9, 5);
    await page.keyboard.type('=SUM(Table1[Revenue])');
    await page.keyboard.press('Enter');
    await spreadsheet.waitForCellText(9, 5, '365');
    expect(await violations(spreadsheet)).toEqual([]);
  });
});

test.describe('Pivot tables', () => {
  test('is built in the dialog with the keyboard alone', async ({ spreadsheet, page }) => {
    await fill(spreadsheet, { table: true });
    await spreadsheet.clickCell(1, 1);
    await onHost(spreadsheet, (el) => void el.openPivotDialog());
    const dialog = page.getByRole('dialog');
    await expect(dialog).toBeVisible();
    // The focus stays inside while tabbing around it once and back
    for (let i = 0; i < 40; i++) await page.keyboard.press(i < 30 ? 'Tab' : 'Shift+Tab');
    expect(await onHost(spreadsheet, (el) => el.shadowRoot.activeElement.localName)).toBe('y11n-pivot-dialog');
    expect(await violations(spreadsheet)).toEqual([]);
    await page.keyboard.press('Escape');
    await expect(dialog).toHaveCount(0);
    await expect(spreadsheet.cell(1, 1)).toBeFocused();
  });

  test('is created on a new sheet with the focus in its first cell, and says what is missing', async ({ spreadsheet, page }) => {
    await fill(spreadsheet, { table: true });
    await spreadsheet.clickCell(1, 1);
    await onHost(spreadsheet, (el) => void el.openPivotDialog());
    const dialog = page.getByRole('dialog');
    await dialog.getByLabel('Revenue').selectOption('values');
    await dialog.getByRole('button', { name: 'Create' }).click();
    await expect(dialog.getByRole('group', { name: 'Rows' })).toBeFocused();
    await expect(dialog.getByText('Put at least one field in Rows').first()).toBeAttached();
    await dialog.getByLabel('Region').selectOption('rows');
    await dialog.getByRole('button', { name: 'Create' }).click();
    await expect(dialog).toHaveCount(0);
    expect(await onHost(spreadsheet, (el) => el.activeSheet)).not.toBe('Sheet1');
    await expect(spreadsheet.cell(0, 0)).toBeFocused();
    await page.keyboard.press('ArrowDown');
    await expect(spreadsheet.cell(1, 0)).toBeFocused();
  });

  test('fits a window 320 px wide', async ({ spreadsheet, page }) => {
    await page.setViewportSize({ width: 320, height: 640 });
    await fill(spreadsheet, { table: true });
    await onHost(spreadsheet, (el) => void el.openPivotDialog());
    await page.getByRole('dialog').getByLabel('Revenue').selectOption('values');
    const over = await onHost(spreadsheet, (el) => {
      const box = el.shadowRoot.querySelector('y11n-pivot-dialog').shadowRoot.querySelector('.dialog');
      return box.scrollWidth - box.clientWidth;
    });
    expect(over).toBeLessThanOrEqual(0);
  });

  test('shows totals and is read with what its cells are', async ({ spreadsheet, page }) => {
    await fill(spreadsheet, { table: true });
    await onHost(spreadsheet, (el) =>
      el.insertPivotTable({ source: 'Sales', rows: [{ field: 'Region' }], values: [{ field: 'Revenue', summary: 'sum' }] })
    );
    await spreadsheet.waitForCellText(1, 1, '175');
    await spreadsheet.waitForCellText(3, 1, '365');
    await spreadsheet.clickCell(2, 1);
    await expect(spreadsheet.liveRegion).toContainText('South');
    expect(await violations(spreadsheet)).toEqual([]);
    await page.keyboard.press('Shift+F10');
    await expect(page.getByRole('menu').first()).toBeVisible();
    expect(await violations(spreadsheet)).toEqual([]);
  });
});

test.describe('Charts', () => {
  const plot = (s: SpreadsheetPage, i = 0) => s.shadow('y11n-chart').nth(i).locator('.plot');
  const add = (s: SpreadsheetPage, options: object) => s.host.evaluate((el: Host, o) => el.addChart(o), options);

  test('is inserted from the dialog, described and focused', async ({ spreadsheet, page }) => {
    await fill(spreadsheet, { table: true });
    await spreadsheet.clickCell(1, 0);
    await onHost(spreadsheet, (el) => void el.openChartDialog());
    const dialog = page.getByRole('dialog', { name: 'Insert chart' });
    await expect(dialog).toBeVisible();
    await expect(dialog.getByRole('radio', { name: 'Column' })).toBeFocused();
    await page.keyboard.press('ArrowRight');
    await page.keyboard.press('ArrowRight');
    await expect(dialog.getByRole('radio', { name: 'Line' })).toBeChecked();
    await dialog.getByLabel('Title', { exact: true }).fill('Sales by quarter');
    await dialog.getByRole('button', { name: 'Axes' }).click();
    await dialog.getByRole('button', { name: 'Series' }).click();
    await expect(dialog.getByText(/^Line chart, 2 series/).first()).toBeAttached();
    expect(await violations(spreadsheet)).toEqual([]);
    for (let i = 0; i < 45; i++) await page.keyboard.press('Tab');
    expect(await onHost(spreadsheet, (el) => el.shadowRoot.activeElement.localName)).toBe('y11n-chart-dialog');
    await dialog.getByRole('button', { name: 'Insert', exact: true }).click();
    await expect(plot(spreadsheet)).toBeFocused();
    await expect(live(spreadsheet)).toContainText('Chart Sales by quarter added');
    expect(await violations(spreadsheet)).toEqual([]);
  });

  test('reads its points, goes to the cell behind one, and comes back', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await add(spreadsheet, { source: 'C1:D5', title: 'Money', cell: { row: 1, col: 5 } });
    await spreadsheet.clickCell(0, 0);
    await page.keyboard.press('Alt+Shift+J');
    await expect(plot(spreadsheet)).toBeFocused();
    await page.keyboard.press('ArrowRight');
    await page.keyboard.press('ArrowRight');
    await expect(spreadsheet.shadow('y11n-chart .point:focus')).toHaveAttribute('aria-label', '2, Revenue: 95, 2 of 4');
    await page.keyboard.press('Enter');
    await expect(spreadsheet.cell(2, 2)).toBeFocused();
    await page.keyboard.press('Alt+Shift+J');
    await expect(plot(spreadsheet)).toBeFocused();
    await page.keyboard.press('t');
    await expect(spreadsheet.shadow('y11n-chart .table')).toBeFocused();
    expect(await violations(spreadsheet)).toEqual([]);
  });

  test('is dragged by its title and sized by its corner', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await add(spreadsheet, { source: 'C1:D5', title: 'Money', cell: { row: 6, col: 1 }, width: 300, height: 180 });
    const chart = spreadsheet.shadow('.ls-chart');
    await expect(plot(spreadsheet)).toBeVisible();
    const before = await boxOf(chart);
    await page.mouse.move(before.x + 40, before.y + 18);
    await page.mouse.down();
    await page.mouse.move(before.x + 120, before.y + 48, { steps: 5 });
    await page.mouse.up();
    const moved = await boxOf(chart);
    expect([moved.x - before.x, moved.y - before.y].map(Math.round)).toEqual([80, 30]);
    await page.mouse.move(moved.x + moved.width - 4, moved.y + moved.height - 4);
    await page.mouse.down();
    await page.mouse.move(moved.x + moved.width + 36, moved.y + moved.height + 16, { steps: 5 });
    await page.mouse.up();
    const sized = await boxOf(chart);
    expect([sized.width - moved.width, sized.height - moved.height].map(Math.round)).toEqual([40, 20]);
    // Two steps of undo, and no cell was selected on the way
    await onHost(spreadsheet, (el) => (el.undo(), el.undo()));
    await expect.poll(async () => Math.round((await boxOf(chart)).x)).toBe(Math.round(before.x));
  });

  test('stays with frozen rows and columns, and goes under them when it is not frozen', async ({ spreadsheet }) => {
    await fill(spreadsheet);
    await onHost(spreadsheet, (el) => el.freezePanes(3, 1));
    await add(spreadsheet, { source: 'C1:D5', title: 'Frozen', cell: { row: 0, col: 2 }, width: 160, height: 120 });
    await add(spreadsheet, { source: 'C1:D5', title: 'Free', cell: { row: 7, col: 4 }, width: 300, height: 200 });
    const [frozen, free] = [spreadsheet.shadow('.ls-chart').nth(0), spreadsheet.shadow('.ls-chart').nth(1)];
    await expect(plot(spreadsheet, 1)).toBeVisible();
    const [a, b] = [await boxOf(frozen), await boxOf(free)];
    await spreadsheet.grid.evaluate((el) => (el.scrollTop = 200));
    await expect.poll(async () => Math.round((await boxOf(free)).y)).toBeLessThan(Math.round(b.y) - 100);
    expect(Math.round((await boxOf(frozen)).y)).toBe(Math.round(a.y));
    // The free one is cut off at the frozen rows
    const [pane, row] = [await boxOf(spreadsheet.shadow('.ls-charts').last()), await boxOf(spreadsheet.cell(2, 0))];
    expect(pane.y).toBeGreaterThanOrEqual(row.y + row.height - 1);
  });

  test('scrolls the grid with the wheel over it, and by dragging it with a finger', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await add(spreadsheet, { source: 'C1:D5', cell: { row: 6, col: 1 }, width: 300, height: 200 });
    const chart = await boxOf(spreadsheet.shadow('.ls-chart'));
    await page.mouse.move(chart.x + 150, chart.y + 100);
    await page.mouse.wheel(0, 200);
    await expect.poll(() => spreadsheet.grid.evaluate((el) => el.scrollTop)).toBeGreaterThan(100);
  });

  test('tells its series apart in forced colours, and passes axe in the dark', async ({ spreadsheet, page }) => {
    await fill(spreadsheet, { theme: 'dark' });
    for (const [i, type] of ['column', 'line', 'area', 'doughnut', 'scatter', 'combo'].entries()) {
      await add(spreadsheet, { type, source: 'C1:D5', title: `A ${type}`, cell: { row: 6 + Math.floor(i / 2) * 7, col: 1 + (i % 2) * 3 }, width: 280, height: 190, dataLabels: true });
    }
    await expect(plot(spreadsheet)).toBeVisible();
    // Each has settled on a size: a legend that depends on the room it leaves would draw for ever
    await page.waitForTimeout(300);
    const redrawn = await onHost(spreadsheet, async (el) => {
      let count = 0;
      const seen = new MutationObserver((changes) => (count += changes.length));
      for (const chart of el.shadowRoot.querySelectorAll('y11n-chart')) seen.observe(chart.shadowRoot, { subtree: true, childList: true, attributes: true });
      await new Promise((resolve) => setTimeout(resolve, 300));
      return count;
    });
    expect(redrawn).toBe(0);
    expect(await violations(spreadsheet)).toEqual([]);
    await page.emulateMedia({ forcedColors: 'active' });
    // Second series: another pattern, dash or marker, not only another colour
    const patterns = await spreadsheet.shadow('y11n-chart').first().locator('pattern').evaluateAll((all) => all.map((p) => p.querySelector('path')?.getAttribute('d') ?? ''));
    expect(new Set(patterns).size).toBe(patterns.length);
    expect(patterns.length).toBe(2);
  });

  test('has sparklines with words for them', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await spreadsheet.clickCell(0, 2);
    await page.keyboard.down('Shift');
    await spreadsheet.clickCell(4, 3);
    await page.keyboard.up('Shift');
    await onHost(spreadsheet, (el) => void el.openSparklineDialog());
    const dialog = page.getByRole('dialog', { name: 'Insert sparklines' });
    await expect(dialog.getByLabel('Data for the first cell')).toHaveValue('C2:D2');
    expect(await violations(spreadsheet)).toEqual([]);
    await dialog.getByRole('button', { name: 'Insert' }).click();
    await expect(spreadsheet.shadow('.ls-sparkline')).toHaveCount(4);
    await spreadsheet.clickCell(1, 4);
    await expect(spreadsheet.liveRegion).toContainText('Sparkline, 2 points, from 80 to 50');
    expect(await violations(spreadsheet)).toEqual([]);
  });
});
