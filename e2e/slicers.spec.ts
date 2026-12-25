import AxeBuilder from '@axe-core/playwright';
import type { Locator } from '@playwright/test';
import { test, expect, type SpreadsheetPage } from './fixtures';

/** Slicers, as they are used with a mouse, a keyboard and a screen reader. */

const ROWS = [
  ['Region', 'Kind', 'Sold'],
  ['North', 'Pen', '10'],
  ['South', 'Ink', '20'],
  ['North', 'Ink', '9'],
  ['East', 'Pen', '20'],
  ['', 'Pad', '1'],
];

type Host = any;
const onHost = <T>(s: SpreadsheetPage, run: (el: Host) => T) => s.host.evaluate(run as (el: Element) => T);

async function fill(spreadsheet: SpreadsheetPage, slicers: object[] = [], dark = false) {
  await spreadsheet.host.evaluate(
    (el: Host, { rows, slicers, dark }) => {
      const theme: Record<string, string> = { 'cell-bg': '#1e1e1e', 'text-color': '#e0e0e0', 'border-color': '#444', 'header-bg': '#2d2d2d', 'editor-bg': '#1e1e1e', 'formula-bar-bg': '#2d2d2d', 'formula-mode-active-bg': '#4a3f63', 'formula-ref-bg': '#1e1e1e', 'formula-input-bg': '#1e1e1e', 'status-bg': '#2d2d2d', 'status-color': '#c0c0c0' };
      if (dark) for (const [name, value] of Object.entries(theme)) el.style.setProperty(`--ls-${name}`, value);
      el.setData(new Map(rows.flatMap((cells: string[], r: number) => cells.map((rawValue, c) => [`${r}:${c}`, { rawValue, displayValue: rawValue, type: 'text' }]))));
      el.addTable({ start: { row: 0, col: 0 }, end: { row: 5, col: 2 } }, { name: 'Sales' });
      for (const slicer of slicers) el.addSlicer({ table: 'Sales', ...slicer });
    },
    { rows: ROWS, slicers, dark }
  );
}

const live = (s: SpreadsheetPage) => s.shadow('[role="log"]');
const slicer = (s: SpreadsheetPage, name = 'Region') => s.page.getByRole('group', { name: `Slicer ${name}` });
const option = (s: SpreadsheetPage, value: string, name = 'Region') => slicer(s, name).getByRole('option', { name: value });
const violations = async (s: SpreadsheetPage) => {
  const { violations } = await new AxeBuilder({ page: s.page }).include('y11n-spreadsheet').analyze();
  return violations.map((v) => `${v.id}: ${v.nodes.map((n) => n.target.join(' ')).join(', ')}`);
};
const boxOf = async (l: Locator) => (await l.boundingBox())!;

test.describe('Slicers', () => {
  test('are inserted, used, moved and removed with the keyboard alone', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await spreadsheet.clickCell(1, 1);
    await page.keyboard.press('Shift+F10');
    const entry = page.getByRole('menuitem', { name: 'Insert slicer…' });
    for (let i = 0; i < 40 && !(await entry.evaluate((el) => el.matches(':focus'))); i++) await page.keyboard.press('ArrowDown');
    await page.keyboard.press('Enter');
    const dialog = page.getByRole('dialog', { name: 'Insert slicers' });
    await expect(dialog).toBeVisible();
    expect(await violations(spreadsheet)).toEqual([]);
    for (let i = 0; i < 12; i++) await page.keyboard.press('Tab');
    expect(await onHost(spreadsheet, (el) => el.shadowRoot.activeElement.localName)).toBe('y11n-slicer-dialog');
    await dialog.getByRole('checkbox', { name: 'Region' }).focus();
    await page.keyboard.press('Space');
    await dialog.getByRole('checkbox', { name: 'Kind' }).focus();
    await page.keyboard.press('Space');
    await page.keyboard.press('Enter');
    await expect(dialog).toHaveCount(0);
    await expect(option(spreadsheet, 'East')).toBeFocused();
    await expect(live(spreadsheet)).toContainText('2 slicers added');

    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('Space');
    await expect(option(spreadsheet, 'North')).toHaveAttribute('aria-selected', 'true');
    await expect(option(spreadsheet, 'South')).toHaveAttribute('aria-selected', 'false');
    await expect(spreadsheet.cell(2, 0)).toHaveCount(0);
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('Control+Space');
    await expect(live(spreadsheet)).toContainText('Region: 2 of 4 selected, 3 rows shown');
    await expect(option(spreadsheet, 'South')).toBeFocused();
    await expect(option(spreadsheet, 'Pad', 'Kind')).toContainText('no rows');

    // Back through the buttons, to move it
    const place = await boxOf(slicer(spreadsheet));
    await slicer(spreadsheet).getByRole('button', { name: 'Move', exact: true }).focus();
    await page.keyboard.press('Enter');
    await expect(spreadsheet.shadow('.ls-float-mode')).toBeFocused();
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('Enter');
    await expect(slicer(spreadsheet).getByRole('button', { name: 'Move', exact: true })).toBeFocused();
    expect((await boxOf(slicer(spreadsheet))).y).toBeGreaterThan(place.y + 10);

    // The settings give the focus back
    await slicer(spreadsheet).getByRole('button', { name: 'Slicer settings…' }).press('Enter');
    await expect(page.getByRole('dialog', { name: 'Slicer settings' })).toBeVisible();
    expect(await violations(spreadsheet)).toEqual([]);
    await page.keyboard.press('Escape');
    await expect(option(spreadsheet, 'South')).toBeFocused();

    // To the next one, to the cells, and off the sheet
    await page.keyboard.press('Alt+Shift+J');
    await expect(option(spreadsheet, 'Ink', 'Kind')).toBeFocused();
    await slicer(spreadsheet, 'Kind').getByRole('button', { name: 'Remove slicer' }).press('Enter');
    await expect(slicer(spreadsheet, 'Kind')).toHaveCount(0);
    await expect(spreadsheet.cell(1, 1)).toBeFocused();
    expect(await violations(spreadsheet)).toEqual([]);
  });

  test('are clicked, with Ctrl for several, and stay in view when rows go', async ({ spreadsheet, page }) => {
    await fill(spreadsheet, [{ field: 'Region', cell: { row: 2, col: 4 } }]);
    await option(spreadsheet, 'East').click();
    expect(await onHost(spreadsheet, (el) => el.getFilters()[0].hiddenRows)).toEqual([1, 2, 3, 5]);
    await expect(option(spreadsheet, 'East')).toBeFocused();
    await expect(option(spreadsheet, 'East')).toBeInViewport();
    await option(spreadsheet, 'North').click({ modifiers: ['Control'] });
    expect(await onHost(spreadsheet, (el) => el.getFilters()[0].hiddenRows)).toEqual([2, 5]);
    await page.keyboard.press('Control+z');
    expect(await onHost(spreadsheet, (el) => el.getFilters()[0].hiddenRows)).toEqual([1, 2, 3, 5]);
    await expect(option(spreadsheet, 'North')).toBeFocused();
    await slicer(spreadsheet).getByRole('button', { name: 'Select all' }).click();
    expect(await onHost(spreadsheet, (el) => el.getFilters()[0].hiddenRows)).toEqual([]);
  });

  test('come into view when they get the focus, from far down the sheet too', async ({ spreadsheet, page }) => {
    const wrapper = spreadsheet.grid;
    /** The whole box is clear of the headers and the edges of the view. */
    const inView = (selector: string) =>
      expect
        .poll(async () => {
          const [view, box] = [await boxOf(wrapper), await boxOf(spreadsheet.shadow(selector))];
          return box.y >= view.y + 25 && box.y + box.height <= view.y + view.height + 1;
        })
        .toBe(true);
    await onHost(spreadsheet, (el) => (el.rows = 200));
    await fill(spreadsheet, [{ field: 'Region', cell: { row: 3, col: 4 } }]);
    const away = async (row: number) => {
      await spreadsheet.host.evaluate((el: Host, row) => {
        el.goTo(`A${row + 1}`);
        el.focus();
      }, row);
      await expect(spreadsheet.cell(row, 0)).toBeFocused();
      await expect(spreadsheet.cell(row, 0)).toBeInViewport();
    };
    for (const row of [49, 150]) {
      await away(row);
      await page.keyboard.press('Alt+Shift+J');
      await expect(option(spreadsheet, 'East')).toBeFocused();
      await inView('.ls-slicer');
      // Where it is scrolled to stays after what is there was drawn
      await page.waitForTimeout(300);
      await inView('.ls-slicer');
    }
    // The view scrolled away under the focus: the next key in it brings it back
    await wrapper.evaluate((el) => (el.scrollTop = 3000));
    await page.waitForTimeout(100);
    await page.keyboard.press('ArrowDown');
    await inView('.ls-slicer');
    await expect(option(spreadsheet, 'North')).toBeFocused();
    await page.waitForTimeout(300);
    await inView('.ls-slicer');
    // And Shift+Tab, to its buttons
    await wrapper.evaluate((el) => (el.scrollTop = 3000));
    await page.waitForTimeout(100);
    await page.keyboard.press('Shift+Tab');
    await inView('.ls-slicer');
    expect(await onHost(spreadsheet, (el) => el.shadowRoot.activeElement?.localName)).toBe('y11n-slicer');
    await onHost(spreadsheet, (el) => void el.addChart({ source: 'C1:C6', type: 'column', anchor: { row: 90, col: 1, dx: 0, dy: 0, width: 300, height: 200 } }));
    await away(20);
    await page.keyboard.press('Alt+Shift+J');
    if (await option(spreadsheet, 'East').evaluate((el) => el.matches(':focus'))) await page.keyboard.press('Alt+Shift+J');
    await expect.poll(() => onHost(spreadsheet, (el) => el.shadowRoot.activeElement?.localName)).toBe('y11n-chart');
    await inView('.ls-chart');
    await page.waitForTimeout(300);
    await inView('.ls-chart');
  });

  test('are dragged by the title and sized by the corner', async ({ spreadsheet, page }) => {
    await fill(spreadsheet, [{ field: 'Region', cell: { row: 1, col: 4 } }]);
    const box = spreadsheet.shadow('.ls-slicer');
    await expect(option(spreadsheet, 'East')).toBeVisible();
    const before = await boxOf(box);
    await page.mouse.move(before.x + 30, before.y + 16);
    await page.mouse.down();
    await page.mouse.move(before.x + 70, before.y + 46, { steps: 5 });
    await page.mouse.up();
    const moved = await boxOf(box);
    expect([moved.x - before.x, moved.y - before.y].map(Math.round)).toEqual([40, 30]);
    await page.mouse.move(moved.x + moved.width - 4, moved.y + moved.height - 4);
    await page.mouse.down();
    await page.mouse.move(moved.x + moved.width + 36, moved.y + moved.height - 44, { steps: 5 });
    await page.mouse.up();
    const sized = await boxOf(box);
    expect([sized.width - moved.width, sized.height - moved.height].map(Math.round)).toEqual([40, -40]);
  });

  test('show a part of a thousand values, and are searched', async ({ spreadsheet, page }) => {
    await spreadsheet.host.evaluate((el: Host) => {
      el.rows = 1200;
      el.setData(new Map([['0:0', { rawValue: 'Item', displayValue: '', type: 'text' }], ...Array.from({ length: 1000 }, (_, i) => [`${i + 1}:0`, { rawValue: `Item ${i + 1}`, displayValue: '', type: 'text' }])] as never));
      el.addTable({ start: { row: 0, col: 0 }, end: { row: 1000, col: 0 } }, { name: 'Items' });
      el.focusSlicer(el.addSlicer({ table: 'Items', field: 'Item', cell: { row: 1, col: 2 } }));
    });
    await expect(option(spreadsheet, 'Item 1', 'Item').first()).toBeFocused();
    expect(await slicer(spreadsheet, 'Item').getByRole('option').count()).toBeLessThan(40);
    await page.keyboard.press('End');
    const last = spreadsheet.shadow('y11n-slicer [role="option"]:focus');
    await expect(last).toHaveAttribute('aria-posinset', '1000');
    await expect(last).toBeInViewport();
    const [list, end] = [await boxOf(spreadsheet.shadow('y11n-slicer .list')), await boxOf(last)];
    expect(end.y + end.height).toBeLessThanOrEqual(list.y + list.height + 1);
    await slicer(spreadsheet, 'Item').getByRole('searchbox').fill('Item 77');
    await expect(slicer(spreadsheet, 'Item').getByRole('option')).toHaveCount(11);
    await page.keyboard.press('Escape');
    await expect(slicer(spreadsheet, 'Item').getByRole('searchbox')).toHaveValue('');
    await page.keyboard.press('Escape');
    await expect(spreadsheet.cell(0, 0)).toBeFocused();
  });

  test('say what became of their table', async ({ spreadsheet }) => {
    await fill(spreadsheet, [{ field: 'Region', cell: { row: 1, col: 4 } }]);
    await onHost(spreadsheet, (el) => el.removeTable(el.getTables()[0].id));
    await expect(slicer(spreadsheet)).toContainText('Sales was deleted');
    expect(await violations(spreadsheet)).toEqual([]);
    await onHost(spreadsheet, (el) => el.undo());
    await expect(option(spreadsheet, 'East')).toBeVisible();
  });

  test('tell what is selected in forced colours, and pass axe in the dark', async ({ spreadsheet, page }) => {
    await fill(spreadsheet, [{ field: 'Region', cell: { row: 1, col: 4 } }, { field: 'Kind', columns: 2, cell: { row: 1, col: 7 } }], true);
    await option(spreadsheet, 'North').click();
    await expect(option(spreadsheet, 'Pad', 'Kind')).toContainText('no rows');
    expect(await violations(spreadsheet)).toEqual([]);
    await page.emulateMedia({ forcedColors: 'active' });
    const look = (value: string) => option(spreadsheet, value).evaluate((el) => [getComputedStyle(el).backgroundColor, getComputedStyle(el.querySelector('.check')!).visibility]);
    const [on, off] = [await look('North'), await look('South')];
    expect(on[0]).not.toBe(off[0]);
    expect([on[1], off[1]]).toEqual(['visible', 'hidden']);
  });

  test('fit a window 320 px wide', async ({ spreadsheet, page }) => {
    await page.setViewportSize({ width: 320, height: 640 });
    await fill(spreadsheet, [{ field: 'Region', cell: { row: 1, col: 3 }, width: 500 }]);
    await onHost(spreadsheet, (el) => el.focusSlicer(el.getSlicers()[0].id));
    await expect(option(spreadsheet, 'East')).toBeFocused();
    const box = await boxOf(spreadsheet.shadow('.ls-slicer'));
    expect(box.width).toBeLessThanOrEqual(320);
    await onHost(spreadsheet, (el) => void el.openSlicerDialog());
    await expect(page.getByRole('dialog')).toBeVisible();
    const over = await onHost(spreadsheet, (el) => {
      const dialog = el.shadowRoot.querySelector('y11n-slicer-dialog').shadowRoot.querySelector('.dialog');
      return dialog.scrollWidth - dialog.clientWidth;
    });
    expect(over).toBeLessThanOrEqual(0);
  });
});
