import type { Page } from '@playwright/test';
import { test, expect, type SpreadsheetPage } from './fixtures';

/** A grid as tall as its rows, in a window that shows a part of it: whatever has the focus is scrolled into the window. */

type Host = any;
const onHost = <T>(s: SpreadsheetPage, run: (el: Host) => T) => s.host.evaluate(run as (el: Element) => T);

async function start(s: SpreadsheetPage, page: Page, [width, height]: readonly [number, number]) {
  await page.setViewportSize({ width, height });
  await page.addStyleTag({ content: '.demo-container { height: auto !important; overflow: visible !important } y11n-spreadsheet { height: auto !important }' });
  await onHost(s, (el) => {
    el.rows = 25;
    el.cols = 8;
    const rows = [['Region', 'Amount'], ...['North', 'South', 'West', 'East', 'Up', 'Down', 'In'].map((name, i) => [name, String(i + 1)])];
    el.setData(new Map(rows.flatMap((row, r) => row.map((rawValue, c) => [`${r}:${c}`, { rawValue, displayValue: rawValue, type: 'text' }] as const))));
    el.addTable({ start: { row: 0, col: 0 }, end: { row: 7, col: 1 } }, { name: 'Sales' });
    el.goTo('A2');
    el.focus();
  });
}

/** What has the focus is in the window, all of it. */
const inWindow = (page: Page) =>
  expect
    .poll(() =>
      page.evaluate(() => {
        let el = document.activeElement as HTMLElement;
        while (el.shadowRoot?.activeElement) el = el.shadowRoot.activeElement as HTMLElement;
        const { left, top, right, bottom } = el.getBoundingClientRect();
        return [el === document.body, left < -1, top < -1, right > innerWidth + 1, bottom > innerHeight + 1];
      })
    )
    .toEqual([false, false, false, false, false]);

/** Nor is it cut off by what scrolls around it. */
const inView = (page: Page) =>
  expect
    .poll(() =>
      page.evaluate(() => {
        let el = document.activeElement as HTMLElement;
        while (el.shadowRoot?.activeElement) el = el.shadowRoot.activeElement as HTMLElement;
        const { left, top, right, bottom } = el.getBoundingClientRect();
        const root = el.getRootNode() as ShadowRoot;
        return [[left + 3, top + 3], [right - 3, bottom - 3]].map(([x, y]) => el.contains(root.elementFromPoint(x, y)));
      })
    )
    .toEqual([true, true]);

for (const size of [
  [1100, 300],
  [320, 256],
] as const) {
  test.describe(`In a window of ${size[0]}x${size[1]}`, () => {
    test('a value of a slicer', async ({ spreadsheet, page }) => {
      await start(spreadsheet, page, size);
      await onHost(spreadsheet, (el) => el.addSlicer({ table: 'Sales', field: 'Region', cell: { row: 6, col: 3 }, width: 170, height: 260 }));
      await page.keyboard.press('Alt+Shift+J');
      const values = spreadsheet.shadow('y11n-slicer').getByRole('option');
      await expect(values.first()).toBeFocused();
      await inWindow(page);
      for (let i = 1; i < 7; i++) {
        await page.keyboard.press('ArrowDown');
        await expect(values.nth(i)).toBeFocused();
        await inWindow(page);
      }
      // And back up after the page was scrolled
      await page.evaluate(() => scrollTo(0, 0));
      await page.keyboard.press('ArrowUp');
      await inWindow(page);
    });

    test('a point of a chart, and a chart that is moved', async ({ spreadsheet, page }) => {
      await start(spreadsheet, page, size);
      const id = await onHost(spreadsheet, (el) => el.addChart({ source: 'A1:B8', type: 'bar', anchor: { row: 10, col: 3, dx: 0, dy: 0, width: 260, height: 220 } }));
      await page.keyboard.press('Alt+Shift+J');
      await expect.poll(() => onHost(spreadsheet, (el) => el.shadowRoot.activeElement?.localName)).toBe('y11n-chart');
      await inWindow(page);
      expect(id).toBeTruthy();
      await page.evaluate(() => scrollTo(0, 0));
      await page.keyboard.press('ArrowDown');
      await page.keyboard.press('ArrowRight');
      await inWindow(page);
      await spreadsheet.shadow('y11n-chart').evaluate((el: Host) => el.focusAction('move'));
      await page.keyboard.press('Enter');
      const mode = spreadsheet.shadow('.ls-float-mode');
      await expect(mode).toBeFocused();
      for (let i = 0; i < 6; i++) await page.keyboard.press('ArrowDown');
      // The top edge follows the moves
      await expect.poll(() => mode.evaluate((el) => el.getBoundingClientRect().top >= -1 && el.getBoundingClientRect().top < innerHeight - 20)).toBe(true);
    });

    test('a cell, the editor, the menu, the comment card', async ({ spreadsheet, page }) => {
      await start(spreadsheet, page, size);
      await page.keyboard.press('Control+End');
      for (let i = 0; i < 14; i++) await page.keyboard.press('ArrowDown');
      await inWindow(page);
      await page.keyboard.press('Shift+F10');
      await expect(page.getByRole('menu')).toBeVisible();
      await inWindow(page);
      for (let i = 0; i < 8; i++) {
        await page.keyboard.press('ArrowDown');
        await inWindow(page);
      }
      await page.keyboard.press('Escape');
      await inWindow(page);
      await page.keyboard.press('F2');
      await inWindow(page);
      await page.keyboard.press('Escape');
      await page.keyboard.press('Shift+F2');
      await expect(page.getByRole('dialog')).toBeVisible();
      await inWindow(page);
      await page.keyboard.type('One');
      await page.keyboard.press('Control+Enter');
      await expect(spreadsheet.shadow('y11n-comment-card').getByLabel('Reply', { exact: true })).toBeFocused();
      await inWindow(page);
    });

    test('a merged cell whose first row someone else hides', async ({ spreadsheet, page }) => {
      await start(spreadsheet, page, size);
      await onHost(spreadsheet, (el) => {
        el.mergeCells({ start: { row: 17, col: 2 }, end: { row: 19, col: 3 } });
        el.goTo('C18');
      });
      await inWindow(page);
      await onHost(spreadsheet, (el) => el.hideRows(17));
      await inWindow(page);
    });
  });
}

for (const [width, height, cell] of [
  [320, 256, 'G14'],
  [500, 180, 'G14'],
  [500, 180, 'C3'],
  [1100, 300, 'C20'],
] as const) {
  test(`the comment card on ${cell} as it grows, in a window of ${width}x${height}`, async ({ spreadsheet, page }) => {
    await start(spreadsheet, page, [width, height]);
    await spreadsheet.host.evaluate((el: Host, ref) => el.goTo(ref), cell);
    await page.keyboard.press('Shift+F2');
    const card = spreadsheet.shadow('y11n-comment-card');
    await expect(card.getByLabel('Comment', { exact: true })).toBeFocused();
    await inWindow(page);
    for (const text of ['One', 'Two', 'Three\nlines\nof it']) {
      await page.keyboard.type(text);
      await page.keyboard.press('Control+Enter');
      await expect(card.getByLabel('Reply', { exact: true })).toBeFocused();
      await expect(card.getByLabel('Reply', { exact: true })).toHaveValue('');
      await page.waitForTimeout(100);
      await inWindow(page);
      await inView(page);
    }
    // Someone else's reply comes in above the field
    await onHost(spreadsheet, (el) => {
      const { cell, id } = el.getComments()[0];
      const object = { id: 'bo', cell, author: { name: 'Bo' }, text: 'A reply\nof some\nlines', parent: id, at: '2026-01-05T10:00:00Z' };
      el.applyRemote({ id: 'bo:1', sequenced: false, ops: [{ type: 'setObject', sheet: el.getSheetId(el.activeSheet), list: 'comments', object }] });
    });
    await page.waitForTimeout(100);
    await inWindow(page);
    await inView(page);
  });
}
