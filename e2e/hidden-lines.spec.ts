import AxeBuilder from '@axe-core/playwright';
import type { Page } from '@playwright/test';
import { test, expect, type SpreadsheetPage } from './fixtures';

/** Hiding rows and columns, finding out about it, and showing them again. */

type Host = any;
const onHost = <T>(s: SpreadsheetPage, run: (el: Host) => T) => s.host.evaluate(run as (el: Element) => T);
const violations = async (s: SpreadsheetPage) => {
  const { violations } = await new AxeBuilder({ page: s.page }).include('y11n-spreadsheet').analyze();
  return violations.map((v) => `${v.id}: ${v.nodes.map((n) => n.target.join(' ')).join(', ')}`);
};
const menu = (page: Page) => page.getByRole('menu');
const said = (s: SpreadsheetPage) => s.shadow('[role=log]');
const hidden = (s: SpreadsheetPage, row: number) => s.host.evaluate((el: Host, r) => el.isRowHidden(r) as boolean, row);

test.describe('Hidden rows and columns', () => {
  test('hides, finds and shows rows from the keyboard alone', async ({ spreadsheet, page }) => {
    await spreadsheet.clickCell(4, 0);
    for (let i = 0; i < 3; i++) await page.keyboard.press('Shift+ArrowDown');
    await page.keyboard.press('Control+9');
    await expect(said(spreadsheet)).toHaveText('Rows 5 to 8 hidden');
    await expect(spreadsheet.cell(8, 0)).toBeFocused();
    await expect(spreadsheet.cell(5, 0)).toHaveCount(0);
    expect(await violations(spreadsheet)).toEqual([]);

    // Coming by, it is said once
    await page.keyboard.press('ArrowUp');
    await expect(spreadsheet.cell(3, 0)).toBeFocused();
    await expect(spreadsheet.liveRegion.first()).toContainText('rows 5 to 8 hidden');
    await page.keyboard.press('ArrowUp');
    await expect(spreadsheet.liveRegion.first()).not.toContainText('hidden');
    await expect(spreadsheet.shadow('[data-header-row="8"]')).toHaveAccessibleName('Row 9, rows 5 to 8 hidden above');

    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('Control+Shift+9');
    await expect(said(spreadsheet)).toHaveText('4 hidden rows shown');
    await expect(spreadsheet.cell(5, 0)).toBeVisible();
    await expect(spreadsheet.cell(3, 0)).toBeFocused();
    await page.keyboard.press('Control+Z');
    await expect(spreadsheet.cell(5, 0)).toHaveCount(0);
  });

  test('hides columns from the menu, and shows all again from that of all cells', async ({ spreadsheet, page }) => {
    await spreadsheet.clickCell(1, 1);
    await page.keyboard.press('Shift+ArrowRight');
    await page.keyboard.press('Control+Space');
    await page.keyboard.press('Shift+F10');
    await expect(menu(page).getByRole('menuitem', { name: 'Column width…' })).toBeFocused();
    await page.keyboard.press('h');
    await expect(menu(page).getByRole('menuitem', { name: 'Hide 2 columns' })).toBeFocused();
    await page.keyboard.press('Enter');
    await expect(spreadsheet.shadow('[data-header-col="1"]')).toHaveCount(0);
    await expect(spreadsheet.cell(1, 3)).toBeFocused();
    await expect(spreadsheet.shadow('[data-header-col="3"]')).toHaveAccessibleName(/columns B to C hidden to the left/);
    // Cells and headers stay in line
    const left = async (selector: string) => Math.round((await spreadsheet.shadow(selector).boundingBox())!.x);
    expect(await left('[data-header-col="3"]')).toBe(await left('[data-row="1"][data-col="3"]'));

    await page.keyboard.press('Control+A');
    await page.keyboard.press('Shift+F10');
    await expect(menu(page).getByRole('menuitem', { name: 'Row height…' })).toBeFocused();
    await page.keyboard.press('u');
    await expect(menu(page).getByRole('menuitem', { name: 'Unhide all rows and columns' })).toBeFocused();
    await page.keyboard.press('Enter');
    await expect(said(spreadsheet)).toHaveText('All rows and columns shown');
    expect(await onHost(spreadsheet, (el) => el.isColumnHidden(1))).toBe(false);
  });

  test('shows them with one click on the double line, whose target is 24 px', async ({ spreadsheet, page }) => {
    await onHost(spreadsheet, (el) => {
      el.hideRows(4, 4);
      el.hideColumns(1, 2);
    });
    const rows = spreadsheet.shadow('[data-header-row="8"] .ls-gap');
    const box = (await rows.boundingBox())!;
    expect([box.width, box.height]).toEqual([24, 24]);
    await expect(rows).toHaveAttribute('title', 'Show 4 hidden rows');
    await rows.click();
    await expect(spreadsheet.cell(5, 0)).toBeVisible();
    await spreadsheet.shadow('[data-header-col="3"] .ls-gap').click();
    await expect(spreadsheet.shadow('[data-header-col="2"]')).toBeVisible();
    // The edges of the headers beside a gap can still be dragged
    await onHost(spreadsheet, (el) => el.hideRows(4, 4));
    const edge = (await spreadsheet.shadow('[data-resize-row="3"]').boundingBox())!;
    await page.mouse.move(edge.x + 10, edge.y + 2);
    await page.mouse.down();
    await page.mouse.move(edge.x + 10, edge.y + 22);
    await page.mouse.up();
    expect(await onHost(spreadsheet, (el) => el.getRowHeight(3))).toBe(48);
    expect(await hidden(spreadsheet, 4)).toBe(true);
  });

  test('marks the gap in forced colors too, and works at 400% zoom', async ({ spreadsheet, page }) => {
    await page.setViewportSize({ width: 320, height: 256 });
    await page.emulateMedia({ forcedColors: 'active' });
    await onHost(spreadsheet, (el) => el.hideRows(2, 3));
    const above = await spreadsheet.shadow('[data-header-row="5"]').evaluate((el) => getComputedStyle(el, '::before').borderTop);
    const below = await spreadsheet.shadow('[data-header-row="1"]').evaluate((el) => getComputedStyle(el, '::after').borderBottom);
    expect(above).toMatch(/^3px double/);
    expect(below).toMatch(/^3px double/);
    await spreadsheet.clickCell(1, 0);
    await page.keyboard.press('Shift+Space');
    await page.keyboard.press('Shift+F10');
    const box = (await spreadsheet.shadow('y11n-menu').boundingBox())!;
    expect(box.x).toBeGreaterThanOrEqual(0);
    expect(box.x + box.width).toBeLessThanOrEqual(320);
    await expect(menu(page).getByRole('menuitem', { name: 'Row height…' })).toBeFocused();
    await page.keyboard.press('u');
    await expect(menu(page).getByRole('menuitem', { name: 'Unhide rows' })).toBeFocused();
    await page.keyboard.press('Enter');
    await expect.poll(() => hidden(spreadsheet, 3)).toBe(false);
  });

  test('takes hidden rows out of scrolling, paging and what floats over the cells', async ({ spreadsheet, page }) => {
    await onHost(spreadsheet, (el) => {
      el.rows = 200;
      el.hideRows(10, 150);
      el.freezePanes(1, 0);
    });
    await spreadsheet.clickCell(9, 0);
    await page.keyboard.press('ArrowDown');
    await expect(spreadsheet.cell(160, 0)).toBeFocused();
    await page.keyboard.press('Control+End');
    const total = await spreadsheet.grid.evaluate((grid) => grid.scrollHeight);
    expect(total).toBe(51 * 28);
    await page.keyboard.press('PageUp');
    await expect(spreadsheet.shadow('.active-cell')).toBeFocused();
  });

  test('the line of hidden columns is on the side they are on, right to left too', async ({ spreadsheet, page }) => {
    await onHost(spreadsheet, (el) => el.hideColumns(2, 1));
    for (const dir of ['ltr', 'rtl']) {
      await page.evaluate((dir) => (document.documentElement.dir = dir), dir);
      const sides = await onHost(spreadsheet, (el) =>
        ['before', 'after'].map((at) => {
          const { borderLeftWidth, borderRightWidth } = getComputedStyle(el.shadowRoot.querySelector(`.ls-col-header.gap-${at}`), `::${at}`);
          return [borderLeftWidth, borderRightWidth];
        })
      );
      expect(sides).toEqual(dir === 'ltr' ? [['3px', '0px'], ['0px', '3px']] : [['0px', '3px'], ['3px', '0px']]);
    }
  });
});
