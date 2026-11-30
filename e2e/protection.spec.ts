import { test, expect } from './fixtures';
import type { Page } from '@playwright/test';
import AxeBuilder from '@axe-core/playwright';

const log = (page: Page) => page.locator('y11n-spreadsheet').locator('[role="log"]');

/** A1:B3 filled; B1:B3 and the empty C1 unlocked; Sheet1 protected, and a protected Rates sheet with no unlocked cell. */
async function protect(page: Page) {
  await page.evaluate(() => {
    const el = document.querySelector('y11n-spreadsheet') as any;
    const data = new Map();
    const rows = [
      ['Item', '1'],
      ['Paper', '2'],
      ['Toner', '3'],
    ];
    rows.forEach((row, i) =>
      row.forEach((value, j) => data.set(`${i}:${j}`, { rawValue: value, displayValue: value, type: 'text' }))
    );
    el.setData(data);
    el.setCellsUnlocked({ start: { row: 0, col: 1 }, end: { row: 2, col: 2 } }, true);
    el.setCellsUnlocked({ start: { row: 1, col: 2 }, end: { row: 2, col: 2 } }, false);
    el.setSheetProtection('Sheet1', {});
    el.addSheet('Rates');
    el.setSheetProtection('Rates', {});
  });
}

test.describe('Sheet protection', () => {
  test.beforeEach(async ({ spreadsheet: _, page }) => {
    await protect(page);
  });

  test('the keyboard edits unlocked cells and is refused on locked ones', async ({ spreadsheet, page }) => {
    await spreadsheet.clickCell(0, 0);
    await page.keyboard.type('x');
    expect(await spreadsheet.isEditorVisible()).toBe(false);
    await expect(log(page)).toHaveText('A1 is locked: Sheet1 is protected');

    await page.keyboard.press('ArrowRight');
    await page.keyboard.type('5');
    await page.keyboard.press('Enter');
    await expect(spreadsheet.cell(0, 1)).toContainText('5');

    // An empty unlocked cell
    await spreadsheet.clickCell(0, 2);
    await page.keyboard.press('F2');
    await page.keyboard.type('note');
    await page.keyboard.press('Enter');
    await expect(spreadsheet.cell(0, 2)).toContainText('note');

    // Delete over locked and unlocked cells clears the unlocked ones
    await spreadsheet.clickCell(1, 0);
    await page.keyboard.press('Shift+ArrowRight');
    await page.keyboard.press('Delete');
    await expect(spreadsheet.cell(1, 0)).toContainText('Paper');
    await expect(spreadsheet.cell(1, 1)).toHaveText('');
    await expect(log(page)).toHaveText('1 locked cell was not changed: Sheet1 is protected');

    // Rows cannot be inserted
    await page.keyboard.press('Shift+Space');
    await page.keyboard.press('Control+Shift+Equal');
    await expect(log(page)).toHaveText('Cannot insert rows: Sheet1 is protected');
    await expect(spreadsheet.cell(1, 0)).toContainText('Paper');
  });

  test('exposes locked cells as read-only, and a sheet with none unlocked as a read-only grid', async ({ spreadsheet, page }) => {
    await expect(spreadsheet.grid).toHaveAttribute('aria-readonly', 'false');
    await expect(spreadsheet.cell(0, 0)).toHaveAttribute('aria-readonly', 'true');
    await expect(spreadsheet.cell(0, 1)).toHaveAttribute('aria-readonly', 'false');
    await expect(spreadsheet.cell(5, 5)).toHaveAttribute('aria-readonly', 'true');

    const rates = page.locator('y11n-sheet-tabs').getByRole('tab', { name: 'Rates, protected' });
    await expect(rates).toBeVisible();
    await expect(page.locator('y11n-sheet-tabs').getByRole('tab', { name: 'Sheet1, protected' })).toBeVisible();
    await rates.click();
    await expect(log(page)).toHaveText('Rates, sheet 2 of 2, protected');
    await expect(spreadsheet.grid).toHaveAttribute('aria-readonly', 'true');
  });

  test('has no axe violations', async ({ spreadsheet, page }) => {
    await spreadsheet.clickCell(0, 1);
    const results = await new AxeBuilder({ page }).include('y11n-spreadsheet').analyze();
    expect(results.violations).toEqual([]);
  });
});
