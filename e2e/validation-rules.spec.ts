import AxeBuilder from '@axe-core/playwright';
import { expect, test } from './fixtures.js';
import type { Y11nSpreadsheet } from '../src/index.js';

test.beforeEach(async ({ spreadsheet }) => {
  await spreadsheet.host.evaluate(host => {
    const grid = host as Y11nSpreadsheet;
    const sheet = grid.getSheetId(grid.activeSheet);
    grid.setData(new Map());
    grid.validationRules = [
      { sheet, range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }, type: 'list', values: ['Open', 'Done', 'Closed'] },
      { sheet, range: { start: { row: 0, col: 1 }, end: { row: 2, col: 1 } }, type: 'number', min: 1.5, max: 3 },
    ];
  });
});

test('Alt+Down opens a named single-choice list, traps Tab, cancels and commits as an edit', async ({ spreadsheet, page }) => {
  const cell = spreadsheet.cell(0, 0);
  await spreadsheet.clickCell(0, 0);
  await expect(cell).toHaveAccessibleName(/Alt\+Down/);
  await expect(cell).toHaveAttribute('aria-haspopup', 'dialog');
  await expect(spreadsheet.liveRegion).toContainText('Alt+Down');
  await cell.press('Alt+ArrowDown');
  const dialog = page.getByRole('dialog', { name: /A1/ });
  const list = dialog.getByRole('listbox', { name: /A1/ });
  await expect(dialog).toHaveAttribute('aria-modal', 'true');
  await expect(cell).toHaveAttribute('aria-expanded', 'true');
  await expect(list).toBeFocused();
  await expect(list.getByRole('option')).toHaveText(['Open', 'Done', 'Closed']);
  await page.keyboard.press('Shift+Tab');
  await expect(dialog.getByRole('button', { name: 'Cancel' })).toBeFocused();
  await page.keyboard.press('Tab');
  await expect(list).toBeFocused();
  await page.keyboard.press('ArrowDown');
  await expect(list.getByRole('option', { selected: true })).toHaveText('Done');
  await page.keyboard.press('Escape');
  await expect(cell).toBeFocused();
  await expect(cell).toHaveAttribute('aria-expanded', 'false');
  await expect(cell.locator('.cell-text')).toHaveText('');

  await cell.press('Alt+ArrowDown');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('Enter');
  await expect(cell).toBeFocused();
  await expect(cell.locator('.cell-text')).toHaveText('Done');
  await cell.press('Alt+ArrowDown');
  await expect(list.getByRole('option', { selected: true })).toHaveText('Done');
  const results = await new AxeBuilder({ page }).include('y11n-spreadsheet').analyze();
  expect(results.violations.map(v => v.id)).toEqual([]);
  await page.keyboard.press('Escape');
  await cell.press('Control+z');
  await expect(cell.locator('.cell-text')).toHaveText('');
});

test('pointer selection targets the clicked cell and Turkish bounds are visible and enforced', async ({ spreadsheet, page }) => {
  await spreadsheet.setProperty('locale', 'tr-TR');
  const cell = spreadsheet.cell(2, 0);
  await cell.getByTitle(/Alt\+Down/).click();
  const dialog = page.getByRole('dialog', { name: /A3/ });
  await expect(dialog).toBeVisible();
  await dialog.getByRole('listbox').selectOption({ label: 'Closed' });
  await dialog.getByRole('button', { name: 'Tamam' }).click();
  await expect(cell).toBeFocused();
  await expect(cell.locator('.cell-text')).toHaveText('Closed');

  await spreadsheet.clickCell(0, 1);
  await expect(spreadsheet.shadow('[part="status-bar"]')).toContainText('1,5');
  await expect(spreadsheet.liveRegion).toContainText('1,5');
  await page.keyboard.press('F2');
  await spreadsheet.typeInEditor('1,4');
  await spreadsheet.commitWithEnter();
  await expect(spreadsheet.editor).toHaveAttribute('aria-invalid', 'true');
  await expect(spreadsheet.shadow('#editor-error')).toContainText('1,5');
  await spreadsheet.typeInEditor('2,5');
  await spreadsheet.commitWithEnter();
  await expect(spreadsheet.cell(0, 1).locator('.cell-text')).toHaveText('2,5');
  expect((await spreadsheet.getData())['0:1'].rawValue).toBe('2.5');
});

test('switching directly between dropdowns discards the previous uncommitted choice', async ({ spreadsheet, page }) => {
  const first = spreadsheet.cell(0, 0);
  const other = spreadsheet.cell(0, 1);
  await spreadsheet.host.evaluate(host => {
    const grid = host as Y11nSpreadsheet;
    grid.validationRules = [{
      sheet: grid.getSheetId(grid.activeSheet),
      range: { start: { row: 0, col: 0 }, end: { row: 0, col: 1 } },
      type: 'list',
      values: ['Open', 'Done'],
    }];
  });
  await first.getByTitle(/Alt\+Down/).click();
  await page.keyboard.press('ArrowDown');
  await other.getByTitle(/Alt\+Down/).click();
  const list = page.getByRole('listbox', { name: /B1/ });
  await expect(list.getByRole('option', { selected: true })).toHaveText('Open');
  await page.keyboard.press('Enter');
  await expect(first.locator('.cell-text')).toHaveText('');
  await expect(other.locator('.cell-text')).toHaveText('Open');
});

test('the list of a stored rule is chosen from with keys, undone and redone', async ({ spreadsheet, page }) => {
  await spreadsheet.host.evaluate((host) => {
    const grid = host as Y11nSpreadsheet;
    grid.validationRules = [];
    grid.addValidation({ ranges: [{ start: { row: 0, col: 2 }, end: { row: 30, col: 2 } }], type: 'list', values: ['Open', 'In progress', 'Done', 'Dropped'] } as never);
  });
  await spreadsheet.clickCell(2, 2);
  const cell = spreadsheet.cell(3, 2);
  await page.keyboard.press('ArrowDown');
  await expect(cell).toBeFocused();
  const top = await spreadsheet.grid.evaluate((grid) => grid.scrollTop);
  await page.keyboard.press('Alt+ArrowDown');
  const list = page.getByRole('listbox', { name: /C4/ });
  await expect(list).toBeFocused();
  await page.keyboard.press('End');
  await expect(list.getByRole('option', { selected: true })).toHaveText('Dropped');
  await page.keyboard.press('ArrowUp');
  await page.keyboard.press('Enter');
  await expect(page.getByRole('dialog')).toHaveCount(0);
  await expect(cell).toBeFocused();
  await expect(cell.locator('.cell-text')).toHaveText('Done');
  await page.keyboard.press('Control+z');
  await expect(cell.locator('.cell-text')).toHaveText('');
  await expect(cell).toBeFocused();
  await page.keyboard.press('Control+y');
  await expect(cell.locator('.cell-text')).toHaveText('Done');
  await expect(cell).toBeFocused();
  // By its buttons, and again without a change
  await page.keyboard.press('Alt+ArrowDown');
  await expect(list.getByRole('option', { selected: true })).toHaveText('Done');
  await page.keyboard.press('Home');
  await page.keyboard.press('Tab');
  await page.keyboard.press('Space');
  await expect(cell.locator('.cell-text')).toHaveText('Open');
  await expect(cell).toBeFocused();
  await page.keyboard.press('ArrowDown');
  await expect(spreadsheet.cell(4, 2)).toBeFocused();
  expect(await spreadsheet.grid.evaluate((grid) => grid.scrollTop)).toBe(top);
});
