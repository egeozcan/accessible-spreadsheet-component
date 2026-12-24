import AxeBuilder from '@axe-core/playwright';
import { test, expect, type SpreadsheetPage } from './fixtures';

/** Validation stored in the workbook with the keyboard alone: the rule, what it refuses or asks, lists, invalid cells. */

type Host = any;
const onHost = <T>(s: SpreadsheetPage, run: (el: Host) => T) => s.host.evaluate(run as (el: Element) => T);
const live = (s: SpreadsheetPage) => s.shadow('[role="log"]');
const violations = async (s: SpreadsheetPage) => {
  const { violations } = await new AxeBuilder({ page: s.page }).include('y11n-spreadsheet').analyze();
  return violations.map((v) => `${v.id}: ${v.nodes.map((n) => n.target.join(' ')).join(', ')}`);
};

async function start(spreadsheet: SpreadsheetPage) {
  await onHost(spreadsheet, (el) => {
    const cells = { '0:0': 'Rating', '1:0': '5', '2:0': '40', '0:3': 'Open', '1:3': 'Done' };
    el.setData(new Map(Object.entries(cells).map(([key, rawValue]) => [key, { rawValue, displayValue: rawValue, type: 'text' }])));
  });
  await spreadsheet.clickCell(1, 0);
}
/** A rule for whole numbers from 1 to 10 on A2:A6 */
const rate = (s: SpreadsheetPage, style: string) =>
  s.host.evaluate(
    (el: Host, how) =>
      el.addValidation({
        ranges: [{ start: { row: 1, col: 0 }, end: { row: 5, col: 0 } }],
        type: 'whole',
        formula1: '=1',
        formula2: '=10',
        prompt: { title: 'Rating', text: 'From 1 to 10' },
        error: { style: how, title: 'Unusual rating', text: 'Ratings go from 1 to 10' },
      }),
    style
  );
async function dataMenu(spreadsheet: SpreadsheetPage, item: string) {
  await spreadsheet.page.keyboard.press('Alt+Shift+D');
  await expect(spreadsheet.page.getByRole('menu', { name: 'Data' })).toBeVisible();
  await spreadsheet.page.keyboard.type(item);
  await spreadsheet.page.keyboard.press('Enter');
}

test('a rule is made in the dialog, refuses a value, and is undone', async ({ spreadsheet, page }) => {
  await start(spreadsheet);
  await page.keyboard.press('Shift+ArrowDown');
  // The first item of the menu
  await dataMenu(spreadsheet, '');
  const dialog = page.getByRole('dialog', { name: 'Data validation' });
  await expect(dialog.getByLabel('Allow')).toBeFocused();
  await page.keyboard.type('Whole');
  await page.keyboard.press('Tab');
  await page.keyboard.press('Tab');
  await expect(dialog.getByLabel('Minimum')).toBeFocused();
  await page.keyboard.type('one');
  await page.keyboard.press('Enter');
  await expect(dialog.getByLabel('Minimum')).toBeFocused();
  await expect(dialog.getByLabel('Minimum')).toHaveAccessibleDescription(/Enter a number, a cell or a formula/);
  expect(await violations(spreadsheet)).toEqual([]);
  await page.keyboard.press('Control+a');
  await page.keyboard.type('1');
  await page.keyboard.press('Tab');
  await page.keyboard.type('10');
  // The other tabs, with the arrow keys
  await dialog.getByRole('tab', { name: 'Settings' }).focus();
  await page.keyboard.press('ArrowRight');
  await expect(dialog.getByRole('tab', { name: 'Input message' })).toBeFocused();
  expect(await violations(spreadsheet)).toEqual([]);
  await page.keyboard.press('ArrowRight');
  await expect(dialog.getByRole('tab', { name: 'Error alert' })).toBeFocused();
  expect(await violations(spreadsheet)).toEqual([]);
  await dialog.getByRole('button', { name: 'Save' }).press('Enter');
  await expect(dialog).toHaveCount(0);
  await expect(spreadsheet.cell(2, 0)).toBeFocused();
  await expect(live(spreadsheet)).toContainText('Data validation set for A2:A3');
  await expect(spreadsheet.cell(2, 0)).toHaveAttribute('aria-invalid', 'true');

  await page.keyboard.type('12');
  await page.keyboard.press('Enter');
  await expect(spreadsheet.editor).toBeFocused();
  await expect(spreadsheet.editor).toHaveValue('12');
  await expect(spreadsheet.editor).toHaveAccessibleDescription('Enter a whole number between 1 and 10');
  await page.keyboard.press('Escape');
  await expect(spreadsheet.cell(2, 0).locator('.cell-text')).toHaveText('40');
  await page.keyboard.press('Control+z');
  await expect(spreadsheet.cell(2, 0)).not.toHaveAttribute('aria-invalid', 'true');
});

test('a warning asks, keeps the typed text, and gives the focus back', async ({ spreadsheet, page }) => {
  await start(spreadsheet);
  await rate(spreadsheet, 'warning');
  await expect(spreadsheet.shadow('.ls-input-message')).toContainText('From 1 to 10');
  await expect(spreadsheet.liveRegion).toContainText('Rating: From 1 to 10');
  await page.keyboard.type('12');
  await page.keyboard.press('Enter');
  const alert = page.getByRole('alertdialog', { name: 'Unusual rating' });
  await expect(alert).toHaveAccessibleDescription(/You entered 12 in A2\. Ratings go from 1 to 10/);
  await expect(alert.getByRole('button', { name: 'Edit' })).toBeFocused();
  expect(await violations(spreadsheet)).toEqual([]);
  // Tab stays inside
  for (let i = 0; i < 4; i++) await page.keyboard.press('Tab');
  await expect(alert.getByRole('button', { name: 'Edit' })).toHaveCount(1);
  await alert.getByRole('button', { name: 'Edit' }).press('Enter');
  await expect(spreadsheet.editor).toBeFocused();
  await expect(spreadsheet.editor).toHaveValue('12');
  await page.keyboard.type('0');
  await page.keyboard.press('Tab');
  await alert.getByRole('button', { name: 'Keep' }).press('Enter');
  await expect(spreadsheet.cell(1, 1)).toBeFocused();
  await expect(spreadsheet.cell(1, 0).locator('.cell-text')).toHaveText('120');
  // Escape: the cell as it was
  await page.keyboard.press('ArrowLeft');
  await page.keyboard.type('99');
  await page.keyboard.press('Enter');
  await expect(alert).toBeVisible();
  await page.keyboard.press('Escape');
  await expect(alert).toHaveCount(0);
  await expect(spreadsheet.cell(1, 0)).toBeFocused();
  await expect(spreadsheet.cell(1, 0).locator('.cell-text')).toHaveText('120');
});

test('clicking into another cell keeps a value a rule warns of, and says so', async ({ spreadsheet, page }) => {
  await start(spreadsheet);
  await rate(spreadsheet, 'warning');
  await page.keyboard.type('12');
  await spreadsheet.clickCell(4, 2);
  await expect(live(spreadsheet)).toContainText('Kept, but not valid: Unusual rating: Ratings go from 1 to 10');
  await expect(spreadsheet.cell(1, 0).locator('.cell-text')).toHaveText('12');
  await expect(spreadsheet.cell(4, 2)).toBeFocused();
});

test('a list from cells is chosen from, and invalid cells are found', async ({ spreadsheet, page }) => {
  await start(spreadsheet);
  await rate(spreadsheet, 'information');
  await onHost(spreadsheet, (el) => el.addValidation({ ranges: [{ start: { row: 1, col: 1 }, end: { row: 3, col: 1 } }], type: 'list', formula1: '=$D$1:$D$2' }));
  await page.keyboard.press('ArrowRight');
  await expect(spreadsheet.cell(1, 1)).toHaveAttribute('aria-haspopup', 'dialog');
  await page.keyboard.press('Alt+ArrowDown');
  const list = page.getByRole('listbox', { name: /B2/ });
  await expect(list).toBeFocused();
  expect(await violations(spreadsheet)).toEqual([]);
  await page.keyboard.type('Do');
  await page.keyboard.press('Enter');
  await expect(spreadsheet.cell(1, 1)).toContainText('Done');
  await expect(spreadsheet.cell(1, 1)).toBeFocused();

  await dataMenu(spreadsheet, 'n');
  await expect(spreadsheet.cell(2, 0)).toBeFocused();
  await expect(live(spreadsheet)).toContainText('Invalid cell 1 of 1');
  await expect(spreadsheet.cell(2, 0).locator('.ls-invalid-mark')).toBeVisible();
  expect(await violations(spreadsheet)).toEqual([]);
});

test('everything fits a narrow window and shows in forced colours', async ({ spreadsheet, page }) => {
  await page.setViewportSize({ width: 320, height: 640 });
  await page.emulateMedia({ forcedColors: 'active' });
  await start(spreadsheet);
  await rate(spreadsheet, 'warning');
  // The message is beside or under the cell, in the grid
  const [message, cell, grid] = await Promise.all([spreadsheet.shadow('.ls-input-message'), spreadsheet.cell(1, 0), spreadsheet.grid].map(async (l) => (await l.boundingBox())!));
  expect(message.x + message.width).toBeLessThanOrEqual(grid.x + grid.width + 1);
  expect(message.x >= cell.x + cell.width - 1 || message.y >= cell.y + cell.height - 1 || message.y + message.height <= cell.y + 1).toBe(true);
  const mark = await spreadsheet.cell(2, 0).locator('.ls-invalid-mark').evaluate((el) => {
    const probe = document.createElement('span');
    probe.style.color = 'CanvasText';
    document.body.append(probe);
    const text = getComputedStyle(probe).color;
    probe.remove();
    return getComputedStyle(el).backgroundColor === text;
  });
  expect(mark).toBe(true);

  await onHost(spreadsheet, (el) => void el.openValidationDialog());
  const dialog = page.getByRole('dialog', { name: 'Data validation' });
  await expect(dialog).toBeVisible();
  const fits = (tag: string) =>
    spreadsheet.host.evaluate((el: Host, name) => {
      const dialog = el.shadowRoot.querySelector(name);
      const box = dialog.shadowRoot.querySelector('.dialog');
      const { left, right } = box.getBoundingClientRect();
      const focused = dialog.shadowRoot.activeElement;
      return { over: box.scrollWidth > box.clientWidth || left < 0 || right > innerWidth, inside: el.shadowRoot.activeElement === dialog, outline: focused && getComputedStyle(focused).outlineStyle };
    }, tag);
  for (const tab of ['Settings', 'Input message', 'Error alert']) {
    await dialog.getByRole('tab', { name: tab }).click();
    for (let i = 0; i < 14; i++) await page.keyboard.press(i < 9 ? 'Tab' : 'Shift+Tab');
    expect(await fits('y11n-validation-dialog'), tab).toEqual({ over: false, inside: true, outline: 'solid' });
    expect(await violations(spreadsheet)).toEqual([]);
  }
  await page.keyboard.press('Escape');
  await expect(dialog).toHaveCount(0);
  await expect(spreadsheet.cell(1, 0)).toBeFocused();
  await page.keyboard.type('12');
  await page.keyboard.press('Enter');
  await expect(page.getByRole('alertdialog')).toBeVisible();
  expect(await fits('y11n-input-warning')).toEqual({ over: false, inside: true, outline: 'solid' });
});
