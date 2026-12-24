import AxeBuilder from '@axe-core/playwright';
import { test, expect, type SpreadsheetPage } from './fixtures';

/** Goal seek, data tables and scenarios with the keyboard alone, from the Data menu to the result. */

type Host = any;
const onHost = <T>(s: SpreadsheetPage, run: (el: Host) => T) => s.host.evaluate(run as (el: Element) => T);
const live = (s: SpreadsheetPage) => s.shadow('[role="log"]');
const violations = async (s: SpreadsheetPage) => {
  const { violations } = await new AxeBuilder({ page: s.page }).include('y11n-spreadsheet').analyze();
  return violations.map((v) => `${v.id}: ${v.nodes.map((n) => n.target.join(' ')).join(', ')}`);
};
const formulaOf = (s: SpreadsheetPage, key: string) => s.host.evaluate((el: Host, k) => el.getData().get(k)?.rawValue ?? '', key);

/** A price, a number of them, and what they come to, on B1:B3. The active cell is B3, with the focus. */
async function start(spreadsheet: SpreadsheetPage) {
  await onHost(spreadsheet, (el) => {
    const cells = { '0:0': 'Price', '0:1': '20', '1:0': 'Sold', '1:1': '30', '2:0': 'Income', '2:1': '=B1*B2-100' };
    el.setData(new Map(Object.entries(cells).map(([key, rawValue]) => [key, { rawValue, displayValue: rawValue, type: 'text' }])));
  });
  await spreadsheet.clickCell(2, 1);
}
/** Open a dialog from the Data menu */
async function choose(spreadsheet: SpreadsheetPage, letter: string) {
  await spreadsheet.page.keyboard.press('Alt+Shift+D');
  await expect(spreadsheet.page.getByRole('menu', { name: 'Data' })).toBeVisible();
  await spreadsheet.page.keyboard.press(letter);
  await spreadsheet.page.keyboard.press('Enter');
  const dialog = spreadsheet.page.getByRole('dialog');
  await expect(dialog).toBeVisible();
  return dialog;
}

test('goal seek: from the Data menu to a kept result', async ({ spreadsheet, page }) => {
  await start(spreadsheet);
  const dialog = await choose(spreadsheet, 'g');
  await expect(dialog.getByLabel('Set cell')).toBeFocused();
  await expect(dialog.getByLabel('Set cell')).toHaveValue('B3');
  await page.keyboard.press('Tab');
  await page.keyboard.type('2000');
  await page.keyboard.press('Tab');
  await page.keyboard.type('A1');
  await page.keyboard.press('Enter');
  await expect(dialog.getByLabel('By changing cell')).toBeFocused();
  await expect(dialog.getByLabel('By changing cell')).toHaveAccessibleDescription(/A1 does not hold a number/);
  expect(await violations(spreadsheet)).toEqual([]);
  await page.keyboard.press('Control+a');
  await page.keyboard.type('B1');
  await page.keyboard.press('Enter');
  await expect(dialog.getByText('Found: B1 = 70 gives B3 = 2000')).toBeVisible();
  // Nothing is written before it is kept
  await expect(spreadsheet.cell(0, 1)).toHaveText('20');
  expect(await violations(spreadsheet)).toEqual([]);
  await page.keyboard.press('Tab');
  await page.keyboard.press('Tab');
  await expect(dialog.getByRole('button', { name: 'Keep it' })).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(dialog).toHaveCount(0);
  await spreadsheet.waitForCellText(2, 1, '2000');
  await expect(spreadsheet.cell(0, 1)).toBeFocused();
  await expect(live(spreadsheet)).toContainText('B1 is now 70');
  await page.keyboard.press('Control+z');
  await spreadsheet.waitForCellText(2, 1, '500');
});

test('goal seek keeps the page alive on a slow workbook and can be stopped', async ({ spreadsheet, page }) => {
  await start(spreadsheet);
  await onHost(spreadsheet, (el) => {
    el.registerFunction('SLOW', (_ctx: unknown, value: unknown) => {
      for (const end = performance.now() + 30; performance.now() < end; );
      return Math.sin(Number(value)) + 2;
    });
    el.setData(new Map([['0:1', { rawValue: '1', displayValue: '', type: 'text' }], ['2:1', { rawValue: '=SLOW(B1)', displayValue: '', type: 'text' }]]));
  });
  await spreadsheet.clickCell(2, 1);
  const dialog = await choose(spreadsheet, 'g');
  await page.keyboard.press('Tab');
  await page.keyboard.type('0');
  await page.keyboard.press('Tab');
  await page.keyboard.type('B1');
  await page.keyboard.press('Enter');
  await expect(dialog.getByRole('progressbar', { name: 'Searching' })).toBeVisible();
  await page.keyboard.press('Tab');
  await page.keyboard.press('Tab');
  await expect(dialog.getByRole('button', { name: 'Stop' })).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(dialog.getByText('Search stopped')).toBeVisible();
  await expect(dialog.getByRole('button', { name: 'Find' })).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(spreadsheet.cell(2, 1)).toBeFocused();
});

test('a data table is made from the selection and says what its results are for', async ({ spreadsheet, page }) => {
  await start(spreadsheet);
  await spreadsheet.clickCell(4, 0);
  for (const [text, key] of [['=B3', 'Tab'], ['10', 'Tab'], ['20', 'Enter']]) {
    await page.keyboard.type(text);
    await page.keyboard.press(key);
  }
  await spreadsheet.clickCell(5, 0);
  for (const text of ['40', '50']) {
    await page.keyboard.type(text);
    await page.keyboard.press('Enter');
  }
  await spreadsheet.clickCell(4, 0);
  for (const key of ['ArrowRight', 'ArrowRight', 'ArrowDown', 'ArrowDown']) await page.keyboard.press(`Shift+${key}`);
  const dialog = await choose(spreadsheet, 'd');
  await expect(dialog.getByLabel('Cells', { exact: true })).toHaveValue('A5:C7');
  await page.keyboard.press('Enter');
  await expect(dialog.getByLabel('Cell for the values in the first row')).toBeFocused();
  expect(await violations(spreadsheet)).toEqual([]);
  await page.keyboard.type('B1');
  await page.keyboard.press('Tab');
  await page.keyboard.type('B2');
  await page.keyboard.press('Enter');
  await expect(dialog).toHaveCount(0);
  expect(await formulaOf(spreadsheet, '5:1')).toBe('=TABLE(B1,B2)');
  await spreadsheet.waitForCellText(6, 2, '900');
  await expect(spreadsheet.cell(5, 1)).toBeFocused();
  await expect(spreadsheet.liveRegion).toContainText('B1 = 10, B2 = 40, B6: 300');
  await page.keyboard.press('ArrowRight');
  await expect(spreadsheet.liveRegion).toContainText('B1 = 20, C6: 700');
  await page.keyboard.press('ArrowDown');
  await expect(spreadsheet.liveRegion).toContainText('B2 = 50, C7: 900');
  await page.keyboard.press('ArrowDown');
  await expect(spreadsheet.liveRegion).toContainText('Left data table, C8');
  await page.keyboard.press('ArrowUp');
  await expect(spreadsheet.liveRegion).toContainText('Data table, B1 = 20, B2 = 50, C7: 900');
  // Below the commands every cell has: its first letter goes from Cut over Copy to it
  await page.keyboard.press('Shift+F10');
  await expect(page.getByRole('menu').getByRole('menuitem').first()).toBeFocused();
  await page.keyboard.type('cc');
  await expect(page.getByRole('menu').getByRole('menuitem', { name: 'Change data table…' })).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(page.getByRole('dialog', { name: 'Change data table' }).getByLabel('Cells', { exact: true })).toHaveValue('A5:C7');
  await page.keyboard.press('Escape');
  await expect(spreadsheet.cell(6, 2)).toBeFocused();
});

test('scenarios are added, shown and compared', async ({ spreadsheet, page }) => {
  // Several scans with axe
  test.slow();
  await start(spreadsheet);
  await spreadsheet.clickCell(0, 1);
  await page.keyboard.press('Shift+ArrowDown');
  const dialog = await choose(spreadsheet, 's');
  await expect(dialog.getByRole('button', { name: 'Add…' })).toBeFocused();
  for (const [name, price, sold] of [['Cheap', '10', '90'], ['Dear', '50', '15']]) {
    await dialog.getByRole('button', { name: 'Add…' }).focus();
    await page.keyboard.press('Enter');
    await expect(dialog.getByLabel('Name')).toBeFocused();
    await page.keyboard.type(name);
    await page.keyboard.press('Tab');
    await expect(dialog.getByLabel('Changing cells')).toHaveValue('B1:B2');
    await page.keyboard.press('Tab');
    await expect(dialog.getByLabel('B1', { exact: true })).toBeFocused();
    await page.keyboard.press('Control+a');
    await page.keyboard.type(price);
    await page.keyboard.press('Tab');
    await page.keyboard.press('Control+a');
    await page.keyboard.type(sold);
    expect(await violations(spreadsheet)).toEqual([]);
    await page.keyboard.press('Enter');
    await expect(dialog.getByText(`Scenario ${name} added`)).toBeVisible();
    await expect(dialog.getByRole('button', { name: 'Add…' })).toBeFocused();
  }
  expect(await violations(spreadsheet)).toEqual([]);
  // To the list: it is the first stop
  const list = dialog.getByLabel('Scenarios', { exact: true });
  await list.focus();
  await page.keyboard.press('Home');
  await expect(list).toHaveAccessibleDescription('Sets B1 = 10, B2 = 90');
  await page.keyboard.press('Enter');
  await expect(dialog.getByText('Scenario Cheap shown, 2 cells changed')).toBeVisible();
  await spreadsheet.waitForCellText(2, 1, '800');

  await dialog.getByRole('button', { name: 'Summary…' }).focus();
  await page.keyboard.press('Enter');
  await expect(dialog.getByLabel('Result cells')).toBeFocused();
  await page.keyboard.type('B3');
  await page.keyboard.press('Enter');
  await expect(dialog).toHaveCount(0);
  expect(await onHost(spreadsheet, (el) => el.activeSheet)).toBe('Scenario summary');
  await expect(live(spreadsheet)).toContainText('Summary of 2 scenarios');
  const texts = await Promise.all([0, 1, 2, 3].map((col) => spreadsheet.getCellText(6, col)));
  expect(texts).toEqual(['B3', '800', '800', '650']);
  await expect(spreadsheet.cell(0, 0)).toBeFocused();
  expect(await violations(spreadsheet)).toEqual([]);
});

test('the dialogs keep Tab inside, fit a narrow window and work in forced colours', async ({ spreadsheet, page }) => {
  // Several scans with axe
  test.slow();
  await page.setViewportSize({ width: 320, height: 640 });
  await page.emulateMedia({ forcedColors: 'active' });
  await start(spreadsheet);
  await onHost(spreadsheet, (el) => el.addScenario({ name: 'Cheap', comment: 'Many small sales', cells: [{ cell: { row: 0, col: 1 }, value: '10' }] }));
  for (const [open, tag] of [
    ['openGoalSeek', 'y11n-goal-seek-dialog'],
    ['openDataTableDialog', 'y11n-data-table-dialog'],
    ['openScenarioManager', 'y11n-scenario-dialog'],
  ]) {
    await spreadsheet.host.evaluate((el: Host, method) => void el[method](), open);
    await expect(page.getByRole('dialog')).toBeVisible();
    for (let i = 0; i < 24; i++) await page.keyboard.press(i < 16 ? 'Tab' : 'Shift+Tab');
    const { over, inside, outline } = await spreadsheet.host.evaluate((el: Host, name) => {
      const dialog = el.shadowRoot.querySelector(name);
      const box = dialog.shadowRoot.querySelector('.dialog');
      const focused = dialog.shadowRoot.activeElement;
      return { over: box.scrollWidth - box.clientWidth, inside: el.shadowRoot.activeElement === dialog, outline: focused && getComputedStyle(focused).outlineStyle };
    }, tag);
    expect({ over: over <= 0, inside, outline }, tag).toEqual({ over: true, inside: true, outline: 'solid' });
    expect(await violations(spreadsheet)).toEqual([]);
    await page.keyboard.press('Escape');
    await expect(spreadsheet.cell(2, 1)).toBeFocused();
  }
});

test('the toolbar button gets the focus back', async ({ spreadsheet, page }) => {
  await start(spreadsheet);
  await onHost(spreadsheet, (el) => {
    const toolbar = Object.assign(document.createElement('y11n-toolbar'), { items: 'whatIf', target: el });
    el.before(toolbar);
  });
  const button = page.getByRole('button', { name: 'What-if analysis' });
  await button.focus();
  await page.keyboard.press('Enter');
  await expect(page.getByRole('menu', { name: 'What-if analysis' })).toBeVisible();
  await page.keyboard.press('Enter');
  await expect(page.getByRole('dialog', { name: 'Goal seek' })).toBeVisible();
  await page.keyboard.press('Escape');
  await expect(button).toBeFocused();
});
