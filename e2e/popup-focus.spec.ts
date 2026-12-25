import { test, expect, type SpreadsheetPage } from './fixtures';

/**
 * Where the focus is when code takes away what had it: a popup that closes
 * because another sheet is shown or a workbook loaded, a control that
 * `readOnly` disables. Never on the page's body, where a keyboard user starts
 * all over, and never taken from a control outside the grid.
 */
type Host = any;

const POPUPS: Record<string, (el: Host) => void> = {
  'filter menu': (el) => void el.openFilterMenu(1),
  'Paste Special': (el) => void el.openPasteSpecial(),
  'conditional formats': (el) => void el.openConditionalFormatManager(),
  'defined names': (el) => void el.openNameManager(),
};
const CHANGES: Record<string, (el: Host) => void> = {
  'another sheet is shown': (el) => void (el.activeSheet = 'Other'),
  'a workbook is loaded': (el) => void el.loadWorkbook(el.getWorkbook()),
  'the workbook is loaded again, keeping the view': (el) => void el.loadWorkbook(el.getWorkbook(), { preserveView: true }),
};

const focused = (s: SpreadsheetPage) =>
  s.page.evaluate(() => {
    let el = document.activeElement as HTMLElement | null;
    while (el?.shadowRoot?.activeElement) el = el.shadowRoot.activeElement as HTMLElement;
    return el?.dataset.row !== undefined ? 'cell' : el?.id || el?.localName || '';
  });

test.describe('Focus when code changes what is shown', () => {
  test.beforeEach(async ({ spreadsheet, page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    await spreadsheet.host.evaluate((el: Host) => {
      el.loadWorkbook({
        format: 'y11n-workbook',
        version: 1,
        sheets: [
          { id: 'm', name: 'Main', rows: 40, cols: 8, cells: Object.fromEntries(Array.from({ length: 12 }, (_, i) => [[`${i}:0`, { rawValue: i ? `r${i}` : 'Id' }], [`${i}:1`, { rawValue: i ? String(i * 3) : 'Qty' }]]).flat()) },
          { id: 'o', name: 'Other', rows: 20, cols: 5, cells: { '0:0': { rawValue: 'x' } } },
        ],
      });
      el.setFilter({ start: { row: 0, col: 0 }, end: { row: 11, col: 1 } });
      const button = Object.assign(document.createElement('button'), { id: 'outside', textContent: 'Outside' });
      document.body.prepend(button);
    });
    await spreadsheet.cell(3, 1).click();
    await page.keyboard.press('Control+c');
  });

  for (const [popup, open] of Object.entries(POPUPS)) {
    for (const [what, change] of Object.entries(CHANGES)) {
      test(`from the ${popup}, when ${what}`, async ({ spreadsheet, page }) => {
        await spreadsheet.host.evaluate(open);
        await expect(spreadsheet.page.getByRole('dialog')).toBeVisible();
        await expect.poll(() => focused(spreadsheet)).not.toBe('cell');
        await spreadsheet.host.evaluate(change);
        // The name manager is about the workbook, not a sheet: it can stay, with the focus in it
        if (await page.getByRole('dialog').isVisible()) {
          expect(popup).toBe('defined names');
          expect(['body', 'cell', '']).not.toContain(await focused(spreadsheet));
          return;
        }
        await expect.poll(() => focused(spreadsheet)).toBe('cell');
        await page.keyboard.press('Control+Home');
        await expect(spreadsheet.cell(0, 0)).toBeFocused();
      });
    }

    test(`the ${popup}: a control outside that has the focus keeps it, and the page does not scroll`, async ({ spreadsheet, page }) => {
      await spreadsheet.host.evaluate(() => {
        const space = document.createElement('div');
        space.style.height = '3000px';
        document.body.append(space);
      });
      await spreadsheet.host.evaluate(open);
      await expect(page.getByRole('dialog')).toBeVisible();
      await page.evaluate(() => window.scrollTo(0, 900));
      const top = await page.evaluate(() => window.scrollY);
      await spreadsheet.host.evaluate((el: Host) => void (el.activeSheet = 'Other'));
      await page.waitForTimeout(150);
      if (popup !== 'defined names') expect(await focused(spreadsheet)).toBe('cell');
      expect(await page.evaluate(() => window.scrollY)).toBe(top);

      await spreadsheet.host.evaluate((el: Host) => void (el.activeSheet = 'Main'));
      await page.keyboard.press('Escape');
      await spreadsheet.host.evaluate(open);
      await expect(page.getByRole('dialog')).toHaveCount(1);
      await page.evaluate(() => document.getElementById('outside')!.focus());
      await spreadsheet.host.evaluate((el: Host) => void el.loadWorkbook(el.getWorkbook()));
      await page.waitForTimeout(150);
      expect(await focused(spreadsheet)).toBe('outside');
    });
  }

  for (const [dialog, open, control] of [
    ['conditional formats', (el: Host) => void el.openConditionalFormatManager(), 'button'],
    ['chart', (el: Host) => void el.openChartDialog(), 'input, select'],
  ] as const) {
    test(`stays in the ${dialog} dialog when the grid becomes read-only`, async ({ spreadsheet, page }) => {
      await spreadsheet.host.evaluate(open);
      const box = page.getByRole('dialog');
      await expect(box).toBeVisible();
      const controls = box.locator(control);
      const count = await controls.count();
      expect(count).toBeGreaterThan(0);
      for (let i = 0; i < count; i++) {
        await spreadsheet.host.evaluate((el: Host) => void (el.readOnly = false));
        await page.waitForTimeout(50);
        if (!(await controls.nth(i).isVisible().catch(() => false)) || !(await controls.nth(i).isEnabled())) continue;
        await controls.nth(i).focus();
        await spreadsheet.host.evaluate((el: Host) => void (el.readOnly = true));
        await page.waitForTimeout(50);
        expect(['body', 'cell', '', 'y11n-spreadsheet']).not.toContain(await focused(spreadsheet));
      }
      await page.keyboard.press('Escape');
      await expect(box).toHaveCount(0);
      await expect.poll(() => focused(spreadsheet)).toBe('cell');
    });
  }
});
