import AxeBuilder from '@axe-core/playwright';
import { test, expect, type SpreadsheetPage } from './fixtures';

/** Number formats, borders and fonts in cells, and the Format cells dialog. */

type Host = any;
const onHost = <T>(s: SpreadsheetPage, run: (el: Host) => T) => s.host.evaluate(run as (el: Element) => T);
const violations = async (s: SpreadsheetPage) => {
  const { violations } = await new AxeBuilder({ page: s.page }).include('y11n-spreadsheet').analyze();
  return violations.map((v) => `${v.id}: ${v.nodes.map((n) => n.target.join(' ')).join(', ')}`);
};

async function fill(s: SpreadsheetPage) {
  await onHost(s, (el) =>
    el.setData(
      new Map(
        Object.entries({ '0:0': '1234.5', '0:1': '-7', '1:0': '45000', '1:1': 'Ann' }).map(([key, rawValue]) => [key, { rawValue, displayValue: rawValue, type: isNaN(Number(rawValue)) ? 'text' : 'number' }])
      )
    )
  );
  await s.clickCell(0, 0);
}

test.describe('Format cells dialog', () => {
  test('formats cells with the keyboard alone and gives the focus back', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await page.keyboard.press('Shift+ArrowRight');
    await page.keyboard.press('Control+1');
    const dialog = page.getByRole('dialog', { name: 'Format cells' });
    await expect(dialog).toBeVisible();
    const tab = (name: string) => dialog.getByRole('tab', { name });
    await expect(tab('Number')).toBeFocused();
    await expect(tab('Number')).toHaveAttribute('aria-selected', 'true');
    // Number: a code of its own
    await page.keyboard.press('Tab');
    await expect(dialog.getByLabel('Category')).toBeFocused();
    await dialog.getByLabel('Category').selectOption('custom');
    await dialog.getByLabel('Format code').focus();
    await page.keyboard.press('Control+a');
    await page.keyboard.type('#,##0.0;[Red](#,##0.0)');
    // The active cell in it
    await expect(dialog.locator('.sample')).toHaveText('(7.0) (red)');
    // Font, by its tab
    await page.keyboard.press('Shift+Tab');
    while (!(await tab('Number').evaluate((el) => el === (el.getRootNode() as ShadowRoot).activeElement))) await page.keyboard.press('Shift+Tab');
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('ArrowDown');
    await expect(tab('Font')).toBeFocused();
    await expect(tab('Font')).toHaveAttribute('aria-selected', 'true');
    await dialog.getByLabel('Bold').focus();
    await page.keyboard.press('Space');
    await dialog.getByRole('button', { name: 'Apply' }).focus();
    await page.keyboard.press('Enter');
    await expect(dialog).toHaveCount(0);
    await expect(spreadsheet.cell(0, 1)).toBeFocused();
    await expect(spreadsheet.cell(0, 1).locator('.cell-text')).toContainText('(7.0)');
    await expect(spreadsheet.cell(0, 1)).toContainText('minus');
    expect(await onHost(spreadsheet, (el) => el.getCellFormat('0:0'))).toEqual({ bold: true, numberFormat: { type: 'custom', code: '#,##0.0;[Red](#,##0.0)' } });
    await page.keyboard.press('Control+z');
    expect(await onHost(spreadsheet, (el) => el.getCellFormat('0:0'))).toBeUndefined();
  });

  test('sets fonts and borders with nothing but keys', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await page.keyboard.press('Shift+ArrowRight');
    await page.keyboard.press('Shift+ArrowDown');
    await page.keyboard.press('Control+1');
    const dialog = page.getByRole('dialog', { name: 'Format cells' });
    await expect(dialog.getByRole('tab', { name: 'Number' })).toBeFocused();
    const focusedId = () => onHost(spreadsheet, (el) => el.shadowRoot.activeElement?.shadowRoot?.activeElement?.id);
    const tabTo = async (id: string) => {
      for (let i = 0; i < 40 && (await focusedId()) !== id; i++) await page.keyboard.press('Tab');
      expect(await focusedId()).toBe(id);
    };
    for (let i = 0; i < 2; i++) await page.keyboard.press('ArrowDown');
    await expect(dialog.getByRole('tab', { name: 'Font' })).toBeFocused();
    await tabTo('format-size');
    await page.keyboard.type('18');
    await tabTo('format-bold');
    await page.keyboard.press('Space');
    await tabTo('format-tab-font');
    await page.keyboard.press('ArrowDown');
    await tabTo('format-line-style');
    await page.keyboard.type('Do');
    await tabTo('format-preset-outline');
    await page.keyboard.press('Enter');
    await expect(dialog).toBeVisible();
    await tabTo('format-edge-left');
    await page.keyboard.press('Space');
    await tabTo('format-apply');
    await page.keyboard.press('Enter');
    await expect(dialog).toHaveCount(0);
    await expect(spreadsheet.cell(1, 1)).toBeFocused();
    const formats = () => onHost(spreadsheet, (el) => ['0:0', '1:1'].map((key) => el.getCellFormat(key)));
    const font = { bold: true, fontSize: 18 };
    const line = { style: 'double' };
    expect(await formats()).toEqual([{ ...font, borders: { top: line } }, { ...font, borders: { bottom: line, right: line } }]);
    expect(await onHost(spreadsheet, (el) => JSON.stringify(el.getSelection().range))).toBe('{"start":{"row":0,"col":0},"end":{"row":1,"col":1}}');
    await page.keyboard.press('Control+z');
    expect(await formats()).toEqual([undefined, undefined]);
    await expect(spreadsheet.cell(1, 1)).toBeFocused();
    await page.keyboard.press('Control+y');
    expect((await formats())[1]).toEqual({ ...font, borders: { bottom: line, right: line } });
    expect(await onHost(spreadsheet, (el) => el.canUndo)).toBe(true);
  });

  test('keeps the focus inside, closes with Escape, and has no accessibility violations on any tab', async ({ spreadsheet, page }) => {
    // axe goes over the page once for each of the six tabs
    test.slow();
    await fill(spreadsheet);
    await page.keyboard.press('Control+1');
    const dialog = page.getByRole('dialog');
    await expect(dialog).toBeVisible();
    for (const name of ['Number', 'Alignment', 'Font', 'Border', 'Fill', 'Protection']) {
      await dialog.getByRole('tab', { name }).click();
      await expect(dialog.getByRole('tabpanel', { name })).toBeVisible();
      expect(await violations(spreadsheet), name).toEqual([]);
    }
    for (let i = 0; i < 20; i++) await page.keyboard.press(i < 12 ? 'Tab' : 'Shift+Tab');
    expect(await onHost(spreadsheet, (el) => el.shadowRoot.activeElement.localName)).toBe('y11n-format-dialog');
    await page.keyboard.press('Escape');
    await expect(dialog).toHaveCount(0);
    await expect(spreadsheet.cell(0, 0)).toBeFocused();
  });

  test('fits a window 320 px wide (400% zoom) on every tab', async ({ spreadsheet, page }) => {
    await page.setViewportSize({ width: 320, height: 256 });
    await onHost(spreadsheet, (el) => void el.openFormatDialog());
    const dialog = page.getByRole('dialog');
    await expect(dialog).toBeVisible();
    for (const name of ['Number', 'Alignment', 'Font', 'Border', 'Fill', 'Protection']) {
      await dialog.getByRole('tab', { name }).click();
      const over = await onHost(spreadsheet, (el) => {
        const box = el.shadowRoot.querySelector('y11n-format-dialog').shadowRoot.querySelector('.dialog');
        return box.scrollWidth - box.clientWidth;
      });
      expect(over, name).toBeLessThanOrEqual(0);
      const apply = dialog.getByRole('button', { name: 'Apply' });
      await apply.scrollIntoViewIfNeeded();
      await expect(apply).toBeInViewport();
    }
  });

  test('is measured without an error when it is narrow', async ({ spreadsheet, page }) => {
    await onHost(spreadsheet, () => {
      (window as Host).wrong = [];
      window.addEventListener('error', (e) => (window as Host).wrong.push(e.message));
    });
    for (const width of [320, 400]) {
      await page.setViewportSize({ width, height: 500 });
      await fill(spreadsheet);
      await onHost(spreadsheet, (el) => void el.openFormatDialog());
      const dialog = page.getByRole('dialog', { name: 'Format cells' });
      await expect(dialog.getByRole('tablist')).toHaveAttribute('aria-orientation', 'horizontal');
      await page.waitForTimeout(100);
      await page.keyboard.press('Escape');
      await expect(dialog).toHaveCount(0);
    }
    expect(await page.evaluate(() => (window as Host).wrong)).toEqual([]);
  });

  for (const [name, tag, open] of [
    ['this dialog', 'y11n-format-dialog', (el: Host) => void el.openFormatDialog()],
    ['the one of the validation', 'y11n-validation-dialog', (el: Host) => void el.openValidationDialog()],
  ] as const) {
    test(`marks only the selected tab in forced colors: ${name}`, async ({ spreadsheet, page }) => {
      await page.emulateMedia({ forcedColors: 'active' });
      for (const width of [1000, 320]) {
        await page.setViewportSize({ width, height: 600 });
        await fill(spreadsheet);
        await onHost(spreadsheet, open);
        const tabs = page.getByRole('tab');
        await expect(tabs.first()).toBeVisible();
        await page.waitForTimeout(100);
        const looks = await tabs.evaluateAll((all) =>
          all.map((tab) => {
            const { borderRightWidth, borderRightColor, borderBottomWidth, borderBottomColor, backgroundColor } = getComputedStyle(tab);
            const color = borderRightWidth === '3px' ? borderRightColor : borderBottomWidth === '3px' ? borderBottomColor : '';
            return { selected: tab.getAttribute('aria-selected') === 'true', color, background: backgroundColor };
          })
        );
        for (const { selected, color, background } of looks) {
          expect(color).not.toBe('');
          expect(color === background).toBe(!selected);
        }
        await page.keyboard.press('Escape');
        await expect(spreadsheet.shadow(tag)).toHaveCount(0);
      }
    });
  }

  test('shows its state in forced colors', async ({ spreadsheet, page }) => {
    await page.emulateMedia({ forcedColors: 'active' });
    await fill(spreadsheet);
    await onHost(spreadsheet, (el) => void el.openFormatDialog('border'));
    const dialog = page.getByRole('dialog');
    const top = dialog.getByRole('button', { name: 'Top border' });
    const looks = () => top.evaluate((el) => ((s) => `${s.borderTopWidth} ${s.backgroundColor} ${s.color}`)(getComputedStyle(el)));
    const before = await looks();
    await top.click();
    await expect(top).toHaveAttribute('aria-pressed', 'true');
    expect(await looks()).not.toBe(before);
    expect(await violations(spreadsheet)).toEqual([]);
  });
});

test.describe('Formats in cells', () => {
  test('says a number that is too wide, and fits it when its column grows', async ({ spreadsheet }) => {
    await fill(spreadsheet);
    await onHost(spreadsheet, (el) => {
      el.setCellFormat('0:0', { numberFormat: { type: 'custom', code: '#,##0.000000000 "kilograms"' } });
      el.setColumnWidth(0, 60);
    });
    const cell = spreadsheet.cell(0, 0);
    await expect(cell.locator('.cell-text')).toContainText('###');
    await expect(cell.locator('.cell-text')).toHaveAttribute('title', /1,234\.500000000 kilograms/);
    await expect(cell).toContainText('1,234.500000000 kilograms');
    await onHost(spreadsheet, (el) => el.autoFitColumns([0]));
    await expect(cell.locator('.cell-text')).not.toContainText('#');
    expect(await onHost(spreadsheet, (el) => el.getData().get('0:0').displayValue)).toBe('1,234.500000000 kilograms');
  });

  test('measures a grid as it is added, without an update within an update', async ({ spreadsheet, page }) => {
    const warnings: string[] = [];
    page.on('console', (message) => message.text().includes('after an update completed') && warnings.push(message.text()));
    // In a real page: what the numbers need is known only once they are drawn
    await onHost(spreadsheet, (el) => {
      const grid = document.createElement('y11n-spreadsheet') as Host;
      grid.id = 'second';
      grid.setData(new Map([['0:0', { rawValue: '1234567890123', displayValue: '', type: 'number', format: { bold: true, numberFormat: { type: 'currency', currency: 'USD', decimals: 2 } } }]]));
      el.after(grid);
    });
    await expect(page.locator('#second').locator('[data-row="0"][data-col="0"] .cell-text')).toContainText('##');
    expect(warnings).toEqual([]);
  });

  test('measures again when the font or the background of the page changes', async ({ spreadsheet }) => {
    await fill(spreadsheet);
    await onHost(spreadsheet, (el) => {
      el.setCellFormat('0:0', { numberFormat: { type: 'number', decimals: 3 } });
      el.setCellFormat('0:1', { numberFormat: { type: 'custom', code: '0;[Blue]-0' } });
    });
    const text = spreadsheet.cell(0, 0).locator('.cell-text');
    await expect(text).toHaveText('1,234.500');
    await onHost(spreadsheet, (el) => el.style.setProperty('--ls-font-size', '40px'));
    await expect(text).toContainText('##');
    await onHost(spreadsheet, (el) => el.style.removeProperty('--ls-font-size'));
    await expect(text).toHaveText('1,234.500');

    const color = () => spreadsheet.cell(0, 1).evaluate((el) => getComputedStyle(el).color);
    const light = await color();
    await onHost(spreadsheet, (el) => el.style.setProperty('--ls-cell-bg', '#101020'));
    await expect.poll(color).not.toBe(light);
  });

  test('draws borders without moving anything, under the selection too and in forced colors', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    const text = spreadsheet.cell(1, 1).locator('.cell-text');
    const before = (await text.boundingBox())!;
    await onHost(spreadsheet, (el) => {
      el.goTo('A1:C3');
      el.setSelectionBorders('all', { style: 'thick', color: '#c00000' });
    });
    const line = () => spreadsheet.cell(1, 1).evaluate((el) => ((s) => [s.borderBottomWidth, s.borderBottomStyle])(getComputedStyle(el)));
    await expect.poll(line).toEqual(['3px', 'solid']);
    const after = (await text.boundingBox())!;
    expect(Math.abs(after.x - before.x)).toBeLessThan(0.6);
    expect(Math.abs(after.y - before.y)).toBeLessThan(0.6);
    await page.emulateMedia({ forcedColors: 'active' });
    expect(await line()).toEqual(['3px', 'solid']);
    expect(await violations(spreadsheet)).toEqual([]);
  });

  test('copies borders, fonts and number formats for other programs, and pastes those of Excel', async ({ spreadsheet, page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    await fill(spreadsheet);
    await onHost(spreadsheet, (el) =>
      el.setCellFormat('0:0', { fontFamily: 'Georgia', indent: 1, borders: { top: { style: 'double', color: '#ff0000' } }, numberFormat: { type: 'custom', code: '0.0" kg"' } })
    );
    await page.keyboard.press('Control+c');
    await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe('1234.5 kg');
    await spreadsheet.clickCell(4, 2);
    await page.keyboard.press('Control+v');
    await spreadsheet.waitForCellText(4, 2, '1234.5 kg');
    expect(await onHost(spreadsheet, (el) => el.getCellFormat('4:2'))).toEqual(await onHost(spreadsheet, (el) => el.getCellFormat('0:0')));
    const html = await page.evaluate(async () => (await (await (navigator.clipboard as any).read({ unsanitized: ['text/html'] }))[0].getType('text/html')).text());
    expect(html).toContain('mso-number-format');
    expect(html).toContain('font-family: Georgia');
    expect(html).toMatch(/border-top: 3px double (#ff0000|rgb\(255, 0, 0\))/);
    // What Excel writes, with its formats as classes
    await page.evaluate(async () => {
      const excel =
        '<html><head><style>td {font-size:11pt} .xl65 {mso-number-format:"0\\.00\\0022 h\\0022"; font-family:Georgia, serif; border-top:1.5pt solid windowtext;}</style></head>' +
        '<body><table><tr><td class=xl65>5</td><td>6</td></tr></table></body></html>';
      await navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([excel], { type: 'text/html' }), 'text/plain': new Blob(['5\t6'], { type: 'text/plain' }) })]);
    });
    await spreadsheet.clickCell(6, 0);
    await page.keyboard.press('Control+v');
    await spreadsheet.waitForCellText(6, 1, '6');
    expect(await onHost(spreadsheet, (el) => el.getCellFormat('6:0'))).toEqual({
      fontFamily: 'Georgia', borders: { top: { style: 'thick' } }, numberFormat: { type: 'custom', code: '0.00" h"' },
    });
    expect(await onHost(spreadsheet, (el) => el.getCellFormat('6:1'))).toBeUndefined();
  });
});

test.describe('Toolbar', () => {
  test('draws borders from its menu, chooses a font and opens the dialog', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await page.evaluate(() => {
      const toolbar = document.createElement('y11n-toolbar');
      toolbar.setAttribute('for', 'sheet');
      const container = document.querySelector('.demo-container')!;
      container.parentElement!.insertBefore(toolbar, container);
    });
    const bar = page.locator('y11n-toolbar');
    await bar.getByRole('button', { name: 'Borders', exact: true }).focus();
    await page.keyboard.press('ArrowDown');
    await expect(bar.getByRole('menuitem', { name: 'Bottom border' })).toBeFocused();
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('Enter');
    await expect(bar.getByRole('button', { name: 'Apply borders: Top border' })).toBeVisible();
    expect(await onHost(spreadsheet, (el) => el.getCellFormat('0:0'))).toEqual({ borders: { top: { style: 'thin' } } });
    await bar.getByRole('combobox', { name: 'Font', exact: true }).selectOption('Georgia');
    expect(await onHost(spreadsheet, (el) => el.getCellFormat('0:0').fontFamily)).toBe('Georgia');
    const { violations } = await new AxeBuilder({ page }).include('y11n-toolbar').analyze();
    expect(violations.map((v) => v.id)).toEqual([]);

    await bar.getByLabel('Number format').focus();
    await page.keyboard.press('Enter');
    await bar.getByLabel('Number format').selectOption('more');
    await expect(page.getByRole('dialog', { name: 'Format cells' })).toBeVisible();
    await page.keyboard.press('Escape');
    // Back to where it was opened from
    await expect(bar.getByLabel('Number format')).toBeFocused();
    await expect(bar.getByLabel('Number format')).toHaveValue('general');
  });
});
