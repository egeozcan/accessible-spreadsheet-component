import type { Page } from '@playwright/test';
import { test, expect } from './fixtures';

/** Copy something in the page, outside of the grid, as another program would write it. */
async function copyElsewhere(page: Page, html: string, text: string): Promise<void> {
  await page.evaluate(
    ([html, text]) => {
      const input = document.createElement('input');
      input.id = 'elsewhere';
      input.addEventListener('copy', (e) => {
        e.clipboardData!.setData('text/html', html);
        e.clipboardData!.setData('text/plain', text);
        e.preventDefault();
      });
      document.body.prepend(input);
    },
    [html, text]
  );
  await page.locator('#elsewhere').press('Control+c');
  await page.locator('#elsewhere').evaluate((input) => input.remove());
}

test.describe('Without permission to read the clipboard', () => {
  test('what was copied elsewhere is pasted, and not an older copy of the grid', async ({ spreadsheet, page }) => {
    await spreadsheet.setData({ '0:0': { rawValue: 'mine', displayValue: 'mine', type: 'text' } });
    await spreadsheet.clickCell(0, 0);
    await spreadsheet.cell(0, 0).press('Control+c');
    await spreadsheet.clickCell(2, 0);
    await spreadsheet.cell(2, 0).press('Control+v');
    await spreadsheet.waitForCellText(2, 0, 'mine');
    await copyElsewhere(page, '<b>other</b>', 'other');
    await spreadsheet.clickCell(3, 0);
    await spreadsheet.cell(3, 0).press('Control+v');
    await spreadsheet.waitForCellText(3, 0, 'other');
  });

  // The parser of Chromium follows each level, and has no end to it but that of the page
  for (const [what, before, unit] of [
    ['a style element', '<style>', '.a{'],
    ['a style element that is not closed', '<table><tr><td>x</table><style>', '.a{'],
    ['a style element in a drawing', '<svg><style>', '.a{'],
    ['the style of a cell', '<table><tr><td style="', '--a:{('],
    ['a style attribute', '<div style="', 'a:({['],
    ['the condition of a link', '<link rel="stylesheet" href="data:," media="', '(not '],
    ['the sizes of a picture', '<img srcset="data:, 1w" sizes="', 'calc('],
  ]) {
    test(`rules nested thousands deep in ${what} do no harm`, async ({ spreadsheet, page }) => {
      const nested = before + unit.repeat(100_000);
      const end = before.endsWith('="') ? '">' : what.endsWith('closed') ? '' : '</style>';
      await copyElsewhere(page, `${nested}${end}<table><tr><td>pasted</table>`, 'plain');
      await spreadsheet.clickCell(3, 0);
      await spreadsheet.cell(3, 0).press('Control+v');
      await expect(spreadsheet.cell(3, 0)).not.toHaveText('');
      expect(await page.evaluate(() => 1 + 1)).toBe(2);
    });
  }

  test('the class rules of a style element are read', async ({ spreadsheet, page }) => {
    await copyElsewhere(page, '<style>.b{font-weight:700}</style><table><tr><td class="b">bold</table>', 'bold');
    await spreadsheet.clickCell(3, 0);
    await spreadsheet.cell(3, 0).press('Control+v');
    await spreadsheet.waitForCellText(3, 0, 'bold');
    expect(await page.evaluate(() => document.querySelector('y11n-spreadsheet')!.getCellFormat('3:0'))).toEqual({ bold: true });
  });
});

test.describe('Clipboard Operations', () => {
  test.use({
    permissions: ['clipboard-read', 'clipboard-write'],
  });

  test('Ctrl+C copies cell value to clipboard', async ({ spreadsheet }) => {
    // Cell A1 has "Item"
    await spreadsheet.clickCell(0, 0);
    await spreadsheet.copyFromCell(0, 0);

    const clipboardText = await spreadsheet.page.evaluate(() =>
      navigator.clipboard.readText()
    );
    expect(clipboardText).toBe('Item');
  });

  test('Ctrl+V pastes clipboard content into cell', async ({ spreadsheet }) => {
    await spreadsheet.page.evaluate(() =>
      navigator.clipboard.writeText('Pasted Value')
    );

    await spreadsheet.clickCell(7, 0);
    await spreadsheet.cell(7, 0).press('Control+v');

    await spreadsheet.waitForCellText(7, 0, 'Pasted Value');
  });

  test('pasting an HTML table with merged cells keeps values in their columns', async ({ spreadsheet }) => {
    // What Excel/Sheets put on the clipboard for a title merged across B:C
    await spreadsheet.page.evaluate(async () => {
      const html =
        '<table><tr><td>Left</td><td colspan="2">Title</td><td>Right</td></tr>' +
        '<tr><td>1</td><td>2</td><td>3</td><td>4</td></tr></table>';
      await navigator.clipboard.write([
        new ClipboardItem({
          'text/html': new Blob([html], { type: 'text/html' }),
          'text/plain': new Blob(['Left\tTitle\t\tRight\n1\t2\t3\t4'], { type: 'text/plain' }),
        }),
      ]);
    });

    await spreadsheet.clickCell(10, 0);
    await spreadsheet.cell(10, 0).press('Control+v');

    await spreadsheet.waitForCellText(10, 3, 'Right');
    expect(await spreadsheet.getCellText(10, 1)).toBe('Title');
    // The cells are merged here too: the one under the title is not there
    await expect(spreadsheet.cell(10, 1)).toHaveAttribute('aria-colspan', '2');
    await expect(spreadsheet.cell(10, 2)).toHaveCount(0);
    expect(await spreadsheet.getCellText(11, 3)).toBe('4');
  });

  test('paste anchors at the top-left of the selection, not the active cell', async ({ spreadsheet }) => {
    await spreadsheet.page.evaluate(() => navigator.clipboard.writeText('X'));

    // Select C8:D9 by extending right and down; the active cell ends at D9.
    await spreadsheet.clickCell(7, 2);
    await spreadsheet.cell(7, 2).press('Shift+ArrowRight');
    await spreadsheet.cell(7, 3).press('Shift+ArrowDown');
    await spreadsheet.cell(8, 3).press('Control+v');

    await spreadsheet.waitForCellText(7, 2, 'X');
    await spreadsheet.waitForCellText(8, 3, '');
  });

  test('typing a letter that is also a Ctrl shortcut starts editing', async ({ spreadsheet }) => {
    await spreadsheet.clickCell(7, 0);
    await spreadsheet.cell(7, 0).press('c');
    await expect(spreadsheet.editor).toBeVisible();
    await expect(spreadsheet.editor).toHaveValue('c');
  });

  test('Ctrl+X cuts cell value (copies and clears)', async ({ spreadsheet }) => {
    // Use an existing demo data cell
    await spreadsheet.waitForCellText(1, 0, 'Widget A');

    await spreadsheet.clickCell(1, 0);
    await spreadsheet.copyFromCell(1, 0, 'Control+x');

    // Cell should be cleared
    await spreadsheet.waitForCellText(1, 0, '');

    // Clipboard should have the value
    const clipboardText = await spreadsheet.page.evaluate(() =>
      navigator.clipboard.readText()
    );
    expect(clipboardText).toBe('Widget A');
  });

  test('Ctrl+X keeps a moved formula pointing to A1 while Ctrl+C shifts it to A2', async ({ spreadsheet }) => {
    await spreadsheet.setData({
      '0:0': { rawValue: '7', displayValue: '7', type: 'number' },
      '1:0': { rawValue: '99', displayValue: '99', type: 'number' },
      '2:0': { rawValue: '123', displayValue: '123', type: 'number' },
      '0:1': { rawValue: '=A1', displayValue: '7', type: 'number' },
    });

    await spreadsheet.clickCell(0, 1);
    await spreadsheet.copyFromCell(0, 1, 'Control+x');
    await spreadsheet.waitForCellText(0, 1, '');
    await spreadsheet.clickCell(1, 1);
    await spreadsheet.cell(1, 1).press('Control+v');
    await spreadsheet.waitForCellText(1, 1, '7');
    expect((await spreadsheet.getData())['1:1'].rawValue).toBe('=A1');

    // A second paste needs the original clipboard snapshot to shift relative references.
    await spreadsheet.clickCell(2, 1);
    await spreadsheet.cell(2, 1).press('Control+v');
    await spreadsheet.waitForCellText(2, 1, '123');
    expect((await spreadsheet.getData())['2:1'].rawValue).toBe('=A3');

    await spreadsheet.clickCell(1, 1);
    await spreadsheet.copyFromCell(1, 1);
    await spreadsheet.clickCell(2, 1);
    await spreadsheet.cell(2, 1).press('Control+v');
    await spreadsheet.waitForCellText(2, 1, '99');
    expect((await spreadsheet.getData())['2:1'].rawValue).toBe('=A2');
  });

  test('replacing a cut formula with its displayed text pastes a literal', async ({ spreadsheet, page }) => {
    await spreadsheet.setData({
      '0:0': { rawValue: '7', displayValue: '7', type: 'number' },
      '0:1': { rawValue: '=A1', displayValue: '7', type: 'number' },
    });
    await spreadsheet.clickCell(0, 1);
    await spreadsheet.copyFromCell(0, 1, 'Control+x');
    await spreadsheet.waitForCellText(0, 1, '');
    await page.evaluate(() => navigator.clipboard.writeText('7'));

    await spreadsheet.clickCell(1, 1);
    await spreadsheet.cell(1, 1).press('Control+v');
    await spreadsheet.waitForCellText(1, 1, '7');
    expect((await spreadsheet.getData())['1:1'].rawValue).toBe('7');
  });

  test('copy and paste a range of cells', async ({ spreadsheet }) => {
    await spreadsheet.setData({
      '0:0': { rawValue: 'A', displayValue: 'A', type: 'text' },
      '0:1': { rawValue: 'B', displayValue: 'B', type: 'text' },
      '1:0': { rawValue: 'C', displayValue: 'C', type: 'text' },
      '1:1': { rawValue: 'D', displayValue: 'D', type: 'text' },
    });

    // Select the 2x2 range
    await spreadsheet.clickCell(0, 0);
    await spreadsheet.cell(0, 0).press('Shift+ArrowRight');
    await spreadsheet.cell(0, 1).press('Shift+ArrowDown');

    // Copy
    await spreadsheet.copyFromCell(1, 1);

    // Verify clipboard has TSV format
    const clipboardText = await spreadsheet.page.evaluate(() =>
      navigator.clipboard.readText()
    );
    expect(clipboardText).toContain('A\tB');
    expect(clipboardText).toContain('C\tD');

    // Paste to a new location
    await spreadsheet.clickCell(0, 4);
    await spreadsheet.cell(0, 4).press('Control+v');

    // Verify pasted data
    await spreadsheet.waitForCellText(0, 4, 'A');
    await spreadsheet.waitForCellText(0, 5, 'B');
    await spreadsheet.waitForCellText(1, 4, 'C');
    await spreadsheet.waitForCellText(1, 5, 'D');
  });

  test('pasting TSV data from external source works', async ({ spreadsheet }) => {
    await spreadsheet.page.evaluate(() =>
      navigator.clipboard.writeText('X1\tX2\tX3\nY1\tY2\tY3')
    );

    await spreadsheet.clickCell(8, 0);
    await spreadsheet.cell(8, 0).press('Control+v');

    await spreadsheet.waitForCellText(8, 0, 'X1');
    await spreadsheet.waitForCellText(8, 1, 'X2');
    await spreadsheet.waitForCellText(8, 2, 'X3');
    await spreadsheet.waitForCellText(9, 0, 'Y1');
    await spreadsheet.waitForCellText(9, 1, 'Y2');
    await spreadsheet.waitForCellText(9, 2, 'Y3');
  });

  test('cut a range of cells clears the source', async ({ spreadsheet }) => {
    await spreadsheet.setData({
      '3:4': { rawValue: 'X', displayValue: 'X', type: 'text' },
      '3:5': { rawValue: 'Y', displayValue: 'Y', type: 'text' },
    });

    // Select range
    await spreadsheet.clickCell(3, 4);
    await spreadsheet.cell(3, 4).press('Shift+ArrowRight');

    // Cut
    await spreadsheet.copyFromCell(3, 5, 'Control+x');

    // Source cells should be cleared
    await spreadsheet.waitForCellText(3, 4, '');
    await spreadsheet.waitForCellText(3, 5, '');
  });

  test('pasting over identical values still applies formatting', async ({ spreadsheet }) => {
    // Set A1 = "Hello" with bold, and B1 = "Hello" with no formatting
    await spreadsheet.setData({
      '0:0': { rawValue: 'Hello', displayValue: 'Hello', type: 'text' },
      '0:1': { rawValue: 'Hello', displayValue: 'Hello', type: 'text' },
    });
    await spreadsheet.setCellFormat('0:0', { bold: true });

    // Copy A1 (which has bold formatting)
    await spreadsheet.clickCell(0, 0);
    await spreadsheet.copyFromCell(0, 0);

    // Paste onto B1 (same value "Hello" but no bold)
    await spreadsheet.clickCell(0, 1);
    await spreadsheet.cell(0, 1).press('Control+v');

    // B1 should now have bold formatting from the paste
    await expect
      .poll(async () => (await spreadsheet.getCellFormat('0:1'))?.bold)
      .toBe(true);
  });

  test('external clipboard overwrites stale internal copy data', async ({ spreadsheet }) => {
    // Set A1 = "original"
    await spreadsheet.setData({
      '0:0': { rawValue: 'original', displayValue: 'original', type: 'text' },
    });

    // Internal copy of A1
    await spreadsheet.clickCell(0, 0);
    await spreadsheet.copyFromCell(0, 0);

    // Simulate an external app overwriting the clipboard
    await spreadsheet.page.evaluate(() =>
      navigator.clipboard.writeText('external data')
    );

    // Paste into B1 — should get "external data", NOT "original"
    await spreadsheet.clickCell(0, 1);
    await spreadsheet.cell(0, 1).press('Control+v');

    await spreadsheet.waitForCellText(0, 1, 'external data');
  });
});
