import AxeBuilder from '@axe-core/playwright';
import type { Page } from '@playwright/test';
import { test, expect, type SpreadsheetPage } from './fixtures';

/** A Turkish grid with A1:A4 filled, so the fill handle has a table to follow. */
async function turkishGrid(spreadsheet: SpreadsheetPage) {
  await spreadsheet.page.evaluate(() => {
    const sheet = document.querySelector('y11n-spreadsheet') as any;
    sheet.locale = 'tr-TR';
    sheet.setData(new Map());
  });
  await expect(spreadsheet.shadow('.ls-wrapper')).toHaveAttribute('lang', 'tr-TR');
}

const raw = (page: Page, key: string) =>
  page.evaluate((k) => (document.querySelector('y11n-spreadsheet') as any).getData().get(k)?.rawValue ?? '', key);

async function typeAt(spreadsheet: SpreadsheetPage, row: number, col: number, text: string) {
  await spreadsheet.clickCell(row, col);
  await spreadsheet.page.keyboard.press('F2');
  await spreadsheet.typeInEditor(text);
  await spreadsheet.commitWithEnter();
}

test.describe('Turkish locale', () => {
  test('reads typed numbers, percentages, dates, currency and formulas the Turkish way', async ({ spreadsheet, page }) => {
    await turkishGrid(spreadsheet);
    const cases: Array<[string, string, string]> = [
      ['1.234,56', '1234.56', '1.234,56'],
      ['%15', '0.15', '%15'],
      ['30.11.2026', '46356', '30.11.2026'],
      ['1.200 TL', '1200', '1.200 TL'],
    ];
    for (const [i, [typed, stored, shown]] of cases.entries()) {
      await typeAt(spreadsheet, i, 0, typed);
      await spreadsheet.waitForCellText(i, 0, shown);
      expect(await raw(page, `${i}:0`)).toBe(stored);
    }
    await typeAt(spreadsheet, 0, 1, '2');
    await typeAt(spreadsheet, 4, 1, '=SUM(A1;B1*1,5)');
    expect(await raw(page, '4:1')).toBe('=SUM(A1,B1*1.5)');
    await spreadsheet.waitForCellText(4, 1, '1237,56');
  });

  test('picks a reference after ; with the arrow keys', async ({ spreadsheet, page }) => {
    await turkishGrid(spreadsheet);
    await spreadsheet.clickCell(0, 2);
    await page.keyboard.type('=SUM(A1;');
    await page.keyboard.press('ArrowDown');
    await expect(spreadsheet.editor).toHaveValue('=SUM(A1;C2');
    await page.keyboard.type(')');
    await page.keyboard.press('Enter');
    expect(await raw(page, '0:2')).toBe('=SUM(A1,C2)');
  });

  test('a comma between arguments keeps the editor open and says to use ;', async ({ spreadsheet, page }) => {
    await turkishGrid(spreadsheet);
    await spreadsheet.clickCell(0, 0);
    await page.keyboard.type('=IF(A2>0,1,2)');
    await page.keyboard.press('Enter');
    await expect(spreadsheet.editor).toBeVisible();
    await expect(spreadsheet.shadow('.ls-validation-message')).toHaveText('Bağımsız değişkenleri ; ile ayırın');
    expect(await raw(page, '0:0')).toBe('');
  });

  test('F2 and Enter leave a formula exactly as stored', async ({ spreadsheet, page }) => {
    await turkishGrid(spreadsheet);
    await page.evaluate(() => {
      const sheet = document.querySelector('y11n-spreadsheet') as any;
      sheet.setData(new Map([['0:0', { rawValue: '=SUM( 1.5 ,2 )', displayValue: '', type: 'text' }]]));
    });
    await spreadsheet.clickCell(0, 0);
    await page.keyboard.press('F2');
    await expect(spreadsheet.editor).toHaveValue('=SUM( 1,5 ;2 )');
    await page.keyboard.press('Enter');
    expect(await raw(page, '0:0')).toBe('=SUM( 1.5 ,2 )');
  });

  test('the name manager shows and takes formulas in Turkish syntax', async ({ spreadsheet, page }) => {
    await turkishGrid(spreadsheet);
    await page.evaluate(() => {
      const sheet = document.querySelector('y11n-spreadsheet') as any;
      sheet.defineName('Oran', '=0.18');
      void sheet.openNameManager();
    });
    const manager = page.locator('y11n-name-manager');
    await expect(manager.locator('[role="dialog"]')).toHaveAttribute('lang', 'tr-TR');
    await expect(manager.locator('tr[data-name="Oran"]')).toContainText('=0,18');
    await manager.locator('button[data-action="edit"][data-name="Oran"]').click();
    await manager.locator('#name-refers').fill('=ROUND(0,185;2)');
    await manager.locator('#name-save').click();
    const names = await page.evaluate(() => (document.querySelector('y11n-spreadsheet') as any).getNames());
    expect(names.find((n: { name: string }) => n.name === 'Oran').refersTo).toBe('=ROUND(0.185,2)');
  });

  test('the conditional-format dialog reads and shows values in Turkish', async ({ spreadsheet, page }) => {
    await turkishGrid(spreadsheet);
    await page.evaluate(() => {
      const sheet = document.querySelector('y11n-spreadsheet') as any;
      sheet.addConditionalFormat({
        range: { start: { row: 0, col: 0 }, end: { row: 9, col: 0 } },
        condition: { type: 'cellValue', operator: 'greaterThan', value: 1.5 },
        format: { bold: true },
      });
      void sheet.openConditionalFormatManager();
    });
    const dialog = page.locator('y11n-conditional-format-dialog');
    await expect(dialog.locator('.rule-desc')).toContainText('1,5');
    await dialog.locator('button[data-action="edit"]').click();
    await expect(dialog.locator('#cf-value')).toHaveValue('1,5');
    await dialog.locator('#cf-value').fill('2,25');
    await dialog.locator('#cf-save').click();
    const rules = await page.evaluate(() => (document.querySelector('y11n-spreadsheet') as any).getConditionalFormats());
    expect(rules[0].condition.value).toBe(2.25);
  });

  test.describe('clipboard', () => {
    test.use({ permissions: ['clipboard-read', 'clipboard-write'] });

    test('copies Turkish text with the canonical value beside it, and reads Turkish text in', async ({ spreadsheet, page }) => {
      await turkishGrid(spreadsheet);
      await typeAt(spreadsheet, 0, 0, '1234,5');
      await spreadsheet.clickCell(0, 0);
      await spreadsheet.copyFromCell(0, 0);
      expect(await page.evaluate(() => navigator.clipboard.readText())).toBe('1234,5');
      await spreadsheet.clickCell(1, 0);
      await spreadsheet.cell(1, 0).press('Control+v');
      await spreadsheet.waitForCellText(1, 0, '1234,5');
      expect(await raw(page, '1:0')).toBe('1234.5');

      // From another application, written the Turkish way
      await page.evaluate(() => navigator.clipboard.writeText('1.234,5\t=SUM(A1;0,5)'));
      await spreadsheet.clickCell(3, 0);
      await spreadsheet.cell(3, 0).press('Control+v');
      await spreadsheet.waitForCellText(3, 1, '1235');
      expect(await raw(page, '3:0')).toBe('1234.5');
      expect(await raw(page, '3:1')).toBe('=SUM(A1,0.5)');
    });
  });

  test('the fill handle continues Turkish day names', async ({ spreadsheet, page }) => {
    await turkishGrid(spreadsheet);
    for (let r = 0; r < 4; r++) await typeAt(spreadsheet, r, 0, String(r + 1));
    await typeAt(spreadsheet, 0, 1, 'Pazartesi');
    await spreadsheet.clickCell(0, 1);
    await spreadsheet.shadow('.ls-fill-handle').dblclick();
    await spreadsheet.waitForCellText(1, 1, 'Salı');
    expect(await spreadsheet.getCellText(3, 1)).toBe('Perşembe');
    void page;
  });

  test('announces in Turkish and has no axe violations under lang="tr-TR"', async ({ spreadsheet, page }) => {
    await turkishGrid(spreadsheet);
    await typeAt(spreadsheet, 0, 0, '1,5');
    await spreadsheet.clickCell(0, 0);
    await expect(spreadsheet.liveRegion).toContainText('A1: 1,5');
    await page.keyboard.press('Shift+ArrowDown');
    await expect(spreadsheet.liveRegion).toContainText('2 satır, 1 sütun seçili');
    await page.keyboard.press('F2');
    await expect(spreadsheet.shadow('[role="log"]')).toContainText('düzenleniyor');
    await page.keyboard.press('Escape');
    const results = await new AxeBuilder({ page }).include('y11n-spreadsheet').analyze();
    expect(results.violations).toEqual([]);
  });
});
