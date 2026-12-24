import { test, expect } from '@playwright/test';

/**
 * A host with a strict Content-Security-Policy (`style-src 'self'`, no
 * `'unsafe-inline'`) refuses every `style="…"` attribute, so inline styles
 * must be set through the CSSOM (`styleMap`). The Vite dev server injects
 * `<style>` tags and sends no CSP, so `scripts/csp-server.mjs` (a webServer in
 * playwright.config.ts) builds `e2e/csp/` for production and serves it with
 * the header.
 */
const CSP = "default-src 'self'; script-src 'self'; style-src 'self'";
const ORIGIN = 'http://localhost:4174';

test.describe('Strict Content-Security-Policy', () => {
  test('renders the grid, toolbar, conditional formats, sheet tabs and co-editors without a violation', async ({ page }) => {
    await page.addInitScript(() => {
      const seen: string[] = [];
      (window as unknown as { __cspViolations: string[] }).__cspViolations = seen;
      document.addEventListener('securitypolicyviolation', (e) =>
        seen.push(`${e.violatedDirective} ${(e.target as Element)?.nodeName ?? ''} ${e.sample}`)
      );
    });
    const consoleErrors: string[] = [];
    page.on('console', (msg) => {
      if (msg.type() === 'error' && /Content Security Policy/i.test(msg.text())) consoleErrors.push(msg.text());
    });

    const response = await page.goto(ORIGIN + '/');
    expect(response?.headers()['content-security-policy']).toBe(CSP);

    const grid = page.locator('y11n-spreadsheet').locator('[role="grid"]');
    await expect(grid).toBeVisible();
    // Rows render, with their cells
    await expect(page.locator('y11n-spreadsheet').locator('[role="row"]').nth(5)).toBeVisible();
    await expect(page.locator('y11n-spreadsheet').locator('[data-row="1"][data-col="0"]')).toHaveText(/7/);
    const box = await grid.boundingBox();
    expect(box?.width ?? 0).toBeGreaterThan(0);
    expect(box?.height ?? 0).toBeGreaterThan(0);

    // What the bound styles do took effect: column B is 140px wide, the frozen column sticks
    const widthB = await page
      .locator('y11n-spreadsheet')
      .locator('[data-row="1"][data-col="1"]')
      .evaluate((el) => el.getBoundingClientRect().width);
    expect(Math.round(widthB)).toBe(140);
    const left = await page
      .locator('y11n-spreadsheet')
      .locator('[data-row="0"][data-col="0"]')
      .evaluate((el) => getComputedStyle(el).left);
    expect(left).not.toBe('auto');

    // Conditional formats (bars, meters, icons), the sheet tabs and the toolbar are there
    await expect(page.locator('y11n-spreadsheet').locator('.ls-cf-bar').first()).toBeAttached();
    await expect(page.locator('y11n-spreadsheet').locator('.ls-cf-meter').first()).toBeAttached();
    await expect(page.locator('y11n-spreadsheet').locator('.ls-cf-icon').first()).toBeAttached();
    await expect(page.locator('y11n-spreadsheet').locator('[role="tab"]')).toHaveCount(3);
    await expect(page.locator('y11n-toolbar').locator('.indicator').first()).toBeAttached();

    // Borders (a line between two cells is drawn by the upper one), fonts, indents and number formats
    const cell = (row: number, col: number) => page.locator('y11n-spreadsheet').locator(`[data-row="${row}"][data-col="${col}"]`);
    const look = (row: number, col: number, property: string) => cell(row, col).evaluate((el, name) => getComputedStyle(el).getPropertyValue(name), property);
    expect(await look(1, 3, 'border-bottom-color')).toBe('rgb(192, 0, 0)');
    expect(await look(1, 3, 'border-bottom-width')).toBe('3px');
    expect(await look(3, 3, 'font-family')).toMatch(/^Georgia/);
    expect(parseFloat(await look(3, 3, 'padding-left'))).toBeGreaterThan(15);
    await expect(cell(2, 3).locator('.cell-filler')).toBeAttached();
    await expect(cell(4, 3).locator('.cell-text')).toContainText('###');

    // Co-editors' outlines in their colour (set through a custom property) with their name tags
    const presence = page.locator('y11n-spreadsheet').locator('[data-row="0"][data-col="0"] .ls-presence');
    await expect(presence.locator('.ls-presence-tag')).toHaveText('Ana');
    expect(await presence.evaluate((el) => getComputedStyle(el).borderTopColor)).toBe('rgb(11, 87, 208)');
    await expect(page.locator('y11n-spreadsheet').locator('[data-row="2"][data-col="1"] .ls-presence-tag')).toHaveText('Bo +1');

    // The validation picker is positioned at the active cell in the frozen row.
    await grid.locator('[data-key="0:3"]').press('Alt+ArrowDown');
    await expect(page.getByRole('listbox', { name: /D1/ })).toBeVisible();
    await page.keyboard.press('Escape');

    // The input message of a rule, a list of it, the mark of an invalid cell, and the warning
    await expect(cell(1, 2).locator('.ls-invalid-mark')).toBeAttached();
    await cell(5, 4).click();
    const message = page.locator('y11n-spreadsheet').locator('.ls-input-message');
    await expect(message).toContainText('Pick one');
    expect(await message.evaluate((el) => (el as HTMLElement).style.left)).toMatch(/px$/);
    await page.keyboard.press('Alt+ArrowDown');
    await expect(page.getByRole('listbox', { name: /E6/ })).toBeVisible();
    await page.keyboard.press('Escape');
    await page.locator('y11n-spreadsheet').evaluate((el) => {
      const sheet = el as unknown as { getValidations(): { id: string; type: string }[]; updateValidation(id: string, changes: object): boolean };
      sheet.updateValidation(sheet.getValidations().find((rule) => rule.type === 'list')!.id, { error: { style: 'warning' } });
    });
    await page.keyboard.type('Cup');
    await page.keyboard.press('Enter');
    await expect(page.getByRole('alertdialog')).toBeVisible();
    await page.keyboard.press('Escape');

    // The preview of a comment and its card
    await cell(6, 4).locator('.ls-comment-mark').hover();
    await expect(page.locator('y11n-spreadsheet').locator('.ls-comment-preview')).toContainText('A comment');
    await cell(6, 4).locator('.ls-comment-mark').click();
    await expect(page.getByRole('dialog', { name: 'Comments on E7' })).toBeVisible();
    await page.keyboard.press('Escape');

    // The editor grows with the lines typed
    const sheet = page.locator('y11n-spreadsheet');
    await cell(8, 1).click();
    await page.keyboard.type('a');
    for (const line of ['b', 'c']) {
      await page.keyboard.press('Alt+Enter');
      await page.keyboard.type(line);
    }
    expect((await sheet.locator('#editor').boundingBox())!.height).toBeGreaterThan(40);
    await page.keyboard.press('Escape');

    // The menu of a cell, and the Format cells dialog on each of its tabs
    await cell(2, 1).click({ button: 'right' });
    await expect(sheet.locator('y11n-menu [role="menu"]')).toBeVisible();
    await page.keyboard.press('Escape');
    await page.keyboard.press('Control+1');
    await expect(sheet.locator('y11n-format-dialog [role="dialog"]')).toBeVisible();
    for (const tab of await sheet.locator('y11n-format-dialog [role="tab"]').all()) await tab.click();
    await page.keyboard.press('Escape');
    await expect(sheet.locator('y11n-format-dialog')).toHaveCount(0);

    // Merged cells, and the question before values are lost
    const merged = await cell(8, 3).boundingBox();
    expect(Math.round(merged!.height)).toBe(2 * Math.round((await cell(7, 3).boundingBox())!.height));
    expect(await cell(8, 3).evaluate((el) => (el as HTMLElement).style.marginBottom)).toMatch(/^-.*px$/);
    await expect(cell(14, 0).locator('.ls-hides-mark')).toBeAttached();
    await cell(6, 0).click();
    await page.keyboard.press('Shift+ArrowRight');
    await sheet.evaluate((el) => void (el as unknown as { mergeSelection(): unknown }).mergeSelection());
    await expect(sheet.locator('y11n-merge-dialog [role="alertdialog"]')).toBeVisible();
    await page.keyboard.press('Escape');
    await expect(sheet.locator('y11n-merge-dialog')).toHaveCount(0);

    // The rule manager lists the rules with their swatches
    await page.locator('y11n-spreadsheet').evaluate((el) =>
      (el as unknown as { openConditionalFormatManager(): void }).openConditionalFormatManager()
    );
    await expect(page.locator('y11n-spreadsheet').locator('[role="dialog"]').first()).toBeVisible();
    await expect(page.locator('y11n-spreadsheet').locator('.swatch').first()).toBeAttached();

    // Scroll so the virtual-scroll spacers change
    await grid.evaluate((el) => {
      el.scrollTop = 2000;
      el.scrollLeft = 1500;
    });
    await page.waitForTimeout(200);

    // Tables, pivot tables, charts, sparklines and slicers, and their dialogs, which are loaded when they are needed
    const host = page.locator('y11n-spreadsheet');
    await host.evaluate((el) => {
      const sheet = el as unknown as { closeConditionalFormatManager(): void; activateSheet(name: string): void };
      sheet.closeConditionalFormatManager();
      sheet.activateSheet('Objects');
    });
    await expect(host.locator('y11n-chart')).toHaveCount(8);
    await expect(host.locator('y11n-chart .plot svg').first()).toBeVisible();
    await expect(host.locator('.ls-sparkline')).toHaveCount(4);
    const place = await host.locator('.ls-chart').first().evaluate((el) => (el as HTMLElement).style.width);
    expect(place).toBe('200px');
    await expect(host.locator('y11n-slicer [role="option"]')).toHaveCount(4);
    expect(await host.locator('y11n-slicer [role="option"]').nth(1).evaluate((el) => (el as HTMLElement).style.left)).toBe('50%');
    await host.locator('y11n-chart .plot').first().focus();
    await page.keyboard.press('ArrowRight');
    await expect(host.locator('y11n-chart .tip').first()).toBeVisible();
    for (const [open, tag] of [
      ['openChartDialog', 'y11n-chart-dialog'],
      ['openTableDialog', 'y11n-table-dialog'],
      ['openPivotDialog', 'y11n-pivot-dialog'],
      ['openSparklineDialog', 'y11n-sparkline-dialog'],
      ['openSlicerDialog', 'y11n-slicer-dialog'],
      ['openGoalSeek', 'y11n-goal-seek-dialog'],
      ['openDataTableDialog', 'y11n-data-table-dialog'],
      ['openScenarioManager', 'y11n-scenario-dialog'],
      ['openValidationDialog', 'y11n-validation-dialog'],
      ['openAllComments', 'y11n-comments-dialog'],
    ]) {
      await host.evaluate((el, method) => void (el as unknown as Record<string, () => unknown>)[method](), open);
      await expect(host.locator(`${tag} [role="dialog"]`)).toBeVisible();
      await page.keyboard.press('Escape');
      await expect(host.locator(tag)).toHaveCount(0);
    }

    const violations = await page.evaluate(() => (window as unknown as { __cspViolations: string[] }).__cspViolations);
    expect(violations).toEqual([]);
    expect(consoleErrors).toEqual([]);
  });
});
