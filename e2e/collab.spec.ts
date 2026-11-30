import { test, expect, type Page } from '@playwright/test';
import AxeBuilder from '@axe-core/playwright';

/**
 * Two grids on one page, wired directly: A's `operation` events go to
 * B.applyRemote() and B's to A's (e2e/collab/index.html), as a server would
 * relay them.
 */

async function open(page: Page): Promise<void> {
  await page.goto('/e2e/collab/index.html');
  await page.waitForFunction(() => (window as unknown as { collabReady?: boolean }).collabReady === true);
}

const cell = (page: Page, grid: 'a' | 'b', row: number, col: number) =>
  page.locator(`#${grid}`).locator(`[data-row="${row}"][data-col="${col}"]`);

type Grid = HTMLElement & {
  getSheetData(name: string): Map<string, { rawValue: string }>;
  getSelection(): { activeCell: { row: number; col: number } };
};

const raw = (page: Page, grid: 'a' | 'b', key: string) =>
  page.evaluate(([id, k]) => (document.getElementById(id) as Grid).getSheetData('Main').get(k)?.rawValue ?? '', [grid, key]);

const activeCell = (page: Page, grid: 'a' | 'b') =>
  page.evaluate((id) => (document.getElementById(id) as Grid).getSelection().activeCell, grid);

/** Which grid has the focus, and what in it. */
const focus = (page: Page) =>
  page.evaluate(() => {
    const host = document.activeElement as HTMLElement | null;
    const inner = host?.shadowRoot?.activeElement as HTMLElement | null | undefined;
    return { host: host?.id ?? null, row: inner?.dataset.row ?? null, col: inner?.dataset.col ?? null, id: inner?.id ?? null };
  });

test.describe('co-editing between two grids', () => {
  test.beforeEach(async ({ page }) => {
    await open(page);
  });

  test('typing in A shows in B without moving B\'s selection or taking the focus', async ({ page }) => {
    await cell(page, 'b', 4, 2).click();
    await cell(page, 'a', 1, 1).click();
    await page.keyboard.type('15%');
    await page.keyboard.press('Enter');
    await expect(cell(page, 'b', 1, 1)).toHaveText('15%');
    // B: the formula that reads it, recomputed
    await expect(cell(page, 'b', 3, 1)).toHaveText('30.15');
    expect(await activeCell(page, 'b')).toEqual({ row: 4, col: 2 });
    expect((await focus(page)).host).toBe('a');
  });

  test('B\'s open editor survives a change to its cell from A, and B\'s commit wins', async ({ page }) => {
    await cell(page, 'b', 6, 1).click();
    await page.keyboard.type('draft');
    await expect(page.locator('#b').locator('#editor')).toBeVisible();
    await page.evaluate(() => (document.getElementById('a') as unknown as { fromCSV(t: string, o: object): void }).fromCSV('from A', { start: { row: 6, col: 1 } }));
    expect(await raw(page, 'b', '6:1')).toBe('from A');
    await expect(page.locator('#b').locator('#editor')).toBeVisible();
    await expect(page.locator('#b').locator('#editor')).toHaveValue('draft');
    expect((await focus(page))).toMatchObject({ host: 'b', id: 'editor' });
    // B's user is told, politely, that the cell they are on changed
    await expect(page.locator('#b').locator('[data-remote-announcements]')).toHaveText('B7 changed by Ana');
    await page.keyboard.press('Enter');
    expect(await raw(page, 'b', '6:1')).toBe('draft');
    expect(await raw(page, 'a', '6:1')).toBe('draft');
  });

  test('rows inserted in A move B\'s selection and focus with their cells', async ({ page }) => {
    await cell(page, 'b', 3, 1).click();
    await expect(cell(page, 'b', 3, 1)).toBeFocused();
    await page.evaluate(() => (document.getElementById('a') as unknown as { insertRows(i: number, n: number): void }).insertRows(1, 2));
    expect(await activeCell(page, 'b')).toEqual({ row: 5, col: 1 });
    await expect(cell(page, 'b', 5, 1)).toBeFocused();
    await expect(cell(page, 'b', 5, 1)).toHaveText('42');
    await expect(page.locator('#b').locator('[data-remote-announcements]')).toHaveText('Ana inserted 2 rows above row 2');
    // The keyboard goes on from there
    await page.keyboard.press('ArrowDown');
    expect(await activeCell(page, 'b')).toEqual({ row: 6, col: 1 });
  });

  test('has no axe violations after remote changes', async ({ page }) => {
    await cell(page, 'b', 1, 1).click();
    await page.evaluate(() => {
      const a = document.getElementById('a') as unknown as { insertRows(i: number, n: number): void; setCellFormat(k: string, f: object): void };
      a.insertRows(0, 1);
      a.setCellFormat('2:1', { bold: true });
    });
    const results = await new AxeBuilder({ page }).include('y11n-spreadsheet').analyze();
    expect(results.violations).toEqual([]);
  });
});
