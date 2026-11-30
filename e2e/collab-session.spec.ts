import { test, expect, type Page } from '@playwright/test';
import AxeBuilder from '@axe-core/playwright';

/**
 * Two grids in collaborative mode, each with a CollabSession on one
 * in-memory sequencer (e2e/collab-session/index.html). Submissions and
 * deliveries wait until the test settles them, so concurrent changes really
 * race at the server.
 */

async function open(page: Page): Promise<void> {
  await page.goto('/e2e/collab-session/index.html');
  await page.waitForFunction(() => (window as unknown as { collabReady?: boolean }).collabReady === true);
}

const cell = (page: Page, grid: 'a' | 'b', row: number, col: number) => page.locator(`#${grid}`).locator(`[data-row="${row}"][data-col="${col}"]`);

const settle = (page: Page) => page.evaluate(() => (window as any).collab.settle());

/** Both grids store what the server's log gives. */
async function converged(page: Page): Promise<void> {
  const [a, b, server] = await page.evaluate(() => {
    const strip = (w: any) => ({ ...w, sheets: w.sheets.map(({ filter: _f, ...s }: any) => s) });
    const { clients, sequencer } = (window as any).collab;
    return [strip(clients.a.grid.getWorkbook()), strip(clients.b.grid.getWorkbook()), strip(sequencer.workbook())];
  });
  expect(a).toEqual(server);
  expect(b).toEqual(server);
}

const raw = (page: Page, grid: 'a' | 'b', key: string) =>
  page.evaluate(([id, k]) => (document.getElementById(id) as any).getSheetData('Main').get(k)?.rawValue ?? '', [grid, key]);

test.describe('co-editing through a sequencer', () => {
  test.beforeEach(async ({ page }) => {
    await open(page);
  });

  test('typing in A reaches B through the server', async ({ page }) => {
    await cell(page, 'a', 2, 2).click();
    await page.keyboard.type('hello');
    await page.keyboard.press('Enter');
    await settle(page);
    await expect(cell(page, 'b', 2, 2)).toHaveText('hello');
    await converged(page);
  });

  test('concurrent row changes from both grids converge', async ({ page }) => {
    // A inserts a row above Ink; B deletes the Pen row, at the same time
    await cell(page, 'a', 2, 0).click();
    await page.evaluate(() => (document.getElementById('a') as any).insertRowsAtSelection('above'));
    await cell(page, 'b', 1, 0).click();
    await page.evaluate(() => (document.getElementById('b') as any).deleteSelectedRows());
    // Proposals: nothing changed yet
    expect(await raw(page, 'a', '2:0')).toBe('Ink');
    expect(await raw(page, 'b', '1:0')).toBe('Pen');
    await settle(page);
    // A's insertion went first; B's deletion was refused as stale, moved and made again
    for (const grid of ['a', 'b'] as const) {
      expect(await raw(page, grid, '1:0')).toBe('');
      expect(await raw(page, grid, '2:0')).toBe('Ink');
      expect(await raw(page, grid, '5:1')).toBe('=SUM(B2:B4)');
    }
    await expect(cell(page, 'b', 5, 1)).toHaveText('37');
    await converged(page);
  });

  test('undo of a row deletion while B edits keeps B\'s value and brings the row back on both', async ({ page }) => {
    await cell(page, 'a', 2, 0).click();
    await page.evaluate(() => (document.getElementById('a') as any).deleteSelectedRows());
    await settle(page);
    await cell(page, 'b', 6, 3).click();
    await page.keyboard.type('Bo');
    await page.keyboard.press('Enter');
    await settle(page);
    await cell(page, 'a', 1, 0).click();
    await page.keyboard.press('ControlOrMeta+z');
    await settle(page);
    for (const grid of ['a', 'b'] as const) {
      expect(await raw(page, grid, '2:0')).toBe('Ink');
      expect(await raw(page, grid, '7:3')).toBe('Bo');
    }
    await converged(page);
  });

  test('a change the server refuses is put back and announced', async ({ page }) => {
    await page.evaluate(() => {
      const { sequencer, clients } = (window as any).collab;
      sequencer.rejectNext('NOT_ALLOWED', clients.a.connection.connectionId);
    });
    await cell(page, 'a', 1, 0).click();
    await page.keyboard.type('Pencil');
    await page.keyboard.press('Enter');
    await settle(page);
    await expect(cell(page, 'a', 1, 0)).toHaveText('Pen');
    await expect(page.locator('#a').locator('[aria-live="assertive"]').first()).toContainText('refused');
    await converged(page);
  });

  test('has no axe violations with a co-editor shown', async ({ page }) => {
    await cell(page, 'b', 1, 1).click();
    await cell(page, 'a', 2, 1).click();
    await expect(page.locator('#a').locator('.ls-presence-tag, [data-presence]').first()).toBeVisible();
    const results = await new AxeBuilder({ page }).include('#a').include('#b').analyze();
    expect(results.violations).toEqual([]);
  });
});
