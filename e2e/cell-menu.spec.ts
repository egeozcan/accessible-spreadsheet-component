import AxeBuilder from '@axe-core/playwright';
import type { Page } from '@playwright/test';
import { test, expect, type SpreadsheetPage } from './fixtures';

/** The menu of a cell, a row and a column, with the pointer and the keyboard. */

type Host = any;
const onHost = <T>(s: SpreadsheetPage, run: (el: Host) => T) => s.host.evaluate(run as (el: Element) => T);
const violations = async (s: SpreadsheetPage) => {
  const { violations } = await new AxeBuilder({ page: s.page }).include('y11n-spreadsheet').analyze();
  return violations.map((v) => `${v.id}: ${v.nodes.map((n) => n.target.join(' ')).join(', ')}`);
};
const menu = (page: Page) => page.getByRole('menu');

async function fill(s: SpreadsheetPage) {
  await onHost(s, (el) => el.setData(new Map(['a', 'b', 'c'].map((rawValue, r) => [`${r}:0`, { rawValue, displayValue: rawValue, type: 'text' }]))));
  await s.clickCell(0, 0);
}

test.describe('Cell menu', () => {
  test('does its commands from the keyboard alone', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('Shift+F10');
    await expect(menu(page)).toHaveAttribute('aria-label', 'Commands for A2');
    await expect(menu(page).getByRole('menuitem', { name: 'Cut' })).toBeFocused();
    expect(await violations(spreadsheet)).toEqual([]);
    // The menu's own keys: a letter, the end, around
    await page.keyboard.press('End');
    await expect(menu(page).getByRole('menuitem', { name: 'Describe cell' })).toBeFocused();
    await page.keyboard.press('ArrowDown');
    await expect(menu(page).getByRole('menuitem', { name: 'Cut' })).toBeFocused();
    await page.keyboard.press('i');
    await expect(menu(page).getByRole('menuitem', { name: 'Insert row above' })).toBeFocused();
    await page.keyboard.press('Enter');
    await expect(menu(page)).toHaveCount(0);
    await spreadsheet.waitForCellText(2, 0, 'b');
    // The focus is in the grid again
    expect(await onHost(spreadsheet, (el) => el.shadowRoot.activeElement?.getAttribute('role'))).toBe('gridcell');

    await page.keyboard.press('Shift+F10');
    await expect(menu(page)).toBeVisible();
    await page.keyboard.press('Escape');
    await expect(menu(page)).toHaveCount(0);
    expect(await onHost(spreadsheet, (el) => el.shadowRoot.activeElement?.getAttribute('role'))).toBe('gridcell');
  });

  test('goes from the menu to the Format cells dialog and back to the cell', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await page.keyboard.press('Shift+F10');
    await expect(menu(page).getByRole('menuitem', { name: 'Cut' })).toBeFocused();
    await page.keyboard.press('f');
    await page.keyboard.press('Enter');
    await expect(page.getByRole('dialog', { name: 'Format cells' })).toBeVisible();
    await page.keyboard.press('Escape');
    await expect(spreadsheet.cell(0, 0)).toBeFocused();
  });

  test('copies and pastes from the menu', async ({ spreadsheet, page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    await fill(spreadsheet);
    await spreadsheet.cell(0, 0).click({ button: 'right' });
    await menu(page).getByRole('menuitem', { name: 'Copy' }).click();
    await spreadsheet.cell(4, 2).click({ button: 'right' });
    await menu(page).getByRole('menuitem', { name: 'Paste', exact: true }).click();
    await spreadsheet.waitForCellText(4, 2, 'a');
  });

  test('opens at the pointer, for the cell or line that is clicked', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await page.keyboard.press('Shift+ArrowDown');
    await spreadsheet.cell(1, 0).click({ button: 'right' });
    await expect(menu(page)).toHaveAttribute('aria-label', 'Commands for A1:A2');
    await page.keyboard.press('Escape');
    const box = (await spreadsheet.cell(3, 2).boundingBox())!;
    await spreadsheet.cell(3, 2).click({ button: 'right', position: { x: 10, y: 10 } });
    await expect(menu(page)).toHaveAttribute('aria-label', 'Commands for C4');
    const at = (await spreadsheet.shadow('y11n-menu').boundingBox())!;
    expect(Math.abs(at.x - box.x - 10)).toBeLessThan(6);
    await page.keyboard.press('Escape');
    // Nothing is dragged: moving the pointer afterwards selects no more
    await spreadsheet.cell(6, 4).hover();
    await page.keyboard.press('Shift+F10');
    await expect(menu(page)).toHaveAttribute('aria-label', 'Commands for C4');
    await page.keyboard.press('Escape');

    await spreadsheet.rowHeaders.nth(2).click({ button: 'right' });
    await expect(menu(page)).toHaveAttribute('aria-label', /^Commands for A3:/);
    await expect(menu(page).getByRole('menuitem', { name: 'Delete row' })).toBeVisible();
    await expect(menu(page).getByRole('menuitem', { name: 'Delete column' })).toHaveCount(0);
  });

  test('keeps disabled commands in reach, described', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await onHost(spreadsheet, (el) => (el.readOnly = true));
    await spreadsheet.clickCell(0, 0);
    await page.keyboard.press('Shift+F10');
    const cut = menu(page).getByRole('menuitem', { name: 'Cut' });
    await expect(cut).toBeFocused();
    await expect(cut).toHaveAccessibleDescription('The spreadsheet is read-only');
    await expect(cut).toHaveAttribute('aria-disabled', 'true');
    expect(await violations(spreadsheet)).toEqual([]);
    await page.keyboard.press('Enter');
    await expect(cut).toBeVisible();
  });

  test('is all in view at 400% zoom, and in forced colors', async ({ spreadsheet, page }) => {
    await page.setViewportSize({ width: 320, height: 420 });
    await page.emulateMedia({ forcedColors: 'active' });
    await fill(spreadsheet);
    await page.keyboard.press('Shift+F10');
    await expect(menu(page).getByRole('menuitem', { name: 'Cut' })).toBeFocused();
    for (const key of ['Home', 'End']) {
      await page.keyboard.press(key);
      const inside = await onHost(spreadsheet, (el) => {
        const item = el.shadowRoot.querySelector('y11n-menu').shadowRoot.activeElement.getBoundingClientRect();
        const shell = el.getBoundingClientRect();
        return item.left >= shell.left && item.right <= shell.right && item.top >= shell.top && item.bottom <= shell.bottom;
      });
      expect(inside, key).toBe(true);
    }
    expect(await violations(spreadsheet)).toEqual([]);
  });

  test('leaves the event to the page, and to the browser with Shift', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await page.evaluate(() => {
      const w = window as any;
      w.seen = [];
      // Prevented by the page: the grid opens nothing
      document.body.addEventListener('contextmenu', (e) => w.take && e.preventDefault());
      window.addEventListener('contextmenu', (e) => setTimeout(() => w.seen.push(e.defaultPrevented)));
      w.take = true;
    });
    await spreadsheet.cell(2, 1).click({ button: 'right' });
    await expect.poll(() => page.evaluate(() => (window as any).seen)).toEqual([true]);
    await expect(menu(page)).toHaveCount(0);
    await page.evaluate(() => ((window as any).take = false));
    await spreadsheet.cell(2, 1).click({ button: 'right', modifiers: ['Shift'] });
    await expect.poll(() => page.evaluate(() => (window as any).seen)).toEqual([true, false]);
    await expect(menu(page)).toHaveCount(0);
  });
});

test('Alt+Shift+H twice reads the format', async ({ spreadsheet, page }) => {
  await fill(spreadsheet);
  await onHost(spreadsheet, (el) => el.setCellFormat('0:0', { bold: true, backgroundColor: '#ffff00' }));
  await page.keyboard.press('Alt+Shift+H');
  await page.keyboard.press('Alt+Shift+H');
  await expect(spreadsheet.shadow('[aria-live]').filter({ hasText: /bold.*yellow fill/ }).first()).toBeAttached();
});

test('Paste says which keys to use when the browser keeps the clipboard, and they work', async ({ spreadsheet, page }) => {
  // Something is copied without the permission to read it
  await page.evaluate(() => {
    const field = document.body.appendChild(document.createElement('textarea'));
    field.value = 'from\toutside';
    field.select();
  });
  await page.keyboard.press('Control+c');
  await fill(spreadsheet);
  await page.keyboard.press('Shift+F10');
  await menu(page).getByRole('menuitem', { name: 'Paste', exact: true }).click();
  await expect(spreadsheet.shadow('[role=log]')).toContainText('Press Ctrl+V to paste');
  await expect(spreadsheet.cell(0, 0)).toBeFocused();
  await page.keyboard.press('Control+v');
  await spreadsheet.waitForCellText(0, 0, 'from');
  await spreadsheet.waitForCellText(0, 1, 'outside');
});
