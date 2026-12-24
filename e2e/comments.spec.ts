import AxeBuilder from '@axe-core/playwright';
import { test, expect, type SpreadsheetPage } from './fixtures';

/** Comments with the keyboard alone: writing, answering, finding them; and with the pointer on their marks. */

type Host = any;
const onHost = <T>(s: SpreadsheetPage, run: (el: Host) => T) => s.host.evaluate(run as (el: Element) => T);
const live = (s: SpreadsheetPage) => s.shadow('[role="log"]');
const violations = async (s: SpreadsheetPage) => {
  const { violations } = await new AxeBuilder({ page: s.page }).include('y11n-spreadsheet').analyze();
  return violations.map((v) => `${v.id}: ${v.nodes.map((n) => n.target.join(' ')).join(', ')}`);
};

/** Ann is here; Bo has commented on B3, and that thread was resolved on B5 */
async function start(spreadsheet: SpreadsheetPage) {
  await onHost(spreadsheet, (el) => {
    const cells = { '0:0': 'Item', '0:1': 'Price', '1:1': '20', '2:1': '30', '4:1': '40' };
    el.setData(new Map(Object.entries(cells).map(([key, rawValue]) => [key, { rawValue, displayValue: rawValue, type: 'text' }])));
    const author = { id: 'u2', name: 'Bo' };
    el.addComment({ row: 2, col: 1 }, 'Is this with tax?', { author });
    el.resolveComment(el.addComment({ row: 4, col: 1 }, 'Too much', { author }));
    el.currentUser = { id: 'u1', name: 'Ann' };
  });
  await spreadsheet.clickCell(1, 1);
}

test('writing, answering, changing and deleting comments', async ({ spreadsheet, page }) => {
  await start(spreadsheet);
  await page.keyboard.press('Shift+F2');
  let card = page.getByRole('dialog', { name: 'New comment on B2' });
  await expect(card.getByLabel('Comment', { exact: true })).toBeFocused();
  expect(await violations(spreadsheet)).toEqual([]);
  await page.keyboard.type('Where is this from?');
  await page.keyboard.press('Enter');
  await page.keyboard.type('Ask Bo');
  await page.keyboard.press('Control+Enter');
  card = page.getByRole('dialog', { name: 'Comments on B2' });
  await expect(card.getByRole('listitem')).toHaveText(/Ann[\s\S]*Where is this from\?\nAsk Bo/);
  await expect(card.getByLabel('Reply', { exact: true })).toBeFocused();
  await expect(card.getByText('Comment added')).toBeVisible();
  expect(await violations(spreadsheet)).toEqual([]);
  // Round to the first button of the comment
  await page.keyboard.press('Shift+Tab');
  await page.keyboard.press('Shift+Tab');
  await page.keyboard.press('Shift+Tab');
  await expect(card.getByRole('button', { name: 'Edit comment by Ann' })).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(card.getByLabel('Comment by Ann')).toBeFocused();
  expect(await violations(spreadsheet)).toEqual([]);
  await page.keyboard.press('Control+a');
  await page.keyboard.type('Who knows?');
  await page.keyboard.press('Control+Enter');
  await expect(card.getByRole('button', { name: 'Edit comment by Ann' })).toBeFocused();
  await expect(card.getByRole('listitem')).toContainText('Who knows?');
  await page.keyboard.press('Escape');
  await expect(spreadsheet.cell(1, 1)).toBeFocused();
  await expect(spreadsheet.cell(1, 1).locator('.ls-comment-mark')).toBeVisible();

  // The other one's thread: the text is read with the card
  await page.keyboard.press('ArrowDown');
  await expect(spreadsheet.liveRegion).toContainText('has 1 comment, Shift+F2 opens it');
  await page.keyboard.press('Shift+F2');
  card = page.getByRole('dialog', { name: 'Comments on B3' });
  await expect(card).toHaveAccessibleDescription(/Bo .*Is this with tax\?/);
  await expect(card.getByRole('button', { name: /Edit|Delete/ })).toHaveCount(0);
  await page.keyboard.type('Without');
  await page.keyboard.press('Escape');
  await expect(live(spreadsheet)).toContainText('Your unsent comment on B3 is kept');
  await page.keyboard.press('Shift+F2');
  await expect(card.getByLabel('Reply', { exact: true })).toHaveValue('Without');
  await page.keyboard.press('Control+Enter');
  await expect(card.getByRole('listitem')).toHaveCount(2);
  await card.getByRole('button', { name: 'Delete comment by Ann' }).press('Enter');
  await expect(card.getByRole('listitem')).toHaveCount(1);
  await expect(card.getByRole('listitem')).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(spreadsheet.cell(2, 1)).toBeFocused();
  await page.keyboard.press('Control+z');
  await expect(spreadsheet.liveRegion).toContainText('has 2 comments');
});

test('going from comment to comment, and the list of all of them', async ({ spreadsheet, page }) => {
  await start(spreadsheet);
  await page.keyboard.press('Shift+F10');
  await expect(page.getByRole('menu')).toBeVisible();
  await page.keyboard.press('n');
  await expect(page.getByRole('menuitem', { name: 'Next comment' })).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(spreadsheet.cell(2, 1)).toBeFocused();
  await expect(live(spreadsheet)).toContainText('Comment 1 of 2');

  await page.keyboard.press('Alt+Shift+N');
  await expect(page.getByRole('menu', { name: 'Insert' }).getByRole('menuitem').first()).toBeFocused();
  await page.keyboard.press('a');
  await page.keyboard.press('a');
  await expect(page.getByRole('menuitem', { name: 'All comments…' })).toBeFocused();
  await page.keyboard.press('Enter');
  const dialog = page.getByRole('dialog', { name: 'All comments' });
  await expect(dialog.getByRole('button', { name: /B3 Bo .*Is this with tax/ })).toBeFocused();
  expect(await violations(spreadsheet)).toEqual([]);
  await dialog.getByLabel('Show').selectOption('all');
  await dialog.getByRole('button', { name: /B3/ }).press('ArrowDown');
  await expect(dialog.getByRole('button', { name: /B5 .*Resolved/ })).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(dialog).toHaveCount(0);
  await expect(spreadsheet.cell(4, 1)).toBeFocused();
});

test('the mark shows a preview beside its cell, and opens the card', async ({ spreadsheet, page }) => {
  await start(spreadsheet);
  const mark = spreadsheet.cell(2, 1).locator('.ls-comment-mark');
  const preview = spreadsheet.shadow('.ls-comment-preview');
  await mark.hover();
  await expect(preview).toContainText('Is this with tax?');
  const [box, cell] = [(await preview.boundingBox())!, (await spreadsheet.cell(2, 1).boundingBox())!];
  expect(box.x >= cell.x + cell.width || box.y >= cell.y + cell.height).toBe(true);
  await preview.hover();
  await page.waitForTimeout(500);
  await expect(preview).toBeVisible();
  await page.keyboard.press('Escape');
  await expect(preview).toHaveCount(0);
  await mark.click();
  const card = page.getByRole('dialog', { name: 'Comments on B3' });
  await expect(card.getByLabel('Reply', { exact: true })).toBeFocused();
  await card.getByRole('button', { name: 'Close' }).click();
  await expect(spreadsheet.cell(2, 1)).toBeFocused();
});

test('everything fits a narrow window and shows in forced colours', async ({ spreadsheet, page }) => {
  await page.setViewportSize({ width: 320, height: 640 });
  await page.emulateMedia({ forcedColors: 'active' });
  await start(spreadsheet);
  const drawn = (row: number) => spreadsheet.cell(row, 1).locator('.ls-comment-mark svg').evaluate((el) => [getComputedStyle(el).fill !== 'none', getComputedStyle(el).stroke !== 'none']);
  expect([await drawn(2), await drawn(4)]).toEqual([[true, true], [false, true]]);
  await onHost(spreadsheet, (el) => {
    el.addComment({ row: 2, col: 1 }, `${'Averylongwordwithoutanyspaces'.repeat(4)}\n${'and more words '.repeat(60)}`);
  });
  await page.keyboard.press('ArrowDown');
  for (const [open, tag] of [
    ['openComments', 'y11n-comment-card'],
    ['openAllComments', 'y11n-comments-dialog'],
  ]) {
    await spreadsheet.host.evaluate((el: Host, method) => void el[method](), open);
    await expect(page.getByRole('dialog')).toBeVisible();
    for (let i = 0; i < 14; i++) await page.keyboard.press(i < 9 ? 'Tab' : 'Shift+Tab');
    const state = await spreadsheet.host.evaluate((el: Host, name) => {
      const dialog = el.shadowRoot.querySelector(name);
      const box = dialog.shadowRoot.querySelector('.dialog');
      const { left, right, height } = dialog.getBoundingClientRect();
      const focused = dialog.shadowRoot.activeElement;
      return { over: box.scrollWidth > box.clientWidth || left < 0 || right > innerWidth, tall: height > 100, inside: el.shadowRoot.activeElement === dialog, outline: focused && getComputedStyle(focused).outlineStyle };
    }, tag);
    expect(state, tag).toEqual({ over: false, tall: true, inside: true, outline: 'solid' });
    expect(await violations(spreadsheet)).toEqual([]);
    await page.keyboard.press('Escape');
    await expect(spreadsheet.cell(2, 1)).toBeFocused();
  }
});

test('the card has room at 400% zoom', async ({ spreadsheet, page }) => {
  await page.setViewportSize({ width: 320, height: 256 });
  await start(spreadsheet);
  await onHost(spreadsheet, (el) => (el.style.height = '250px'));
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('Shift+F2');
  const card = spreadsheet.shadow('y11n-comment-card');
  await expect(card).toBeVisible();
  const [box, grid] = [(await card.boundingBox())!, (await spreadsheet.grid.boundingBox())!];
  // As a dialog, not in what is left below the cell
  expect(box.height).toBeGreaterThan(grid.height * 0.8);
  await expect(card.getByLabel('Reply', { exact: true })).toBeFocused();
  await expect(card.getByLabel('Reply', { exact: true })).toBeInViewport();
});
