import AxeBuilder from '@axe-core/playwright';
import type { Locator } from '@playwright/test';
import { test, expect, type SpreadsheetPage } from './fixtures';

/** The inline editor and the formula bar as fields with several lines, and cells with line breaks. */

type Host = any;
const onHost = <T>(s: SpreadsheetPage, run: (el: Host) => T) => s.host.evaluate(run as (el: Element) => T);
const raw = (s: SpreadsheetPage, key: string) => s.host.evaluate((el: Host, at) => el.getData().get(at)?.rawValue as string | undefined, key);
const field = (s: SpreadsheetPage) => s.shadow('y11n-formula-bar .formula-input');
const caret = (l: Locator) => l.evaluate((el: HTMLTextAreaElement) => el.selectionStart);
const box = async (l: Locator) => (await l.boundingBox())!;

test.describe('Line breaks', () => {
  test('Alt+Enter starts a line in the editor; Up and Down go between lines; undo takes it back', async ({ spreadsheet, page }) => {
    const { editor } = spreadsheet;
    // Below what is drawn before the grid is scrolled
    await spreadsheet.grid.evaluate((el) => (el.scrollTop = 200));
    await spreadsheet.clickCell(20, 6);
    await page.keyboard.type('one');
    const low = await box(editor);
    await page.keyboard.press('Alt+Enter');
    await page.keyboard.type('two');
    await expect(editor).toHaveValue('one\ntwo');
    await expect(spreadsheet.shadow('[role=log]')).toHaveText('New line');
    await page.keyboard.press('ArrowUp');
    expect(await caret(editor)).toBe(3);
    await page.keyboard.press('ArrowDown');
    expect(await caret(editor)).toBe(7);
    // The browser's own undo still works in the field
    await page.keyboard.press('Control+Z');
    await expect(editor).toHaveValue(/^one\n?$/);
    await page.keyboard.press('Control+A');
    await page.keyboard.type('one');
    for (const line of ['two', 'three']) {
      await page.keyboard.press('Alt+Enter');
      await page.keyboard.type(line);
    }
    // It grew downwards, in the same place and as wide
    const high = await box(editor);
    expect([high.x, high.y, high.width]).toEqual([low.x, low.y, low.width]);
    expect(high.height).toBeGreaterThan(low.height + 10);
    expect(await editor.evaluate((el) => el.scrollHeight - el.clientHeight)).toBeLessThanOrEqual(0);
    await page.keyboard.press('Enter');
    expect(await raw(spreadsheet, '20:6')).toBe('one\ntwo\nthree');
    await expect(spreadsheet.cell(21, 6)).toBeFocused();
    // The row is as tall as its lines
    const text = spreadsheet.cell(20, 6).locator('.cell-text');
    const lines = await text.evaluate((el) => el.getBoundingClientRect().height / parseFloat(getComputedStyle(el).fontSize));
    expect(lines).toBeGreaterThan(3);
    expect(await text.evaluate((el) => el.scrollHeight <= el.closest('.ls-cell')!.clientHeight)).toBe(true);
    // In a tall row the editor has the height of the cell
    await page.keyboard.press('ArrowUp');
    await page.keyboard.press('F2');
    expect((await box(editor)).height).toBeGreaterThanOrEqual((await box(spreadsheet.cell(20, 6))).height - 1);
  });

  test('looks like the input it was: one line in the middle of the cell', async ({ spreadsheet, page }) => {
    await spreadsheet.clickCell(3, 3);
    const cell = await box(spreadsheet.cell(3, 3));
    await page.keyboard.type('x');
    const lookOf = (field: Locator) =>
      field.evaluate((el: HTMLTextAreaElement) => {
        const style = getComputedStyle(el);
        const line = parseFloat(style.fontSize) * 1.2;
        return { resize: style.resize, overflow: style.overflowY, font: style.fontFamily, off: Math.abs(parseFloat(style.paddingTop) * 2 + line - el.clientHeight) };
      });
    const look = await lookOf(spreadsheet.editor);
    const { height, y } = await box(spreadsheet.editor);
    expect([Math.round(height), Math.round(y)]).toEqual([Math.round(cell.height), Math.round(cell.y)]);
    expect(look.resize).toBe('none');
    expect(look.overflow).toBe('hidden');
    expect(look.off).toBeLessThanOrEqual(3);
    expect(look.font).toBe(await spreadsheet.cell(3, 3).evaluate((el) => getComputedStyle(el).fontFamily));
    // As high as the Name Box beside it
    expect((await box(field(spreadsheet))).height).toBe((await box(spreadsheet.shadow('.name-box'))).height);
    // Its text too, whether it is edited or not
    await page.keyboard.press('Escape');
    for (const focused of [false, true]) {
      if (focused) await field(spreadsheet).focus();
      const bar = await lookOf(field(spreadsheet));
      expect(bar.overflow).toBe('hidden');
      expect(bar.off).toBeLessThanOrEqual(3);
    }
  });

  test('grows to half of the grid at most, upwards at its end', async ({ spreadsheet, page }) => {
    await spreadsheet.clickCell(0, 0);
    await page.keyboard.press('Control+End');
    await page.keyboard.press('F2');
    for (let i = 0; i < 30; i++) {
      await page.keyboard.type(`${i}`);
      await page.keyboard.press('Alt+Enter');
    }
    const grid = await spreadsheet.grid.evaluate((el) => ({ top: el.getBoundingClientRect().top, height: el.clientHeight }));
    const editor = await box(spreadsheet.editor);
    expect(editor.height).toBeCloseTo(grid.height / 2, 0);
    expect(editor.y + editor.height).toBeLessThanOrEqual(grid.top + grid.height + 1);
    // The line with the caret is in view
    expect(await spreadsheet.editor.evaluate((el) => el.scrollHeight - el.clientHeight - el.scrollTop)).toBeLessThanOrEqual(1);
  });

  test('the formula bar has one line, and all of them over the grid while it is edited', async ({ spreadsheet, page }) => {
    await onHost(spreadsheet, (el) => el.setData(new Map(el.getData()).set('2:1', { rawValue: 'a\nb\nc\nd\ne', displayValue: '', type: 'text' })));
    await spreadsheet.clickCell(2, 1);
    const grid = await box(spreadsheet.grid);
    await expect(field(spreadsheet)).toHaveValue('a\nb\nc\nd\ne');
    const { height } = await box(field(spreadsheet));
    expect(height).toBeLessThan(36);
    await field(spreadsheet).click();
    const open = await box(field(spreadsheet));
    expect(open.height).toBeGreaterThan(60);
    expect(await box(spreadsheet.grid)).toEqual(grid);
    // Nothing of the grid is over it
    expect(await field(spreadsheet).evaluate((el) => {
      const { left, bottom } = el.getBoundingClientRect();
      return (el.getRootNode() as ShadowRoot).elementFromPoint(left + 40, bottom - 6) === el;
    })).toBe(true);
    const { violations } = await new AxeBuilder({ page }).include('y11n-spreadsheet').analyze();
    expect(violations.map((v) => v.id)).toEqual([]);
    await page.keyboard.press('Control+End');
    await page.keyboard.press('Alt+Enter');
    await page.keyboard.type('f');
    await page.keyboard.press('Control+Z');
    await expect(field(spreadsheet)).toHaveValue(/^a\nb\nc\nd\ne\n?$/);
    await page.keyboard.press('Escape');
    await page.keyboard.press('Control+End');
    await page.keyboard.press('Alt+Enter');
    await page.keyboard.type('g');
    await page.keyboard.press('Enter');
    expect(await raw(spreadsheet, '2:1')).toBe('a\nb\nc\nd\ne\ng');
    await spreadsheet.clickCell(1, 1);
    expect((await box(field(spreadsheet))).height).toBe(height);
    // Tab leaves it, as an input
    await field(spreadsheet).focus();
    await page.keyboard.press('Tab');
    await expect(field(spreadsheet)).not.toBeFocused();
  });

  test('pastes lines into both fields, and one copied cell without its line end', async ({ spreadsheet, page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    const copy = (text: string) => page.evaluate((t) => navigator.clipboard.writeText(t), text);
    await spreadsheet.clickCell(5, 0);
    await page.keyboard.press('F2');
    await page.keyboard.press('Control+A');
    await copy('x\ny');
    await page.keyboard.press('Control+V');
    await expect(spreadsheet.editor).toHaveValue('x\ny');
    await page.keyboard.press('Enter');
    expect(await raw(spreadsheet, '5:0')).toBe('x\ny');
    await field(spreadsheet).click();
    await copy('12\n');
    await page.keyboard.press('Control+A');
    await page.keyboard.press('Control+V');
    await expect(field(spreadsheet)).toHaveValue('12');
    await page.keyboard.press('Control+Z');
    await expect(field(spreadsheet)).toHaveValue('');
  });

  test('an input method keeps its keys, and Enter commits after it', async ({ spreadsheet, page }) => {
    await spreadsheet.clickCell(6, 0);
    await page.keyboard.press('F2');
    const client = await page.context().newCDPSession(page);
    await client.send('Input.imeSetComposition', { text: 'にほ', selectionStart: 2, selectionEnd: 2 });
    await client.send('Input.dispatchKeyEvent', { type: 'rawKeyDown', key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 229 });
    await expect(spreadsheet.editor).toBeVisible();
    await expect(spreadsheet.editor).toHaveValue('にほ');
    await client.send('Input.insertText', { text: '日本' });
    await expect(spreadsheet.editor).toHaveValue('日本');
    await page.keyboard.press('Enter');
    expect(await raw(spreadsheet, '6:0')).toBe('日本');
  });

  test('a formula on several lines takes references from arrows and the pointer', async ({ spreadsheet, page }) => {
    await spreadsheet.clickCell(8, 3);
    await page.keyboard.type('=SUM(');
    await page.keyboard.press('Alt+Enter');
    await spreadsheet.cell(1, 1).click();
    await page.keyboard.type(',');
    await page.keyboard.press('Alt+Enter');
    await page.keyboard.press('ArrowLeft');
    await expect(spreadsheet.editor).toHaveValue('=SUM(\nB2,\nC9');
    await page.keyboard.type(')');
    await page.keyboard.press('Enter');
    expect(await raw(spreadsheet, '8:3')).toBe('=SUM(\nB2,\nC9)');
    await expect(spreadsheet.cell(8, 3)).toHaveText(/\d/);
  });

  test('works at 400% zoom and in forced colors, and the message of a refused value is below it', async ({ spreadsheet, page }) => {
    await page.setViewportSize({ width: 320, height: 420 });
    await page.emulateMedia({ forcedColors: 'active' });
    await onHost(spreadsheet, (el) => (el.validateCell = () => 'Not that'));
    await spreadsheet.clickCell(1, 0);
    await page.keyboard.type('a');
    for (const line of ['b', 'c']) {
      await page.keyboard.press('Alt+Enter');
      await page.keyboard.type(line);
    }
    await page.keyboard.press('Enter');
    const message = await box(spreadsheet.shadow('#editor-error'));
    const editor = await box(spreadsheet.editor);
    expect(Math.abs(message.y - editor.y - editor.height)).toBeLessThanOrEqual(1);
    await expect(spreadsheet.editor).toHaveAccessibleDescription('Not that');
    expect(await spreadsheet.editor.evaluate((el) => parseFloat(getComputedStyle(el).borderTopWidth))).toBeGreaterThan(0);
  });
});
