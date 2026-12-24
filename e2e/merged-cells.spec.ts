import AxeBuilder from '@axe-core/playwright';
import type { Locator } from '@playwright/test';
import { test, expect, type SpreadsheetPage } from './fixtures';

/** Merged cells, as they are used with a mouse, a keyboard and a screen reader. */

type Host = any;
type Range = [number, number, number, number];
const onHost = <T>(s: SpreadsheetPage, run: (el: Host) => T) => s.host.evaluate(run as (el: Element) => T);

/** 60 rows and 26 columns with their address in every cell, but for what merges cover. */
async function fill(spreadsheet: SpreadsheetPage, merges: Range[] = [], options: { frozen?: [number, number]; empty?: boolean } = {}) {
  await spreadsheet.host.evaluate(
    (el: Host, { merges, frozen, empty }) => {
      const covered = (r: number, c: number) => merges.some(([r1, c1, r2, c2]) => r >= r1 && r <= r2 && c >= c1 && c <= c2 && (r !== r1 || c !== c1));
      const cells = new Map();
      el.rows = 60;
      for (let r = 0; r < 60; r++) {
        for (let c = 0; c < 26; c++) {
          const rawValue = `${String.fromCharCode(65 + c)}${r + 1}`;
          if (!empty && !covered(r, c)) cells.set(`${r}:${c}`, { rawValue, displayValue: rawValue, type: 'text' });
        }
      }
      el.setData(cells);
      if (frozen) el.freezePanes(...frozen);
      for (const [r1, c1, r2, c2] of merges) el.mergeCells({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });
    },
    { merges, ...options }
  );
}

const live = (s: SpreadsheetPage) => s.shadow('[role="log"]');
const spoken = (s: SpreadsheetPage) => s.shadow('.ls-wrapper > [role="status"].sr-only');
const violations = async (s: SpreadsheetPage) => {
  const { violations } = await new AxeBuilder({ page: s.page }).include('y11n-spreadsheet').analyze();
  return violations.map((v) => `${v.id}: ${v.nodes.map((n) => n.target.join(' ')).join(', ')}`);
};
const boxOf = async (l: Locator) => {
  const { x, y, width, height } = (await l.boundingBox())!;
  return { left: x, top: y, right: x + width, bottom: y + height };
};
const scroll = async (s: SpreadsheetPage, top: number, left: number) => {
  await s.grid.evaluate((el, [top, left]) => {
    // Exactly there, not at the start of a row
    el.style.scrollSnapType = 'none';
    el.scrollTop = top;
    el.scrollLeft = left;
  }, [top, left]);
  await s.host.evaluate((el: Host) => new Promise((r) => requestAnimationFrame(() => el.updateComplete.then(r))));
};
const near = (a: number, b: number) => expect(Math.abs(a - b), `${a} is ${b}`).toBeLessThanOrEqual(1.5);
/** The key of the cell that is seen at a point of the page. */
const seenAt = (s: SpreadsheetPage, x: number, y: number) =>
  s.host.evaluate((el: Host, [x, y]) => el.shadowRoot.elementFromPoint(x, y)?.closest('.ls-cell')?.dataset.key, [x, y]);

test.describe('Merged cells', () => {
  test('are made, walked, edited and taken apart with the keyboard alone', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await spreadsheet.clickCell(1, 1);
    await page.keyboard.press('Shift+ArrowRight');
    await page.keyboard.press('Shift+ArrowDown');
    const choose = async (name: string) => {
      await page.keyboard.press('Shift+F10');
      const entry = page.getByRole('menuitem', { name });
      await expect(entry).toBeVisible();
      for (let i = 0; i < 40 && !(await entry.evaluate((el) => el.matches(':focus'))); i++) await page.keyboard.press('ArrowDown');
      await page.keyboard.press('Enter');
    };
    await choose('Merge & center');
    const dialog = page.getByRole('alertdialog', { name: 'Merge these cells?' });
    await expect(dialog).toContainText('3 other values will be cleared');
    await expect(dialog.getByRole('button', { name: 'Cancel' })).toBeFocused();
    expect(await violations(spreadsheet)).toEqual([]);
    for (let i = 0; i < 5; i++) await page.keyboard.press('Tab');
    expect(await onHost(spreadsheet, (el) => el.shadowRoot.activeElement.localName)).toBe('y11n-merge-dialog');
    await page.keyboard.press('Escape');
    await expect(dialog).toHaveCount(0);
    await expect(spreadsheet.cell(2, 2)).toBeFocused();
    await expect(live(spreadsheet)).toHaveText('The cells were not changed');

    await choose('Merge & center');
    await dialog.getByRole('button', { name: 'Merge', exact: true }).press('Enter');
    const cell = spreadsheet.cell(1, 1);
    await expect(cell).toBeFocused();
    await expect(cell).toHaveAttribute('aria-colspan', '2');
    await expect(cell).toHaveAttribute('aria-rowspan', '2');
    await expect(live(spreadsheet)).toHaveText('Merged B2 to C3');
    await expect(spoken(spreadsheet)).toHaveText('B2: B2, merged B2 to C3');
    expect(await violations(spreadsheet)).toEqual([]);

    // Out on the far side, and back in the row it came from
    await page.keyboard.press('ArrowRight');
    await expect(spreadsheet.cell(1, 3)).toBeFocused();
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('ArrowLeft');
    await expect(cell).toBeFocused();
    await page.keyboard.press('ArrowLeft');
    await expect(spreadsheet.cell(2, 0)).toBeFocused();
    await page.keyboard.press('ArrowRight');

    await page.keyboard.type('Title');
    const [editor, merged] = [await boxOf(spreadsheet.editor), await boxOf(cell)];
    near(editor.right - editor.left, merged.right - merged.left);
    near(editor.bottom - editor.top, merged.bottom - merged.top);
    await page.keyboard.press('Enter');
    await expect(spreadsheet.cell(3, 1)).toBeFocused();
    await expect(cell).toContainText('Title');

    await page.keyboard.press('ArrowUp');
    await choose('Unmerge cells');
    await expect(cell).toBeFocused();
    await expect(cell).not.toHaveAttribute('aria-colspan');
    await expect(spreadsheet.cell(2, 2)).toBeVisible();
    await page.keyboard.press('Control+z');
    await page.keyboard.press('Control+z');
    await page.keyboard.press('Control+z');
    await expect(spreadsheet.cell(2, 2)).toContainText('C3');
    await expect(cell).toContainText('B2');
  });

  test('cover exactly the cells they are made of', async ({ spreadsheet }) => {
    await fill(spreadsheet, [[1, 1, 3, 2], [5, 0, 5, 3]]);
    await onHost(spreadsheet, (el) => {
      el.setColumnWidth(2, 160);
      el.setRowHeight(2, 50);
      el.hideRows(3, 1);
    });
    const cell = await boxOf(spreadsheet.cell(1, 1));
    const [above, beside, below] = [await boxOf(spreadsheet.cell(0, 2)), await boxOf(spreadsheet.cell(2, 3)), await boxOf(spreadsheet.cell(4, 1))];
    near(cell.right, above.right);
    near(cell.right, beside.left);
    near(cell.bottom, beside.bottom);
    near(cell.bottom, below.top);
    near((await boxOf(spreadsheet.cell(5, 0))).right, (await boxOf(spreadsheet.cell(4, 3))).right);
    await expect(spreadsheet.cell(1, 1)).toHaveAttribute('aria-rowspan', '2');
  });

  test('leave nothing behind where all of their rows or columns are hidden', async ({ spreadsheet }) => {
    const merges: Range[] = [[3, 1, 3, 2], [5, 0, 7, 0], [6, 2, 7, 3], [0, 4, 1, 4], [9, 5, 9, 6]];
    for (const frozen of [[0, 0], [5, 5]] as Array<[number, number]>) {
      await fill(spreadsheet, merges, { frozen });
      await onHost(spreadsheet, (el) => {
        el.hideRows(3, 1);
        el.hideColumns(4, 3);
        el.setFilter({ start: { row: 4, col: 0 }, end: { row: 12, col: 1 } });
        el.setColumnFilter(1, ['B9', 'B10', 'B11']);
      });
      const hidden = [3, 5, 6, 7, 11, 12];
      const drawn = await onHost(spreadsheet, (el) => {
        const cells = [...el.shadowRoot.querySelectorAll('.ls-cell')] as HTMLElement[];
        return { rows: [...new Set(cells.map((c) => Number(c.dataset.row)))], cols: [...new Set(cells.map((c) => Number(c.dataset.col)))] };
      });
      expect(drawn.rows.filter((row) => hidden.includes(row))).toEqual([]);
      expect(drawn.cols.filter((col) => col >= 4 && col <= 6)).toEqual([]);
      const said = await spreadsheet.shadow('.ls-grid').ariaSnapshot();
      expect(said).toContain('A9');
      expect(said).not.toMatch(/\b(B4|A6|C7|E1|F10)\b/);
      // The rows below are where rows of the default height put them
      const [first, last] = [await boxOf(spreadsheet.cell(0, 0)), await boxOf(spreadsheet.cell(13, 0))];
      near(last.top - first.top, (13 - hidden.length) * (first.bottom - first.top));
    }
  });

  test('keep the focus when their first row or column is hidden or shown', async ({ spreadsheet, page }) => {
    await fill(spreadsheet, [[1, 1, 2, 2]]);
    await spreadsheet.clickCell(1, 1);
    await expect(spreadsheet.cell(1, 1)).toBeFocused();
    const focused = () =>
      onHost(spreadsheet, (el) => {
        const { row, col } = el.shadowRoot.activeElement?.dataset ?? {};
        return `${row}:${col}`;
      });
    const steps: Array<[(el: Host) => void, string]> = [
      [(el) => el.hideRows(1), '2:1'],
      [(el) => el.unhideRows(1), '1:1'],
      [(el) => el.hideColumns(1), '1:2'],
      [(el) => el.applyRemote({ id: 'ann:1', sequenced: false, ops: [{ type: 'setHidden', sheet: el.getWorkbook().sheets[0].id, axis: 'row', ranges: [[1, 1]] }] }), '2:2'],
      [(el) => el.unhideColumns(1), '2:1'],
      [(el) => el.applyRemote({ id: 'ann:1', sequenced: false, ops: [{ type: 'setHidden', sheet: el.getWorkbook().sheets[0].id, axis: 'row', ranges: [] }] }), '1:1'],
    ];
    for (const [step, key] of steps) {
      await onHost(spreadsheet, step);
      await expect.poll(focused).toBe(key);
    }
    await page.keyboard.press('ArrowDown');
    await expect(spreadsheet.cell(3, 1)).toBeFocused();
  });

  test('stay in place over the edge of frozen cells', async ({ spreadsheet }) => {
    // Across both edges, across each of them, and one that scrolls
    await fill(spreadsheet, [[0, 1, 3, 4], [5, 0, 7, 3], [0, 6, 4, 7], [9, 4, 12, 6]], { frozen: [2, 2] });
    const check = async (row: number, col: number, last: [number, number]) => {
      const cell = await boxOf(spreadsheet.cell(row, col));
      const frozen = { bottom: (await boxOf(spreadsheet.cell(1, 0))).bottom, right: (await boxOf(spreadsheet.cell(4, 1))).right };
      // Up to the line of its last row and column, or the edge once they are under it
      const [bottom, right] = [await boxOf(spreadsheet.shadow(`[data-header-row="${last[0]}"]`)), await boxOf(spreadsheet.shadow(`[data-header-col="${last[1]}"]`))];
      near(cell.bottom, row < 2 ? Math.max(frozen.bottom, bottom.bottom) : bottom.bottom);
      near(cell.right, col < 2 ? Math.max(frozen.right, right.right) : right.right);
    };
    for (const [top, left] of [[0, 0], [30, 130], [70, 250], [100, 420]]) {
      await scroll(spreadsheet, top, left);
      await check(0, 1, [3, 4]);
      await check(5, 0, [7, 3]);
      // What is right of the frozen columns and below the frozen rows is not covered by any of them
      const corner = await boxOf(spreadsheet.cell(1, 0));
      const right = (await boxOf(spreadsheet.shadow('[data-header-col="1"]'))).right;
      const seen = await seenAt(spreadsheet, right + 60, corner.bottom + 100);
      expect(seen).toBeTruthy();
      expect(seen).not.toBe('0:1');
    }
    // Slid under the frozen rows, a cell in the frozen columns doesn't cover them
    await scroll(spreadsheet, 180, 0);
    const corner = await boxOf(spreadsheet.cell(1, 0));
    expect(await seenAt(spreadsheet, corner.left + 20, corner.bottom - 8)).toBe('1:0');
    expect(await seenAt(spreadsheet, corner.right + 20, corner.bottom - 8)).toBe('0:1');
  });

  test('are drawn when they start outside the view', async ({ spreadsheet, page }) => {
    await fill(spreadsheet, [[2, 1, 45, 2], [20, 3, 20, 24]]);
    await scroll(spreadsheet, 18 * 28, 900);
    await expect(spreadsheet.cell(20, 3)).toBeInViewport();
    await scroll(spreadsheet, 25 * 28, 0);
    await expect(spreadsheet.cell(2, 1)).toBeInViewport();
    const [cell, last] = [await boxOf(spreadsheet.cell(2, 1)), await boxOf(spreadsheet.shadow('[data-header-row="30"]'))];
    expect(cell.bottom).toBeGreaterThan(last.bottom);
    await page.mouse.click(cell.left + 30, last.top + 5);
    await expect(spreadsheet.cell(2, 1)).toBeFocused();
    await expect(spreadsheet.shadow('y11n-formula-bar input').first()).toHaveValue('B3');
  });

  test('grow a selection drawn with the pointer, and are filled along', async ({ spreadsheet, page }) => {
    await fill(spreadsheet, [[2, 1, 3, 2]]);
    await spreadsheet.cell(0, 2).hover();
    await page.mouse.down();
    await spreadsheet.cell(2, 1).hover({ position: { x: 150, y: 10 } });
    await page.mouse.up();
    expect(await onHost(spreadsheet, (el) => el.getSelection().range)).toEqual({ start: { row: 0, col: 1 }, end: { row: 3, col: 2 } });
    await spreadsheet.clickCell(2, 1);
    const handle = await boxOf(spreadsheet.shadow('.ls-fill-handle'));
    const cell = await boxOf(spreadsheet.cell(2, 1));
    expect(Math.abs(handle.right - cell.right)).toBeLessThan(8);
    await page.mouse.move(handle.left + 3, handle.top + 3);
    await page.mouse.down();
    await spreadsheet.cell(7, 2).hover();
    await page.mouse.up();
    expect(await onHost(spreadsheet, (el) => el.getMergedRanges().map((r: Host) => r.start.row))).toEqual([2, 4, 6]);
    await expect(spreadsheet.cell(6, 1)).toHaveAttribute('aria-rowspan', '2');
  });

  test('are offered by a toolbar, which leaves the focus in the grid', async ({ spreadsheet, page }) => {
    await fill(spreadsheet, [], { empty: true });
    await onHost(spreadsheet, (el) => {
      const toolbar = document.createElement('y11n-toolbar') as Host;
      toolbar.target = el;
      toolbar.items = 'merge';
      el.before(toolbar);
    });
    await spreadsheet.clickCell(1, 1);
    await page.keyboard.press('Shift+ArrowRight');
    const button = page.locator('y11n-toolbar').getByRole('button', { name: 'Merge cells' });
    await button.click();
    await page.getByRole('menuitem', { name: 'Merge & center' }).click();
    await expect(spreadsheet.cell(1, 1)).toHaveAttribute('aria-colspan', '2');
    await expect(spreadsheet.cell(1, 1)).toBeFocused();
    await onHost(spreadsheet, (el) => el.setSheetProtection('Sheet1', {}));
    await expect(button).toBeDisabled();
  });

  test('show what they hide, in forced colours too, and pass axe', async ({ spreadsheet, page }) => {
    await fill(spreadsheet, [[1, 1, 2, 3]]);
    await onHost(spreadsheet, (el) => el.fromCSV('under', { start: { row: 2, col: 2 } }));
    await spreadsheet.clickCell(1, 1);
    await expect(spoken(spreadsheet)).toHaveText('B2: B2, merged B2 to D3, hides 1 value');
    expect(await violations(spreadsheet)).toEqual([]);
    const mark = spreadsheet.shadow('.ls-hides-mark');
    await expect(mark).toBeVisible();
    await page.emulateMedia({ forcedColors: 'active' });
    const [edge, ground] = await mark.evaluate((el) => [getComputedStyle(el).borderBottomColor, getComputedStyle(el.parentElement!).backgroundColor]);
    expect(edge).not.toBe(ground);
    expect(await violations(spreadsheet)).toEqual([]);
  });

  test('fit a window 320 px wide', async ({ spreadsheet, page }) => {
    await page.setViewportSize({ width: 320, height: 640 });
    await fill(spreadsheet, [[0, 0, 0, 7]]);
    // Wider than the view: walking on goes past it, and its text stays where it starts
    await spreadsheet.cell(0, 0).click({ position: { x: 20, y: 10 } });
    await page.keyboard.press('ArrowRight');
    await expect(spreadsheet.cell(0, 8)).toBeFocused();
    await expect(spreadsheet.cell(0, 8)).toBeInViewport();
    await page.keyboard.press('ArrowLeft');
    await expect(spreadsheet.cell(0, 0)).toBeFocused();
    await expect(spreadsheet.cell(0, 0)).toBeInViewport();
    await spreadsheet.clickCell(1, 0);
    await page.keyboard.press('Shift+ArrowDown');
    await onHost(spreadsheet, (el) => void el.mergeSelection());
    const dialog = page.getByRole('alertdialog');
    await expect(dialog).toBeVisible();
    const over = await onHost(spreadsheet, (el) => {
      const box = el.shadowRoot.querySelector('y11n-merge-dialog').shadowRoot.querySelector('.dialog');
      return [box.scrollWidth - box.clientWidth, box.getBoundingClientRect().right];
    });
    expect(over[0]).toBeLessThanOrEqual(0);
    expect(over[1]).toBeLessThanOrEqual(320);
    for (const name of ['Merge', 'Cancel']) expect((await dialog.getByRole('button', { name, exact: true }).boundingBox())!.height).toBeGreaterThanOrEqual(24);
  });
});
