import { test, expect, type Page } from '@playwright/test';

/**
 * What becomes of keys, focus and what is open when a co-editor changes the
 * rows, columns or sheets under it: real keys in two grids co-editing
 * through a sequencer (e2e/collab-session/index.html).
 */

type Collab = { settle(): Promise<void>; sequencer: any; clients: Record<'a' | 'b', { grid: any; session: any; connection: any }> };

const cell = (page: Page, row: number, col: number, grid: 'a' | 'b' = 'a') => page.locator(`#${grid}`).locator(`[data-row="${row}"][data-col="${col}"]`);
const settle = (page: Page) => page.evaluate(() => (window as any).collab.settle());
const said = (page: Page) => page.locator('#a').locator('[role="log"]').first();
const field = (page: Page) => page.locator('#a').locator('y11n-formula-bar .formula-input');

/** Bo does something, and everyone hears of it. */
async function bo(page: Page, work: (grid: any) => void): Promise<void> {
  await page.evaluate(`(${work.toString()})(document.getElementById('b'))`);
  await settle(page);
}

/** What the grids and the server store: one text when they agree. */
async function stored(page: Page): Promise<Record<string, string>> {
  const all = await page.evaluate(() => {
    const { clients, sequencer } = (window as any).collab as Collab;
    return [clients.a.grid.getWorkbook(), clients.b.grid.getWorkbook(), sequencer.workbook()].map((w) =>
      JSON.stringify(w.sheets.map((s: any) => Object.fromEntries(Object.entries<any>(s.cells).map(([k, c]) => [k, c.rawValue]).sort())))
    );
  });
  expect(new Set(all).size).toBe(1);
  return JSON.parse(all[0])[0];
}

/** Where the focus of grid A is: a cell's key, a class or tag, or `body`. */
const focus = (page: Page) =>
  page.evaluate(() => {
    let active = document.activeElement as HTMLElement | null;
    while (active?.shadowRoot?.activeElement) active = active.shadowRoot.activeElement as HTMLElement;
    return active?.dataset.row !== undefined ? `${active.dataset.row}:${active.dataset.col}` : active?.className || active?.localName || 'body';
  });

test.beforeEach(async ({ page }) => {
  await page.goto('/e2e/collab-session/index.html');
  await page.waitForFunction(() => (window as any).collabReady === true);
});

const NOTHING = { '0:0': 'Item', '0:1': 'Qty', '1:0': 'Pen', '1:1': '12', '2:0': 'Cap', '2:1': '7', '4:1': '=SUM(B2:B3)' };

test.describe('keys after an edit ended with its cell', () => {
  test('go nowhere, until something is done on purpose', async ({ page }) => {
    await cell(page, 2, 0).click();
    await page.keyboard.type('Ink');
    await bo(page, (g) => g.deleteRows(2, 1));
    await page.keyboard.type(' blue Pen', { delay: 5 });
    for (const key of ['Backspace', 'Delete', 'Space', 'Shift+Space']) await page.keyboard.press(key);
    await settle(page);
    expect(await stored(page)).toEqual(NOTHING);
    expect(await focus(page)).toBe('2:0');
    await expect(said(page)).toContainText('Edit of A3 cancelled');
    await expect(said(page)).toContainText('ignored until');
    // The Enter that was to end the text ends this, and opens nothing
    await page.keyboard.press('Enter');
    await expect(page.locator('#a').locator('#editor')).not.toBeFocused();
    await page.keyboard.type('Net');
    await page.keyboard.press('Enter');
    await settle(page);
    expect((await stored(page))['2:0']).toBe('Net');
  });

  test('are said to be ignored where it can be seen, beside the active cell and as long as they are', async ({ page }) => {
    const note = page.locator('#a').locator('.ls-lost-note');
    const boxes = async () => {
      const [n, active, grid] = await Promise.all([note.boundingBox(), page.locator('#a').locator('.ls-cell[tabindex="0"]').boundingBox(), page.locator('#a').locator('.ls-grid').boundingBox()]);
      return { note: n!, active: active!, grid: grid! };
    };
    for (const [forcedColors, width] of [['none', 320], ['active', 320], ['none', 900]] as const) {
      await page.emulateMedia({ forcedColors });
      await page.setViewportSize({ width, height: 700 });
      const rows = await page.evaluate(() => (document.getElementById('a') as any).getViewport().endRow as number);
      for (const row of [6, rows - 1]) {
        await cell(page, row, 0).click();
        await page.keyboard.type('Ink');
        await expect(note).toHaveCount(0);
        await page.evaluate((r) => (document.getElementById('b') as any).deleteRows(r, 1), row);
        await settle(page);
        await page.keyboard.type('more');
        await expect(note).toContainText('What you type is ignored');
        const b = await boxes();
        // In the grid, whole, and not over the active cell
        expect(b.note.x).toBeGreaterThanOrEqual(b.grid.x);
        expect(b.note.x + b.note.width).toBeLessThanOrEqual(b.grid.x + b.grid.width);
        expect(b.note.y).toBeGreaterThanOrEqual(b.grid.y);
        expect(b.note.y + b.note.height).toBeLessThanOrEqual(b.grid.y + b.grid.height);
        expect(b.note.y >= b.active.y + b.active.height || b.note.y + b.note.height <= b.active.y).toBe(true);
        expect(await note.evaluate((el) => el.scrollWidth <= el.clientWidth && getComputedStyle(el).borderTopStyle)).toBe('solid');
        expect(await note.getAttribute('aria-hidden')).toBe('true');
        await page.keyboard.press('ArrowUp');
        await expect(note).toHaveCount(0);
      }
    }
  });

  for (const [name, release, at] of [
    ['an arrow key', (page: Page) => page.keyboard.press('ArrowRight'), '2:1'],
    ['Escape', (page: Page) => page.keyboard.press('Escape'), '2:0'],
    ['a click', (page: Page) => cell(page, 2, 0).click(), '2:0'],
    ['F2', (page: Page) => page.keyboard.press('F2'), null],
    ['leaving the grid', async (page: Page) => {
      await cell(page, 1, 1, 'b').click();
      await page.evaluate(() => (document.getElementById('a') as any).focus());
    }, '2:0'],
  ] as const) {
    test(`${name} ends that`, async ({ page }) => {
      await cell(page, 2, 0).click();
      await page.keyboard.type('Ink');
      await bo(page, (g) => g.deleteRows(2, 1));
      await page.keyboard.type(' blue');
      await release(page);
      await page.keyboard.type('x');
      await page.keyboard.press('Enter');
      await settle(page);
      expect((await stored(page))[at ?? '2:0']).toBe(at ? 'x' : 'Capx');
    });
  }

  test('go nowhere from the formula bar either', async ({ page }) => {
    for (const typed of ['Ink', '']) {
      await page.reload();
      await page.waitForFunction(() => (window as any).collabReady === true);
      await cell(page, 2, 0).click();
      await field(page).click();
      await page.keyboard.press('End');
      await page.keyboard.type(typed);
      await bo(page, (g) => g.deleteRows(2, 1));
      expect(await focus(page)).toBe('2:0');
      await page.keyboard.type(' blue');
      await page.keyboard.press('Enter');
      await settle(page);
      expect(await stored(page)).toEqual(NOTHING);
      await expect(said(page)).toContainText('Edit of A3 cancelled');
    }
  });

  test('go nowhere when the sheet went, whose text is said to be lost', async ({ page }) => {
    for (const where of ['cell', 'bar']) {
      await page.reload();
      await page.waitForFunction(() => (window as any).collabReady === true);
      await bo(page, (g) => g.addSheet('Notes'));
      await page.evaluate(() => (document.getElementById('a') as any).activateSheet('Notes'));
      await cell(page, 1, 1).click();
      if (where === 'bar') await field(page).click();
      await page.keyboard.type('some');
      await bo(page, (g) => g.removeSheet('Notes'));
      await page.keyboard.type(' text');
      await settle(page);
      expect((await stored(page))['1:1']).toBe('12');
      expect(await focus(page)).toMatch(/^\d+:\d+$/);
      await expect(said(page)).toContainText('Edit of B2 cancelled: Bo deleted the sheet Notes');
    }
  });

  test('with an input method', async ({ page, context }) => {
    const cdp = await context.newCDPSession(page);
    await cell(page, 2, 0).click();
    await page.keyboard.press('F2');
    await cdp.send('Input.imeSetComposition', { text: 'かん', selectionStart: 2, selectionEnd: 2 });
    await bo(page, (g) => g.deleteRows(2, 1));
    await cdp.send('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Process', windowsVirtualKeyCode: 229 });
    await cdp.send('Input.insertText', { text: '漢字' });
    await page.keyboard.type('kanji');
    await settle(page);
    expect(await stored(page)).toEqual(NOTHING);
  });

  test('when a reload drops it, which says so beside the change that was not made', async ({ page }) => {
    await cell(page, 1, 0).click();
    await page.evaluate(() => (document.getElementById('a') as any).insertRowsAtSelection('above'));
    await cell(page, 2, 0).click();
    await page.keyboard.type('Ink');
    // Rows moved that A never heard of
    await page.evaluate(() => {
      const { clients, sequencer } = (window as any).collab as Collab;
      sequencer.rejectNext('DENIED', clients.a.connection.connectionId);
      sequencer.process();
      clients.b.grid.insertRows(0, 1);
      sequencer.process();
      clients.a.session.receive({ type: 'resync' });
    });
    await settle(page);
    expect(await focus(page)).toBe('2:0');
    await page.keyboard.type(' blue');
    await settle(page);
    expect((await stored(page))['2:0']).toBe('Pen');
    await expect(said(page)).toContainText('Edit of A3 cancelled: the workbook was reloaded');
    await expect(said(page)).toContainText('Inserting or deleting rows or columns: not done');
  });
});

test.describe('what is open over the grid', () => {
  const inGrid = (page: Page, selector: string) => page.locator('#a').locator(selector);

  test('a comment being typed stays with its cell, and the caret where it was', async ({ page }) => {
    await cell(page, 2, 0).click();
    await page.keyboard.press('Shift+F2');
    await expect(inGrid(page, '#comment-text')).toBeFocused();
    await page.keyboard.type('Which');
    await bo(page, (g) => g.insertRows(0, 2));
    await page.keyboard.type(' one?');
    await expect(inGrid(page, '#comment-text')).toHaveValue('Which one?');
    await page.keyboard.press('Control+Enter');
    await settle(page);
    expect(await page.evaluate(() => (document.getElementById('b') as any).getComments().map((c: any) => [c.cell.row, c.text]))).toEqual([[4, 'Which one?']]);
  });

  test('a comment whose cell is deleted is said to be lost, and what is typed on goes nowhere', async ({ page }) => {
    await cell(page, 2, 0).click();
    await page.keyboard.press('Shift+F2');
    await expect(inGrid(page, '#comment-text')).toBeFocused();
    await page.keyboard.type('Which');
    await bo(page, (g) => g.deleteRows(2, 1));
    await page.keyboard.type(' one?', { delay: 5 });
    await settle(page);
    await expect(said(page)).toContainText('Your unsent comment on A3 is lost');
    expect(await stored(page)).toEqual(NOTHING);
    expect(await focus(page)).toBe('2:0');
  });

  test('a rule goes to the cells it was asked for, with the references typed for it', async ({ page }) => {
    await cell(page, 1, 1).click();
    await page.keyboard.press('Shift+ArrowDown');
    await page.evaluate(() => void (document.getElementById('a') as any).openValidationDialog());
    await inGrid(page, '#validation-type').selectOption('custom');
    await inGrid(page, '#validation-formula').fill('=B2>');
    await bo(page, (g) => g.insertRows(0, 1));
    await expect(inGrid(page, '#validation-formula')).toHaveValue('=B3>');
    await page.keyboard.type('0');
    await page.keyboard.press('Enter');
    await settle(page);
    expect(await page.evaluate(() => (document.getElementById('b') as any).getValidations().map((v: any) => [v.formula1, v.ranges[0].start.row, v.ranges[0].end.row]))).toEqual([['=B3>0', 2, 3]]);
  });

  test('an own table that waited for the server leaves the text alone that is typed when it is made', async ({ page }) => {
    await cell(page, 0, 0).click();
    await page.evaluate(() => void (document.getElementById('a') as any).openTableDialog());
    await expect(inGrid(page, '#table-name')).toBeFocused();
    await page.keyboard.press('Enter');
    await expect(inGrid(page, 'y11n-table-dialog')).toHaveCount(0);
    await cell(page, 5, 4).click();
    await page.keyboard.type('Ink');
    await settle(page);
    await page.keyboard.type(' blue');
    await page.keyboard.press('Enter');
    await settle(page);
    expect(await page.evaluate(() => {
      const b = document.getElementById('b') as any;
      return [b.getTables().length, b.getSheetData(b.activeSheet).get('5:4')?.rawValue];
    })).toEqual([1, 'Ink blue']);
  });

  test('the filter menu stays with its column, and gives the focus to the grid when that is deleted', async ({ page }) => {
    await page.evaluate(() => (document.getElementById('a') as any).setFilter({ start: { row: 0, col: 0 }, end: { row: 3, col: 1 } }));
    await page.evaluate(() => (document.getElementById('a') as any).openFilterMenu(1));
    await expect(inGrid(page, '#filter-search')).toBeFocused();
    await page.keyboard.type('3');
    await bo(page, (g) => g.insertColumns(0, 1));
    await expect(inGrid(page, '#filter-search')).toBeFocused();
    await page.keyboard.type('0');
    await expect(inGrid(page, '#filter-search')).toHaveValue('30');
    await bo(page, (g) => g.deleteColumns(2, 1));
    await page.keyboard.type('7', { delay: 5 });
    await expect(inGrid(page, '.ls-filter-menu')).toHaveCount(0);
    expect(await focus(page)).toMatch(/^\d+:\d+$/);
    expect(Object.values(await stored(page))).not.toContain('7');
    await expect(inGrid(page, '#editor')).not.toBeFocused();
  });
});
