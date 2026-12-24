import { test, expect } from './fixtures';
import type { Page } from '@playwright/test';

// What a host that saves as the user works relies on (2.2.0): commitEdit()
// where a blur does not commit, cancelGestures() for drags in progress, popups
// that fit a small grid, and the bounds on what a stored workbook can make the
// grid render or compute.

const tabs = (page: Page) => page.locator('y11n-sheet-tabs');
const sheet = <T>(page: Page, fn: (el: any) => T) =>
  page.evaluate((source) => new Function('el', `return (${source})(el)`)(document.querySelector('y11n-spreadsheet')), fn.toString()) as Promise<T>;
const raw = (page: Page, key: string) =>
  page.evaluate((k) => (document.querySelector('y11n-spreadsheet') as any).getData().get(k)?.rawValue ?? '', key);

test.describe('commitEdit()', () => {
  test('commits a formula whose reference is being picked with the pointer', async ({ spreadsheet, page }) => {
    await spreadsheet.clickCell(0, 0);
    await page.keyboard.type('=1+');
    const target = (await spreadsheet.cell(2, 2).boundingBox())!;
    await page.mouse.move(target.x + 10, target.y + 10);
    await page.mouse.down();
    await expect(spreadsheet.editor).toHaveValue('=1+C3');
    // A host about to make the grid read-only, with the pointer still down
    await sheet(page, (el) => {
      el.commitEdit();
      el.readOnly = true;
    });
    await page.mouse.move(target.x + 120, target.y + 40, { steps: 3 });
    await page.mouse.up();
    expect(await raw(page, '0:0')).toBe('=1+C3');
    await expect(spreadsheet.editor).toBeHidden();
  });

  test('commits a formula whose reference was picked on another sheet', async ({ spreadsheet, page }) => {
    await sheet(page, (el) => el.addSheet('Data', { activate: false }));
    await spreadsheet.clickCell(0, 0);
    await page.keyboard.type('=');
    await tabs(page).locator('[role="tab"]', { hasText: 'Data' }).click();
    await spreadsheet.clickCell(1, 1);
    await expect(spreadsheet.editor).toHaveValue('=Data!B2');
    // Focus goes outside the grid (a host's Done button); the blur keeps the edit open for the pick
    await page.evaluate(() => {
      const done = document.createElement('button');
      done.textContent = 'Done';
      document.body.append(done);
      done.focus();
    });
    await sheet(page, (el) => {
      el.commitEdit();
      el.readOnly = true;
    });
    await expect(tabs(page).locator('[role="tab"][aria-selected="true"]')).toHaveText('Sheet1');
    expect(await raw(page, '0:0')).toBe('=Data!B2');
  });
});

test.describe('cancelGestures()', () => {
  test('ends a column resize drag: the preview goes back, and releasing changes nothing', async ({ spreadsheet, page }) => {
    let resizes = 0;
    await page.exposeFunction('onResize', () => resizes++);
    await sheet(page, (el) => el.addEventListener('column-resize', () => (window as any).onResize()));
    const box = (await spreadsheet.shadow('[data-resize-col="0"]').boundingBox())!;
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
    await page.mouse.down();
    await page.mouse.move(box.x + box.width / 2 + 60, box.y + box.height / 2, { steps: 5 });
    await expect.poll(async () => (await spreadsheet.cell(0, 0).boundingBox())?.width).toBeCloseTo(160, 0);
    await sheet(page, (el) => el.cancelGestures());
    // Back while the pointer is still held
    await expect.poll(async () => (await spreadsheet.cell(0, 0).boundingBox())?.width).toBeCloseTo(100, 0);
    await page.mouse.move(box.x + box.width / 2 + 90, box.y + box.height / 2, { steps: 3 });
    await page.mouse.up();
    await expect.poll(async () => (await spreadsheet.cell(0, 0).boundingBox())?.width).toBeCloseTo(100, 0);
    expect(resizes).toBe(0);
    expect(await sheet(page, (el) => el.getColumnWidths())).toEqual({});
  });

  test('ends a fill drag: releasing fills nothing', async ({ spreadsheet, page }) => {
    await sheet(page, (el) => el.setData(new Map([['0:0', { rawValue: '1', displayValue: '1', type: 'number' }]])));
    await spreadsheet.clickCell(0, 0);
    const handle = (await spreadsheet.shadow('.ls-fill-handle').boundingBox())!;
    await page.mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2);
    await page.mouse.down();
    const below = (await spreadsheet.cell(4, 0).boundingBox())!;
    await page.mouse.move(below.x + 10, below.y + 10, { steps: 5 });
    await sheet(page, (el) => el.cancelGestures());
    await page.mouse.up();
    expect(await raw(page, '3:0')).toBe('');
  });
});

test.describe('popups on a small grid', () => {
  test('the filter menu fits a five-row grid 200px wide, and OK and Cancel are reachable', async ({ page }) => {
    await page.goto('/');
    await page.evaluate(() => {
      document.body.innerHTML = '';
      const el = document.createElement('y11n-spreadsheet') as any;
      el.rows = 5;
      el.cols = 3;
      el.style.cssText = 'display:block;width:200px;height:190px';
      document.body.append(el);
      el.setData(
        new Map([
          ['0:0', { rawValue: 'Name', displayValue: 'Name', type: 'text' }],
          ['1:0', { rawValue: 'Ann', displayValue: 'Ann', type: 'text' }],
          ['2:0', { rawValue: 'Bob', displayValue: 'Bob', type: 'text' }],
        ])
      );
      el.setFilter({ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } });
    });
    const host = page.locator('y11n-spreadsheet');
    await host.locator('[data-row="0"][data-col="0"] .ls-filter-button').click();
    const menu = host.locator('.ls-filter-menu');
    await expect(menu).toBeVisible();
    const shell = (await host.locator('.ls-grid').boundingBox())!;
    const box = (await menu.boundingBox())!;
    expect(box.x).toBeGreaterThanOrEqual(shell.x - 0.5);
    expect(box.y).toBeGreaterThanOrEqual(shell.y - 0.5);
    expect(box.x + box.width).toBeLessThanOrEqual(shell.x + shell.width + 0.5);
    expect(box.y + box.height).toBeLessThanOrEqual(shell.y + shell.height + 0.5);
    // Both buttons by pointer, scrolling only the menu
    await menu.getByRole('button', { name: 'Cancel' }).click();
    await expect(menu).toBeHidden();
    await host.locator('[data-row="0"][data-col="0"] .ls-filter-button').click();
    await menu.getByRole('button', { name: 'OK' }).click();
    await expect(menu).toBeHidden();
  });
});

test.describe('bounded work for a stored workbook', () => {
  /** Load a workbook with a probe queued first; returns how late the probe ran, in ms */
  async function loadWithProbe(page: Page, workbook: unknown, budget: number | null) {
    return page.evaluate(
      ({ wb, ms }) =>
        new Promise<number>((resolve) => {
          const el = document.querySelector('y11n-spreadsheet') as any;
          el.calcBudget = ms;
          const queued = performance.now();
          setTimeout(() => resolve(performance.now() - queued), 0);
          el.loadWorkbook(wb);
        }),
      { wb: workbook, ms: budget }
    );
  }

  const costly = () => {
    const cells: Record<string, { rawValue: string }> = {};
    for (let r = 0; r < 600; r++) cells[`${r}:0`] = { rawValue: '=SUM(SEQUENCE(300000))' };
    return { format: 'y11n-workbook', version: 1, sheets: [{ id: 'a', name: 'Sheet1', rows: 600, cols: 2, cells }] };
  };

  test('a costly workbook takes over a second without calc-budget, and under 1.5 s with 1000', async ({ spreadsheet, page }) => {
    void spreadsheet;
    const unbounded = await loadWithProbe(page, costly(), null);
    expect(unbounded).toBeGreaterThan(1000);
    const bounded = await loadWithProbe(page, costly(), 1000);
    expect(bounded).toBeLessThan(1500);
    await expect(page.locator('y11n-spreadsheet').locator('[role="log"]')).toContainText('Calculation took too long');
  });

  test('frozen panes past the viewport render only what is on screen', async ({ spreadsheet, page }) => {
    void spreadsheet;
    const workbook = {
      format: 'y11n-workbook',
      version: 1,
      sheets: [{ id: 'a', name: 'Sheet1', rows: 1048576, cols: 16384, cells: {}, frozenRows: 1000000, frozenCols: 16000 }],
    };
    const late = await loadWithProbe(page, workbook, 1000);
    expect(late).toBeLessThan(1500);
    const cells = await page.evaluate(
      () => document.querySelector('y11n-spreadsheet')!.shadowRoot!.querySelectorAll('[data-row][data-col]').length
    );
    expect(cells).toBeLessThan(2000);
  });
});

test.describe('A click on the page while something of the grid is open', () => {
  const open: Record<string, (page: Page) => Promise<unknown>> = {
    'the Insert menu': (page) => page.keyboard.press('Alt+Shift+KeyN'),
    'the cell menu': (page) => page.locator('[data-row="2"][data-col="1"]').click({ button: 'right' }),
    'the Format cells dialog': (page) => page.keyboard.press('Control+1'),
    'the filter menu': async (page) => {
      await sheet(page, (el) => el.setFilter({ start: { row: 2, col: 0 }, end: { row: 5, col: 1 } }));
      await page.keyboard.press('Alt+ArrowDown');
    },
    'the name manager': (page) => page.keyboard.press('Control+F3'),
  };
  for (const [name, show] of Object.entries(open)) {
    test(`is a click where the page is scrolled to, with ${name}`, async ({ spreadsheet, page }) => {
      await sheet(page, () => {
        document.body.insertAdjacentHTML('beforeend', '<div style="height: 500px"></div><button id="save" onclick="this.textContent += \'d\'">Save</button><div style="height: 900px"></div>');
      });
      await spreadsheet.clickCell(2, 1);
      await expect(spreadsheet.cell(2, 1)).toBeFocused();
      await show(page);
      await expect.poll(() => sheet(page, (el) => el.shadowRoot.activeElement?.matches('.ls-cell') === false)).toBe(true);
      await page.evaluate(() => {
        scrollTo(0, 700);
        (window as any).focused = [];
        document.addEventListener('focusin', (e) => (window as any).focused.push((e.target as HTMLElement).id));
      });
      const box = (await page.locator('#save').boundingBox())!;
      const top = await page.evaluate(() => scrollY);
      await page.mouse.move(box.x + 5, box.y + 5);
      await page.mouse.down();
      await page.waitForTimeout(60);
      await page.mouse.up();
      await expect(page.locator('#save')).toHaveText('Saved');
      expect(await page.evaluate(() => [scrollY, (window as any).focused])).toEqual([top, ['save']]);
    });
  }

  test('a dialog that closes gives the focus to what opened it, and to nothing else', async ({ spreadsheet, page }) => {
    await sheet(page, (el) => {
      el.rows = 200;
      document.body.insertAdjacentHTML('afterbegin', '<button id="open">Format</button>');
      document.querySelector<HTMLElement>('#open')!.onclick = () => void el.openFormatDialog();
    });
    await spreadsheet.clickCell(2, 1);
    await spreadsheet.grid.evaluate((grid) => (grid.scrollTop = 28 * 100));
    await page.locator('#open').click();
    await expect(page.getByRole('dialog')).toBeVisible();
    await expect.poll(() => sheet(page, (el) => el.shadowRoot.activeElement?.localName)).toBe('y11n-format-dialog');
    await page.evaluate(() => {
      (window as any).focused = [];
      document.addEventListener('focusin', (e) => (window as any).focused.push((e.target as HTMLElement).id));
    });
    const top = await spreadsheet.grid.evaluate((grid) => grid.scrollTop);
    await page.keyboard.press('Escape');
    await expect(page.locator('#open')).toBeFocused();
    expect(await page.evaluate(() => (window as any).focused)).toEqual(['open']);
    expect(await spreadsheet.grid.evaluate((grid) => grid.scrollTop)).toBe(top);
  });
});
