import AxeBuilder from '@axe-core/playwright';
import type { Page } from '@playwright/test';
import { test, expect, type SpreadsheetPage } from './fixtures';

/** Rows of different heights: fitted to their text, dragged, set in the dialog, and moving among them. */

type Host = any;
const onHost = <T>(s: SpreadsheetPage, run: (el: Host) => T) => s.host.evaluate(run as (el: Element) => T);
const violations = async (s: SpreadsheetPage) => {
  const { violations } = await new AxeBuilder({ page: s.page }).include('y11n-spreadsheet').analyze();
  return violations.map((v) => `${v.id}: ${v.nodes.map((n) => n.target.join(' ')).join(', ')}`);
};
const menu = (page: Page) => page.getByRole('menu');
const frames = (page: Page) => page.evaluate(() => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(() => setTimeout(done)))));

/** 400 rows; every third one has text that wraps, of growing length. */
async function fill(s: SpreadsheetPage, more: (el: Host) => void = () => {}) {
  await onHost(s, (el) => {
    el.rows = 400;
    const data = new Map();
    for (let r = 0; r < 400; r++) {
      const text = r % 3 === 1 ? 'Several words that do not fit on one line. '.repeat(1 + ((r * 7) % 5)) : `row ${r + 1}`;
      data.set(`${r}:0`, { rawValue: text, displayValue: text, type: 'text', ...(r % 3 === 1 ? { format: { wrap: true } } : {}) });
    }
    el.setData(data);
  });
  await onHost(s, more);
  await s.clickCell(0, 0);
  await frames(s.page);
}

/** Texts drawn that don't fit in their cell, and rows whose header has another height. */
const cut = (s: SpreadsheetPage) =>
  onHost(s, (el) =>
    [...el.shadowRoot.querySelectorAll('.ls-cell[data-col="0"]')].flatMap((cell: HTMLElement) => {
      const text = cell.querySelector<HTMLElement>('.cell-text')!;
      const header = el.shadowRoot.querySelector(`[data-header-row="${cell.dataset.row}"]`);
      const ok = text.scrollHeight <= cell.clientHeight + 1 && header.offsetHeight === cell.offsetHeight && header.offsetTop === cell.offsetTop;
      return ok ? [] : [`${cell.dataset.row}: ${text.scrollHeight} in ${cell.clientHeight}, header ${header.offsetHeight}`];
    })
  );

/** Whether the active cell is in view as a whole, or fills the view. */
const activeInView = (s: SpreadsheetPage) =>
  onHost(s, (el) => {
    const grid = el.shadowRoot.querySelector('.ls-grid');
    const cell = el.shadowRoot.querySelector('.active-cell')?.getBoundingClientRect();
    if (!cell || el.shadowRoot.activeElement !== el.shadowRoot.querySelector('.active-cell')) return false;
    const top = grid.getBoundingClientRect().top + el.shadowRoot.querySelector('.ls-corner-header').offsetHeight;
    const bottom = grid.getBoundingClientRect().top + grid.clientHeight;
    return cell.height > bottom - top ? cell.top < bottom && cell.bottom > top : cell.top >= top - 1 && cell.bottom <= bottom + 1;
  });

test.describe('Row heights', () => {
  test('fits rows to their wrapped text, also with the reader’s own spacing', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    expect(await cut(spreadsheet)).toEqual([]);
    const before = await onHost(spreadsheet, (el) => el.getRowHeight(1));
    expect(before).toBeGreaterThan(28);
    // WCAG 1.4.12: what a reader's style sheet sets
    await page.addStyleTag({ content: '* { line-height: 1.5 !important; letter-spacing: 0.12em !important; word-spacing: 0.16em !important; }' });
    await expect.poll(() => onHost(spreadsheet, (el) => el.getRowHeight(1))).toBeGreaterThan(before);
    await frames(page);
    expect(await cut(spreadsheet)).toEqual([]);
    // Typing, and a narrower column
    await onHost(spreadsheet, (el) => el.setColumnWidth(0, 70));
    await frames(page);
    expect(await cut(spreadsheet)).toEqual([]);
    expect(await onHost(spreadsheet, (el) => el.getRowHeights())).toEqual({});
  });

  test('keeps the active cell in view with every key that moves it', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    const keys = ['Control+End', 'PageUp', 'PageUp', 'ArrowUp', 'ArrowUp', 'Control+Home', 'PageDown', 'PageDown', 'ArrowDown', 'ArrowDown', 'ArrowDown', 'ArrowDown', 'Control+ArrowDown', 'Control+ArrowUp'];
    for (const key of keys) {
      await page.keyboard.press(key);
      await expect.poll(() => activeInView(spreadsheet), key).toBe(true);
      await frames(page);
      expect(await activeInView(spreadsheet), key).toBe(true);
      expect(await cut(spreadsheet), key).toEqual([]);
    }
  });

  test('scrolls by pixels without a jump when rows above the view get their height', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    const place = (r: number) => onHost(spreadsheet, (el) => {
      const grid = el.shadowRoot.querySelector('.ls-grid');
      const rows = [...el.shadowRoot.querySelectorAll('[data-header-row]')] as HTMLElement[];
      const top = grid.getBoundingClientRect().top;
      return Object.fromEntries(rows.map((row) => [row.dataset.headerRow, Math.round(row.getBoundingClientRect().top - top)]));
    }).then((places) => places[r] as number | undefined);
    // Into the middle, where nothing was fitted yet, then up
    await spreadsheet.grid.evaluate((grid) => (grid.scrollTop = 6000));
    await frames(page);
    await spreadsheet.grid.hover({ position: { x: 300, y: 200 } });
    for (let i = 0; i < 12; i++) {
      const row = await onHost(spreadsheet, (el) => {
        const grid = el.shadowRoot.querySelector('.ls-grid').getBoundingClientRect();
        return Number(el.shadowRoot.elementFromPoint(grid.left + 40, grid.top + 150).closest('[data-header-row]').dataset.headerRow);
      });
      const before = (await place(row))!;
      await page.mouse.wheel(0, -90);
      await expect.poll(() => place(row).then((at) => at! - before)).toBe(90);
      await frames(page);
      expect((await place(row))! - before).toBe(90);
    }
    expect(await cut(spreadsheet)).toEqual([]);
  });

  test('leaves the view where it is when a co-editor resizes or hides rows above it', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await spreadsheet.grid.evaluate((grid) => (grid.scrollTop = 4000));
    await frames(page);
    const top = (row: string) => onHost(spreadsheet, (el) => Object.fromEntries(
      [...el.shadowRoot.querySelectorAll('[data-header-row]')].map((h: HTMLElement) => [h.dataset.headerRow, h.getBoundingClientRect().top])
    )).then((tops: Record<string, number>) => Math.round(tops[row]));
    const row = await onHost(spreadsheet, (el) => {
      const grid = el.shadowRoot.querySelector('.ls-grid').getBoundingClientRect();
      return el.shadowRoot.elementFromPoint(grid.left + 40, grid.top + 200).closest('[data-header-row]').dataset.headerRow as string;
    });
    const before = await top(row);
    let count = 0;
    const remote = (ops: string) => spreadsheet.host.evaluate((el: Host, [text, n]) => {
      const sheet = el.getWorkbook().sheets[0].id;
      el.applyRemote({ id: `other:${n}`, sequenced: false, source: 'user', applied: true, ops: JSON.parse(text).map((op: object) => ({ ...op, sheet })) });
    }, [ops, ++count] as const);
    await remote(JSON.stringify([{ type: 'setRowHeights', rows: [{ row: 0, height: 300 }, { row: 5, height: 90 }] }]));
    await frames(page);
    expect(await top(row)).toBe(before);
    await remote(JSON.stringify([{ type: 'setHidden', axis: 'row', ranges: [[10, 20]] }]));
    await frames(page);
    expect(await top(row)).toBe(before);
    expect(await onHost(spreadsheet, (el) => [el.getRowHeight(5), el.isRowHidden(12)])).toEqual([90, true]);
  });

  test('pages through a row taller than the view, which arrows don’t scroll about', async ({ spreadsheet, page }) => {
    await fill(spreadsheet, (el) => el.setRowHeights({ 2: 1500 }));
    await spreadsheet.clickCell(1, 0);
    await page.keyboard.press('ArrowDown');
    await frames(page);
    const scrolled = () => spreadsheet.grid.evaluate((grid) => Math.round(grid.scrollTop));
    const start = await scrolled();
    await page.keyboard.press('ArrowRight');
    await frames(page);
    expect(await scrolled()).toBe(start);
    let last = start;
    for (let i = 0; i < 2; i++) {
      await page.keyboard.press('PageDown');
      await frames(page);
      expect(await scrolled()).toBeGreaterThan(last);
      last = await scrolled();
      await expect(spreadsheet.cell(2, 1)).toHaveClass(/active-cell/);
    }
    for (let i = 0; i < 3; i++) await page.keyboard.press('PageDown');
    await frames(page);
    await expect(spreadsheet.cell(2, 1)).not.toHaveClass(/active-cell/);
    expect(await activeInView(spreadsheet)).toBe(true);
  });

  test('stops at rows only while all have one height', async ({ spreadsheet }) => {
    const snap = () => spreadsheet.grid.evaluate((grid) => getComputedStyle(grid).scrollSnapType);
    expect(await snap()).toBe('y mandatory');
    await onHost(spreadsheet, (el) => el.setRowHeight(3, 60));
    await expect.poll(snap).toBe('none');
    await onHost(spreadsheet, (el) => el.undo());
    await expect.poll(snap).toBe('y mandatory');
    // Another default is still one height, and the headers keep theirs
    await onHost(spreadsheet, (el) => el.setDefaultSizes({ rowHeight: 40 }));
    await expect(spreadsheet.cell(1, 0)).toHaveCSS('height', '40px');
    await expect(spreadsheet.shadow('[data-header-col="0"]')).toHaveCSS('height', '28px');
    expect(await snap()).toBe('y mandatory');
  });

  test('keeps frozen rows of any height in place and aligned', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await onHost(spreadsheet, (el) => {
      el.setRowHeight(0, 50);
      el.freezePanes(2, 1);
    });
    await frames(page);
    const top = (r: number) => onHost(spreadsheet, (el) => [...el.shadowRoot.querySelectorAll('[data-row][data-col="0"]')].map((c: HTMLElement) => [c.dataset.row, c.getBoundingClientRect().top] as const))
      .then((all) => Math.round(Number(new Map(all as Array<[string, number]>).get(String(r)))));
    const before = [await top(0), await top(1)];
    await page.keyboard.press('Control+End');
    await frames(page);
    expect([await top(0), await top(1)]).toEqual(before);
    expect(await activeInView(spreadsheet)).toBe(true);
    expect(await cut(spreadsheet)).toEqual([]);
  });

  test('drags the lower edge of a header, and a double click fits the row again', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    const fitted = await onHost(spreadsheet, (el) => el.getRowHeight(1));
    const edge = spreadsheet.shadow('[data-resize-row="1"]');
    const box = (await edge.boundingBox())!;
    await page.mouse.move(box.x + 20, box.y + 3);
    await page.mouse.down();
    await page.mouse.move(box.x + 20, box.y + 43, { steps: 4 });
    await expect(spreadsheet.cell(1, 0)).toHaveCSS('height', `${fitted + 40}px`);
    await page.mouse.up();
    expect(await onHost(spreadsheet, (el) => el.getRowHeights())).toEqual({ 1: fitted + 40 });
    // The row was not selected by it
    await expect(spreadsheet.cell(0, 0)).toHaveClass(/active-cell/);
    await edge.dblclick();
    await expect.poll(() => onHost(spreadsheet, (el) => [el.getRowHeight(1), el.getRowHeights()])).toEqual([fitted, {}]);
  });

  test('sets a height from the keyboard alone', async ({ spreadsheet, page }) => {
    await fill(spreadsheet);
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('Shift+Space');
    await page.keyboard.press('Shift+F10');
    await expect(menu(page).getByRole('menuitem', { name: 'Row height…' })).toBeFocused();
    await page.keyboard.press('Enter');
    const dialog = page.getByRole('dialog', { name: 'Row height' });
    await expect(dialog.getByRole('textbox', { name: 'Height in pixels' })).toBeFocused();
    expect(await violations(spreadsheet)).toEqual([]);
    await page.keyboard.type('4');
    await page.keyboard.press('Enter');
    await expect(dialog.getByRole('textbox')).toHaveAccessibleDescription(/Enter a number from 12 to 2000/);
    await expect(dialog.getByRole('textbox')).toBeFocused();
    await page.keyboard.press('Control+A');
    await page.keyboard.type('64');
    await page.keyboard.press('Enter');
    await expect(dialog).toHaveCount(0);
    await expect(spreadsheet.cell(2, 0)).toHaveCSS('height', '64px');
    await expect(spreadsheet.cell(2, 0)).toBeFocused();
    await expect(spreadsheet.shadow('[role=log]')).toHaveText('Row 3 height 64 pixels');
    await page.keyboard.press('Control+Z');
    await expect(spreadsheet.cell(2, 0)).toHaveCSS('height', '28px');
  });

  test('works in a window 320 px wide (400% zoom) with forced colors', async ({ spreadsheet, page }) => {
    await page.setViewportSize({ width: 320, height: 256 });
    await page.emulateMedia({ forcedColors: 'active' });
    await page.addStyleTag({ content: '.demo-container { height: 230px !important; }' });
    await fill(spreadsheet);
    expect(await cut(spreadsheet)).toEqual([]);
    for (const key of ['ArrowDown', 'ArrowDown', 'PageDown', 'PageDown', 'Control+End', 'PageUp']) {
      await page.keyboard.press(key);
      await frames(page);
      expect(await activeInView(spreadsheet), key).toBe(true);
    }
    await onHost(spreadsheet, (el) => el.openSizeDialog('row'));
    const box = (await page.getByRole('dialog', { name: 'Row height' }).boundingBox())!;
    expect(box.x).toBeGreaterThanOrEqual(0);
    expect(box.x + box.width).toBeLessThanOrEqual(320);
  });

  test('gives touch a target of 24 px that leaves room to select the row', async ({ browser }) => {
    const context = await browser.newContext({ hasTouch: true, isMobile: true, viewport: { width: 800, height: 700 } });
    const page = await context.newPage();
    await page.goto('/');
    const header = page.locator('y11n-spreadsheet [data-header-row="2"]');
    await expect(header).toBeVisible();
    const box = (await header.boundingBox())!;
    const edge = (await header.locator('.ls-row-resizer').boundingBox())!;
    expect(Math.round(edge.height)).toBeGreaterThanOrEqual(24);
    expect(edge.width).toBeGreaterThanOrEqual(24);
    await page.touchscreen.tap(box.x + 12, box.y + box.height / 2);
    await expect(header).toHaveAttribute('aria-selected', 'true');
    await context.close();
  });
});
