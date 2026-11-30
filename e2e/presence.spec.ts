import { test, expect, type Page } from '@playwright/test';
import AxeBuilder from '@axe-core/playwright';

/**
 * Presence between two grids (e2e/presence/index.html): A's `presence-change`
 * becomes Ana in B's `collaborators`, B's becomes Bo in A's. Both grids have
 * a frozen row and column.
 */

async function open(page: Page): Promise<void> {
  await page.goto('/e2e/presence/index.html');
  await page.waitForFunction(() => (window as unknown as { presenceReady?: boolean }).presenceReady === true);
}

const cell = (page: Page, grid: 'a' | 'b', row: number, col: number) =>
  page.locator(`#${grid}`).locator(`[data-row="${row}"][data-col="${col}"]`);

type Grid = HTMLElement & { collaborators: unknown[] };

/** Give grid B a collaborator, as the relay would. */
const placeInB = (page: Page, activeCell: string, extra: Record<string, unknown> = {}) =>
  page.evaluate(
    ([key, more]) => {
      (document.getElementById('b') as Grid).collaborators = [
        { id: 'ana', name: 'Ana', color: '#0b57d0', sheet: 'main', activeCell: key, ...more },
      ];
    },
    [activeCell, extra] as const
  );

/**
 * Make B show a cell, as the Name Box does. (Setting `scrollTop` directly is
 * no good here: the grid snaps to rows, and only rendered rows are snap
 * targets, so a long jump lands short.)
 */
const showInB = (page: Page, ref: string) =>
  page.locator('#b').evaluate((el, r) => (el as unknown as { goTo(ref: string): boolean }).goTo(r), ref);

/**
 * Whether the name tag on a cell of grid B can be seen: inside the grid's
 * box, and what is drawn at its centre is the tag itself (no header or
 * frozen cell over it). Rects are all viewport-relative.
 */
const tagSeen = (page: Page, row: number, col: number) =>
  page.evaluate<{ found: boolean; inside: boolean; onTop: boolean | string }, readonly [number, number]>(
    ([r, c]) => {
      const host = document.getElementById('b')!;
      const root = host.shadowRoot!;
      const tag = root.querySelector(`[data-row="${r}"][data-col="${c}"] .ls-presence-tag`) as HTMLElement | null;
      if (!tag) return { found: false, inside: false, onTop: false };
      const t = tag.getBoundingClientRect();
      const g = root.querySelector('[role="grid"]')!.getBoundingClientRect();
      const inside = t.width > 0 && t.height > 0 && t.left >= g.left && t.right <= g.right && t.top >= g.top && t.bottom <= g.bottom;
      // The tag lets the pointer through to its cell; take part in hit testing for this one probe
      tag.style.pointerEvents = 'auto';
      const hit = root.elementFromPoint(t.left + t.width / 2, t.top + t.height / 2);
      tag.style.removeProperty('pointer-events');
      // What is on top instead, when it is not the tag, so a failure says what covers it
      const onTop = !!hit && (hit === tag || tag.contains(hit)) ? true : `${(hit as HTMLElement | null)?.dataset?.key ?? hit?.nodeName ?? 'nothing'} at ${Math.round(t.left)},${Math.round(t.top)} for ${r}:${c}`;
      return { found: true, inside, onTop };
    },
    [row, col] as const
  );

test.describe('presence between two grids', () => {
  test.beforeEach(async ({ page }) => {
    await open(page);
  });

  test('moving in A shows Ana\'s outline and name tag in B, and editing is read out', async ({ page }) => {
    await cell(page, 'a', 4, 2).click();
    const target = cell(page, 'b', 4, 2);
    await expect(target.locator('.ls-presence-tag')).toHaveText('Ana');
    await expect(target.locator('.ls-presence-label')).toHaveText(', Ana is here');
    await page.keyboard.press('F2');
    await expect(target.locator('.ls-presence-label')).toHaveText(', Ana is editing');
    await page.keyboard.press('Escape');
    await expect(target.locator('.ls-presence-label')).toHaveText(', Ana is here');
    // And Bo in A once B moves
    await cell(page, 'b', 2, 3).click();
    await expect(cell(page, 'a', 2, 3).locator('.ls-presence-tag')).toHaveText('Bo');
  });

  test('a tag in the frozen row and column stays visible when B is scrolled', async ({ page }) => {
    const seen = { found: true, inside: true, onTop: true };
    for (const [row, col, far] of [
      [0, 0, 'Z150'],
      [0, 3, 'D150'],
      [6, 0, 'Z7'],
    ] as const) {
      await open(page);
      await placeInB(page, `${row}:${col}`);
      await expect(cell(page, 'b', row, col).locator('.ls-presence-tag')).toHaveText('Ana');
      expect(await tagSeen(page, row, col)).toEqual(seen);
      // Scrolled so the frozen row (or column) is all that is left of the cell's line
      await showInB(page, far);
      await expect.poll(() => tagSeen(page, row, col)).toEqual(seen);
    }
  });

  test('a tag on a scrolled cell shows once the cell is scrolled into view, below the frozen panes', async ({ page }) => {
    await placeInB(page, '60:12');
    // Not rendered while far out of view (virtual rendering)
    expect((await tagSeen(page, 60, 12)).found).toBe(false);
    // Scroll so row 60 is right under the frozen row and column 12 right of the frozen column
    await showInB(page, 'M61');
    await expect.poll(() => tagSeen(page, 60, 12)).toEqual({ found: true, inside: true, onTop: true });
  });

  test('Alt+Shift+P announces where everyone is', async ({ page }) => {
    await cell(page, 'b', 1, 1).click();
    await expect(cell(page, 'a', 1, 1).locator('.ls-presence-tag')).toHaveText('Bo');
    await cell(page, 'a', 2, 2).click();
    await page.keyboard.press('F2');
    // B learns that Ana is editing C3
    await expect(cell(page, 'b', 2, 2).locator('.ls-presence-label')).toHaveText(', Ana is editing');
    await page.keyboard.press('Escape');
    await cell(page, 'b', 3, 3).click();
    await page.keyboard.press('Alt+Shift+KeyP');
    await expect(page.locator('#b').locator('[role="log"]')).toHaveText('Ana: Main C3.');
    await page.evaluate(() => {
      (document.getElementById('b') as Grid).collaborators = [];
    });
    await page.keyboard.press('Alt+Shift+KeyP');
    await expect(page.locator('#b').locator('[role="log"]')).toHaveText('No one else is here');
  });

  test('goToCollaborator() takes B to Ana\'s sheet and cell', async ({ page }) => {
    await placeInB(page, '3:2', { sheet: 'second' });
    const result = await page.locator('#b').evaluate((el) => (el as unknown as { goToCollaborator(id: string): boolean }).goToCollaborator('ana'));
    expect(result).toBe(true);
    await expect(cell(page, 'b', 3, 2)).toHaveAttribute('aria-current', 'true');
    await expect(cell(page, 'b', 3, 2).locator('.ls-presence-tag')).toHaveText('Ana');
  });

  test('has no axe violations with collaborators shown', async ({ page }) => {
    await page.evaluate(() => {
      (document.getElementById('b') as Grid).collaborators = [
        { id: 'ana', name: 'Ana', color: '#0b57d0', sheet: 'main', activeCell: '0:0' },
        { id: 'bo', name: 'Bo', sheet: 'main', activeCell: '2:2', editing: true },
        { id: 'cem', name: 'Cem', sheet: 'main', activeCell: '2:2' },
      ];
    });
    await expect(cell(page, 'b', 2, 2).locator('.ls-presence-tag')).toHaveText('Bo +1');
    const results = await new AxeBuilder({ page }).include('y11n-spreadsheet').analyze();
    expect(results.violations).toEqual([]);
  });

  test('forced colours: a dashed outline and a bordered tag', async ({ page }) => {
    await page.emulateMedia({ forcedColors: 'active' });
    await placeInB(page, '2:2');
    const outline = cell(page, 'b', 2, 2).locator('.ls-presence');
    await expect(outline).toBeAttached();
    const style = await outline.evaluate((el) => {
      const s = getComputedStyle(el);
      const t = getComputedStyle(el.querySelector('.ls-presence-tag')!);
      return { outline: s.borderTopStyle, width: s.borderTopWidth, tag: t.borderTopStyle };
    });
    expect(style).toEqual({ outline: 'dashed', width: '2px', tag: 'solid' });
    // Without forced colours the outline is solid
    await page.emulateMedia({ forcedColors: 'none' });
    expect(await outline.evaluate((el) => getComputedStyle(el).borderTopStyle)).toBe('solid');
  });
});
