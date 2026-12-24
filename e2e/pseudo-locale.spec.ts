import type { Page } from '@playwright/test';
import { test, expect } from './fixtures';

/**
 * The pseudo-locale sweep: with every message wrapped in ⟦…⟧, every text
 * the grid, its parts and the toolbar show must be wrapped, or be data
 * (cell values, references, numbers, names the user gave). It finds text
 * that does not go through the string tables.
 */

/** Data in this page: the demo's cell values and what the test adds. */
const DATA = new Set(['Item', 'Qty', 'Price', 'Total', 'Widget A', 'Widget B', 'Widget C', 'Grand Total', 'Sheet1', 'Sheet2', 'Rate', 'Ann', 'Bob', 'Ana', 'Sheet3',
  // The rule manager's and the rule form's preview samples
  'Aa',
  'AaBbCc 123']);

async function setUp(page: Page) {
  await page.evaluate(async () => {
    // Served by Vite in development
    const { pseudoStrings } = await import(/* @vite-ignore */ '/src/i18n/__tests__/pseudo.ts' as string);
    const sheet = document.querySelector('y11n-spreadsheet') as any;
    const toolbar = document.createElement('y11n-toolbar') as any;
    toolbar.target = sheet;
    sheet.parentElement.before(toolbar);
    sheet.strings = pseudoStrings();
    sheet.addSheet('Sheet2');
    sheet.defineName('Rate', '=0.2');
    sheet.addConditionalFormat({
      range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
      condition: { type: 'cellValue', operator: 'greaterThan', value: 8 },
      format: { bold: true },
    });
    sheet.addConditionalFormat({
      range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
      condition: { type: 'dataBar' },
    });
    sheet.setCellValue?.('1:4', '={{"Ann";"Bob"}}');
    sheet.setFilter({ start: { row: 0, col: 0 }, end: { row: 3, col: 4 } });
  });
  await page.waitForTimeout(200);
}

/** Texts (text nodes and aria-label/title/placeholder) that are neither wrapped nor data. */
async function unwrapped(page: Page, where: string): Promise<string[]> {
  const found = await page.evaluate(() => {
    const out: string[] = [];
    const roots = [document.querySelector('y11n-spreadsheet'), document.querySelector('y11n-toolbar')].filter(Boolean) as Element[];
    const dataSelectors = [
      '.cell-text',
      '[role="rowheader"]',
      '[role="columnheader"]',
      '.ls-filter-option span',
      '.rule-range',
      '[role="tab"] .name',
      '.ls-array-card li',
      'td',
      'option',
    ];
    const isData = (el: Element | null) => {
      for (let e: Element | null = el; e; e = (e.parentElement ?? ((e.getRootNode() as ShadowRoot).host as Element | undefined)) ?? null) {
        if (dataSelectors.some((s) => e!.matches?.(s))) return true;
      }
      return false;
    };
    const visit = (node: Node) => {
      if (node.nodeType === Node.TEXT_NODE) {
        const text = node.textContent!.trim();
        const parent = node.parentElement;
        if (text && parent && !['STYLE', 'SCRIPT'].includes(parent.tagName) && !isData(parent)) out.push(text);
        return;
      }
      if (node instanceof Element) {
        for (const attr of ['aria-label', 'title', 'placeholder', 'aria-roledescription', 'aria-valuetext']) {
          const v = node.getAttribute(attr);
          if (v && v.trim()) out.push(`${attr}=${v.trim()}`);
        }
        if (node.shadowRoot) visit(node.shadowRoot);
      }
      node.childNodes.forEach(visit);
    };
    roots.forEach(visit);
    return out;
  });
  const DATA_TEXT = /^(?:[a-z-]+=)?[\s\d.,:;%$₺#!()=+\-*/&<>{}|^'" …↑↓←→▲▼×✕✓·•ΣA-Z]*$/;
  return found
    .filter((t) => !t.includes('⟦'))
    .filter((t) => {
      const value = t.replace(/^[a-z-]+=/, '');
      return !DATA_TEXT.test(value) && !DATA.has(value);
    })
    .map((t) => `${where}: ${t}`);
}

test.describe('pseudo-locale sweep', () => {
  test.use({ permissions: ['clipboard-read', 'clipboard-write'] });

  test('every text the grid, its parts and the toolbar show comes from the string tables', async ({ spreadsheet, page }) => {
    await setUp(page);
    const problems: string[] = [];
    const check = async (where: string) => problems.push(...(await unwrapped(page, where)));

    // The grid, with a range selected (status bar) and the filter header active
    await spreadsheet.clickCell(1, 1);
    await page.keyboard.press('Shift+ArrowDown');
    await check('grid');
    await page.keyboard.press('Alt+Shift+KeyS');
    await check('summary announcement');

    // Editing
    await spreadsheet.clickCell(6, 0);
    await page.keyboard.press('F2');
    await check('editing');
    await page.keyboard.press('Escape');
    await check('edit cancelled');

    // Toolbar menus
    const menuButtons = page.locator('y11n-toolbar [aria-haspopup="menu"]');
    for (let i = 0; i < (await menuButtons.count()); i++) {
      const button = menuButtons.nth(i);
      if (!(await button.isEnabled())) continue;
      await button.click();
      await check(`toolbar menu ${i}`);
      await page.keyboard.press('Escape');
    }

    // Filter menu
    await page.evaluate(() => (document.querySelector('y11n-spreadsheet') as any).openFilterMenu(0));
    await check('filter menu');
    await page.keyboard.press('Escape');

    // Find
    await page.evaluate(() => (document.querySelector('y11n-spreadsheet') as any).openFind());
    await page.keyboard.type('Widget');
    await page.keyboard.press('Enter');
    await check('find');
    await page.keyboard.press('Escape');

    // Paste Special
    await spreadsheet.clickCell(1, 0);
    await spreadsheet.copyFromCell(1, 0);
    await page.evaluate(() => (document.querySelector('y11n-spreadsheet') as any).openPasteSpecial());
    await check('paste special');
    await page.keyboard.press('Escape');

    // Values popup
    await page.evaluate(() => (document.querySelector('y11n-spreadsheet') as any).showCellValues('1:4'));
    await check('values popup');
    await page.keyboard.press('Escape');

    // Rule manager and its form
    await page.evaluate(() => (document.querySelector('y11n-spreadsheet') as any).openConditionalFormatManager());
    await check('rule manager');
    await page.locator('y11n-conditional-format-dialog #cf-new').click();
    await check('rule form');
    await page.keyboard.press('Escape');
    await page.keyboard.press('Escape');

    // Name manager and its form
    await page.evaluate(() => (document.querySelector('y11n-spreadsheet') as any).openNameManager());
    await check('name manager');
    await page.locator('y11n-name-manager #name-new').click();
    await check('name form');
    await page.keyboard.press('Escape');
    await page.keyboard.press('Escape');

    // Co-editors' changes (the polite region for them), and an undo they made stale
    await spreadsheet.clickCell(1, 1);
    await page.keyboard.type('7');
    await page.keyboard.press('Enter');
    await spreadsheet.clickCell(1, 1);
    await page.evaluate(() => {
      const sheet = document.querySelector('y11n-spreadsheet') as any;
      const id = sheet.getSheetId('Sheet1');
      const tx = (n: number, ops: unknown[]) => ({ id: `other:${n}`, ops, sequenced: ops.some((o: any) => o.type !== 'setCells'), source: 'user', applied: true });
      sheet.applyRemote(tx(1, [{ type: 'setCells', sheet: id, cells: [{ key: '1:1', value: '9' }] }]), { author: 'Ana' });
      sheet.applyRemote(tx(2, [{ type: 'structure', sheet: id, axis: 'row', kind: 'insert', index: 5, count: 2 }]), { author: 'Ana' });
      sheet.applyRemote(tx(3, [{ type: 'structure', sheet: id, axis: 'col', kind: 'delete', index: 6, count: 1 }]));
      sheet.applyRemote(tx(4, [{ type: 'renameSheet', sheet: id, name: 'Sheet3' }]), { author: 'Ana' });
    });
    await check('remote change');
    await page.waitForTimeout(1100);
    await check('remote changes, coalesced');
    await page.keyboard.press('ControlOrMeta+z');
    await check('nothing undone');

    // Sheet tab menu
    await page.locator('y11n-sheet-tabs [role="tab"]').first().click({ button: 'right' });
    await check('sheet tab menu');
    await page.keyboard.press('Escape');

    expect([...new Set(problems)]).toEqual([]);
  });
});
