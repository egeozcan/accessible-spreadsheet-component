import { test, expect } from './fixtures';

test.describe('Rendering & Accessibility', () => {
  test('renders the grid with correct ARIA roles', async ({ spreadsheet }) => {
    const grid = spreadsheet.grid;
    await expect(grid).toHaveRole('grid');
    await expect(grid).toHaveAttribute('aria-rowcount');
    await expect(grid).toHaveAttribute('aria-colcount');
    // Rectangular selections select many cells at once
    await expect(grid).toHaveAttribute('aria-multiselectable', 'true');
  });

  test('grid has correct aria-rowcount and aria-colcount', async ({ spreadsheet }) => {
    // Default demo has 50 rows, 26 cols
    // aria-rowcount = rows + 1 (header row), aria-colcount = cols + 1 (row header)
    await expect(spreadsheet.grid).toHaveAttribute('aria-rowcount', '51');
    await expect(spreadsheet.grid).toHaveAttribute('aria-colcount', '27');
  });

  test('renders virtualized column headers and can reveal Z when scrolled', async ({ spreadsheet }) => {
    const headers = spreadsheet.columnHeaders;
    const count = await headers.count();

    // First columnheader is the corner header (empty), followed by a visible subset.
    expect(count).toBeGreaterThan(1);
    expect(count).toBeLessThan(27);

    await expect(headers.nth(1)).toHaveText('A');
    await expect(headers.nth(2)).toHaveText('B');
    await expect(headers.nth(3)).toHaveText('C');

    await spreadsheet.grid.evaluate((grid) => {
      grid.scrollLeft = grid.scrollWidth;
    });
    await spreadsheet.page.waitForTimeout(200);

    const renderedHeaders = spreadsheet.shadow('.ls-col-header');
    await expect(renderedHeaders.last()).toHaveText('Z');
  });

  test('renders row headers with 1-based numbers', async ({ spreadsheet }) => {
    const rowHeaders = spreadsheet.rowHeaders;
    await expect(rowHeaders.first()).toHaveText('1');
    await expect(rowHeaders.nth(1)).toHaveText('2');
    await expect(rowHeaders.nth(2)).toHaveText('3');
  });

  test('cells have correct ARIA attributes', async ({ spreadsheet }) => {
    const cell = spreadsheet.cell(0, 0);
    await expect(cell).toHaveRole('gridcell');
    await expect(cell).toHaveAttribute('aria-colindex');
    await expect(cell).toHaveAttribute('aria-selected');
  });

  test('active cell has tabindex=0, others have tabindex=-1', async ({ spreadsheet }) => {
    // Default active cell is 0,0
    const activeCell = spreadsheet.cell(0, 0);
    await expect(activeCell).toHaveAttribute('tabindex', '0');

    const otherCell = spreadsheet.cell(1, 1);
    await expect(otherCell).toHaveAttribute('tabindex', '-1');
  });

  test('renders pre-populated demo data correctly', async ({ spreadsheet }) => {
    // The demo page sets data: Item, Qty, Price, Total headers
    await expect(spreadsheet.cell(0, 0).locator('.cell-text')).toHaveText('Item');
    await expect(spreadsheet.cell(0, 1).locator('.cell-text')).toHaveText('Qty');
    await expect(spreadsheet.cell(0, 2).locator('.cell-text')).toHaveText('Price');
    await expect(spreadsheet.cell(0, 3).locator('.cell-text')).toHaveText('Total');
  });

  test('renders data row values', async ({ spreadsheet }) => {
    await expect(spreadsheet.cell(1, 0).locator('.cell-text')).toHaveText('Widget A');
    await expect(spreadsheet.cell(1, 1).locator('.cell-text')).toHaveText('10');
    await expect(spreadsheet.cell(1, 2).locator('.cell-text')).toHaveText('5.99');
  });

  test('row elements have correct aria-rowindex', async ({ spreadsheet }) => {
    // Data rows have aria-rowindex starting at 2 (header is 1)
    const rows = spreadsheet.shadow('[role="row"]');
    // Header row
    await expect(rows.first()).toHaveAttribute('aria-rowindex', '1');
    // First data row
    await expect(rows.nth(1)).toHaveAttribute('aria-rowindex', '2');
  });

  test('Alt+Shift+H reads offscreen table headings without moving focus', async ({ spreadsheet }) => {
    await spreadsheet.setData({
      '0:25': { rawValue: 'Total', displayValue: 'Total', type: 'text' },
      '49:0': { rawValue: 'Widget A', displayValue: 'Widget A', type: 'text' },
      '49:25': { rawValue: '59', displayValue: '59', type: 'number' },
    });
    await spreadsheet.host.evaluate((el) => {
      el.setAttribute('header-row', '0');
      el.setAttribute('label-column', '0');
    });
    await spreadsheet.clickCell(0, 0);
    await spreadsheet.cell(0, 0).press('Control+End');
    const cell = spreadsheet.cell(49, 25);
    await expect(cell).toBeFocused();
    await expect(spreadsheet.cell(0, 25)).toHaveCount(0);
    await expect(spreadsheet.cell(49, 0)).toHaveCount(0);
    await cell.press('Alt+Shift+h');
    await expect(spreadsheet.shadow('[role="log"]')).toHaveText('Z50, Total, Widget A: 59');
    await expect(cell).toBeFocused();
  });

  test('has a live region for screen reader announcements', async ({ spreadsheet }) => {
    const liveRegion = spreadsheet.liveRegion;
    await expect(liveRegion).toHaveAttribute('aria-live', 'polite');
    await expect(liveRegion).toHaveAttribute('aria-atomic', 'true');
  });

  test('active cell gets the active-cell class', async ({ spreadsheet }) => {
    const cell = spreadsheet.cell(0, 0);
    await expect(cell).toHaveClass(/active-cell/);
  });

  test('editor input has aria-label', async ({ spreadsheet }) => {
    await expect(spreadsheet.editor).toHaveAttribute('aria-label', 'Cell editor');
  });

  test('column headers have aria-label', async ({ spreadsheet }) => {
    const firstHeader = spreadsheet.shadow('.ls-col-header').first();
    await expect(firstHeader).toHaveAttribute('aria-label', 'Column A');
  });

  test('row headers have aria-label', async ({ spreadsheet }) => {
    const firstRow = spreadsheet.shadow('.ls-row-header').first();
    await expect(firstRow).toHaveAttribute('aria-label', 'Row 1');
  });

  test('corner header has aria-label', async ({ spreadsheet }) => {
    const corner = spreadsheet.shadow('.ls-corner-header');
    await expect(corner).toHaveAttribute('aria-label', 'Select all');
  });

  test('grid has an accessible name (aria-label)', async ({ spreadsheet }) => {
    await expect(spreadsheet.grid).toHaveAttribute('aria-label');
    const label = await spreadsheet.grid.getAttribute('aria-label');
    expect(label).toBeTruthy();
  });

  test('active cell has aria-current="true"', async ({ spreadsheet }) => {
    await expect(spreadsheet.cell(0, 0)).toHaveAttribute('aria-current', 'true');
  });

  test('non-active cells do not have aria-current attribute', async ({ spreadsheet }) => {
    const ariaCurrent = await spreadsheet.cell(1, 1).getAttribute('aria-current');
    expect(ariaCurrent).toBeNull();
  });

  test('live region announces edit mode entry', async ({ spreadsheet }) => {
    const modeRegion = spreadsheet.shadow('[role="log"][aria-live="assertive"]');
    await spreadsheet.clickCell(0, 0);
    await spreadsheet.cell(0, 0).press('Enter');
    await expect(modeRegion).toContainText('Editing');
  });

  test('live region announces selection extent', async ({ spreadsheet }) => {
    await spreadsheet.clickCell(0, 0);
    await spreadsheet.cell(0, 0).press('Shift+ArrowRight');
    const liveRegion = spreadsheet.liveRegion;
    await expect(liveRegion).toContainText('selected');
  });
});
