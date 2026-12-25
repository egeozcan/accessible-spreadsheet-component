import { test, expect, type SpreadsheetPage } from './fixtures';

test.describe('Virtual Scrolling', () => {
  test('only renders a subset of rows (not all 50)', async ({ spreadsheet }) => {
    // The grid should not render all 50 rows at once
    const totalRenderedRows = await spreadsheet.shadow('[role="row"]').count();

    // Header row + visible rows + buffer (not all 50 data rows)
    // Exact count depends on viewport, but should be less than 51
    expect(totalRenderedRows).toBeLessThan(51);
    expect(totalRenderedRows).toBeGreaterThan(1); // at least header + some rows
  });

  test('fills a grid larger than usual, and one that is made larger', async ({ spreadsheet, page }) => {
    await page.setViewportSize({ width: 2400, height: 1500 });
    for (const height of [900, 1300]) {
      await page.evaluate((px) => {
        document.querySelector<HTMLElement>('y11n-spreadsheet')!.style.cssText = `display: block; width: 2300px; height: ${px}px`;
      }, height);
      await expect
        .poll(() =>
          spreadsheet.grid.evaluate((grid) => {
            const cells = [...grid.querySelectorAll('[data-row][data-col]')].map((cell) => cell.getBoundingClientRect());
            const view = grid.getBoundingClientRect();
            const most = (sizes: number[]) => Math.max(...sizes);
            return [most(cells.map((c) => c.bottom)) >= view.bottom, most(cells.map((c) => c.right)) >= view.right, view.height > 700];
          })
        )
        .toEqual([true, true, true]);
    }
  });

  test('scrolling reveals new rows', async ({ spreadsheet }) => {
    const initialVisibleRows = await spreadsheet.shadow('[data-row]').evaluateAll(
      (elements) => elements.map((el) => parseInt((el as HTMLElement).dataset.row!))
    );
    const initialMaxRow = Math.max(...initialVisibleRows);

    // Scroll well down the grid and wait for virtualization to catch up.
    await spreadsheet.grid.evaluate((grid, top) => {
      grid.scrollTop = top as number;
    }, 1000);
    await spreadsheet.page.waitForTimeout(200);

    const visibleRowsAfterScroll = await spreadsheet.shadow('[data-row]').evaluateAll(
      (elements) => elements.map((el) => parseInt((el as HTMLElement).dataset.row!))
    );
    const maxRowAfterScroll = Math.max(...visibleRowsAfterScroll);

    expect(maxRowAfterScroll).toBeGreaterThan(initialMaxRow);
    expect(maxRowAfterScroll).toBeGreaterThan(30);
  });

  test('scrolled-to cells are accessible and clickable', async ({ spreadsheet }) => {
    // Scroll to make a lower row visible
    await spreadsheet.grid.evaluate((grid) => {
      grid.scrollTop = 400;
    });
    await spreadsheet.page.waitForTimeout(200);

    // Find a row that's now rendered
    const visibleRows = await spreadsheet.shadow('[data-row]').evaluateAll(
      (elements) => elements.map((el) => parseInt((el as HTMLElement).dataset.row!))
    );

    const highRow = Math.max(...visibleRows);

    // Click on the high row cell
    await spreadsheet.clickCell(highRow, 0);
    await expect(spreadsheet.cell(highRow, 0)).toHaveClass(/active-cell/);
  });

  test('navigating with arrow keys scrolls the view', async ({ spreadsheet }) => {
    // Click first cell
    await spreadsheet.clickCell(0, 0);

    // Press arrow down many times to go past visible area
    for (let i = 0; i < 30; i++) {
      const activeRow = await spreadsheet.page.evaluate(() => {
        const sheet = document.querySelector('y11n-spreadsheet');
        const active = sheet?.shadowRoot?.querySelector('.active-cell') as HTMLElement;
        return active ? parseInt(active.dataset.row!) : -1;
      });

      const nextCell = spreadsheet.cell(activeRow, 0);
      await nextCell.press('ArrowDown');
    }

    // The active cell should be at row 30
    await expect(spreadsheet.cell(30, 0)).toHaveClass(/active-cell/);
  });

  test('ensureCellVisible scrolls cell fully into viewport below sticky header', async ({ spreadsheet }) => {
    // Programmatically move the selection to a far-off row via the component's
    // internal API, which calls _ensureCellVisible but does NOT trigger the
    // browser's native focus-scroll. This isolates the scroll calculation.
    await spreadsheet.clickCell(0, 0);

    const visibility = await spreadsheet.page.evaluate(async () => {
      const sheet = document.querySelector('y11n-spreadsheet') as any;
      // Use the public keyboard-like API: set selection then request update
      // We access the selection manager to jump directly
      const sel = sheet._selection;
      sel.moveTo(30, 0);
      // Trigger the internal ensureCellVisible (same as keyboard nav does)
      sheet._ensureCellVisible(30, 0);
      sheet.requestUpdate();
      await sheet.updateComplete;

      const grid = sheet.shadowRoot!.querySelector('[role="grid"]') as HTMLElement;
      const activeCell = sheet.shadowRoot!.querySelector('[data-row="30"][data-col="0"]') as HTMLElement;
      if (!activeCell || !grid) return { visible: false, reason: 'missing element' };

      const gridRect = grid.getBoundingClientRect();
      const cellRect = activeCell.getBoundingClientRect();

      // Find the sticky header height
      const header = sheet.shadowRoot!.querySelector('.ls-col-header') as HTMLElement;
      const headerHeight = header ? header.getBoundingClientRect().height : 0;

      const dataTop = gridRect.top + headerHeight;
      const dataBottom = gridRect.bottom;

      return {
        visible: cellRect.top >= dataTop - 1 && cellRect.bottom <= dataBottom + 1,
        cellTop: Math.round(cellRect.top),
        cellBottom: Math.round(cellRect.bottom),
        dataTop: Math.round(dataTop),
        dataBottom: Math.round(dataBottom),
      };
    });

    expect(visibility.visible).toBe(true);
  });

  test('large grid renders efficiently with spacers', async ({ spreadsheet }) => {
    // Set the grid to have many rows
    await spreadsheet.setProperty('rows', 500);
    await spreadsheet.page.waitForTimeout(200);

    // Count distinct rendered rows using data-row attributes
    const renderedRowNumbers = await spreadsheet.shadow('[data-row]').evaluateAll(
      (elements) => {
        const rows = new Set(elements.map((el) => (el as HTMLElement).dataset.row));
        return rows.size;
      }
    );
    // Should render far fewer rows than 500 due to virtualization
    expect(renderedRowNumbers).toBeLessThan(100);
    expect(renderedRowNumbers).toBeGreaterThan(0);

    // aria-rowcount should reflect the full size
    await expect(spreadsheet.grid).toHaveAttribute('aria-rowcount', '501');
  });
});

test.describe('Cell sizes in non-px units', () => {
  // 6.3rem x 1.9rem = 100.8px x 30.4px at the default 16px root font size.
  // Fractional on purpose: rounding errors would add up over many columns.
  const WIDTH = 6.3 * 16;
  const HEIGHT = 1.9 * 16;

  test.beforeEach(async ({ spreadsheet }) => {
    await spreadsheet.host.evaluate((el) => {
      el.style.setProperty('--ls-cell-width', '6.3rem');
      el.style.setProperty('--ls-cell-height', '1.9rem');
    });
    // The component re-measures through a ResizeObserver; wait for the re-render
    await expect
      .poll(async () => (await spreadsheet.cell(0, 0).boundingBox())?.width)
      .toBeCloseTo(WIDTH, 1);
  });

  test('scrolled-to region renders the cells under the viewport', async ({ spreadsheet }) => {
    await spreadsheet.grid.evaluate((grid) => {
      grid.scrollLeft = 1200;
      grid.scrollTop = 800;
    });

    // Compare the rendered cell with the expected one in a single read: scroll
    // snapping may still adjust scrollTop after it is set
    await expect
      .poll(() =>
        spreadsheet.page.evaluate((size) => {
          const sheet = document.querySelector('y11n-spreadsheet')!;
          const grid = sheet.shadowRoot!.querySelector<HTMLElement>('[role="grid"]')!;
          const rect = grid.getBoundingClientRect();
          const cell = sheet
            .shadowRoot!.elementFromPoint(rect.left + rect.width / 2, rect.top + rect.height / 2)
            ?.closest<HTMLElement>('[data-row][data-col]');
          const rowHeader = 50;
          const row = Math.floor((grid.scrollTop + rect.height / 2 - size.height) / size.height);
          const col = Math.floor((grid.scrollLeft + rect.width / 2 - rowHeader) / size.width);
          const rendered = cell ? `${cell.dataset.row}:${cell.dataset.col}` : 'no cell';
          return rendered === `${row}:${col}` ? 'match' : `rendered ${rendered}, expected ${row}:${col}`;
        }, { width: WIDTH, height: HEIGHT })
      )
      .toBe('match');
  });

  test('keyboard navigation keeps the active cell inside the data viewport', async ({ spreadsheet }) => {
    await spreadsheet.clickCell(0, 0);

    const result = await spreadsheet.page.evaluate(async () => {
      const sheet = document.querySelector('y11n-spreadsheet') as any;
      // Jump directly, bypassing the browser's native focus scrolling, so only
      // the component's own scroll math is exercised. Row 20 keeps the target
      // scroll position within the rendered rows, whose headers are the
      // grid's scroll-snap points.
      sheet._selection.moveTo(20, 20);
      sheet._ensureCellVisible(20, 20);
      sheet.requestUpdate();
      await sheet.updateComplete;

      const root = sheet.shadowRoot!;
      const grid = root.querySelector('[role="grid"]') as HTMLElement;
      const cell = root.querySelector('[data-row="20"][data-col="20"]') as HTMLElement;
      const header = root.querySelector('.ls-col-header') as HTMLElement;
      const rowHeader = root.querySelector('[role="rowheader"]') as HTMLElement;
      const g = grid.getBoundingClientRect();
      const c = cell.getBoundingClientRect();
      return {
        top: c.top - (g.top + header.getBoundingClientRect().height),
        bottom: g.top + grid.clientHeight - c.bottom,
        left: c.left - (g.left + rowHeader.getBoundingClientRect().width),
        right: g.left + grid.clientWidth - c.right,
      };
    });

    for (const gap of Object.values(result)) expect(gap).toBeGreaterThanOrEqual(-1);
    // The view scrolled just far enough: the cell sits at the bottom-right edge
    expect(Math.abs(result.bottom)).toBeLessThan(2);
    expect(Math.abs(result.right)).toBeLessThan(2);
  });

  test('inline editor lines up with the cell being edited', async ({ spreadsheet }) => {
    await spreadsheet.grid.evaluate((grid) => {
      grid.scrollLeft = 700;
      grid.scrollTop = 500;
    });
    await spreadsheet.page.waitForTimeout(200);

    const target = await spreadsheet.page.evaluate(() => {
      const sheet = document.querySelector('y11n-spreadsheet')!;
      const grid = sheet.shadowRoot!.querySelector('[role="grid"]')!;
      const rect = grid.getBoundingClientRect();
      const cell = sheet
        .shadowRoot!.elementFromPoint(rect.left + rect.width / 2, rect.top + rect.height / 2)
        ?.closest<HTMLElement>('[data-row][data-col]');
      return { row: Number(cell!.dataset.row), col: Number(cell!.dataset.col) };
    });

    await spreadsheet.dblClickCell(target.row, target.col);
    await expect(spreadsheet.editor).toBeVisible();

    const cellBox = (await spreadsheet.cell(target.row, target.col).boundingBox())!;
    const editorBox = (await spreadsheet.editor.boundingBox())!;
    expect(Math.abs(editorBox.x - cellBox.x)).toBeLessThan(1);
    expect(Math.abs(editorBox.y - cellBox.y)).toBeLessThan(1);
    expect(editorBox.width).toBeCloseTo(cellBox.width, 0);
    expect(editorBox.height).toBeCloseTo(cellBox.height, 0);
  });

  test('re-measures when the size variable changes at runtime', async ({ spreadsheet }) => {
    await spreadsheet.host.evaluate((el) => el.style.setProperty('--ls-cell-width', '9rem'));
    await expect
      .poll(async () => (await spreadsheet.cell(0, 0).boundingBox())?.width)
      .toBeCloseTo(144, 1);

    // PageDown moves by the number of rows that fit, which depends on the height
    await spreadsheet.host.evaluate((el) => el.style.setProperty('--ls-cell-height', '3rem'));
    await expect
      .poll(async () => (await spreadsheet.cell(0, 0).boundingBox())?.height)
      .toBeCloseTo(48, 1);
    await spreadsheet.clickCell(0, 0);
    const pageRows = await spreadsheet.grid.evaluate(
      (grid) => Math.max(1, Math.floor(grid.clientHeight / 48) - 1)
    );
    await spreadsheet.cell(0, 0).press('PageDown');
    await expect(spreadsheet.cell(pageRows, 0)).toHaveClass(/active-cell/);
  });
});

test.describe('Going to a cell far away', () => {
  type Host = any;
  /** Whether the active cell is in view as a whole, and what the first row in view is cut by. */
  const shown = (s: SpreadsheetPage) =>
    s.host.evaluate(async (el: Host) => {
      // Until the grid has settled where it is
      await new Promise((done) => setTimeout(done, 150));
      const { row, col } = el.getSelection().activeCell;
      const box = (selector: string) => el.shadowRoot.querySelector(selector)!.getBoundingClientRect();
      const [cell, grid, corner] = [box(`[data-row="${row}"][data-col="${col}"]`), box('.ls-grid'), box('.ls-corner, [role="columnheader"]')];
      const inside = cell.top >= corner.bottom - 1 && cell.bottom <= grid.bottom + 1 && cell.left >= corner.right - 1 && cell.right <= grid.right + 1;
      return `${row}:${col} ${inside ? 'in view' : `at ${cell.left - grid.left}, ${cell.top - grid.top}`}`;
    });

  test.beforeEach(async ({ spreadsheet, page }) => {
    await spreadsheet.host.evaluate((el: Host) => {
      el.rows = 1000;
      el.cols = 200;
      el.setData(new Map([['499:1', { rawValue: '5', displayValue: '5', type: 'number' }], ['499:100', { rawValue: 'far', displayValue: 'far', type: 'text' }]]));
      el.addSheet('Other', { activate: false, rows: 20, cols: 5 });
      el.addComment({ row: 499, col: 1 }, 'here');
      el.addValidation({ ranges: [{ start: { row: 499, col: 1 }, end: { row: 499, col: 1 } }], type: 'whole', operator: 'greaterThan', formula1: '=10' });
      el.collaborators = [{ id: 'ana', name: 'Ana', sheet: el.getSheetId('Sheet1'), activeCell: '499:100' }];
      document.body.insertAdjacentHTML('afterbegin', '<button id="go">Go</button>');
    });
    await spreadsheet.clickCell(2, 2);
    await expect(spreadsheet.cell(2, 2)).toBeFocused();
    await page.waitForTimeout(50);
  });

  const calls: Array<[name: string, call: (el: Host) => void, cell: string]> = [
    ['goTo()', (el) => el.goTo('B500'), '499:1'],
    ['goTo() a column', (el) => el.goTo('CW3'), '2:100'],
    ['goTo() the end', (el) => el.goTo('GR1000'), '999:199'],
    ['goToCollaborator()', (el) => el.goToCollaborator('ana'), '499:100'],
    ['goToInvalidCell()', (el) => el.goToInvalidCell(), '499:1'],
    ['goTo() from another sheet', (el) => (el.activeSheet = 'Other') && el.updateComplete.then(() => el.goTo('Sheet1!CW500')), '499:100'],
  ];
  for (const [name, call, cell] of calls) {
    test(`with ${name}, from a button of the page and with the focus in the grid`, async ({ spreadsheet, page }) => {
      await spreadsheet.host.evaluate(call);
      expect(await shown(spreadsheet)).toBe(`${cell} in view`);
      await spreadsheet.host.evaluate((el: Host) => el.goTo('Sheet1!C3'));
      expect(await shown(spreadsheet)).toBe('2:2 in view');
      await spreadsheet.host.evaluate((el: Host, source) => (document.querySelector<HTMLElement>('#go')!.onclick = () => new Function('el', `return (${source})(el)`)(el)), call.toString());
      await page.locator('#go').click();
      expect(await shown(spreadsheet)).toBe(`${cell} in view`);
      await expect(page.locator('#go')).toBeFocused();
    });
  }

  test('with the keyboard, and back with undo and the sheet tabs', async ({ spreadsheet, page }) => {
    await page.keyboard.type('x');
    await page.keyboard.press('Enter');
    await page.keyboard.press('Control+End');
    expect(await shown(spreadsheet)).toBe('999:199 in view');
    await page.keyboard.press('Control+PageDown');
    await expect(spreadsheet.cell(0, 0)).toBeFocused();
    await page.keyboard.press('Control+PageUp');
    expect(await shown(spreadsheet)).toBe('999:199 in view');
    await page.keyboard.press('Control+z');
    expect(await shown(spreadsheet)).toBe('2:2 in view');
    await page.keyboard.press('Control+f');
    await page.keyboard.type('far');
    await page.keyboard.press('Enter');
    expect(await shown(spreadsheet)).toBe('499:100 in view');
    await page.keyboard.press('Escape');
    expect(await shown(spreadsheet)).toBe('499:100 in view');
    for (let i = 0; i < 4; i++) await page.keyboard.press('ArrowUp');
    for (let i = 0; i < 30; i++) await page.keyboard.press('ArrowDown');
    expect(await shown(spreadsheet)).toBe('525:100 in view');
  });

  test('with undo from a button of the page', async ({ spreadsheet, page }) => {
    await page.keyboard.type('x');
    await page.keyboard.press('Enter');
    await spreadsheet.host.evaluate((el: Host) => {
      el.goTo('CW500');
      document.querySelector<HTMLElement>('#go')!.onclick = () => el.undo();
    });
    await page.locator('#go').click();
    expect(await shown(spreadsheet)).toBe('2:2 in view');
    await expect(page.locator('#go')).toBeFocused();
  });

  test('from the Name Box, the name manager and the list of comments', async ({ spreadsheet, page }) => {
    await spreadsheet.host.evaluate((el: Host) => el.defineName('far', '=Sheet1!$CW$500'));
    const back = async () => {
      await spreadsheet.host.evaluate((el: Host) => el.goTo('C3'));
      expect(await shown(spreadsheet)).toBe('2:2 in view');
    };
    const box = page.getByLabel('Name box').first();
    await box.fill('far');
    await box.press('Enter');
    expect(await shown(spreadsheet)).toBe('499:100 in view');
    await back();
    await spreadsheet.host.evaluate((el: Host) => el.openNameManager());
    await page.getByRole('dialog').getByRole('button', { name: /^Go to/ }).first().click();
    expect(await shown(spreadsheet)).toBe('499:100 in view');
    await back();
    await spreadsheet.host.evaluate((el: Host) => void el.openAllComments());
    await page.getByRole('dialog').getByRole('button', { name: /B500/ }).first().click();
    expect(await shown(spreadsheet)).toBe('499:1 in view');
  });

  test('and to a chart, without going back to the active cell', async ({ spreadsheet, page }) => {
    await spreadsheet.host.evaluate((el: Host) => {
      el.addChart({ type: 'column', source: 'B499:B501', cell: { row: 700, col: 60 }, width: 300, height: 200 });
      el.focus();
    });
    await page.keyboard.press('Alt+Shift+J');
    const chart = page.locator('y11n-chart');
    await expect(chart).toBeInViewport({ ratio: 0.9 });
    await page.waitForTimeout(150);
    await expect(chart).toBeInViewport({ ratio: 0.9 });
    expect(await spreadsheet.host.evaluate((el: Host) => el.shadowRoot.activeElement?.localName)).toBe('y11n-chart');
  });

  test('puts its row where rows stop', async ({ spreadsheet }) => {
    // Not one of whole rows
    await spreadsheet.host.evaluate((el: HTMLElement) => (el.style.height = '409px'));
    for (const cell of ['B500', 'B520', 'B480']) {
      await spreadsheet.host.evaluate((el: Host, to) => el.goTo(to), cell);
      expect(await shown(spreadsheet)).toBe(`${Number(cell.slice(1)) - 1}:1 in view`);
      expect(await spreadsheet.grid.evaluate((grid) => grid.scrollTop % grid.querySelector('.ls-cell')!.getBoundingClientRect().height)).toBe(0);
    }
  });
});

/** A panel of tabs that is hidden: the grid has no size there, and scrolls nowhere. */
test.describe('In a panel that is hidden for a while', () => {
  type Host = any;
  const settled = (page: SpreadsheetPage['page']) => page.evaluate(() => new Promise<void>((done) => requestAnimationFrame(() => setTimeout(() => requestAnimationFrame(() => setTimeout(done))))));

  /** Row numbers in view, below the header row, without a blank place among them. */
  const inView = (s: SpreadsheetPage) =>
    s.grid.evaluate((grid) => {
      const { top, bottom } = grid.getBoundingClientRect();
      const boxes = [...grid.querySelectorAll<HTMLElement>('.ls-row-header')].map((el) => ({ row: Number(el.textContent), box: el.getBoundingClientRect() }));
      return boxes.filter(({ box }) => box.bottom > top + 30 && box.top < bottom - 2).map(({ row }) => row).sort((a, b) => a - b);
    });
  const position = (s: SpreadsheetPage) => s.grid.evaluate((grid) => [grid.scrollTop, ((grid.getRootNode() as ShadowRoot).host as Host)._scrollTop]);
  const show = (s: SpreadsheetPage, shown: boolean) => s.host.evaluate((el, on) => void ((el.parentElement as HTMLElement).style.display = on ? '' : 'none'), shown);

  for (const rows of ['alike', 'of several heights']) {
    const load = async (spreadsheet: SpreadsheetPage) => {
      await spreadsheet.host.evaluate((el: Host) => {
        el.loadWorkbook({
          format: 'y11n-workbook',
          version: 1,
          sheets: [
            { id: 'm', name: 'Main', rows: 600, cols: 8, cells: Object.fromEntries(Array.from({ length: 600 }, (_, i) => [`${i}:0`, { rawValue: `r${i}` }])) },
            { id: 'o', name: 'Other', rows: 20, cols: 5, cells: {} },
          ],
        });
      });
    };

    const start = async (s: SpreadsheetPage) => {
      await load(s);
      if (rows !== 'alike') {
        await s.host.evaluate((el: Host) => {
          el.setRangeFormat({ start: { row: 0, col: 3 }, end: { row: 599, col: 3 } }, { wrap: true });
          el.fromCSV(Array.from({ length: 80 }, () => 'some long text that wraps over several lines of a cell\n\n\n\n').join('\n'), { start: { row: 5, col: 3 } });
          el.setRowHeights({ 3: 60 });
        });
      }
      await s.cell(3, 1).click();
      // With the wheel: rows snap to those that are drawn
      for (let i = 0; i < 6; i++) {
        await s.page.mouse.wheel(0, 700);
        await settled(s.page);
      }
      await s.page.waitForTimeout(300);
      const middle = await inView(s);
      await s.cell(middle[4], 1).click();
      await settled(s.page);
      const before = { rows: await inView(s), top: (await position(s))[0] };
      expect(before.top).toBeGreaterThan(2000);
      expect(before.rows.length).toBeGreaterThan(5);
      return before;
    };

    const quiet: Record<string, (el: Host) => void> = {
      nothing: () => undefined,
      'the workbook is loaded again': (el) => void el.loadWorkbook(el.getWorkbook(), { preserveView: true }),
      'a cell in view is formatted': (el) => void el.setCellFormat('2:2', { bold: true }),
      'another sheet is shown and this one again': (el) => {
        el.activeSheet = 'Other';
        el.activeSheet = 'Main';
      },
    };
    for (const [what, run] of Object.entries(quiet)) {
      test(`it is where it was, with rows ${rows}, when ${what}`, async ({ spreadsheet, page }) => {
        const before = await start(spreadsheet);
        await show(spreadsheet, false);
        await settled(page);
        await spreadsheet.host.evaluate(run);
        await settled(page);
        await show(spreadsheet, true);
        // Rows above are fitted to their text again after a load: then the content is the same, or the position but for a few of them
        const near = rows === 'alike' ? 2 : 200;
        const stays = async () => {
          const [top] = await position(spreadsheet);
          const now = await inView(spreadsheet);
          return now.length > 5 && (Math.abs(top - before.top) < near || (rows !== 'alike' && now[0] === before.rows[0]));
        };
        await expect.poll(stays).toBe(true);
        await settled(page);
        expect(await stays()).toBe(true);
        const [top, known] = await position(spreadsheet);
        expect(known).toBe(top);
        // Rows still snap, and the wheel goes on from here
        expect(await spreadsheet.grid.evaluate((grid) => grid.style.scrollSnapType)).toBe('');
      });
    }

    for (const how of ['hidden', 'out of the document']) {
      test(`the cell gone to while it was ${how} is in view, with rows ${rows}`, async ({ spreadsheet, page }) => {
        await start(spreadsheet);
        await spreadsheet.host.evaluate((el: Host, out) => {
          const panel = ((window as any).panel = el.parentElement);
          (window as any).home = panel.parentElement;
          if (out) panel.remove();
          else panel.style.display = 'none';
          (window as any).sheet = el;
        }, how !== 'hidden');
        await settled(page);
        await page.evaluate(() => (window as any).sheet.goTo('B300'));
        await settled(page);
        await page.evaluate(() => {
          const { panel, home } = window as any;
          panel.style.display = '';
          if (!panel.isConnected) home.append(panel);
        });
        await expect.poll(() => inView(spreadsheet)).toContain(300);
        const box = (await spreadsheet.cell(299, 1).boundingBox())!;
        const grid = (await spreadsheet.grid.boundingBox())!;
        expect(box.y).toBeGreaterThanOrEqual(grid.y);
        expect(box.y + box.height).toBeLessThanOrEqual(grid.y + grid.height + 1);
        const [top, known] = await position(spreadsheet);
        expect(known).toBe(top);
      });
    }
  }
});
