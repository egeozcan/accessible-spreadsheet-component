import { test, expect, type SpreadsheetPage } from './fixtures';

/**
 * Every dialog in small windows: no control is drawn over another one, and
 * whatever has the focus can be seen whole.
 */

type Host = any;
const tabs = ['number', 'alignment', 'font', 'border', 'fill', 'protection'] as const;

/** What opens each, and where the dialog is */
const DIALOGS: Record<string, { on: string; at?: string; open: (el: Host, arg?: string) => unknown; arg?: string; then?: string; keys?: string[] }> = {
  ...Object.fromEntries(tabs.map((tab) => [`format: ${tab}`, { on: 'y11n-format-dialog', open: (el: Host, tab?: string) => el.openFormatDialog(tab), arg: tab }])),
  table: { on: 'y11n-table-dialog', at: 'F3:G4', open: (el) => el.openTableDialog() },
  'table options': { on: 'y11n-table-dialog', at: 'A2', open: (el) => el.openTableDialog() },
  pivot: { on: 'y11n-pivot-dialog', at: 'A2', open: (el) => el.openPivotDialog() },
  chart: { on: 'y11n-chart-dialog', at: 'A2', open: (el) => el.openChartDialog() },
  sparkline: { on: 'y11n-sparkline-dialog', at: 'F3', open: (el) => el.openSparklineDialog() },
  slicer: { on: 'y11n-slicer-dialog', at: 'A2', open: (el) => el.openSlicerDialog() },
  'validation: rule': { on: 'y11n-validation-dialog', at: 'F3', open: (el) => el.openValidationDialog() },
  'validation: input message': { on: 'y11n-validation-dialog', at: 'F3', open: (el) => el.openValidationDialog(), then: '[role=tab]:nth-child(2)' },
  'validation: error': { on: 'y11n-validation-dialog', at: 'F3', open: (el) => el.openValidationDialog(), then: '[role=tab]:nth-child(3)' },
  'goal seek': { on: 'y11n-goal-seek-dialog', at: 'D2', open: (el) => el.openGoalSeek() },
  'data table': { on: 'y11n-data-table-dialog', at: 'F3:G6', open: (el) => el.openDataTableDialog() },
  scenarios: { on: 'y11n-scenario-dialog', at: 'B2', open: (el) => el.openScenarioManager() },
  'row height': { on: 'y11n-size-dialog', at: 'A3', open: (el) => el.openSizeDialog('row') },
  names: { on: 'y11n-name-manager', open: (el) => el.openNameManager() },
  'conditional formats': { on: 'y11n-conditional-format-dialog', at: 'B2', open: (el) => el.openConditionalFormatManager() },
  'a conditional format': { on: 'y11n-conditional-format-dialog', at: 'B2', open: (el) => el.openConditionalFormatManager(), then: '.primary' },
  comment: { on: 'y11n-comment-card', at: 'C3', open: (el) => el.openComments() },
  'comments of the sheet': { on: 'y11n-comments-dialog', open: (el) => el.openAllComments() },
  'paste special': { on: '.ls-paste-special', open: (el) => el.openPasteSpecial() },
  find: { on: '.ls-find', open: (el) => el.openFind() },
  'merging values': { on: 'y11n-merge-dialog', at: 'B2:C3', open: (el) => (el.removeTable(el.getTables()[0].id), el.goTo('B2:C3'), el.mergeSelection('cells')) },
  'an input warning': {
    on: 'y11n-input-warning',
    at: 'F3',
    open: (el) => (el.addValidation({ ranges: [{ start: { row: 2, col: 5 }, end: { row: 2, col: 5 } }], type: 'whole', operator: 'greaterThan', formula1: '=5', error: { style: 'warning', title: 'Few', text: 'That is fewer than usual. '.repeat(6) } }), el.goTo('F3')),
    keys: ['1', 'Enter'],
  },
  filter: { on: '.ls-filter-menu', at: 'A1', open: (el) => (el.setFilter({ start: { row: 6, col: 0 }, end: { row: 9, col: 1 } }), el.openFilterMenu(0)) },
};

async function fill(s: SpreadsheetPage) {
  await s.host.evaluate((el: Host) => {
    const rows = [['Region', 'Units', 'Price', 'Total'], ...['North', 'South', 'East', 'West'].map((name, i) => [name, `${i + 3}`, '20', `=B${i + 2}*C${i + 2}`])];
    el.setData(new Map(rows.flatMap((row, r) => row.map((rawValue, c) => [`${r}:${c}`, { rawValue, displayValue: rawValue, type: 'text' }] as const))));
    el.currentUser = { id: 'u1', name: 'Ann' };
    el.addComment({ row: 2, col: 2 }, 'Is this with tax?');
    el.defineName('Prices', '=Sheet1!$C$2:$C$5');
    el.addTable({ start: { row: 0, col: 0 }, end: { row: 4, col: 3 } }, { name: 'Sales' });
  });
}

/** The controls of the dialog that can be seen, each cut to what is seen of it. */
const seen = (s: SpreadsheetPage, on: string) =>
  s.shadow(on).evaluate((dialog: HTMLElement) => {
    const root = dialog.shadowRoot ?? dialog;
    const parent = (el: Element): Element | null => el.assignedSlot ?? el.parentElement ?? (el.getRootNode() as ShadowRoot).host ?? null;
    const cut = (el: Element) => {
      let { left, top, right, bottom } = el.getBoundingClientRect();
      for (let up = parent(el); up && up !== document.documentElement; up = parent(up)) {
        if (getComputedStyle(up).overflow === 'visible') continue;
        const box = up.getBoundingClientRect();
        [left, top, right, bottom] = [Math.max(left, box.left), Math.max(top, box.top), Math.min(right, box.right), Math.min(bottom, box.bottom)];
      }
      return { left, top, right, bottom };
    };
    const controls = [...root.querySelectorAll<HTMLElement>('button, input, select, textarea, [role=tab], [role=option], label, legend')].filter((el) => el.checkVisibility() && !el.closest('.sr-only'));
    const name = (el: HTMLElement) => `${el.tagName.toLowerCase()} ${el.id || el.textContent!.trim().slice(0, 30)}`;
    const boxes = controls.map((el) => ({ el, ...cut(el) })).filter((b) => b.right - b.left > 1 && b.bottom - b.top > 1);
    const over: string[] = [];
    boxes.forEach((a, i) =>
      boxes.slice(i + 1).forEach((b) => {
        if (a.el.contains(b.el) || b.el.contains(a.el)) return;
        const [w, h] = [Math.min(a.right, b.right) - Math.max(a.left, b.left), Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top)];
        if (w > 1.5 && h > 1.5) over.push(`${name(a.el)} and ${name(b.el)}`);
      })
    );
    return { over, controls: boxes.length };
  });

/** What has the focus, and how it is cut off or covered. */
const focused = (s: SpreadsheetPage) =>
  s.page.evaluate(() => {
    let el = document.activeElement as HTMLElement;
    while (el.shadowRoot?.activeElement) el = el.shadowRoot.activeElement as HTMLElement;
    const { left, top, right, bottom, width, height } = el.getBoundingClientRect();
    const name = `${el.tagName.toLowerCase()} ${el.id || el.getAttribute('aria-label') || el.textContent!.trim().slice(0, 30)}`;
    const root = el.getRootNode() as ShadowRoot | Document;
    // Lists and texts may be longer than there is room for: what is seen of them then is their start
    const tall = height > innerHeight / 2;
    const points = [[left + 3, top + 3], [right - 3, top + 3], ...(tall ? [] : [[left + 3, bottom - 3], [right - 3, bottom - 3]]), [left + width / 2, top + Math.min(height, 20) / 2]];
    const hidden = points.filter(([x, y]) => {
      const at = root.elementFromPoint(x, y);
      return !at || !(el.contains(at) || at.contains(el));
    });
    return { name, hidden: hidden.length, ring: left < 0 || right > innerWidth };
  });

/** The windows, and how tall the grid is in them */
for (const [width, height, tall] of [
  [320, 256, 256],
  [390, 600, 400],
  [480, 800, 400],
]) {
  for (const [title, { on, at = 'A2', open, arg, then, keys = [] }] of Object.entries(DIALOGS)) {
    test(`${title} at ${width}x${height}`, async ({ spreadsheet, page }) => {
      await page.setViewportSize({ width, height });
      await page.addStyleTag({ content: `body { padding: 0 !important } h1, body > p { display: none } .demo-container { height: ${tall}px !important; border: 0 !important }` });
      await fill(spreadsheet);
      await spreadsheet.host.evaluate((el: Host, ref) => el.goTo(ref), at);
      await spreadsheet.host.evaluate(open as (el: Element, arg?: string) => unknown, arg);
      if (keys.length) await spreadsheet.host.evaluate((el: Host) => el.focus());
      for (const key of keys) await page.keyboard.press(key);
      const dialog = spreadsheet.shadow(on);
      await expect(dialog).toBeVisible();
      if (then) await dialog.locator(then).first().click();
      // Measured, and measured again
      await page.waitForTimeout(80);
      const looked = await seen(spreadsheet, on);
      expect(looked.over).toEqual([]);
      expect(looked.controls).toBeGreaterThan(1);

      const all = new Set<string>();
      for (let i = 0; i < 60; i++) {
        await page.keyboard.press('Tab');
        const { name, hidden, ring } = await focused(spreadsheet);
        expect({ name, hidden, ring }).toEqual({ name, hidden: 0, ring: false });
        if (all.has(name)) break;
        all.add(name);
        expect((await seen(spreadsheet, on)).over, name).toEqual([]);
      }
      expect(all.size).toBeGreaterThan(1);
    });
  }
}
