// @vitest-environment jsdom
// What a host that saves the workbook as the user works relies on (2.2.0):
// busy / settle(), commitEdit(), the sheet limit, and the bounds on what a
// stored workbook can make the grid compute or render.
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { filterCellMatches, filteredRows } from '../engine/filter.js';
import type { CellData, GridData } from '../types.js';
import type { Workbook } from '../engine/workbook.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import '../y11n-spreadsheet.js';

function data(entries: Record<string, string>): GridData {
  const map: GridData = new Map();
  for (const [key, rawValue] of Object.entries(entries)) {
    map.set(key, { rawValue, displayValue: rawValue, type: 'text' } as CellData);
  }
  return map;
}

async function createSpreadsheet(rows = 20, cols = 6): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  el.rows = rows;
  el.cols = cols;
  document.body.appendChild(el);
  await el.updateComplete;
  return el;
}

const shadow = (el: Y11nSpreadsheet) => el.shadowRoot!;
const grid = (el: Y11nSpreadsheet) => shadow(el).querySelector('.ls-grid') as HTMLElement;
const editor = (el: Y11nSpreadsheet) => shadow(el).querySelector('#editor') as HTMLInputElement;
const isEditing = (el: Y11nSpreadsheet) => editor(el).style.display !== 'none';
const announcement = (el: Y11nSpreadsheet) => shadow(el).querySelector('[role="log"]')!.textContent!.trim();
const raw = (el: Y11nSpreadsheet, key: string) => el.getData().get(key)?.rawValue ?? '';
const display = (el: Y11nSpreadsheet, key: string) => el.getData().get(key)?.displayValue ?? '';

async function press(el: Y11nSpreadsheet, key: string, mods: KeyboardEventInit = {}) {
  grid(el).dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, composed: true, ...mods }));
  await el.updateComplete;
}

async function typeInEditor(el: Y11nSpreadsheet, value: string) {
  editor(el).value = value;
  editor(el).dispatchEvent(new Event('input', { bubbles: true }));
  await el.updateComplete;
}

type Internals = {
  _selection: { moveTo(row: number, col: number, extend?: boolean): void };
  _clipboardManager: { paste: (...a: unknown[]) => Promise<Array<{ id: string; value: string }>> };
  _handleSheetAdd(): void;
};
const internals = (el: Y11nSpreadsheet) => el as unknown as Internals;

async function select(el: Y11nSpreadsheet, r1: number, c1: number, r2 = r1, c2 = c1) {
  internals(el)._selection.moveTo(r1, c1);
  internals(el)._selection.moveTo(r2, c2, true);
  el.requestUpdate();
  await el.updateComplete;
}

async function enterAt(el: Y11nSpreadsheet, row: number, col: number, value: string) {
  await select(el, row, col);
  await press(el, 'F2');
  await typeInEditor(el, value);
  editor(el).dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, composed: true }));
  await el.updateComplete;
}

function workbook(sheets: Array<Partial<Workbook['sheets'][number]>>): Workbook {
  return {
    format: 'y11n-workbook',
    version: 1,
    sheets: sheets.map((sheet, i) => ({ id: `s${i}`, name: `Sheet${i + 1}`, rows: 20, cols: 6, cells: {}, ...sheet })),
  } as Workbook;
}

describe('host coordination', () => {
  beforeEach(() => {
    document.body.innerHTML = '';
  });

  it('evaluates imported functions only against the finished batch, including redo', async () => {
    const el = await createSpreadsheet();
    const seen: unknown[] = [];
    el.registerFunction('RECORDVALUE', (_ctx, value) => {
      seen.push(value);
      return value;
    });
    el.fromCSV('=RECORDVALUE(B1),12\n=RECORDVALUE(B2),34');
    expect([...seen].sort()).toEqual([12, 34]);
    expect(el.getShownText('1:0')).toBe('34');

    el.undo();
    seen.length = 0;
    el.redo();
    expect([...seen].sort()).toEqual([12, 34]);
    expect(el.getShownText('0:0')).toBe('12');
  });

  it('reports the final values to selection listeners and omits unchanged results from recalculate', async () => {
    const el = await createSpreadsheet();
    el.fromCSV('1,=A1+1');
    const changes: unknown[] = [];
    const results: string[] = [];
    el.addEventListener('recalculate', (event) => changes.push((event as CustomEvent).detail.changes));
    el.addEventListener('selection-change', () => results.push(el.getShownText('0:1')));
    el.fromCSV('=A1+1+0', { start: { row: 0, col: 1 } });
    el.fromCSV('=A1+2', { start: { row: 0, col: 1 } });
    expect(results).toEqual(['2', '3']);
    expect(changes).toEqual([{}, { [el.getSheetId('Sheet1')!]: ['0:1'] }]);
  });

  it('reformats a formula whose plain result matches the previous formatted display', async () => {
    const el = await createSpreadsheet();
    el.setCellFormat('0:0', { numberFormat: { type: 'date', datePattern: 'YYYY' } });
    el.fromCSV('=45000');
    expect(el.getShownText('0:0')).toBe('2023');

    const changes: unknown[] = [];
    el.addEventListener('recalculate', (event) => changes.push((event as CustomEvent).detail.changes));
    el.fromCSV('=2023');
    expect(el.getShownText('0:0')).toBe('1905');
    expect(el.toCSV()).toBe('1905');
    expect(changes).toEqual([{ [el.getSheetId('Sheet1')!]: ['0:0'] }]);
    el.undo();
    expect(el.getShownText('0:0')).toBe('2023');
    el.redo();
    expect(el.getShownText('0:0')).toBe('1905');
    el.loadWorkbook(el.getWorkbook());
    expect(el.getShownText('0:0')).toBe('1905');
  });

  it('reports a pasted formula that changes a number to matching text while changing its format', async () => {
    const el = await createSpreadsheet();
    el.fromCSV('=7');
    const changes: unknown[] = [];
    el.addEventListener('recalculate', (event) => changes.push((event as CustomEvent).detail.changes));
    internals(el)._clipboardManager.paste = async () => [{ id: '0:0', value: '="7"', format: { bold: true } }];
    await el.paste();
    expect(el.getData().get('0:0')).toMatchObject({ type: 'text', displayValue: '7', format: { bold: true } });
    expect(changes).toEqual([{ [el.getSheetId('Sheet1')!]: ['0:0'] }]);
  });

  it('finishes a multi-frame paste before running formulas, formatting numbers and reporting changes', async () => {
    const el = await createSpreadsheet(502, 3);
    let calls = 0;
    el.registerFunction('MARK', (_ctx, value) => {
      calls++;
      return value;
    });
    let ticks = 0;
    el.locale = 'tr';
    el.registerFunction('TICKVALUE', () => ++ticks, { volatile: true });
    el.setData(data({ '0:1': '=TICKVALUE()', '0:2': '=A1*10' }));
    await el.updateComplete;
    el.setCellFormat('0:0', { numberFormat: { type: 'percent', decimals: 0 } });
    const results: string[] = [];
    el.addEventListener('recalculate', () => results.push(el.getShownText('0:0')));
    const previous = el.getShownText('0:1');
    const read = vi.fn(async () => ['=MARK(B501)\t1', ...Array(499).fill('1\t1'), '=SEQUENCE(2)\t0,5'].join('\n'));
    const original = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
    Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { readText: read } });
    const frames: FrameRequestCallback[] = [];
    const frame = vi.spyOn(window, 'requestAnimationFrame').mockImplementation((cb) => (frames.push(cb), 0));
    try {
      const paste = el.paste();
      await vi.waitFor(() => expect(frames.length).toBeGreaterThan(0));
      // Leave both literals and formulas at their previous values until the whole batch is ready.
      expect(el.getShownText('0:1')).toBe(previous);
      expect(calls).toBe(0);
      while (frames.length) frames.shift()!(0);
      await paste;
    } finally {
      frame.mockRestore();
      if (original) Object.defineProperty(navigator, 'clipboard', original);
      else Reflect.deleteProperty(navigator, 'clipboard');
    }
    expect(calls).toBe(1);
    expect(results).toEqual(['%50']);
    expect(el.getShownText('0:2')).toBe('5');
    expect(el.getShownText('501:0')).toBe('2');
  });

  describe('busy and settle()', () => {
    it('cover a clipboard read until the paste is applied', async () => {
      const el = await createSpreadsheet();
      let release!: () => void;
      internals(el)._clipboardManager.paste = () =>
        new Promise((resolve) => (release = () => resolve([{ id: '0:0', value: 'pasted' }])));
      expect(el.busy).toBe(false);
      await press(el, 'v', { ctrlKey: true });
      expect(el.busy).toBe(true);
      let settled = false;
      const settling = el.settle().then(() => (settled = true));
      await new Promise((r) => setTimeout(r, 10));
      expect(settled).toBe(false);
      release();
      await settling;
      expect(el.busy).toBe(false);
      expect(raw(el, '0:0')).toBe('pasted');
    });

    it('cover a change applied over several frames until its last frame', async () => {
      const el = await createSpreadsheet(1200, 2);
      el.setData(data({ '0:0': '1', '1:0': '2' }));
      await el.updateComplete;
      await select(el, 0, 0, 999, 0);
      await press(el, 'd', { ctrlKey: true, altKey: true, code: 'KeyD' });
      expect(el.busy).toBe(true);
      expect(raw(el, '999:0')).toBe('');
      await el.settle();
      expect(el.busy).toBe(false);
      expect(raw(el, '999:0')).toBe('1000');
    });

    it('settle() waits for a paste started by a listener, in the update it awaits or one after', async () => {
      const el = await createSpreadsheet();
      let release!: () => void;
      internals(el)._clipboardManager.paste = () =>
        new Promise((resolve) => (release = () => resolve([{ id: '2:0', value: 'late' }])));
      await enterAt(el, 0, 0, 'x');
      // Clearing the history fires history-change in the next update; its listener asks for
      // another update (locale), whose locale-change listener starts a paste
      el.addEventListener('history-change', () => (el.locale = 'en-US'), { once: true });
      el.addEventListener('locale-change', () => void press(el, 'v', { ctrlKey: true }), { once: true });
      el.setData(data({ '0:0': 'reset' }));
      let settled = false;
      const settling = el.settle().then(() => (settled = true));
      await new Promise((r) => setTimeout(r, 30));
      expect(el.busy).toBe(true);
      expect(settled).toBe(false);
      release();
      await settling;
      expect(el.busy).toBe(false);
    });

    it('resolve at once when nothing is pending', async () => {
      const el = await createSpreadsheet();
      await el.settle();
      expect(el.busy).toBe(false);
    });
  });

  describe('commitEdit()', () => {
    it('commits an open inline edit', async () => {
      const el = await createSpreadsheet();
      await press(el, 'F2');
      await typeInEditor(el, '=1+2');
      el.commitEdit();
      await el.updateComplete;
      expect(isEditing(el)).toBe(false);
      expect(raw(el, '0:0')).toBe('=1+2');
      expect(display(el, '0:0')).toBe('3');
    });

    it('discards a value the cell rejects, as a blur does', async () => {
      const el = await createSpreadsheet();
      el.validateCell = (_key, value) => (value === 'bad' ? 'Not allowed' : null);
      await press(el, 'F2');
      await typeInEditor(el, 'bad');
      el.commitEdit();
      await el.updateComplete;
      expect(isEditing(el)).toBe(false);
      expect(raw(el, '0:0')).toBe('');
    });

    it('leaves an edit open while a large paste is applied, and commits it after settle()', async () => {
      const el = await createSpreadsheet(1200, 3);
      let release!: () => void;
      internals(el)._clipboardManager.paste = () =>
        new Promise((resolve) =>
          (release = () => resolve(Array.from({ length: 600 }, (_, r) => ({ id: `${r}:0`, value: `v${r}` }))))
        );
      await select(el, 0, 0);
      await press(el, 'v', { ctrlKey: true });
      // An edit opened while the clipboard is read
      await select(el, 0, 2);
      await press(el, 'F2');
      await typeInEditor(el, 'typed');
      // The paste's frames wait until released, so it is still being applied below
      const held: FrameRequestCallback[] = [];
      const frame = vi.spyOn(window, 'requestAnimationFrame').mockImplementation((cb) => (held.push(cb), 0));
      release();
      await vi.waitFor(() => expect(held.length).toBeGreaterThan(0));
      expect(el.busy).toBe(true);
      el.commitEdit();
      await el.updateComplete;
      expect(isEditing(el)).toBe(true);
      expect(announcement(el)).toBe('Still pasting. The edit stays open until the paste is done');
      frame.mockRestore();
      for (const cb of held.splice(0)) requestAnimationFrame(cb);
      await el.settle();
      el.commitEdit();
      await el.updateComplete;
      expect(isEditing(el)).toBe(false);
      expect(raw(el, '0:2')).toBe('typed');
      expect(raw(el, '599:0')).toBe('v599');
    });

    const heldPaste = async (el: Y11nSpreadsheet) => {
      let release!: () => void;
      internals(el)._clipboardManager.paste = () =>
        new Promise((resolve) =>
          (release = () => resolve(Array.from({ length: 600 }, (_, r) => ({ id: `${r}:0`, value: `v${r}` }))))
        );
      await select(el, 0, 0);
      await press(el, 'v', { ctrlKey: true });
      return () => release();
    };
    const holdFrames = async (start: () => void) => {
      const held: FrameRequestCallback[] = [];
      const frame = vi.spyOn(window, 'requestAnimationFrame').mockImplementation((cb) => (held.push(cb), 0));
      start();
      await vi.waitFor(() => expect(held.length).toBeGreaterThan(0));
      return () => {
        frame.mockRestore();
        for (const cb of held.splice(0)) requestAnimationFrame(cb);
      };
    };

    it('Enter during a large paste keeps the edit open instead of losing it', async () => {
      const el = await createSpreadsheet(1200, 4);
      const release = await heldPaste(el);
      await select(el, 0, 2);
      await press(el, 'F2');
      await typeInEditor(el, 'typed');
      const frames = await holdFrames(release);
      editor(el).dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, composed: true }));
      await el.updateComplete;
      expect(isEditing(el)).toBe(true);
      frames();
      await el.settle();
      el.commitEdit();
      await el.updateComplete;
      expect(raw(el, '0:2')).toBe('typed');
      expect(raw(el, '599:0')).toBe('v599');
    });

    it('a formula bar commit during a large paste is applied when the paste is done', async () => {
      const el = await createSpreadsheet(1200, 4);
      const release = await heldPaste(el);
      await select(el, 0, 3);
      const frames = await holdFrames(release);
      shadow(el).querySelector('y11n-formula-bar')!.dispatchEvent(
        new CustomEvent('formula-bar-commit', { detail: { value: 'from the bar', cellRef: 'D1' }, bubbles: true, composed: true })
      );
      expect(raw(el, '0:3')).toBe('');
      frames();
      await el.settle();
      expect(raw(el, '0:3')).toBe('from the bar');
      expect(raw(el, '599:0')).toBe('v599');
    });

    it('cancelGestures() ends every drag in progress, not only the newest', async () => {
      const el = await createSpreadsheet();
      const follow = (el as unknown as { _followGesture(c: AbortController, cancel: () => void): void })._followGesture.bind(el);
      const ended: string[] = [];
      const first = new AbortController();
      const second = new AbortController();
      follow(first, () => (ended.push('resize'), first.abort()));
      follow(second, () => (ended.push('selection'), second.abort()));
      el.cancelGestures();
      expect(ended.sort()).toEqual(['resize', 'selection']);
      el.cancelGestures();
      expect(ended).toHaveLength(2);
    });

    it('does nothing when no edit is open', async () => {
      const el = await createSpreadsheet();
      el.setData(data({ '0:0': 'kept' }));
      await el.updateComplete;
      let changes = 0;
      el.addEventListener('operation', () => changes++);
      el.commitEdit();
      el.cancelGestures();
      await el.updateComplete;
      expect(raw(el, '0:0')).toBe('kept');
      expect(changes).toBe(0);
    });
  });

  describe('sheet limit', () => {
    const full = () => workbook(Array.from({ length: 64 }, () => ({})));

    it('addSheet() refuses a 65th sheet', async () => {
      const el = await createSpreadsheet();
      el.loadWorkbook(full());
      expect(() => el.addSheet()).toThrow(RangeError);
      expect(el.sheets.length).toBe(64);
    });

    it('the user is told instead of getting a sheet loadWorkbook() would refuse', async () => {
      const el = await createSpreadsheet();
      el.loadWorkbook(full());
      internals(el)._handleSheetAdd();
      await el.updateComplete;
      expect(el.sheets.length).toBe(64);
      expect(announcement(el)).toBe('A workbook holds at most 64 sheets. Delete one to add another.');
      // One fewer, and the user can add one again
      el.removeSheet(el.sheets[63]);
      internals(el)._handleSheetAdd();
      expect(el.sheets.length).toBe(64);
    });
  });

  it('the user cannot pass 64 sheets when a before-sheets-change listener adds one', async () => {
    const el = await createSpreadsheet();
    el.loadWorkbook(workbook(Array.from({ length: 63 }, () => ({}))));
    el.addEventListener('before-sheets-change', () => el.addSheet('Helper', { activate: false }), { once: true });
    internals(el)._handleSheetAdd();
    expect(el.sheets.length).toBe(64);
  });

  it('loads a sheet whose id is the name of an Object.prototype property', async () => {
    const el = await createSpreadsheet();
    for (const id of ['constructor', '__proto__', 'toString']) {
      el.loadWorkbook(workbook([{ id, cells: { '0:0': { rawValue: 'x' } } }]));
      expect(raw(el, '0:0')).toBe('x');
    }
  });

  describe('filter evaluation', () => {
    it('hides the same rows as checking every criterion of every row', async () => {
      const el = await createSpreadsheet(40, 6);
      let seed = 7;
      const random = () => ((seed = (seed * 1103515245 + 12345) % 2147483648) / 2147483648);
      const pick = <T>(items: T[]) => items[Math.floor(random() * items.length)];
      for (let round = 0; round < 25; round++) {
        const entries: Record<string, string> = {};
        for (let r = 0; r < 40; r++) for (let c = 0; c < 6; c++) if (random() < 0.4) entries[`${r}:${c}`] = pick(['a', 'b', 'c']);
        el.setData(data(entries));
        await el.updateComplete;
        const criteria = new Map<number, Set<string>>();
        for (let c = 0; c < 6; c++) if (random() < 0.6) criteria.set(c, new Set(['a', 'b', 'c', ''].filter(() => random() < 0.5)));
        const top = Math.floor(random() * 5);
        const bottom = 20 + Math.floor(random() * 25);
        const cells = el.getData();
        const hidden = filteredRows(cells, el.rows, { start: { row: top, col: 0 }, end: { row: bottom, col: 5 } }, criteria);
        const matches = (r: number) => [...criteria].every(([c, values]) => filterCellMatches(cells.get(`${r}:${c}`), values));
        const expected = new Set<number>();
        if (criteria.size > 0) {
          for (let r = top + 1; r <= Math.min(bottom, 39); r++) if (!matches(r)) expected.add(r);
        }
        expect([...hidden].sort((a, b) => a - b)).toEqual([...expected].sort((a, b) => a - b));
      }
    });

    it('counts a cell stored under two keys once', async () => {
      const el = await createSpreadsheet();
      el.loadWorkbook(
        workbook([
          {
            cells: { '0:0': { rawValue: 'A' }, '0:1': { rawValue: 'B' }, '1:0': { rawValue: 'yes' }, '01:0': { rawValue: 'yes' } },
            filter: {
              range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
              columns: [
                { col: 0, values: ['yes'] },
                { col: 1, values: ['yes'] },
              ],
            },
          },
        ])
      );
      expect(el.getFilter()?.hiddenRows).toContain(1);
    });

    it('loads a whole-sheet filter on an empty full-size sheet quickly', async () => {
      const el = await createSpreadsheet();
      const columns = Array.from({ length: 16384 }, (_, col) => ({ col, values: [''] }));
      const wb = workbook([
        {
          rows: 1048576,
          cols: 16384,
          filter: { range: { start: { row: 0, col: 0 }, end: { row: 1048575, col: 16383 } }, columns },
        },
      ]);
      const started = performance.now();
      el.loadWorkbook(wb);
      expect(performance.now() - started).toBeLessThan(1500);
      expect(el.getFilter()?.hiddenRows.length).toBe(0);
    });
  });

  describe('calcBudget', () => {
    // Each cell sums a 200,000-value array: some milliseconds each
    const costly = (count: number) => {
      const cells: Record<string, { rawValue: string }> = {};
      for (let r = 0; r < count; r++) cells[`${r}:0`] = { rawValue: '=SUM(SEQUENCE(200000))' };
      return workbook([{ rows: count, cols: 2, cells }]);
    };

    it('stops a load that runs over it, marks what it did not finish and says so', async () => {
      // Without a budget the workload takes well over a second
      const reference = await createSpreadsheet();
      let started = performance.now();
      reference.loadWorkbook(costly(400));
      const unbounded = performance.now() - started;
      expect(unbounded).toBeGreaterThan(1000);
      reference.remove();

      const el = await createSpreadsheet();
      el.calcBudget = 200;
      started = performance.now();
      el.loadWorkbook(costly(400));
      const bounded = performance.now() - started;
      expect(bounded).toBeLessThan(200 + unbounded / 400 + 300);
      await el.updateComplete;
      const shown = Array.from({ length: 400 }, (_, r) => display(el, `${r}:0`));
      expect(shown).toContain('20000100000');
      expect(shown).toContain('#BUSY!');
      expect(raw(el, '399:0')).toBe('=SUM(SEQUENCE(200000))');
      expect(announcement(el)).toContain('Calculation took too long and was stopped');
    }, 60_000);

    it('calculates what it did not finish again after the next change', async () => {
      const el = await createSpreadsheet();
      el.calcBudget = 100;
      el.loadWorkbook(costly(150));
      expect(Array.from({ length: 150 }, (_, r) => display(el, `${r}:0`))).toContain('#BUSY!');
      el.calcBudget = null;
      await enterAt(el, 0, 1, 'x');
      expect(Array.from({ length: 150 }, (_, r) => display(el, `${r}:0`))).not.toContain('#BUSY!');
    });

    it('a formula reading one that runs out of time shows #BUSY! too, and both finish later', async () => {
      const el = await createSpreadsheet();
      let expire = false;
      el.registerFunction('TICK', () => ((expire = true), 0));
      // B1 comes first and pulls A2, which runs out of time while it computes
      el.loadWorkbook(workbook([{ cells: { '0:1': { rawValue: '=A2*2' }, '1:0': { rawValue: '=TICK()+SUM(ABS(SEQUENCE(5000)))' } } }]));
      el.calcBudget = 50;
      const real = Date.now.bind(Date);
      const clock = vi.spyOn(Date, 'now').mockImplementation(() => (expire ? real() + 1e9 : real()));
      expire = false;
      el.loadWorkbook(workbook([{ cells: { '0:1': { rawValue: '=A2*2' }, '1:0': { rawValue: '=TICK()+SUM(ABS(SEQUENCE(5000)))' } } }]));
      clock.mockRestore();
      expect(display(el, '1:0')).toBe('#BUSY!');
      expect(display(el, '0:1')).toBe('#BUSY!');
      el.calcBudget = null;
      await enterAt(el, 5, 2, 'x');
      expect(display(el, '1:0')).toBe('12502500');
      expect(display(el, '0:1')).toBe('25005000');
    });

    it('finishes an edit whose recalculation runs over it, with a spill that has to go and a range that was read', async () => {
      const el = await createSpreadsheet();
      let expire = false;
      el.registerFunction('TICK', (_ctx, x) => ((expire = Number(x) > 1000), 0));
      el.loadWorkbook(workbook([{ cells: {
        '0:0': { rawValue: '1' }, '1:0': { rawValue: '3' }, '0:2': { rawValue: '=SUM(A1:A2)' }, '1:2': { rawValue: '=TICK(A1)+SUM(ABS(SEQUENCE(5000)))' }, '0:4': { rawValue: '=SEQUENCE(A2)+0*A1' }, '6:6': { rawValue: '=A1+1' },
      } }]));
      expect(display(el, '2:4')).toBe('3');
      el.calcBudget = 50;
      const sent = vi.fn();
      el.addEventListener('operation', sent);
      const real = Date.now.bind(Date);
      const clock = vi.spyOn(Date, 'now').mockImplementation(() => (expire ? real() + 1e9 : real()));
      await enterAt(el, 0, 0, '9000');
      clock.mockRestore();
      expect(['0:2', '1:2', '0:4', '6:6'].map((key) => display(el, key))).toEqual(['9003', '#BUSY!', '#BUSY!', '#BUSY!']);
      expect(sent).toHaveBeenCalledTimes(1);
      el.calcBudget = null;
      await enterAt(el, 5, 2, 'x');
      expect(['0:2', '1:2', '0:4', '2:4', '6:6'].map((key) => display(el, key))).toEqual(['9003', '12502500', '1', '3', '9001']);
    });

    it('what a timeout left does not carry over to the next workbook loaded', async () => {
      const second = workbook([{ cells: { '0:1': { rawValue: '=SEQUENCE(2,2,100)' }, '1:0': { rawValue: '=SEQUENCE(2,2,10)' } } }]);
      const fresh = await createSpreadsheet();
      fresh.loadWorkbook(JSON.parse(JSON.stringify(second)));
      const el = await createSpreadsheet();
      el.loadWorkbook(workbook([{ cells: { '1:0': { rawValue: '=SEQUENCE(2,2,D1)' }, '0:3': { rawValue: '1' } } }]));
      el.calcBudget = 1;
      let now = Date.now();
      const clock = vi.spyOn(Date, 'now').mockImplementation(() => (now += 10));
      await enterAt(el, 0, 3, '2');
      clock.mockRestore();
      expect(display(el, '1:0')).toBe('#BUSY!');
      el.calcBudget = null;
      el.loadWorkbook(JSON.parse(JSON.stringify(second)));
      expect(['0:1', '1:0', '1:1'].map((k) => display(el, k))).toEqual(['0:1', '1:0', '1:1'].map((k) => display(fresh, k)));
    });

    it('keeps which overlapping spill wins when a recalculation runs out of time', async () => {
      // A2 spills over B2; B1 would spill over B2 too, and is blocked
      const cells = {
        '1:0': { rawValue: '=SEQUENCE(2,2,D2)' },
        '0:1': { rawValue: '=SEQUENCE(2,2,D1)' },
        '0:3': { rawValue: '1' },
        '1:3': { rawValue: '10' },
        '0:4': { rawValue: '=B2' },
      };
      const reference = await createSpreadsheet();
      reference.loadWorkbook(workbook([{ cells }]));
      expect(display(reference, '0:1')).toBe('#SPILL!');
      const el = await createSpreadsheet();
      el.loadWorkbook(workbook([{ cells }]));
      // Both changes run out of time: each clock reading is 10 ms later
      el.calcBudget = 1;
      let now = Date.now();
      const clock = vi.spyOn(Date, 'now').mockImplementation(() => (now += 10));
      await enterAt(el, 0, 3, '2');
      await enterAt(el, 1, 3, '20');
      clock.mockRestore();
      expect(display(el, '1:0')).toBe('#BUSY!');
      el.calcBudget = null;
      await enterAt(el, 5, 5, 'x');
      await enterAt(reference, 0, 3, '2');
      await enterAt(reference, 1, 3, '20');
      expect(display(reference, '0:4')).toBe('21');
      expect(display(el, '1:0')).toBe(display(reference, '1:0'));
      expect(display(el, '0:1')).toBe(display(reference, '0:1'));
      expect(display(el, '0:4')).toBe(display(reference, '0:4'));
    });

    it('a conditional-format result that ran out of time is not kept past its render', async () => {
      const el = await createSpreadsheet();
      el.addConditionalFormat({
        range: { start: { row: 0, col: 0 }, end: { row: 0, col: 1 } },
        condition: { type: 'formula', formula: '=TRUE' },
        format: { bold: true },
      });
      await el.updateComplete;
      const cf = (el as unknown as { _cf: { invalidate(): void; resultFor(r: number, c: number): unknown } })._cf;
      cf.invalidate();
      el.calcBudget = 1;
      let now = Date.now();
      const clock = vi.spyOn(Date, 'now').mockImplementation(() => (now += 10));
      el.requestUpdate();
      await el.updateComplete;
      clock.mockRestore();
      el.calcBudget = null;
      await el.updateComplete;
      expect(cf.resultFor(0, 1)).not.toBeNull();
    });

    it('a paste of costly formulas is bounded by the budget too', async () => {
      const el = await createSpreadsheet(400, 2);
      el.calcBudget = 200;
      const tsv = Array.from({ length: 300 }, () => '=SUM(SEQUENCE(200000))').join('\n');
      internals(el)._clipboardManager.paste = async () =>
        Array.from({ length: 300 }, (_, r) => ({ id: `${r}:0`, value: '=SUM(SEQUENCE(200000))' }));
      void tsv;
      const started = performance.now();
      await press(el, 'v', { ctrlKey: true });
      await el.settle();
      expect(performance.now() - started).toBeLessThan(1500);
      expect(Array.from({ length: 300 }, (_, r) => display(el, `${r}:0`))).toContain('#BUSY!');
    });

    it('a spill finished before the budget ran out keeps its range afterwards', async () => {
      // A2 spills over B2 after D1 changes; B1 would spill over B2 as well. A2 is computed first.
      const run = async (timeout: boolean) => {
        const el = await createSpreadsheet();
        let expire = false;
        el.registerFunction('TICK', () => {
          if (timeout) expire = true;
          return 0;
        });
        el.loadWorkbook(
          workbook([
            {
              cells: {
                '1:0': { rawValue: '=SEQUENCE(1,2,10+D1+TICK())' },
                '0:1': { rawValue: '=SEQUENCE(D1,2,20)' },
                '0:3': { rawValue: '1' },
              },
            },
          ])
        );
        el.calcBudget = 50;
        const real = Date.now.bind(Date);
        const clock = vi.spyOn(Date, 'now').mockImplementation(() => (expire ? real() + 1e9 : real()));
        // From the moment A2 has been computed in this recalculation, the clock is far past its deadline
        expire = false;
        await enterAt(el, 0, 3, '2');
        clock.mockRestore();
        if (timeout) expect(display(el, '0:1')).toBe('#BUSY!');
        el.calcBudget = null;
        await enterAt(el, 6, 5, 'x');
        return ['1:0', '1:1', '0:1'].map((k) => display(el, k));
      };
      expect(await run(true)).toEqual(await run(false));
    });

    it('a formula reading itself through whole columns is still caught as growing without end', async () => {
      const el = await createSpreadsheet();
      const started = performance.now();
      el.loadWorkbook(
        workbook([{ rows: 1048576, cols: 16, cells: { '1:11': { rawValue: '=CHOOSECOLS(A:J,1)' }, '1:12': { rawValue: '=CHOOSECOLS(A:J,1)' } } }])
      );
      expect(performance.now() - started).toBeLessThan(5000);
      expect([display(el, '1:11'), display(el, '1:12')]).toContain('#SPILL!');
    }, 30_000);

    it('a conditional-format query from code has no budget left over from the last render', async () => {
      const el = await createSpreadsheet(1200, 3);
      el.addConditionalFormat({
        range: { start: { row: 999, col: 0 }, end: { row: 999, col: 0 } },
        condition: { type: 'formula', formula: '=TRUE' },
        format: { bold: true },
      });
      el.calcBudget = 100;
      el.requestUpdate();
      await el.updateComplete;
      const real = Date.now.bind(Date);
      const clock = vi.spyOn(Date, 'now').mockImplementation(() => real() + 1000);
      const result = el.getConditionalFormatResult('999:0');
      clock.mockRestore();
      expect(result).not.toBeNull();
    });

    it('a function applied to each element of a large array stops at the budget', async () => {
      const el = await createSpreadsheet();
      el.calcBudget = 50;
      const started = performance.now();
      el.loadWorkbook(workbook([{ cells: { '0:0': { rawValue: '=SUM(ABS(SEQUENCE(1000000,10)))' } } }]));
      expect(performance.now() - started).toBeLessThan(800);
      expect(display(el, '0:0')).toBe('#BUSY!');
    }, 30_000);

    it('changes nothing for a workbook that fits it', async () => {
      const el = await createSpreadsheet();
      el.calcBudget = 1000;
      el.loadWorkbook(workbook([{ cells: { '0:0': { rawValue: '2' }, '1:0': { rawValue: '=A1*3' } } }]));
      expect(display(el, '1:0')).toBe('6');
      await enterAt(el, 0, 0, '5');
      expect(display(el, '1:0')).toBe('15');
    });
  });

  it('refuses a range read larger than any array may be, without reading it', async () => {
    const el = await createSpreadsheet();
    const started = performance.now();
    el.loadWorkbook(workbook([{ rows: 20000, cols: 16384, cells: { '0:0': { rawValue: '=SUM(A2:XFD12208)' } } }]));
    expect(performance.now() - started).toBeLessThan(1000);
    expect(display(el, '0:0')).toBe('#NUM!');
  });

  it('array arithmetic larger than any array may be is #NUM!, without building it', async () => {
    const el = await createSpreadsheet();
    const started = performance.now();
    el.loadWorkbook(workbook([{ cells: { '0:0': { rawValue: '=ROWS(SEQUENCE(10001)+SEQUENCE(1,1000))' } } }]));
    expect(performance.now() - started).toBeLessThan(500);
    expect(display(el, '0:0')).toBe('#NUM!');
  });

  it('COUNTBLANK of a range too large to read is #NUM!, not 0', async () => {
    const el = await createSpreadsheet();
    el.loadWorkbook(workbook([{ rows: 1048576, cols: 12, cells: { '0:0': { rawValue: '=COUNTBLANK(B1:K1048576)' } } }]));
    expect(display(el, '0:0')).toBe('#NUM!');
  });

  it('an array too large to spill into the sheet is #SPILL!, without writing it', async () => {
    const el = await createSpreadsheet();
    const started = performance.now();
    el.loadWorkbook(workbook([{ rows: 300000, cols: 20, cells: { '0:0': { rawValue: '=SEQUENCE(250000,16)' }, '0:19': { rawValue: '=SEQUENCE(500,500)' } } }]));
    expect(performance.now() - started).toBeLessThan(2000);
    expect(display(el, '0:0')).toBe('#SPILL!');
    expect(display(el, '0:19')).toBe('#SPILL!');
    expect(el.getData().size).toBeLessThan(10);
  });

  it('conditional formats comparing with formulas stop at the render budget', async () => {
    const el = await createSpreadsheet(30, 10);
    const long = '=SUM(' + Array.from({ length: 1900 }, (_, i) => `A${(i % 30) + 1}`).join(',') + ')';
    el.loadWorkbook(
      workbook([
        {
          rows: 30,
          cols: 10,
          cells: Object.fromEntries(
            Array.from({ length: 300 }, (_, i) => [`${Math.floor(i / 10)}:${i % 10}`, { rawValue: String(i) }])
          ),
          conditionalFormats: Array.from({ length: 200 }, (_, i) => ({
            id: `rule-${i}`,
            range: { start: { row: 0, col: 0 }, end: { row: 29, col: 9 } },
            condition: { type: 'cellValue', operator: 'lessThan', value: long },
            format: { bold: true },
          })),
        },
      ])
    );
    el.calcBudget = 100;
    const started = performance.now();
    el.requestUpdate();
    await el.updateComplete;
    expect(performance.now() - started).toBeLessThan(1500);
  }, 60_000);

  it('renders frozen panes only as far as the viewport', async () => {
    const el = await createSpreadsheet();
    const started = performance.now();
    el.loadWorkbook(workbook([{ rows: 1048576, cols: 16384, frozenRows: 1000000, frozenCols: 16000 }]));
    await el.updateComplete;
    expect(performance.now() - started).toBeLessThan(1500);
    expect(shadow(el).querySelectorAll('[data-row][data-col]').length).toBeLessThan(2000);
    expect(el.frozenRows).toBe(1000000);
  });
});
