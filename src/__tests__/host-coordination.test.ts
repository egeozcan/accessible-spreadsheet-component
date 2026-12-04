// @vitest-environment jsdom
// What a host that saves the workbook as the user works relies on (2.2.0):
// busy / settle(), commitEdit(), the sheet limit, and the bounds on what a
// stored workbook can make the grid compute or render.
import { beforeEach, describe, expect, it } from 'vitest';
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
  _evaluateFilter(
    range: { start: { row: number; col: number }; end: { row: number; col: number } },
    criteria: Map<number, Set<string>>
  ): { hidden: Set<number> };
  _rowMatches(row: number, criteria: Map<number, Set<string>>): boolean;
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

    it('commits a formula bar draft', async () => {
      const el = await createSpreadsheet();
      const bar = shadow(el).querySelector('y11n-formula-bar')!;
      await (bar as unknown as { updateComplete: Promise<unknown> }).updateComplete;
      const input = bar.shadowRoot!.querySelector<HTMLInputElement>('input:not(.name-box)')!;
      input.value = 'typed';
      input.dispatchEvent(new Event('input', { bubbles: true }));
      el.commitEdit();
      await el.updateComplete;
      expect(raw(el, '0:0')).toBe('typed');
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
        const { hidden } = internals(el)._evaluateFilter({ start: { row: top, col: 0 }, end: { row: bottom, col: 5 } }, criteria);
        const expected = new Set<number>();
        if (criteria.size > 0) {
          for (let r = top + 1; r <= Math.min(bottom, 39); r++) if (!internals(el)._rowMatches(r, criteria)) expected.add(r);
        }
        expect([...hidden].sort((a, b) => a - b)).toEqual([...expected].sort((a, b) => a - b));
      }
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
