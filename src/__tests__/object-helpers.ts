/** What the tests of tables, pivot tables and charts in the grid share. Needs jsdom. */
import { expect } from 'vitest';
import type { LitElement } from 'lit';
import type { CellData, GridData, SelectionRange } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import '../y11n-spreadsheet.js';

export type Internals = {
  _selection: { moveTo(row: number, col: number, extend?: boolean): void; activeCell: { row: number; col: number } };
};

export const range = (r1: number, c1: number, r2: number, c2: number): SelectionRange => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });

export function gridData(entries: Record<string, string | Partial<CellData>>): GridData {
  return new Map(
    Object.entries(entries).map(([key, value]) => {
      const cell = typeof value === 'string' ? { rawValue: value } : value;
      return [key, { displayValue: '', type: 'text', rawValue: '', ...cell } as CellData];
    })
  );
}

export async function mount(entries: Record<string, string | Partial<CellData>>): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  el.rows = 20;
  el.cols = 8;
  document.body.appendChild(el);
  el.setData(gridData(entries));
  await el.updateComplete;
  return el;
}

export const raw = (el: Y11nSpreadsheet, key: string) => el.getData().get(key)?.rawValue ?? '';
export const shown = (el: Y11nSpreadsheet, key: string) => el.getData().get(key)?.displayValue ?? '';
export const said = (el: Y11nSpreadsheet) => el.shadowRoot!.querySelector('[role="log"]')!.textContent!.trim();
export const status = (el: Y11nSpreadsheet) => el.shadowRoot!.querySelector('.ls-wrapper > [role="status"].sr-only')!.textContent!.trim();
export const cellEl = (el: Y11nSpreadsheet, key: string) => el.shadowRoot!.querySelector(`[data-key="${key}"]`) as HTMLElement;

export async function go(el: Y11nSpreadsheet, row: number, col: number, row2 = row, col2 = col): Promise<void> {
  const selection = (el as unknown as Internals)._selection;
  selection.moveTo(row, col);
  if (row2 !== row || col2 !== col) selection.moveTo(row2, col2, true);
  el.requestUpdate();
  await el.updateComplete;
}

export async function press(el: Y11nSpreadsheet, key: string, init: KeyboardEventInit = {}): Promise<boolean> {
  const grid = el.shadowRoot!.querySelector('.ls-grid')!;
  const event = new KeyboardEvent('keydown', { key, bubbles: true, composed: true, cancelable: true, ...init });
  grid.dispatchEvent(event);
  await el.updateComplete;
  return event.defaultPrevented;
}

export async function type(el: Y11nSpreadsheet, row: number, col: number, text: string): Promise<void> {
  await go(el, row, col);
  await press(el, 'F2');
  const editor = el.shadowRoot!.querySelector('#editor') as HTMLInputElement;
  editor.value = text;
  editor.dispatchEvent(new Event('input', { bubbles: true }));
  await el.updateComplete;
  editor.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, composed: true }));
  await el.updateComplete;
}

/** Undo everything, then redo it: both ends must be as they were. */
export async function thereAndBack(el: Y11nSpreadsheet, before: unknown): Promise<void> {
  const after = el.getWorkbook();
  let steps = 0;
  while (el.canUndo) {
    expect(el.undo()).toBe(true);
    steps++;
  }
  expect(el.getWorkbook()).toEqual(before);
  for (let i = 0; i < steps; i++) expect(el.redo()).toBe(true);
  expect(el.getWorkbook()).toEqual(after);
  await el.updateComplete;
}

/** The open dialog of a kind, once it is loaded. */
export async function openDialog<T extends LitElement>(el: Y11nSpreadsheet, tag: string): Promise<T> {
  for (let i = 0; i < 100 && !el.shadowRoot!.querySelector(tag); i++) await new Promise((r) => setTimeout(r, 10));
  const found = el.shadowRoot!.querySelector(tag) as T;
  await found.updateComplete;
  return found;
}
