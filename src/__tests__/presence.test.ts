// @vitest-environment jsdom
/**
 * Presence: where co-editors are (`collaborators`), drawn in the cells they
 * are on, read by screen readers on landing there, announced with
 * Alt+Shift+P; and this grid's own presence (`presence-change`).
 */
import { afterEach, describe, expect, it } from 'vitest';
import type { Collaborator, PresenceChangeDetail } from '../index.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import '../y11n-spreadsheet.js';
import type { Workbook } from '../engine/workbook.js';

const WORKBOOK: Workbook = {
  format: 'y11n-workbook',
  version: 1,
  sheets: [
    { id: 'main', name: 'Main', rows: 20, cols: 6, cells: { '0:0': { rawValue: 'Item' }, '2:1': { rawValue: '12' } } },
    { id: 'other', name: 'Other', rows: 10, cols: 4, cells: {} },
  ],
};

const shadow = (el: Y11nSpreadsheet) => el.shadowRoot!;
const cellEl = (el: Y11nSpreadsheet, row: number, col: number) =>
  shadow(el).querySelector(`[data-row="${row}"][data-col="${col}"]`) as HTMLElement;
const grid = (el: Y11nSpreadsheet) => shadow(el).querySelector('.ls-grid') as HTMLElement;
const announcement = (el: Y11nSpreadsheet) => shadow(el).querySelector('[role="log"]')!.textContent!.trim();
const tag = (el: Y11nSpreadsheet, row: number, col: number) =>
  cellEl(el, row, col).querySelector('.ls-presence-tag')?.textContent?.trim() ?? null;
const srText = (el: Y11nSpreadsheet, row: number, col: number) =>
  cellEl(el, row, col).querySelector('.ls-presence-label')?.textContent?.trim() ?? null;

async function mount(setup?: (el: Y11nSpreadsheet) => void): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  setup?.(el);
  document.body.appendChild(el);
  await el.updateComplete;
  el.loadWorkbook(WORKBOOK);
  await el.updateComplete;
  return el;
}

async function press(el: Y11nSpreadsheet, key: string, init: KeyboardEventInit = {}): Promise<void> {
  grid(el).dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, composed: true, ...init }));
  await el.updateComplete;
}

const ana: Collaborator = { id: 'u1', name: 'Ana', color: '#0b57d0', sheet: 'main', activeCell: '2:1' };
const bo: Collaborator = { id: 'u2', name: 'Bo', color: '#b3261e', sheet: 'main', activeCell: '2:1' };

afterEach(() => {
  document.body.innerHTML = '';
});

describe('collaborators in the cells', () => {
  it('draws an outline and a name tag on the collaborator\'s cell, and nothing elsewhere', async () => {
    const el = await mount();
    el.collaborators = [ana];
    await el.updateComplete;
    const cell = cellEl(el, 2, 1);
    const outline = cell.querySelector('.ls-presence') as HTMLElement;
    expect(outline).not.toBeNull();
    expect(outline.getAttribute('aria-hidden')).toBe('true');
    expect(outline.style.getPropertyValue('--_presence-color')).toBe('#0b57d0');
    expect(tag(el, 2, 1)).toBe('Ana');
    expect(cellEl(el, 0, 0).querySelector('.ls-presence')).toBeNull();
    expect(srText(el, 0, 0)).toBeNull();
  });

  it('shows «Ana +1» when two are on the same cell, the first one\'s colour', async () => {
    const el = await mount();
    el.collaborators = [ana, bo];
    await el.updateComplete;
    expect(tag(el, 2, 1)).toBe('Ana +1');
    const outline = cellEl(el, 2, 1).querySelector('.ls-presence') as HTMLElement;
    expect(outline.style.getPropertyValue('--_presence-color')).toBe('#0b57d0');
  });

  it('puts someone who is editing first', async () => {
    const el = await mount();
    el.collaborators = [ana, { ...bo, editing: true }];
    await el.updateComplete;
    expect(tag(el, 2, 1)).toBe('Bo +1');
    expect(srText(el, 2, 1)).toBe(', Bo is editing, Ana is here');
  });

  it('gives a collaborator without a colour one of its own, the same for the same id', async () => {
    const el = await mount();
    el.collaborators = [{ ...ana, color: undefined }];
    await el.updateComplete;
    const first = (cellEl(el, 2, 1).querySelector('.ls-presence') as HTMLElement).style.getPropertyValue('--_presence-color');
    expect(first).toMatch(/^#[0-9a-f]{6}$/);
    el.collaborators = [{ ...ana, color: undefined, activeCell: '0:0' }];
    await el.updateComplete;
    expect((cellEl(el, 0, 0).querySelector('.ls-presence') as HTMLElement).style.getPropertyValue('--_presence-color')).toBe(first);
  });

  it('reads who is on the cell to screen readers, as whole sentences', async () => {
    const el = await mount();
    el.collaborators = [ana];
    await el.updateComplete;
    expect(srText(el, 2, 1)).toBe(', Ana is here');
    el.collaborators = [{ ...ana, editing: true }];
    await el.updateComplete;
    expect(srText(el, 2, 1)).toBe(', Ana is editing');
    el.collaborators = [ana, bo];
    await el.updateComplete;
    expect(srText(el, 2, 1)).toBe(', Ana and Bo are here');
    el.collaborators = [ana, bo, { ...bo, id: 'u3', name: 'Cem' }];
    await el.updateComplete;
    expect(srText(el, 2, 1)).toBe(', Ana, Bo, and Cem are here');
  });

  it('reads them in Turkish', async () => {
    const el = await mount((e) => (e.locale = 'tr-TR'));
    el.collaborators = [ana];
    await el.updateComplete;
    expect(srText(el, 2, 1)).toBe(', Ana burada');
    el.collaborators = [{ ...ana, editing: true }];
    await el.updateComplete;
    expect(srText(el, 2, 1)).toBe(', Ana düzenliyor');
    el.collaborators = [ana, bo];
    await el.updateComplete;
    expect(srText(el, 2, 1)).toBe(', Ana ve Bo buradalar');
    el.collaborators = [{ ...ana, editing: true }, { ...bo, editing: true }, { ...bo, id: 'u3', name: 'Cem' }];
    await el.updateComplete;
    expect(srText(el, 2, 1)).toBe(', Ana ve Bo düzenliyorlar, Cem burada');
  });

  it('does not show collaborators on another sheet, and shows them when that sheet is', async () => {
    const el = await mount();
    el.collaborators = [{ ...ana, sheet: 'other', activeCell: '0:0' }];
    await el.updateComplete;
    expect(shadow(el).querySelector('.ls-presence')).toBeNull();
    el.activateSheet('Other');
    await el.updateComplete;
    expect(tag(el, 0, 0)).toBe('Ana');
  });

  it('keeps the joins and leaves silent', async () => {
    const el = await mount();
    const polite = () => shadow(el).querySelector('[role="status"]')!.textContent!.trim();
    const before = [polite(), announcement(el)];
    el.collaborators = [{ ...ana, activeCell: '0:0' }];
    await el.updateComplete;
    expect([polite(), announcement(el)]).toEqual(before);
    el.collaborators = [];
    await el.updateComplete;
    expect([polite(), announcement(el)]).toEqual(before);
    expect(shadow(el).querySelector('.ls-presence')).toBeNull();
  });

  it('sets no style attribute as text', async () => {
    const el = await mount();
    const set = Element.prototype.setAttribute;
    const written: string[] = [];
    Element.prototype.setAttribute = function (this: Element, name: string, value: string) {
      if (name === 'style') written.push(value);
      return set.call(this, name, value);
    };
    try {
      el.collaborators = [ana, { ...bo, activeCell: '0:0' }];
      await el.updateComplete;
    } finally {
      Element.prototype.setAttribute = set;
    }
    expect(written).toEqual([]);
    expect(shadow(el).querySelectorAll('.ls-presence')).toHaveLength(2);
  });
});

describe('presence-change', () => {
  async function recording(): Promise<{ el: Y11nSpreadsheet; events: PresenceChangeDetail[] }> {
    const el = await mount();
    const events: PresenceChangeDetail[] = [];
    el.addEventListener('presence-change', (e) => events.push((e as CustomEvent<PresenceChangeDetail>).detail));
    return { el, events };
  }

  it('fires when the active cell moves, with the sheet id, cell and range', async () => {
    const { el, events } = await recording();
    await press(el, 'ArrowDown');
    expect(events).toEqual([
      { sheet: 'main', activeCell: '1:0', range: { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }, editing: false },
    ]);
  });

  it('bubbles out of the shadow root', async () => {
    const el = await mount();
    let seen = 0;
    document.body.addEventListener('presence-change', () => seen++);
    await press(el, 'ArrowRight');
    expect(seen).toBe(1);
  });

  it('fires when the selection grows', async () => {
    const { el, events } = await recording();
    await press(el, 'ArrowRight', { shiftKey: true });
    expect(events).toHaveLength(1);
    expect(events[0].range).toEqual({ start: { row: 0, col: 0 }, end: { row: 0, col: 1 } });
  });

  it('fires when editing starts and ends', async () => {
    const { el, events } = await recording();
    await press(el, 'F2');
    expect(events.map((e) => e.editing)).toEqual([true]);
    await press(el, 'Escape');
    expect(events.map((e) => e.editing)).toEqual([true, false]);
  });

  it('fires when another sheet is shown', async () => {
    const { el, events } = await recording();
    el.activateSheet('Other');
    await el.updateComplete;
    expect(events.map((e) => e.sheet)).toEqual(['other']);
  });

  it('does not fire when nothing about the presence changed', async () => {
    const { el, events } = await recording();
    el.collaborators = [ana];
    await el.updateComplete;
    el.setCellFormat('3:3', { bold: true });
    await el.updateComplete;
    el.requestUpdate();
    await el.updateComplete;
    // Moving to where it already is
    el.goTo('A1');
    await el.updateComplete;
    expect(events).toEqual([]);
  });
});

describe('Alt+Shift+P', () => {
  const altShiftP = (el: Y11nSpreadsheet) => press(el, 'P', { code: 'KeyP', altKey: true, shiftKey: true });

  it('announces where everyone is', async () => {
    const el = await mount();
    el.collaborators = [{ ...ana, editing: true }, { ...bo, sheet: 'other', activeCell: '0:0' }];
    await el.updateComplete;
    await altShiftP(el);
    expect(announcement(el)).toBe('Ana: Main B3, editing. Bo: Other A1.');
  });

  it('says when no one else is here', async () => {
    const el = await mount();
    await altShiftP(el);
    expect(announcement(el)).toBe('No one else is here');
  });

  it('says a sheet this grid does not have is elsewhere', async () => {
    const el = await mount();
    el.collaborators = [{ ...ana, sheet: 'gone' }];
    await el.updateComplete;
    await altShiftP(el);
    expect(announcement(el)).toBe('Ana: on a sheet not shown here.');
  });

  it('announces in Turkish', async () => {
    const el = await mount((e) => (e.locale = 'tr-TR'));
    await altShiftP(el);
    expect(announcement(el)).toBe('Burada başka kimse yok');
    el.collaborators = [{ ...ana, editing: true }, { ...bo, sheet: 'other', activeCell: '0:0' }];
    await el.updateComplete;
    await altShiftP(el);
    expect(announcement(el)).toBe('Ana: Main B3, düzenliyor. Bo: Other A1.');
  });
});

describe('goToCollaborator', () => {
  it('shows the collaborator\'s sheet and moves the active cell to their cell', async () => {
    const el = await mount();
    el.collaborators = [{ ...ana, sheet: 'other', activeCell: '3:2' }];
    await el.updateComplete;
    expect(el.goToCollaborator('u1')).toBe(true);
    await el.updateComplete;
    expect(el.activeSheet).toBe('Other');
    expect(el.getSelection().activeCell).toEqual({ row: 3, col: 2 });
  });

  it('commits an open edit first, as other navigation does', async () => {
    const el = await mount();
    el.collaborators = [ana];
    await el.updateComplete;
    await press(el, 'F2');
    const editor = shadow(el).querySelector('#editor') as HTMLInputElement;
    editor.value = 'typed';
    editor.dispatchEvent(new Event('input', { bubbles: true }));
    await el.updateComplete;
    expect(el.goToCollaborator('u1')).toBe(true);
    await el.updateComplete;
    expect(el.getSheetData('Main').get('0:0')?.rawValue).toBe('typed');
    expect(el.getSelection().activeCell).toEqual({ row: 2, col: 1 });
  });

  it('returns false for someone unknown, or a cell this grid does not have', async () => {
    const el = await mount();
    el.collaborators = [{ ...ana, activeCell: '99:0' }, { ...bo, sheet: 'gone' }, { ...bo, id: 'u3', activeCell: 'B3' }];
    await el.updateComplete;
    expect(el.goToCollaborator('nobody')).toBe(false);
    expect(el.goToCollaborator('u1')).toBe(false);
    expect(el.goToCollaborator('u2')).toBe(false);
    expect(el.goToCollaborator('u3')).toBe(false);
    expect(el.getSelection().activeCell).toEqual({ row: 0, col: 0 });
  });
});
