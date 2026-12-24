// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import type { CellData, GridData } from '../types.js';
import type { Y11nSpreadsheet } from '../y11n-spreadsheet.js';
import { pseudoStrings } from '../i18n/__tests__/pseudo.js';
import '../y11n-spreadsheet.js';

function data(entries: Record<string, string>): GridData {
  const map: GridData = new Map();
  for (const [key, rawValue] of Object.entries(entries)) {
    const type = rawValue !== '' && !Number.isNaN(Number(rawValue)) ? 'number' : 'text';
    map.set(key, { rawValue, displayValue: rawValue, type } as CellData);
  }
  return map;
}

/** A1:B4: a header row, names and numbers; C2 holds a list. */
const TABLE = {
  '0:0': 'Ad',
  '0:1': 'Tutar',
  '1:0': 'Ayşe',
  '1:1': '1234.5',
  '2:0': 'Bora',
  '2:1': '20',
  '3:0': 'Cem',
  '3:1': '7',
  '1:2': '={{1;2;3}}',
};

async function createSpreadsheet(setup: (el: Y11nSpreadsheet) => void): Promise<Y11nSpreadsheet> {
  const el = document.createElement('y11n-spreadsheet') as Y11nSpreadsheet;
  el.rows = 12;
  el.cols = 5;
  setup(el);
  document.body.appendChild(el);
  await el.updateComplete;
  el.setData(data(TABLE));
  await el.updateComplete;
  return el;
}

const shadow = (el: Y11nSpreadsheet) => el.shadowRoot!;
const grid = (el: Y11nSpreadsheet) => shadow(el).querySelector('.ls-grid') as HTMLElement;
const editor = (el: Y11nSpreadsheet) => shadow(el).querySelector('#editor') as HTMLInputElement;
const status = (el: Y11nSpreadsheet) => shadow(el).querySelector('.ls-wrapper > [role="status"]')!.textContent!.trim();
const log = (el: Y11nSpreadsheet) => shadow(el).querySelector('[role="log"]')!.textContent!.trim();

async function press(el: Y11nSpreadsheet, key: string, mods: KeyboardEventInit = {}) {
  grid(el).dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, composed: true, ...mods }));
  await el.updateComplete;
}
async function pressInEditor(el: Y11nSpreadsheet, key: string) {
  editor(el).dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, composed: true }));
  await el.updateComplete;
}
/** Move the active cell to (row, col) from A1. */
async function goTo(el: Y11nSpreadsheet, row: number, col: number) {
  await press(el, 'Home', { ctrlKey: true });
  for (let i = 0; i < row; i++) await press(el, 'ArrowDown');
  for (let i = 0; i < col; i++) await press(el, 'ArrowRight');
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('active cell context', () => {
  it('can repeat the same announcement and skips empty, duplicate and out-of-bounds labels', async () => {
    const el = await createSpreadsheet(() => {});
    el.goTo('B2');
    el.announceCellContext();
    await el.updateComplete;
    expect(log(el)).toBe('B2: 1234.5');
    el.headerRow = 0;
    el.labelColumn = 0;
    el.fromCSV('Ad,Name\nName');
    el.announceCellContext();
    await el.updateComplete;
    expect(log(el)).toBe('B2, Name: 1234.5');
    const changes: MutationRecord[] = [];
    const observer = new MutationObserver((batch) => changes.push(...batch));
    observer.observe(shadow(el).querySelector('[role="log"]')!, { childList: true, subtree: true, characterData: true });
    el.announceCellContext();
    await el.updateComplete;
    observer.disconnect();
    expect(changes.length).toBeGreaterThan(0);
    el.labelColumn = 99;
    el.headerRow = 5;
    el.announceCellContext();
    await el.updateComplete;
    expect(log(el)).toBe('B2: 1234.5');
  });

  it('reads the current labels after a sort, filter and freeze', async () => {
    const el = await createSpreadsheet((e) => {
      e.headerRow = 0;
      e.labelColumn = 0;
    });
    const range = { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } };
    el.sort(range, { col: 1, direction: 'ascending' }, { hasHeader: true });
    el.setFilter(range, [{ col: 0, values: ['Cem'] }]);
    el.freezePanes(1, 1);
    el.goTo('B2');
    el.announceCellContext();
    await el.updateComplete;
    expect(log(el)).toBe('B2, Tutar, Cem: 7');
  });
});

describe('a grid with locale tr', () => {
  it('announces the active cell and the selection in Turkish', async () => {
    const el = await createSpreadsheet((e) => (e.locale = 'tr'));
    await goTo(el, 1, 1);
    expect(status(el)).toBe('B2: 1234,5');
    await goTo(el, 1, 0);
    await press(el, 'ArrowDown', { shiftKey: true });
    await press(el, 'ArrowRight', { shiftKey: true });
    expect(status(el)).toBe('B3: 20, 2 satır, 2 sütun seçili');
    await goTo(el, 1, 2);
    expect(status(el)).toMatch(/^C2: .*, 3 öğeli liste\. Değerleri göstermek için Alt\+Down$/);
  });

  it('reads label text on demand without changing focus, selection or normal announcements', async () => {
    const el = await createSpreadsheet((e) => {
      e.locale = 'tr';
      e.headerRow = 0;
      e.labelColumn = 0;
      e.readOnly = true;
    });
    await goTo(el, 1, 1);
    const selection = el.getSelection();
    const shortcut = { altKey: true, shiftKey: true, code: 'KeyH' };
    await press(el, 'H', shortcut);
    expect(log(el)).toBe('B2, Tutar, Ayşe: 1234,5');
    expect(status(el)).toBe('B2: 1234,5');
    expect(el.getSelection()).toEqual(selection);
  });

  it('announces editing and committing in Turkish', async () => {
    const el = await createSpreadsheet((e) => (e.locale = 'tr'));
    await goTo(el, 2, 1);
    await press(el, 'F2');
    expect(log(el)).toBe('B3 düzenleniyor');
    await pressInEditor(el, 'Enter');
    expect(log(el)).toBe('Düzenleme kaydedildi');
    await press(el, 'F2');
    await pressInEditor(el, 'Escape');
    expect(log(el)).toBe('Düzenleme iptal edildi');
  });

  it('shows the filter menu, the find bar and the status bar in Turkish', async () => {
    const el = await createSpreadsheet((e) => (e.locale = 'tr'));
    expect(el.toggleFilter()).toBe(true);
    await el.updateComplete;
    expect(log(el)).toBe(
      'A1:C4 aralığına filtre eklendi. Filtre seçenekleri için bir başlık hücresinde Alt+Down tuşlarına basın'
    );
    expect(await el.openFilterMenu(0)).toBe(true);
    await el.updateComplete;
    const menu = shadow(el).querySelector('.ls-filter-menu')!;
    expect(menu.getAttribute('aria-label')).toBe('Filtre: A sütunu, Ad');
    const buttons = [...menu.querySelectorAll('button')].map((b) => b.textContent!.trim());
    expect(buttons).toEqual(["A'dan Z'ye Sırala", "Z'den A'ya Sırala", 'A sütunundan filtreyi temizle', 'Tamam', 'İptal']);
    expect(menu.querySelector('.ls-filter-option span')!.textContent).toBe('(Tümünü Seç)');
    expect(menu.querySelector('#filter-status')!.textContent).toBe('3 değerden 3 tanesi seçili');
    menu.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, composed: true }));
    await el.updateComplete;
    expect(log(el)).toBe('Filtre menüsü kapatıldı');

    await el.openFind();
    const find = shadow(el).querySelector('.ls-find')!;
    expect(find.getAttribute('aria-label')).toBe('Elektronik tabloda bul');
    const input = find.querySelector('input')!;
    input.value = 'yok böyle bir şey';
    input.dispatchEvent(new Event('input', { bubbles: true }));
    await el.updateComplete;
    expect(find.querySelector('#find-status')!.textContent).toBe('Eşleşme yok');
    input.value = 'Bora';
    input.dispatchEvent(new Event('input', { bubbles: true }));
    await el.updateComplete;
    expect(find.querySelector('#find-status')!.textContent).toBe('1 / 1');
    el.closeFind();
    await el.updateComplete;

    await goTo(el, 1, 1);
    await press(el, 'ArrowDown', { shiftKey: true });
    const bar = [...shadow(el).querySelectorAll('.ls-status span')].map((s) => s.textContent);
    expect(bar).toEqual(['Ortalama: 627,25', 'Sayı: 2', 'Toplam: 1254,5']);
    expect(shadow(el).querySelector('.ls-status')!.getAttribute('title')).toBe('Alt+Shift+S bunları sesli okur');
  });

  it('refuses in Turkish on a protected sheet', async () => {
    const el = await createSpreadsheet((e) => (e.locale = 'tr'));
    el.setSheetProtection(el.activeSheet, {});
    await goTo(el, 1, 1);
    await press(el, 'F2');
    expect(log(el)).toBe('B2 kilitli: Sheet1 korumalı');
    expect(el.insertRowsAtSelection()).toBe(false);
    await el.updateComplete;
    expect(log(el)).toBe('Satır eklenemez: Sheet1 korumalı');
  });
});

/** Text of an element's own text nodes, without whitespace and punctuation between bound parts. */
function ownText(element: Element): string {
  let text = '';
  for (const node of element.childNodes) if (node.nodeType === Node.TEXT_NODE) text += node.textContent;
  return normalize(text);
}

function normalize(text: string): string {
  return text.replace(/[\s,.:;×]+/g, ' ').trim();
}

/**
 * Text, `aria-label`, `title` and `placeholder` in the grid's own shadow DOM
 * that does not come from the string tables (no `⟦`). Data is left out:
 * cell values, row numbers and column letters, the values listed in the
 * filter menu and the values popup, and conditional-format labels.
 */
function unwrapped(el: Y11nSpreadsheet, values: Set<string>): string[] {
  const out: string[] = [];
  const data = new Set([...values].map(normalize));
  const isData = (text: string) => data.has(text) || /^\d+$/.test(text) || /^[A-Z]{1,3}\d*$/.test(text);
  for (const element of shadow(el).querySelectorAll('*')) {
    if (element.closest('style, .cell-text, .ls-cf-label')) continue;
    for (const attr of ['aria-label', 'title', 'placeholder']) {
      const value = element.getAttribute(attr);
      if (value && !value.includes('⟦')) out.push(`${element.tagName.toLowerCase()}[${attr}="${value}"]`);
    }
    // Icons drawn with characters are hidden from the accessibility tree
    const text = element.closest('[aria-hidden="true"]') ? '' : ownText(element);
    if (text && !text.includes('⟦') && !isData(text)) out.push(`${element.tagName.toLowerCase()}.${element.className}: ${text}`);
  }
  return out;
}

describe('a grid with pseudo strings', () => {
  const values = new Set(['Ad', 'Tutar', 'Ayşe', 'Bora', 'Cem', '1234.5', '20', '7']);
  const pseudo = () => createSpreadsheet((e) => {
    e.locale = 'en-US';
    e.strings = pseudoStrings();
  });

  it('wraps every text, label and title of the grid, its status bar and its live regions', async () => {
    const el = await pseudo();
    await goTo(el, 1, 2);
    expect(unwrapped(el, values)).toEqual([]);
    await press(el, 'ArrowDown', { shiftKey: true });
    await press(el, 'ArrowLeft', { shiftKey: true });
    expect(shadow(el).querySelector('.ls-status span')).not.toBeNull();
    expect(unwrapped(el, values)).toEqual([]);
    await press(el, 'F2');
    expect(log(el)).toMatch(/^⟦/);
    await pressInEditor(el, 'Escape');
    expect(log(el)).toMatch(/^⟦/);
    expect(unwrapped(el, values)).toEqual([]);
  });

  it('wraps the filter menu, the filter headers and their announcements', async () => {
    const el = await pseudo();
    el.toggleFilter();
    await el.updateComplete;
    expect(log(el)).toMatch(/^⟦/);
    await el.openFilterMenu(1);
    await el.updateComplete;
    expect(shadow(el).querySelector('.ls-filter-menu')).not.toBeNull();
    expect(unwrapped(el, values)).toEqual([]);
    const search = shadow(el).querySelector<HTMLInputElement>('#filter-search')!;
    search.value = '2';
    search.dispatchEvent(new Event('input', { bubbles: true }));
    await el.updateComplete;
    expect(unwrapped(el, values)).toEqual([]);
  });

  it('wraps the find bar, Paste Special and the values popup', async () => {
    const el = await pseudo();
    await el.openFind();
    const input = shadow(el).querySelector<HTMLInputElement>('#find-input')!;
    input.value = 'zzz';
    input.dispatchEvent(new Event('input', { bubbles: true }));
    await el.updateComplete;
    expect(shadow(el).querySelector('#find-status')!.textContent).toMatch(/^⟦/);
    expect(unwrapped(el, values)).toEqual([]);
    el.closeFind();

    expect(await el.openPasteSpecial()).toBe(true);
    await el.updateComplete;
    expect(shadow(el).querySelector('.ls-paste-special')).not.toBeNull();
    expect(unwrapped(el, values)).toEqual([]);
    shadow(el)
      .querySelector('.ls-paste-special')!
      .dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, composed: true }));
    await el.updateComplete;
    expect(log(el)).toMatch(/^⟦/);

    expect(await el.showCellValues('1:2')).toBe(true);
    await el.updateComplete;
    expect(shadow(el).querySelector('.ls-array-card')).not.toBeNull();
    expect(unwrapped(el, values)).toEqual([]);
  });
});
