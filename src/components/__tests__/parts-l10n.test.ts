// @vitest-environment jsdom
import { describe, it, expect, afterEach, vi } from 'vitest';
import '../y11n-name-manager.js';
import '../y11n-sheet-tabs.js';
import '../y11n-formula-bar.js';
import type { Y11nNameManager } from '../y11n-name-manager.js';
import type { Y11nSheetTabs } from '../y11n-sheet-tabs.js';
import type { Y11nFormulaBar } from '../y11n-formula-bar.js';
import { Localization, resolveLocalization } from '../../i18n/messages.js';
import { pseudoStrings } from '../../i18n/__tests__/pseudo.js';
import { EN_US } from '../../locale/locale.js';
import { sheetNameProblem, validateSheetName } from '../../utils/sheet-names.js';

const TR = resolveLocalization('tr');
const PSEUDO = new Localization(EN_US, pseudoStrings(), true);

const mounted: HTMLElement[] = [];

async function mount<T extends HTMLElement & { updateComplete: Promise<boolean> }>(
  tag: string,
  setup: (el: T) => void
): Promise<T> {
  const el = document.createElement(tag) as T;
  setup(el);
  document.body.appendChild(el);
  mounted.push(el);
  await settle(el);
  return el;
}

async function settle(el: { updateComplete: Promise<boolean> }) {
  await el.updateComplete;
  await el.updateComplete;
}

afterEach(() => {
  for (const el of mounted.splice(0)) el.remove();
});

/**
 * Every visible text, `aria-label`, `title` and `placeholder` in a shadow
 * root that is neither a pseudo-locale message (`⟦…⟧`) nor in `data`.
 * What is hidden from assistive technology (icons such as the `+`) is skipped.
 */
function unwrapped(root: ShadowRoot, data: string[]): string[] {
  const found: string[] = [];
  const check = (text: string | null) => {
    const t = text?.trim();
    if (!t || /^⟦[\s\S]*⟧$/.test(t) || data.includes(t)) return;
    found.push(t);
  };
  for (const el of root.querySelectorAll('*')) {
    if (el.tagName === 'STYLE' || el.closest('[aria-hidden="true"]')) continue;
    for (const node of el.childNodes) if (node.nodeType === Node.TEXT_NODE) check(node.textContent);
    for (const attr of ['aria-label', 'title', 'placeholder']) check(el.getAttribute(attr));
  }
  return found;
}

const key = (target: Element, name: string) =>
  target.dispatchEvent(new KeyboardEvent('keydown', { key: name, bubbles: true, composed: true, cancelable: true }));

function typeInto(field: HTMLInputElement, text: string) {
  field.value = text;
  field.dispatchEvent(new Event('input', { bubbles: true, composed: true }));
}

describe('sheet name rules', () => {
  it('report a problem code, worded in English by default and in the language asked for', () => {
    expect(sheetNameProblem('', [])).toBe('empty');
    expect(sheetNameProblem(' A', [])).toBe('edgeSpace');
    expect(sheetNameProblem('x'.repeat(32), [])).toBe('tooLong');
    expect(sheetNameProblem('a/b', [])).toBe('invalidCharacters');
    expect(sheetNameProblem("'a", [])).toBe('edgeApostrophe');
    expect(sheetNameProblem('İl', ['il'])).toBe('duplicate');
    expect(sheetNameProblem('Fine', ['Other'])).toBeNull();
    expect(validateSheetName('x'.repeat(32), [])).toBe('A sheet name cannot be longer than 31 characters');
    expect(validateSheetName('Data', ['data'])).toBe('There is already a sheet named "Data"');
    expect(validateSheetName('Data', ['data'], TR)).toBe('"Data" adlı bir sayfa zaten var');
    expect(validateSheetName('x'.repeat(32), [], TR)).toBe('Sayfa adı 31 karakterden uzun olamaz');
    expect(validateSheetName('Fine', [], TR)).toBeNull();
  });
});

describe('name manager', () => {
  const NAMES = [
    { name: 'taxRate', refersTo: '=0.19', sheet: 'Sheet1' },
    { name: 'total', refersTo: '=SUM(Sheet1!$A$1:$A$3,1.5)', sheet: 'Sheet1' },
  ];
  const q = (el: Y11nNameManager, s: string) => el.shadowRoot!.querySelector<HTMLElement>(s);

  it('speaks Turkish, with formulas in Turkish syntax, and saves them canonical', async () => {
    const el = await mount<Y11nNameManager>('y11n-name-manager', (e) => {
      e.names = NAMES;
      e.sheets = ['Sheet1'];
      e.activeSheet = 'Sheet1';
      e.l10n = TR;
    });
    const dialog = q(el, '[role="dialog"]')!;
    expect(dialog.getAttribute('lang')).toBe('tr-TR');
    expect(dialog.getAttribute('aria-label')).toBe('Ad Yöneticisi');
    expect([...el.shadowRoot!.querySelectorAll('thead th')].map((h) => h.textContent)).toEqual([
      'Ad',
      'Başvuru yeri',
      'Sayfa',
      'Eylemler',
    ]);
    expect(q(el, 'tr[data-name="total"] td')!.textContent!.trim()).toBe('=SUM(Sheet1!$A$1:$A$3;1,5)');
    expect(q(el, 'button[data-name="total"][data-action="edit"]')!.getAttribute('aria-label')).toBe(
      'total adını düzenle'
    );

    const saved = vi.fn();
    el.addEventListener('name-save', saved);
    q(el, 'button[data-name="total"][data-action="edit"]')!.click();
    await settle(el);
    const refers = q(el, '#name-refers') as HTMLInputElement;
    expect(refers.value).toBe('=SUM(Sheet1!$A$1:$A$3;1,5)');
    expect(q(el, '#name-refers-hint')!.textContent).toContain('=0,19');

    typeInto(refers, '=IF(A1>0,1,2)');
    await settle(el);
    q(el, '#name-save')!.click();
    await settle(el);
    expect(saved).not.toHaveBeenCalled();
    expect(q(el, '#name-refers-error')!.textContent).toBe('Bağımsız değişkenleri ; ile ayırın');

    typeInto(refers, 'SUM(A1;2,5)');
    await settle(el);
    q(el, '#name-save')!.click();
    await settle(el);
    expect(saved).toHaveBeenCalledTimes(1);
    expect(saved.mock.calls[0][0].detail).toEqual({
      name: 'total',
      refersTo: '=SUM(A1,2.5)',
      sheet: 'Sheet1',
      previous: 'total',
    });
  });

  it('leaves no text unwrapped under the pseudo-locale', async () => {
    const el = await mount<Y11nNameManager>('y11n-name-manager', (e) => {
      e.names = NAMES;
      e.sheets = ['Sheet1'];
      e.activeSheet = 'Sheet1';
      e.l10n = PSEUDO;
    });
    const data = ['taxRate', 'total', 'Sheet1', ...NAMES.map((n) => n.refersTo)];
    expect(unwrapped(el.shadowRoot!, data)).toEqual([]);

    q(el, 'button[data-name="total"][data-action="delete"]')!.click();
    await settle(el);
    expect(q(el, '[role="alertdialog"]')).not.toBeNull();
    expect(unwrapped(el.shadowRoot!, data)).toEqual([]);
    key(q(el, '[role="alertdialog"]')!, 'Escape');
    await settle(el);

    q(el, '#name-new')!.click();
    await settle(el);
    typeInto(q(el, '#name-name') as HTMLInputElement, '1bad');
    typeInto(q(el, '#name-refers') as HTMLInputElement, '');
    q(el, '#name-save')!.click();
    await settle(el);
    expect(q(el, '#name-name-error')).not.toBeNull();
    expect(q(el, '#name-refers-error')).not.toBeNull();
    expect(unwrapped(el.shadowRoot!, data)).toEqual([]);

    typeInto(q(el, '#name-name') as HTMLInputElement, 'TAXRATE');
    q(el, '#name-save')!.click();
    await settle(el);
    expect(q(el, '#name-name-error')!.textContent).toBe('⟦There is already a name taxRate⟧');
  });

  it('without a locale sets no lang and keeps formulas as stored', async () => {
    const el = await mount<Y11nNameManager>('y11n-name-manager', (e) => {
      e.names = NAMES;
    });
    expect(q(el, '[role="dialog"]')!.hasAttribute('lang')).toBe(false);
    expect(q(el, 'tr[data-name="total"] td')!.textContent!.trim()).toBe('=SUM(Sheet1!$A$1:$A$3,1.5)');
  });
});

describe('sheet tabs', () => {
  const SHEETS = [
    { id: 1, name: 'Data' },
    { id: 2, name: 'Rates', protected: true },
    { id: 3, name: 'Notes' },
  ];
  const q = (el: Y11nSheetTabs, s: string) => el.shadowRoot!.querySelector<HTMLElement>(s);

  it('speaks Turkish', async () => {
    const el = await mount<Y11nSheetTabs>('y11n-sheet-tabs', (e) => {
      e.sheets = SHEETS;
      e.activeId = 1;
      e.l10n = TR;
    });
    expect(q(el, '.bar')!.getAttribute('lang')).toBe('tr-TR');
    expect(q(el, '[role="tablist"]')!.getAttribute('aria-label')).toBe('Sayfalar');
    expect(q(el, '#sheet-tab-2')!.getAttribute('aria-label')).toBe('Rates, korumalı');
    expect(q(el, '.add-button')!.getAttribute('aria-label')).toBe('Sayfa ekle');

    q(el, '.menu-button')!.click();
    await settle(el);
    expect([...el.shadowRoot!.querySelectorAll('[role="menuitem"]')].map((b) => b.textContent)).toEqual([
      'Yeniden adlandır',
      'Sil',
      'Sola taşı',
      'Sağa taşı',
    ]);
    q(el, '[data-action="right"]')!.click();
    await settle(el);
    expect(q(el, '[role="status"]')!.textContent!.trim()).toBe('Data sağa taşındı');

    el.startRename(1);
    await settle(el);
    expect(q(el, '.rename-input')!.getAttribute('aria-label')).toBe('Data sayfasını yeniden adlandır');
    const input = q(el, '.rename-input') as HTMLInputElement;
    input.value = 'notes';
    key(input, 'Enter');
    await settle(el);
    expect(q(el, '#sheet-rename-error')!.textContent!.trim()).toBe('"notes" adlı bir sayfa zaten var');
  });

  it('keeps a label the host gave', async () => {
    const el = await mount<Y11nSheetTabs>('y11n-sheet-tabs', (e) => {
      e.sheets = SHEETS;
      e.l10n = TR;
      e.label = 'Çalışma sayfaları';
    });
    expect(q(el, '[role="tablist"]')!.getAttribute('aria-label')).toBe('Çalışma sayfaları');
  });

  it('leaves no text unwrapped under the pseudo-locale', async () => {
    const el = await mount<Y11nSheetTabs>('y11n-sheet-tabs', (e) => {
      e.sheets = SHEETS;
      e.activeId = 1;
      e.l10n = PSEUDO;
    });
    const data = SHEETS.map((s) => s.name);
    expect(unwrapped(el.shadowRoot!, data)).toEqual([]);

    q(el, '.menu-button')!.click();
    await settle(el);
    expect(q(el, '[role="menu"]')).not.toBeNull();
    expect(unwrapped(el.shadowRoot!, data)).toEqual([]);
    key(q(el, '[role="menu"]')!, 'Escape');
    await settle(el);

    el.startRename(1);
    await settle(el);
    const input = q(el, '.rename-input') as HTMLInputElement;
    input.value = 'a/b';
    key(input, 'Enter');
    await settle(el);
    expect(q(el, '#sheet-rename-error')).not.toBeNull();
    expect(unwrapped(el.shadowRoot!, data)).toEqual([]);
    key(input, 'Escape');
    await settle(el);

    key(q(el, '#sheet-tab-1')!, 'Delete');
    await settle(el);
    expect(q(el, '[role="alertdialog"]')).not.toBeNull();
    expect(unwrapped(el.shadowRoot!, data)).toEqual([]);
  });

  it('without a locale sets no lang', async () => {
    const el = await mount<Y11nSheetTabs>('y11n-sheet-tabs', (e) => {
      e.sheets = SHEETS;
    });
    expect(q(el, '.bar')!.hasAttribute('lang')).toBe(false);
  });
});

describe('formula bar', () => {
  it('speaks Turkish and leaves no text unwrapped under the pseudo-locale', async () => {
    const tr = await mount<Y11nFormulaBar>('y11n-formula-bar', (e) => {
      e.l10n = TR;
    });
    const q = (s: string) => tr.shadowRoot!.querySelector<HTMLElement>(s)!;
    expect(q('.name-box').getAttribute('aria-label')).toBe('Ad Kutusu');
    expect(q('.formula-input').getAttribute('aria-label')).toBe('Formül çubuğu');
    expect([...tr.shadowRoot!.querySelectorAll('.mode-toggle button')].map((b) => b.textContent!.trim())).toEqual([
      'Ham',
      'Biçimli',
    ]);

    const pseudo = await mount<Y11nFormulaBar>('y11n-formula-bar', (e) => {
      e.l10n = PSEUDO;
      e.names = ['taxRate'];
    });
    expect(unwrapped(pseudo.shadowRoot!, ['A1'])).toEqual([]);
  });
});
