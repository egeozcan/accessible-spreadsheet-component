// @vitest-environment jsdom
import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import { Y11nToolbar } from '../y11n-toolbar.js';
import type { FormatActionDetail } from '../y11n-toolbar.js';
import { FONTS } from '../format/pickers.js';
import { pseudoStrings } from '../../i18n/__tests__/pseudo.js';

describe('Y11nToolbar localisation', () => {
  let toolbar: Y11nToolbar;

  beforeEach(async () => {
    if (!customElements.get('y11n-toolbar')) customElements.define('y11n-toolbar', Y11nToolbar);
    toolbar = document.createElement('y11n-toolbar') as Y11nToolbar;
    document.body.appendChild(toolbar);
    await toolbar.updateComplete;
  });

  afterEach(() => {
    toolbar.remove();
  });

  const root = () => toolbar.shadowRoot!;
  const bar = () => root().querySelector('[role="toolbar"]')!;
  const byItem = (item: string) => root().querySelector(`[data-item="${item}"]`) as HTMLElement;
  const settle = async () => {
    await Promise.resolve();
    await toolbar.updateComplete;
  };

  /** The format the Number format select asks for when `type` is chosen. */
  function chooseFormat(type: string): FormatActionDetail['value'] {
    let value: FormatActionDetail['value'];
    const listener = (e: Event) => {
      value = (e as CustomEvent<FormatActionDetail>).detail.value;
      e.preventDefault();
    };
    toolbar.addEventListener('format-action', listener);
    const select = byItem('numberFormat') as HTMLSelectElement;
    select.value = type;
    select.dispatchEvent(new Event('change'));
    toolbar.removeEventListener('format-action', listener);
    return value;
  }

  it('without a locale is English, has no lang, and keeps the formats of today', () => {
    expect(bar().getAttribute('lang')).toBeNull();
    expect(bar().getAttribute('aria-label')).toBe('Spreadsheet toolbar');
    expect(chooseFormat('currency')).toEqual({ type: 'currency', decimals: 2 });
    expect(chooseFormat('date')).toEqual({ type: 'date', datePattern: 'YYYY-MM-DD' });
  });

  it('shows Turkish with locale="tr", and takes the Turkish currency symbol and date pattern', async () => {
    toolbar.setAttribute('locale', 'tr');
    await toolbar.updateComplete;
    expect(bar().getAttribute('lang')).toBe('tr-TR');
    expect(bar().getAttribute('aria-label')).toBe('Elektronik tablo araç çubuğu');
    expect(byItem('undo').getAttribute('aria-label')).toBe('Geri al');
    expect(byItem('undo').title).toBe('Geri al (Ctrl+Z)');
    expect(byItem('bold').textContent).toBe('K');
    expect(byItem('textAlign-center').getAttribute('aria-label')).toBe('Ortala');
    expect(byItem('undo').closest('[role="group"]')!.getAttribute('aria-label')).toBe('Geçmiş');
    const options = [...(byItem('numberFormat') as HTMLSelectElement).options].map((o) => o.textContent);
    expect(options).toEqual(['Genel', 'Sayı', 'Para birimi', 'Yüzde', 'Bilimsel', 'Tarih', 'Diğer biçimler…']);
    expect(chooseFormat('currency')).toEqual({ type: 'currency', decimals: 2, currencySymbol: '₺' });
    expect(chooseFormat('date')).toEqual({ type: 'date', datePattern: 'DD.MM.YYYY' });

    byItem('freeze').click();
    await toolbar.updateComplete;
    const items = [...root().querySelectorAll('.menu [role="menuitem"]')].map((el) => el.textContent);
    expect(items).toEqual([
      'Etkin hücreye kadar dondur',
      'İlk satırı dondur',
      'İlk sütunu dondur',
      'Bölmeleri çöz',
    ]);

    // A label the host gave is kept
    toolbar.label = 'Biçim';
    await toolbar.updateComplete;
    expect(bar().getAttribute('aria-label')).toBe('Biçim');
  });

  it("follows its target grid's locale and strings, re-syncing on locale-change; its own win", async () => {
    const grid = document.createElement('div') as HTMLDivElement & Record<string, unknown>;
    grid.locale = 'tr';
    toolbar.target = grid as never;
    await toolbar.updateComplete;
    await settle();
    expect(byItem('undo').getAttribute('aria-label')).toBe('Geri al');
    expect(bar().getAttribute('lang')).toBe('tr-TR');

    grid.locale = undefined;
    grid.strings = { toolbar: { undo: 'Back' } };
    grid.dispatchEvent(new CustomEvent('locale-change', { detail: { locale: null } }));
    await settle();
    expect(byItem('undo').getAttribute('aria-label')).toBe('Back');
    expect(byItem('redo').getAttribute('aria-label')).toBe('Redo');
    expect(bar().getAttribute('lang')).toBeNull();

    toolbar.locale = 'tr';
    toolbar.strings = { toolbar: { redo: 'İleri' } };
    await toolbar.updateComplete;
    expect(byItem('undo').getAttribute('aria-label')).toBe('Geri al');
    expect(byItem('redo').getAttribute('aria-label')).toBe('İleri');

    // Taken off its target: only its own settings count
    toolbar.locale = undefined;
    toolbar.strings = undefined;
    toolbar.target = null;
    await toolbar.updateComplete;
    await toolbar.updateComplete;
    expect(byItem('undo').getAttribute('aria-label')).toBe('Undo');
  });

  it('leaves no text, aria-label or title outside the string tables (pseudo-locale)', async () => {
    toolbar.locale = 'en-US';
    toolbar.strings = pseudoStrings();
    toolbar.frozen = true;
    await toolbar.updateComplete;

    // Data, not messages: the AutoSum sign, the fonts and their sizes
    const isData = (text: string) => text === 'Σ' || /^\d+$/.test(text) || FONTS.includes(text);
    const unwrapped = new Set<string>();
    const check = (text: string | null, where: string) => {
      const t = (text ?? '').trim();
      if (t !== '' && !isData(t) && !/^⟦[\s\S]*⟧$/.test(t)) unwrapped.add(`${where}: ${t}`);
    };
    const sweep = () => {
      const walker = document.createTreeWalker(root(), NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        if (node.parentElement?.closest('style')) continue;
        check(node.textContent, 'text');
      }
      for (const el of root().querySelectorAll('*')) {
        check(el.getAttribute('aria-label'), 'aria-label');
        check(el.getAttribute('title'), 'title');
      }
    };

    sweep();
    for (const menu of ['conditionalFormat', 'insert', 'delete', 'freeze']) {
      byItem(menu).click();
      await toolbar.updateComplete;
      expect(root().querySelector('.menu'), menu).not.toBeNull();
      sweep();
      byItem(menu).click();
      await toolbar.updateComplete;
    }
    // Disabled controls carry their tooltip on the element around them
    toolbar.readOnly = true;
    await toolbar.updateComplete;
    sweep();

    expect([...unwrapped]).toEqual([]);
  });
});
