// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import '../y11n-conditional-format-dialog.js';
import type { Y11nConditionalFormatDialog } from '../y11n-conditional-format-dialog.js';
import { Localization, resolveLocalization } from '../../i18n/messages.js';
import { pseudoStrings } from '../../i18n/__tests__/pseudo.js';
import { EN_US } from '../../locale/locale.js';
import type { ConditionalFormatRule } from '../../types.js';

const range = (r1: number, c1: number, r2: number, c2: number) => ({
  start: { row: r1, col: c1 },
  end: { row: r2, col: c2 },
});

const RULES: ConditionalFormatRule[] = [
  { id: 'r1', range: range(1, 2, 5, 2), condition: { type: 'cellValue', operator: 'between', value: 1.5, value2: '=MAX($A$1,2.5)' } },
  { id: 'r2', range: range(1, 2, 5, 2), condition: { type: 'top', rank: 10, percent: true }, label: 'best' },
  { id: 'r3', range: range(1, 2, 5, 2), condition: { type: 'formula', formula: '=AND($A2>0.5,$B2<2)' } },
  { id: 'r4', range: range(1, 2, 5, 2), condition: { type: 'iconSet', icons: 'arrows3' } },
];

describe('Y11nConditionalFormatDialog localisation', () => {
  let el: Y11nConditionalFormatDialog;

  const root = () => el.shadowRoot!;
  const q = <T extends HTMLElement = HTMLElement>(selector: string) => root().querySelector<T>(selector)!;
  const settle = async () => {
    await el.updateComplete;
    await el.updateComplete;
  };

  async function mount(l10n?: Localization, rules = RULES) {
    el = document.createElement('y11n-conditional-format-dialog');
    el.rules = rules;
    el.selection = range(1, 1, 3, 1);
    if (l10n) el.l10n = l10n;
    document.body.appendChild(el);
    await settle();
  }

  async function type(selector: string, text: string) {
    const field = q<HTMLInputElement | HTMLSelectElement>(selector);
    field.value = text;
    field.dispatchEvent(new Event(field.tagName === 'SELECT' ? 'change' : 'input', { bubbles: true, composed: true }));
    await settle();
  }

  async function click(selector: string) {
    q(selector).click();
    await settle();
  }

  async function submit() {
    q('form').dispatchEvent(new Event('submit', { cancelable: true }));
    await settle();
  }

  function saves() {
    const handler = vi.fn();
    el.addEventListener('cf-save', handler);
    return () => handler.mock.calls.map((call) => call[0].detail.rule.condition);
  }

  const error = () => root().querySelector('[role="alert"]')?.textContent?.trim() ?? null;

  /**
   * Every text node, accessible name, title and option label shown, that
   * is not inside something hidden from assistive technology or data.
   */
  function unwrapped(): string[] {
    const out: string[] = [];
    const walk = (node: Node) => {
      if (node instanceof Element) {
        if (node.getAttribute('aria-hidden') === 'true' || node.matches('.rule-range')) return;
        for (const attr of ['aria-label', 'title', 'placeholder', 'label']) {
          const value = node.getAttribute(attr);
          if (value && !value.includes('⟦')) out.push(`${node.tagName}[${attr}]=${value}`);
        }
      } else if (node.nodeType === Node.TEXT_NODE) {
        const text = node.textContent!.trim();
        if (text && !text.includes('⟦')) out.push(text);
      }
      node.childNodes.forEach(walk);
    };
    walk(root());
    return out;
  }

  afterEach(() => el?.remove());

  it('renders the list and form in Turkish, with lang set', async () => {
    await mount(resolveLocalization('tr'));
    expect(q('[role="dialog"]').getAttribute('lang')).toBe('tr-TR');
    expect(q('#cf-title').textContent).toBe('Koşullu Biçimlendirme');
    const descriptions = [...root().querySelectorAll('.rule-desc')].map((d) => d.textContent);
    expect(descriptions).toEqual([
      '1,5 ile =MAX($A$1;2,5) arasında',
      // Turkish capitals: i is İ
      'İlk %10 (best)',
      'Formül =AND($A2>0,5;$B2<2)',
      'Simge kümesi, 3 ok',
    ]);
    expect(q('[data-rule="r1"][data-action="up"]').getAttribute('aria-label')).toBe('Yukarı taşı');
    expect(q('#cf-new').textContent).toBe('Yeni kural');

    await click('[data-rule="r4"][data-action="edit"]');
    expect(q('#cf-title').textContent).toBe('Kuralı düzenle');
    expect(q('.icons').getAttribute('aria-label')).toBe('En düşükten en yükseğe: aşağı ok, yana ok, yukarı ok');
    expect(q('#cf-label-hint').textContent).toContain('örneğin “yukarı ok”');
  });

  it('has no lang and today’s text without a locale', async () => {
    await mount();
    expect(q('[role="dialog"]').hasAttribute('lang')).toBe(false);
    expect([...root().querySelectorAll('.rule-desc')].map((d) => d.textContent)).toEqual([
      'Between 1.5 and =MAX($A$1,2.5)',
      'Top 10% (best)',
      'Formula =AND($A2>0.5,$B2<2)',
      'Icon set, 3 arrows',
    ]);
    await click('[data-rule="r1"][data-action="edit"]');
    expect(q<HTMLInputElement>('#cf-value2').value).toBe('=MAX($A$1,2.5)');
  });

  it('wraps every text, name and option in the pseudo locale', async () => {
    await mount(new Localization(EN_US, pseudoStrings(), true));
    expect(unwrapped()).toEqual([]);
    await click('#cf-new');
    const kinds = [...q<HTMLSelectElement>('#cf-kind').options].map((o) => o.value);
    expect(kinds.length).toBe(17);
    for (const kind of kinds) {
      await type('#cf-kind', kind);
      if (kind === 'cellValue') await type('#cf-comparison', 'between');
      if (kind === 'dataBar') await click('#cf-bar-custom');
      if (!['colorScale', 'dataBar', 'iconSet'].includes(kind)) await type('#cf-style', 'custom');
      expect(unwrapped(), kind).toEqual([]);
    }
    await type('#cf-kind', 'text');
    await submit();
    expect(error()).toBe('⟦Enter the text to look for⟧');
    expect(unwrapped()).toEqual([]);
  });

  it('reads typed operands and formulas the Turkish way and stores them canonical', async () => {
    await mount(resolveLocalization('tr'));
    const saved = saves();
    const add = async (fill: () => Promise<void>) => {
      await click('#cf-new');
      await fill();
      await submit();
    };
    await add(async () => {
      await type('#cf-comparison', 'between');
      await type('#cf-value', '1,5');
      await type('#cf-value2', '%15');
    });
    await add(async () => {
      await type('#cf-value', '₺1.200');
    });
    await add(async () => {
      await type('#cf-value', '30.11.2026');
    });
    await add(async () => {
      await type('#cf-value', '=MAX($A$1;2,5)');
    });
    await add(async () => {
      await type('#cf-kind', 'formula');
      await type('#cf-formula', 'AND($A2>0,5;$B2<2)');
    });
    expect(saved()).toEqual([
      { type: 'cellValue', operator: 'between', value: 1.5, value2: 0.15 },
      { type: 'cellValue', operator: 'greaterThan', value: 1200 },
      { type: 'cellValue', operator: 'greaterThan', value: 46356 },
      { type: 'cellValue', operator: 'greaterThan', value: '=MAX($A$1,2.5)' },
      { type: 'formula', formula: '=AND($A2>0.5,$B2<2)' },
    ]);
  });

  it('refuses an en-US argument separator in Turkish', async () => {
    await mount(resolveLocalization('tr'));
    const saved = saves();
    await click('#cf-new');
    await type('#cf-value', '=MAX($A$1,$B$1)');
    await submit();
    expect(error()).toBe('Bağımsız değişkenleri ; ile ayırın');
    await type('#cf-kind', 'formula');
    await type('#cf-formula', '=AND($A2>$C2,$B2<2)');
    await submit();
    expect(error()).toBe('Bağımsız değişkenleri ; ile ayırın');
    expect(saved()).toEqual([]);
  });

  it('shows a rule’s operands and formula the Turkish way when editing it', async () => {
    await mount(resolveLocalization('tr'));
    await click('[data-rule="r1"][data-action="edit"]');
    expect(q<HTMLInputElement>('#cf-value').value).toBe('1,5');
    expect(q<HTMLInputElement>('#cf-value2').value).toBe('=MAX($A$1;2,5)');
    // Saved unchanged, it stays the same rule
    const saved = saves();
    await submit();
    expect(saved()).toEqual([RULES[0].condition]);
    await click('[data-rule="r3"][data-action="edit"]');
    expect(q<HTMLInputElement>('#cf-formula').value).toBe('=AND($A2>0,5;$B2<2)');
  });
});
