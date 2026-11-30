// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { html, render } from 'lit';
import { inlineStyle } from '../directives/inline-style.js';

/**
 * A strict CSP (`style-src 'self'`) blocks `style` attributes set as text,
 * and Lit's own `styleMap` sets its first render that way. `inlineStyle`
 * must reach the element only through the CSSOM. The e2e test
 * `e2e/csp.spec.ts` checks the whole grid under a real CSP.
 */
describe('inlineStyle', () => {
  afterEach(() => vi.restoreAllMocks());

  it('sets, changes and removes properties without ever writing the style attribute', () => {
    const setAttribute = vi.spyOn(Element.prototype, 'setAttribute');
    const host = document.createElement('div');
    const view = (styles: Record<string, string | undefined>) =>
      render(html`<span style=${inlineStyle(styles)}></span>`, host);

    view({ left: '4px', '--cols': '8', backgroundColor: 'red' });
    const span = host.querySelector('span')!;
    expect(span.style.left).toBe('4px');
    expect(span.style.getPropertyValue('--cols')).toBe('8');
    expect(span.style.backgroundColor).toBe('red');

    view({ left: '6px', backgroundColor: undefined });
    expect(span.style.left).toBe('6px');
    expect(span.style.getPropertyValue('--cols')).toBe('');
    expect(span.style.backgroundColor).toBe('');

    expect(setAttribute.mock.calls.filter(([name]) => name === 'style')).toEqual([]);
  });

  it('is the only way templates set inline styles', () => {
    const sources = import.meta.glob<string>(['../**/*.ts', '!../**/__tests__/**'], {
      eager: true,
      query: '?raw',
      import: 'default',
    });
    const offenders: string[] = [];
    for (const [file, text] of Object.entries(sources)) {
      // Builds the HTML put on the clipboard, a string that is never rendered here
      if (file.endsWith('/clipboard-manager.ts')) continue;
      // A bound value inside a quoted style attribute, or a style binding that is not inlineStyle
      for (const m of text.matchAll(/style="[^"]*\$\{|style=\$\{(?!inlineStyle\()|styleMap\(/g)) {
        offenders.push(`${file}: ${m[0]}`);
      }
    }
    expect(offenders).toEqual([]);
  });
});
