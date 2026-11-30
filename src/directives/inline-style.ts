import { noChange } from 'lit';
import { Directive, PartType, directive, type AttributePart, type PartInfo } from 'lit/directive.js';
import type { StyleInfo } from 'lit/directives/style-map.js';

/**
 * `styleMap` that is safe under a strict Content-Security-Policy.
 *
 * A host serving `style-src 'self'` (no `'unsafe-inline'`) refuses every
 * `style` attribute that is set as text. Lit's `styleMap` writes its first
 * render with `setAttribute('style', …)`, which that CSP blocks; this
 * directive sets every property through the CSSOM (`style.setProperty`),
 * which CSP allows, on the first render too. Use it for every inline style:
 * `style=${inlineStyle({ left: '4px', '--cols': '8' })}`. Names may be
 * kebab-case (custom properties included) or camelCase; `null` / `undefined`
 * values are left out (and removed when they were set before).
 */
class InlineStyleDirective extends Directive {
  private _previous = new Set<string>();

  constructor(partInfo: PartInfo) {
    super(partInfo);
    if (partInfo.type !== PartType.ATTRIBUTE || partInfo.name !== 'style' || (partInfo.strings?.length ?? 0) > 2) {
      throw new Error('inlineStyle must be the only part of a `style` attribute');
    }
  }

  render(_styles: StyleInfo): unknown {
    return noChange;
  }

  override update(part: AttributePart, [styles]: [StyleInfo]): unknown {
    const { style } = part.element as HTMLElement | SVGElement;
    for (const name of this._previous) {
      if (styles[name] == null) {
        this._previous.delete(name);
        style.removeProperty(cssName(name));
      }
    }
    for (const name in styles) {
      const value = styles[name];
      if (value == null) continue;
      this._previous.add(name);
      style.setProperty(cssName(name), String(value));
    }
    return noChange;
  }
}

/** `backgroundColor` -> `background-color` (and `webkitX` -> `-webkit-x`); dashed names as they are. */
function cssName(name: string): string {
  return name.includes('-') ? name : name.replace(/(?:^(webkit|moz|ms|o)|)(?=[A-Z])/g, '-$&').toLowerCase();
}

export const inlineStyle = directive(InlineStyleDirective);
