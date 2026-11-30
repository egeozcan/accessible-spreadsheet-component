/**
 * The calculation locale (`calcLocale`): the conventions a workbook computes
 * with, stored with the workbook and the same for every viewer and the
 * server. This is the one file of the engine that uses the runtime's locale
 * data, always with a fixed tag from the workbook, never the host's locale
 * (`turkish-casing.test.ts` holds it to these lines).
 */
import { EN_US, type LocaleDefinition, resolveLocale } from '../locale/locale.js';
import { CANONICAL_CONVENTIONS, type CalcConventions } from './values.js';

const cache = new WeakMap<LocaleDefinition, CalcConventions>();

/** Turkish (and Azeri) upper and lower case: `i` ↔ `İ`, `ı` ↔ `I`. */
const TURKISH_CASING = {
  upper: (s: string) => s.toLocaleUpperCase('tr'),
  lower: (s: string) => s.toLocaleLowerCase('tr'),
};

/** Text order of a locale (case ignored, accents not), or null when the runtime has no collation for it. */
function collation(tag: string): ((a: string, b: string) => number) | null {
  try {
    if (Intl.Collator.supportedLocalesOf([tag]).length === 0) return null;
    return new Intl.Collator(tag, { sensitivity: 'accent' }).compare;
  } catch {
    return null;
  }
}

/** The conventions for a calculation locale tag (unknown tags resolve as `resolveLocale` does; none is en-US). */
export function calcConventionsFor(tag: string | undefined): CalcConventions {
  const locale = resolveLocale(tag);
  if (locale === EN_US) return CANONICAL_CONVENTIONS;
  let conventions = cache.get(locale);
  if (!conventions) {
    const language = locale.tag.split(/[-_]/)[0].toLowerCase();
    const casing = language === 'tr' || language === 'az' ? TURKISH_CASING : CANONICAL_CONVENTIONS;
    conventions = Object.freeze({
      locale,
      canonical: false,
      upper: casing.upper,
      lower: casing.lower,
      // Comparisons fold as the locale lowercases: tr `I` = `ı`, `İ` = `i`
      fold: casing === TURKISH_CASING ? TURKISH_CASING.lower : CANONICAL_CONVENTIONS.fold,
      listSeparator: locale.listSeparator,
      compare: collation(locale.tag),
    });
    cache.set(locale, conventions);
  }
  return conventions;
}
