/** Number formats of files, as `src/formats/` reads and writes them. */
import type { NumberFormatOptions } from '../types.js';
import { builtinFormatCode } from '../formats/builtin.js';
import { DEFAULT_WORKBOOK_LIMITS, workbookValidators } from '../engine/workbook.js';
import { parseFormatCode } from '../formats/code.js';
import { sectionFor } from '../formats/render.js';
import { formatCodeOf, isStorableCode, optionsForCode } from '../formats/options.js';
import { hasOwn } from '../utils/json.js';

/** Simple formats that read back as another kind of format, by the code they were written with (`Memo.formats`). */
export type FormatMemo = Record<string, NumberFormatOptions>;

/**
 * The code a format id stands for in a file that doesn't list it. `known` is
 * false for one that depends on the language of the program that wrote it
 * (dates and times of East Asian versions of Excel): then it is a near one.
 */
export function codeOfId(id: number): { code: string; known: boolean } {
  const code = builtinFormatCode(id);
  if (code !== undefined) return { code, known: true };
  const regional = (id >= 27 && id <= 36) || (id >= 50 && id <= 58);
  if (!regional) return { code: 'General', known: false };
  if ([32, 34, 55].includes(id)) return { code: 'h:mm', known: false };
  return { code: [33, 35, 56].includes(id) ? 'h:mm:ss' : 'm/d/yyyy', known: false };
}

/** Whether a number is shown as a day. */
export type ShowsDay = (value: number) => boolean;

/**
 * What a format shows as a day: not a time, nor how long something takes,
 * and only where the section for a number does so. Null when it never does.
 */
export function daysOf(options: NumberFormatOptions): ShowsDay | null {
  const sections = parseFormatCode(formatCodeOf(options))?.numbers ?? [];
  const days = new Set(sections.filter((s) => s.tokens.some((t) => t.t === 'date' && !t.elapsed && !['hour', 'minute', 'second'].includes(t.unit))));
  if (days.size === 0) return null;
  return (value) => {
    const section = value >= 0 ? sectionFor(value, sections) : null;
    return section !== null && days.has(section);
  };
}

/** A format code as the grid has it. */
export interface ReadFormat {
  /** Undefined: shown as it is */
  options?: NumberFormatOptions;
  /** False for a code nobody can read */
  exact: boolean;
}

/** What a simple format says when it says nothing. */
const USUAL: Readonly<Record<string, unknown>> = { decimals: 2, thousandsSep: true, currencySymbol: '$' };

/** A format of the memo, which is as untrusted as the rest: only one that is written with this very code. */
function remembered(stored: unknown, code: string): NumberFormatOptions | undefined {
  let valid = true;
  const options = workbookValidators(DEFAULT_WORKBOOK_LIMITS, () => (valid = false)).numberFormat(stored, 'format');
  return valid && options && formatCodeOf(options) === code ? options : undefined;
}

/** @param memo - Of the file, when we wrote it */
export function readCode(code: string, memo?: FormatMemo): ReadFormat {
  const own = memo && hasOwn(memo, code) ? remembered(memo[code], code) : undefined;
  const options = own ?? optionsForCode(code);
  if (options === null || (options?.type === 'custom' && !isStorableCode(options.code))) return { exact: false };
  if (options === undefined) return { exact: true };
  const plain = own ?? (Object.fromEntries(Object.entries(options).filter(([key, value]) => USUAL[key] !== value)) as unknown as NumberFormatOptions);
  return { options: plain, exact: true };
}

/** The code of a format, or null when it is longer than a file can have. */
export function writeCode(options: NumberFormatOptions): string | null {
  const code = formatCodeOf(options);
  return isStorableCode(code) ? code : null;
}
