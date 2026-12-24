/** Number formats of the grid as a file has them. */
import type { NumberFormatOptions } from '../../types.js';
import { builtinFormatCode, builtinFormatId } from '../../formats/builtin.js';
import { formatCodeOf, isStorableCode } from '../../formats/options.js';

/** Dates in the order of who opens the file: read as the code an English Excel shows, and given back as what they were. */
const SHORT_DATES = new Map([14, 22].map((id) => [builtinFormatCode(id), id]));

/** The id a file has for a code without listing it; undefined where the code has to be written. */
export const idOfCode = (code: string): number | undefined => builtinFormatId(code) ?? SHORT_DATES.get(code);

/** The code of a format, or null when it is longer than a file can have. */
export function writeCode(options: NumberFormatOptions): string | null {
  const code = formatCodeOf(options);
  return isStorableCode(code) ? code : null;
}
