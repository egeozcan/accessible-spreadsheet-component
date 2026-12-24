/** Reads references that are not formulas of cells. */
import { parseFormula } from '../../engine/parser.js';
import { type SheetRange, rangeOf } from '../references.js';
import type { SheetReading } from './sheet.js';
import { decodeXString } from './xml.js';

/** What is longer is no reference to one range: a sheet's name has 31 characters */
const LONGEST = 200;

/** `Sheet1!$A$2:$A$9`, with the names sheets have here; null when it is anything else. */
export function readReference(sheet: SheetReading, text: string | undefined): SheetRange | null {
  if (text === undefined || text.length > LONGEST || text.trim() === '') return null;
  const read = sheet.book.names.read(decodeXString(text).trim().replace(/^\((.*)\)$/, '$1'), { sheet: sheet.fileName, as: 'array' });
  if (read.formula === null) return null;
  const node = parseFormula(read.formula.slice(1));
  return node.t === 'ref' ? rangeOf(node.ref, sheet.name) : null;
}
