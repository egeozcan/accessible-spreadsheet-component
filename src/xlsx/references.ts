/** References that stand alone, as charts and sparklines have them. */
import { type RefInfo, parseFormula, sheetPrefix } from '../engine/parser.js';
import type { SelectionRange } from '../types.js';
import { rangeToA1 } from '../utils/conditional-format.js';
import type { SheetReading } from './reading.js';
import { decodeXString } from './xml.js';

/** Cells and the name of the sheet they are on. */
export type SheetRange = { sheet: string } & SelectionRange;

/** `Sheet1!$A$2:$A$9`, with the names sheets have here; null when it is anything else. */
export function readReference(sheet: SheetReading, text: string | undefined): SheetRange | null {
  if (text === undefined || text.trim() === '') return null;
  const read = sheet.book.names.read(decodeXString(text).trim().replace(/^\((.*)\)$/, '$1'), { sheet: sheet.fileName, as: 'array' });
  if (read.formula === null) return null;
  const node = parseFormula(read.formula.slice(1));
  return node.t === 'ref' ? rangeOf(node.ref, sheet.name) : null;
}

/** The cells of a parsed reference, `own` being the sheet it is on when it names none. */
export function rangeOf({ kind, sheet = '', start, end }: RefInfo, own: string): SheetRange | null {
  if (kind !== 'cell' && kind !== 'range') return null;
  return {
    sheet: sheet || own,
    start: { row: Math.min(start.row, end.row), col: Math.min(start.col, end.col) },
    end: { row: Math.max(start.row, end.row), col: Math.max(start.col, end.col) },
  };
}

/** Where `$` goes; both by default. */
export interface Fixed {
  row: boolean;
  col: boolean;
}

/** A range as formulas write it: `Data!$A$1:$C$9`. */
export function referenceText({ sheet, start, end }: SheetRange, own?: string, fixed: Fixed = { row: true, col: true }): string {
  const text = rangeToA1({ start, end }).replace(/([A-Z]+)(\d+)/g, (_, col: string, row: string) => (fixed.col ? '$' : '') + col + (fixed.row ? '$' : '') + row);
  return (sheet === own ? '' : sheetPrefix(sheet)) + text;
}
