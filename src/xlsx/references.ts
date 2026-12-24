/** References in parts that are not formulas of cells: where charts and sparklines have their numbers. */
import type { SelectionRange } from '../types.js';
import { type RefInfo, sheetPrefix } from '../engine/parser.js';
import { rangeToA1 } from '../utils/conditional-format.js';

/** Cells and the name of the sheet they are on. */
export type SheetRange = { sheet: string } & SelectionRange;

/** The cells of a parsed reference, `own` being the sheet it is on when it names none. */
export function rangeOf({ kind, sheet = '', start, end }: RefInfo, own: string): SheetRange | null {
  if (kind !== 'cell' && kind !== 'range') return null;
  return {
    sheet: sheet || own,
    start: { row: Math.min(start.row, end.row), col: Math.min(start.col, end.col) },
    end: { row: Math.max(start.row, end.row), col: Math.max(start.col, end.col) },
  };
}

/** A sheet's name in front of a reference, quoted also where only Excel takes it for something else: a row, a column, a truth value. */
export function fileSheetPrefix(name: string): string {
  return /^(?:R\d*(?:C\d*)?|C\d*|TRUE|FALSE)$/i.test(name) ? `'${name}'!` : sheetPrefix(name);
}

/** Where `$` goes; both by default. */
export interface Fixed {
  row: boolean;
  col: boolean;
}

/** A range as formulas write it: `Data!$A$1:$C$9`. */
export function referenceText({ sheet, start, end }: SheetRange, own?: string, fixed: Fixed = { row: true, col: true }): string {
  const text = rangeToA1({ start, end }).replace(/([A-Z]+)(\d+)/g, (_, col: string, row: string) => (fixed.col ? '$' : '') + col + (fixed.row ? '$' : '') + row);
  return (sheet === own ? '' : fileSheetPrefix(sheet)) + text;
}
