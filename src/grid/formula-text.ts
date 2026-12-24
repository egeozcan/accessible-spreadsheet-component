/** Formula text as it is edited: where a reference fits, and what F4 and fills make of references. */
import type { LocaleDefinition } from '../locale/locale.js';
import { shiftFormulaReferences } from '../utils/references.js';

const OPERATORS = ['+', '-', '*', '/', '^', '&', '(', ':', '{', '<', '>', '=', '@'];

/**
 * Whether a cell reference can be put into a formula at the caret: after
 * `=`, an operator, an opening bracket or a separator.
 */
export function isReferencePosition(text: string, caret: number, locale: LocaleDefinition | null): boolean {
  if (!text.startsWith('=')) return false;
  const before = text.substring(0, caret).trimEnd();
  if (before === '=') return true;
  const last = before[before.length - 1];
  // The locale's separators (tr `;` and `\`), not `,`, which is its decimal separator
  const separators = locale ? [locale.formula.argSep, locale.formula.arrayCol, locale.formula.arrayRow] : [',', ';'];
  return OPERATORS.includes(last) || separators.includes(last);
}

/** A reference replaced in a text. */
export interface CycledReference {
  text: string;
  /** Where the reference starts, and how long it was and is */
  start: number;
  before: number;
  after: number;
}

/**
 * The text with the reference at or just before the caret in its next mode:
 * A1 → $A$1 → A$1 → $A1 → A1. Null when there is no reference there.
 */
export function cycleReference(text: string, caret: number): CycledReference | null {
  let found: RegExpExecArray | null = null;
  for (const match of text.matchAll(/(?<![A-Z0-9_.$])(\$?)([A-Z]+)(\$?)(\d+)(?![A-Z0-9_.(])/gi)) {
    if (match.index <= caret && match.index + match[0].length >= caret - 1) found = match;
  }
  if (!found) return null;
  const [full, absoluteCol, col, absoluteRow, row] = found;
  const start = found.index;
  // The column's $ changes every time; the row has one after the modes that treat both alike
  const nextCol = absoluteCol ? '' : '$';
  const nextRow = absoluteCol === absoluteRow ? '$' : '';
  const next = `${nextCol}${col}${nextRow}${row}`;
  return { text: text.substring(0, start) + next + text.substring(start + full.length), start, before: full.length, after: next.length };
}

/** Shift the relative references of a formula; anything else is returned as it is. */
export function shiftFormula(raw: string, rowOffset: number, colOffset: number): string {
  if (!raw.startsWith('=') || (rowOffset === 0 && colOffset === 0)) return raw;
  return shiftFormulaReferences(raw, rowOffset, colOffset);
}
