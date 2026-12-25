/**
 * What was filled in in the Format cells dialog, without a DOM: what was
 * touched, over what the selected cells have. Only that is applied.
 */
import { isFontSize } from '../../formats/font-size.js';
import { isFontFamily } from '../../engine/workbook.js';
import type { CellFormatChange, SelectionFormat, SelectionFormatChange } from '../../formats/merge.js';
import type { BorderEdge, CellFormat, RangeBorderChange, RangeEdge } from '../../types.js';

export const FORMAT_TABS = ['number', 'alignment', 'font', 'border', 'fill', 'protection'] as const;
export type FormatTab = (typeof FORMAT_TABS)[number];

export type FormatKey = Exclude<keyof CellFormat, 'borders'>;

/** Fields with text that may not be right yet. */
export type TypedField = 'code' | 'decimals' | 'indent' | 'family' | 'size';

export interface Draft {
  format: Omit<CellFormatChange, 'borders'>;
  borders: RangeBorderChange;
  unlocked?: boolean;
  /** What is typed in a field, as it is typed */
  typed: Partial<Record<TypedField, string>>;
}

export const EMPTY_DRAFT: Draft = { format: {}, borders: {}, typed: {} };

/** The selected cells differ in it. */
export const MIXED = Symbol('mixed');

/** What a property is now: what was chosen, else what the cells have. */
export function currentFormat<K extends FormatKey>(key: K, { format }: Draft, { shared, mixed }: SelectionFormat): CellFormat[K] | typeof MIXED {
  if (key in format) return format[key];
  return mixed.has(key) ? MIXED : shared[key];
}

export function currentEdge(edge: RangeEdge, { borders }: Draft, selection: SelectionFormat): BorderEdge | 'mixed' | null {
  return borders[edge] !== undefined ? (borders[edge] ?? null) : selection.borders[edge];
}

export const MOST_INDENT = 15;

type Read = { value: string | number | undefined } | { problem: 'decimalsProblem' | 'indentHint' | 'sizeProblem' | 'familyProblem' };

const whole = (text: string, most: number): number | null => (/^\d{1,3}$/.test(text.trim()) && Number(text) <= most ? Number(text) : null);

/** What a typed text sets, or what to say about it. An empty one is the default. */
export function readTyped(field: Exclude<TypedField, 'code'>, text: string): Read {
  const trimmed = text.trim();
  switch (field) {
    case 'decimals': {
      const value = whole(trimmed, 20);
      return value === null ? { problem: 'decimalsProblem' } : { value };
    }
    case 'indent': {
      const value = trimmed === '' ? 0 : whole(trimmed, MOST_INDENT);
      return value === null ? { problem: 'indentHint' } : { value: value || undefined };
    }
    case 'size': {
      if (trimmed === '') return { value: undefined };
      const value = Number(trimmed.replace(',', '.'));
      return isFontSize(value) ? { value } : { problem: 'sizeProblem' };
    }
    case 'family':
      if (trimmed === '') return { value: undefined };
      return isFontFamily(trimmed) ? { value: trimmed } : { problem: 'familyProblem' };
  }
}

/** The change to apply, with only what was touched; null when nothing was. */
export function changeOf({ format, borders, unlocked }: Draft): SelectionFormatChange | null {
  const change: SelectionFormatChange = {};
  if (Object.keys(format).length > 0) change.format = format;
  if (Object.keys(borders).length > 0) change.borders = borders;
  if (unlocked !== undefined) change.unlocked = unlocked;
  return Object.keys(change).length > 0 ? change : null;
}
