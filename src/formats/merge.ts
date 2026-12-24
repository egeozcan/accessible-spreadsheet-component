/** Changes to a cell's format, as commands make them. */
import type { BorderEdge, CellFormat, RangeBorderChange, RangeEdge } from '../types.js';
import { type BorderChange, mergeBorders } from './borders.js';

/**
 * A change to a format: a property that is left out stays, one set to
 * undefined is removed. Borders are changed side by side, where `null`
 * removes a side; `borders: null` removes them all.
 */
export type CellFormatChange = Omit<CellFormat, 'borders'> & { borders?: BorderChange | null };

/** A format with a change made to it; undefined when nothing is left of it. */
export function mergeFormat(format: CellFormat | undefined, change: CellFormatChange): CellFormat | undefined {
  const { borders, ...rest } = change;
  const merged: CellFormat = { ...format, ...rest };
  if ('borders' in change) {
    const lines = borders ? mergeBorders(format?.borders, borders) : undefined;
    if (lines) merged.borders = lines;
    else delete merged.borders;
  }
  for (const key of Object.keys(merged) as Array<keyof CellFormat>) if (merged[key] === undefined) delete merged[key];
  return Object.keys(merged).length > 0 ? merged : undefined;
}

/** What several cells' formats have in common. */
export interface FormatSummary {
  /** What all of them have */
  shared: CellFormat;
  /** What some of them have, or have differently. A toggle that is off is one that is not set */
  mixed: ReadonlySet<keyof CellFormat>;
}

export function summarizeFormats(formats: Iterable<CellFormat | undefined>): FormatSummary {
  let shared: CellFormat | null = null;
  const mixed = new Set<keyof CellFormat>();
  const same = (a: unknown, b: unknown) => a === b || JSON.stringify(a) === JSON.stringify(b);
  for (const format of formats) {
    if (!shared) {
      shared = { ...format };
      continue;
    }
    for (const key of new Set([...Object.keys(shared), ...Object.keys(format ?? {})]) as Set<keyof CellFormat>) {
      if (same(shared[key] || undefined, format?.[key] || undefined)) continue;
      mixed.add(key);
      delete shared[key];
    }
  }
  const out = shared ?? {};
  for (const key of mixed) delete out[key];
  return { shared: out, mixed };
}

/** What to do to the selected cells; what is left out stays. */
export interface SelectionFormatChange {
  format?: Omit<CellFormatChange, 'borders'>;
  /** The lines around the selection and between its cells */
  borders?: RangeBorderChange;
  /** Whether they can be changed while the sheet is protected */
  unlocked?: boolean;
}

/** What the selected cells have, for a dialog to start from. */
export interface SelectionFormat extends FormatSummary {
  borders: Record<RangeEdge, BorderEdge | 'mixed' | null>;
  locked: boolean | 'mixed';
  /** Visible lines selected */
  rows: number;
  cols: number;
}
