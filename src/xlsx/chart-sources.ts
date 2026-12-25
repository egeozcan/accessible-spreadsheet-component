/**
 * Where a chart's numbers are. Files say it series by series, wherever each
 * is; here a chart has one source. Series beside each other are a range;
 * others are put side by side by a formula, which is read back when the
 * chart is written, so it follows its cells in both programs.
 */
import type { SheetChart } from '../types.js';
import type { SheetRange } from './references.js';

/** The numbers of a series: cells in a row or column, or the numbers themselves, null for a gap */
export type SeriesValues = SheetRange | ReadonlyArray<number | null>;

export interface SeriesPlaces {
  /** A cell, a text, or null when it has none */
  name: SheetRange | string | null;
  values: SeriesValues;
}

export interface ChartPlaces {
  /** The names of the points, or in a scatter chart where they are on the horizontal axis */
  categories: SheetRange | readonly string[] | null;
  series: SeriesPlaces[];
}

export type SourceFields = Pick<SheetChart, 'source' | 'seriesIn' | 'headers'>;

export const isRange = (value: unknown): value is SheetRange => typeof value === 'object' && value !== null && 'start' in value;
export const isLine = ({ start, end }: SheetRange) => start.row === end.row || start.col === end.col;
export const isCell = ({ start, end }: SheetRange) => start.row === end.row && start.col === end.col;
