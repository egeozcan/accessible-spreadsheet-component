import { type GridData, cellKey, refToCoord } from '../../types.js';

export function refToKey(ref: string): string {
  const { row, col } = refToCoord(ref);
  return cellKey(row, col);
}

/** A sheet from raw values by A1 reference. */
export function sheetOf(cells: Record<string, string>): GridData {
  return new Map(
    Object.entries(cells)
      .filter(([, rawValue]) => rawValue !== '')
      .map(([ref, rawValue]) => [refToKey(ref), { rawValue, displayValue: rawValue, type: 'text' }])
  );
}
