/**
 * What a cell shows: the one place where number formats turn values into
 * display text. The grid (every path that writes `displayValue` with a
 * format in play) and the headless workbook both come here, so a server
 * renders exactly what users see. Localised display (W3) is added here too.
 */
import { type CellData, type GridData, formatNumber } from '../types.js';
import { cloneCell, storedCell } from '../utils/cells.js';
import type { FormulaEngine } from './formula-engine.js';

/** How to display values. `locale` is reserved for localised number text; it is not used yet. */
export interface DisplayOptions {
  locale?: string;
}

/**
 * The number a number cell holds, whatever its display format: typed,
 * computed, or spilled into it.
 *
 * @param sheet - The cell's sheet (default: the engine's active sheet)
 */
export function plainNumber(engine: FormulaEngine, key: string, cell: CellData, sheet?: string): number {
  return cell.rawValue.startsWith('=') || cell.spilledFrom !== undefined
    ? Number(engine.resultFor(key, cell.rawValue, sheet).displayValue)
    : Number(cell.rawValue);
}

/**
 * The text a cell shows, given its type as the engine resolved it: a number
 * in the cell's number format (or as plain text without one); anything else
 * as its display value.
 *
 * @param sheet - The cell's sheet (default: the engine's active sheet)
 */
export function displayText(
  engine: FormulaEngine,
  key: string,
  cell: CellData,
  sheet?: string,
  // Localised number text is added here (W3)
  _opts?: DisplayOptions
): string {
  if (cell.type !== 'number') return cell.displayValue;
  const format = cell.format?.numberFormat;
  if (format) return formatNumber(plainNumber(engine, key, cell, sheet), format);
  return engine.resultFor(key, cell.rawValue, sheet).displayValue;
}

/**
 * Write the display text of a number cell that has a number format (others
 * show what the engine wrote). Call after the engine computed the cell, and
 * after a literal's type and plain text were set.
 */
export function applyDisplay(
  engine: FormulaEngine,
  key: string,
  cell: CellData,
  sheet?: string,
  opts?: DisplayOptions
): void {
  if (cell.type === 'number' && cell.format?.numberFormat) {
    cell.displayValue = displayText(engine, key, cell, sheet, opts);
  }
}

/**
 * Cells for a sheet that is about to be given to the engine: copies of the
 * stored part of each cell (no spilled values or computed fields), literal
 * values displayed, formulas left blank for the next recalculation.
 */
export function prepareCells(
  engine: FormulaEngine,
  data: Iterable<[string, CellData]> | undefined,
  opts?: DisplayOptions
): GridData {
  const out: GridData = new Map();
  if (!data) return out;
  for (const [key, cell] of data) {
    const stored = storedCell(cell);
    if (!stored) continue;
    const copy = cloneCell(stored);
    delete copy.spill;
    delete copy.array;
    delete copy.spilledFrom;
    if (copy.rawValue.startsWith('=')) {
      // Computed (and number-formatted) by the next recalculation
      copy.displayValue = '';
      copy.type = 'text';
    } else {
      const evaluated = engine.evaluate(copy.rawValue);
      copy.type = evaluated.type;
      copy.displayValue = evaluated.displayValue;
      applyDisplay(engine, key, copy, undefined, opts);
    }
    out.set(key, copy);
  }
  return out;
}
