/**
 * What a cell shows: the one place where number formats turn values into
 * display text. The grid (every path that writes `displayValue` with a
 * format in play) and the headless workbook both come here, so a server
 * renders exactly what users see. Localised text is made here too, from the
 * canonical `displayValue`, which itself never changes with the reader.
 */
import { type CellArray, type CellArrayItem, type CellData, type GridData, type NumberFormatOptions, type SheetPivot, cellKey, formatNumber } from '../types.js';
import { type LocaleDefinition, resolveLocale } from '../locale/locale.js';
import { cloneCell, storedCell } from '../utils/cells.js';
import { parseFormatCode } from '../formats/code.js';
import { type RenderedFormat, renderNumber, renderText } from '../formats/render.js';
import type { FormulaEngine } from './formula-engine.js';

/**
 * How to display values. `locale` (a definition or a BCP-47 tag) asks for
 * the text a reader of that locale sees (`1.234,5`, `%15`); without it the
 * text is canonical, as stored in `displayValue`.
 */
export interface DisplayOptions {
  locale?: LocaleDefinition | string;
}

function localeOf(opts: DisplayOptions | undefined): LocaleDefinition | null {
  if (!opts?.locale) return null;
  return typeof opts.locale === 'string' ? resolveLocale(opts.locale) : opts.locale;
}

/** Whether a locale writes numbers and lists exactly as canonical text does. */
function writesCanonically(locale: LocaleDefinition): boolean {
  return locale.number.decimal === '.' && locale.listSeparator === ', ';
}

/** Canonical number text (`1234.5`, `1.5E-7`) with the locale's decimal separator, ungrouped. */
function localGeneral(text: string, locale: LocaleDefinition): string {
  return text.replace('.', locale.number.decimal);
}

/**
 * One value of an array as a reader of `locale` sees it: numbers with its
 * decimal separator, nested arrays in braces.
 */
export function localArrayItemText(item: CellArrayItem, locale: LocaleDefinition | null): string {
  if (item === null) return '';
  if (typeof item === 'object') return `{${localArrayText(item, locale)}}`;
  if (typeof item === 'boolean') return item ? 'TRUE' : 'FALSE';
  if (typeof item === 'number' && locale) return localGeneral(String(item), locale);
  return String(item);
}

/**
 * The values of an array as one text: canonically `1, 2; 3, 4` (a column as
 * a plain list). A locale that writes numbers with a decimal comma separates
 * the values with its list separator (`1,5; 2`) and the rows with ` | `.
 */
export function localArrayText(array: CellArray, locale: LocaleDefinition | null): string {
  const canonical = !locale || writesCanonically(locale);
  const itemSep = canonical ? ', ' : locale!.listSeparator;
  const rowSep = canonical ? '; ' : ' | ';
  const rows: string[] = [];
  for (let r = 0; r < array.rows; r++) {
    rows.push(array.values.slice(r * array.cols, (r + 1) * array.cols).map((v) => localArrayItemText(v, locale)).join(itemSep));
  }
  return array.cols === 1 ? rows.join(itemSep) : rows.join(rowSep);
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

/** The number format a cell shows its number in: its own, or for a pivot table's cell the one of its field. */
export function numberFormatOf(engine: FormulaEngine, key: string, cell: CellData, sheet?: string): NumberFormatOptions | undefined {
  return cell.format?.numberFormat ?? (cell.spilledFrom !== undefined || cell.spill ? engine.spillFormat(key, sheet) : undefined);
}

/**
 * Give the engine the number formats of a sheet's pivot tables, and write
 * the display text of the cells of those that changed.
 */
export function setPivotFormats(engine: FormulaEngine, pivots: readonly SheetPivot[], sheet: string, changed: readonly SheetPivot[] = pivots): void {
  const formats = new Map(
    pivots.filter((p) => [...p.valueFormats, ...p.labelFormats].some((f) => f !== null)).map((p) => [cellKey(p.cell.row, p.cell.col), p])
  );
  engine.setSpillFormats(formats, sheet);
  const data = engine.getSheetData(sheet);
  for (const { cell } of changed) {
    const spill = data.get(cellKey(cell.row, cell.col))?.spill;
    for (let row = 0; spill && row < spill.rows; row++) {
      for (let col = 0; col < spill.cols; col++) {
        const key = cellKey(cell.row + row, cell.col + col);
        const shown = data.get(key);
        if (shown?.type === 'number') shown.displayValue = displayText(engine, key, shown, sheet);
      }
    }
  }
}

/**
 * What a cell shows, given its type as the engine resolved it: a number in
 * the cell's number format (or as plain text without one), text through the
 * text section of a custom format, anything else as its display value. With
 * the color, filling character and unsaid minus of a custom format's code.
 *
 * @param sheet - The cell's sheet (default: the engine's active sheet)
 */
export function displayCell(
  engine: FormulaEngine,
  key: string,
  cell: CellData,
  sheet?: string,
  opts?: DisplayOptions
): RenderedFormat {
  const locale = localeOf(opts);
  const format = numberFormatOf(engine, key, cell, sheet);
  const code = format?.type === 'custom' ? parseFormatCode(format.code ?? 'General') : null;
  if (cell.type !== 'number') {
    // Several values in one cell: their numbers are written in the locale too
    const text = locale && cell.array && !writesCanonically(locale) ? localArrayText(cell.array, locale) : cell.displayValue;
    return code && cell.type === 'text' && text !== '' ? renderText(text, code) : { text };
  }
  if (code) return renderNumber(plainNumber(engine, key, cell, sheet), code, locale ?? undefined);
  if (format) return { text: formatNumber(plainNumber(engine, key, cell, sheet), format, locale ?? undefined) };
  const text = engine.resultFor(key, cell.rawValue, sheet).displayValue;
  return { text: locale ? localGeneral(text, locale) : text };
}

/** The text a cell shows (see `displayCell()`). */
export function displayText(
  engine: FormulaEngine,
  key: string,
  cell: CellData,
  sheet?: string,
  opts?: DisplayOptions
): string {
  return displayCell(engine, key, cell, sheet, opts).text;
}

/**
 * Whether a cell shows something else than its `displayValue` also without a
 * locale: text through a custom format's text section. `displayValue` stays
 * the text itself, which is what sorting, filtering and formulas go by.
 */
export function hasTextFormat(cell: CellData): boolean {
  const format = cell.format?.numberFormat;
  return cell.type === 'text' && format?.type === 'custom' && !!parseFormatCode(format.code ?? 'General')?.text;
}

/** Whether what a cell shows is not its `displayValue` as the engine wrote it, but made from it by a number format. */
export function isFormatted(engine: FormulaEngine, key: string, cell: CellData, sheet?: string): boolean {
  return cell.type === 'number' ? numberFormatOf(engine, key, cell, sheet) !== undefined : hasTextFormat(cell);
}

/** Steps it takes to show a value in a number format (`FormulaEngine.count()`): they go by the length of its code. */
export function formatSteps(format: NumberFormatOptions | undefined): number {
  return 10 + (format?.code?.length ?? 0) / 2;
}

/**
 * Write the display text of a number cell that has a number format (others
 * show what the engine wrote). Call after the engine computed the cell, and
 * after a literal's type and plain text were set. `displayValue` is always
 * canonical: a `locale` in `opts` is ignored here.
 */
export function applyDisplay(
  engine: FormulaEngine,
  key: string,
  cell: CellData,
  sheet?: string,
  opts?: DisplayOptions
): void {
  if (cell.type === 'number' && numberFormatOf(engine, key, cell, sheet)) {
    cell.displayValue = displayText(engine, key, cell, sheet, { ...opts, locale: undefined });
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
  const out = plainCells(engine, data);
  for (const [key, cell] of out) applyDisplay(engine, key, cell, undefined, opts);
  return out;
}

/** The same without number formats: for whoever doesn't show the cells, and makes the texts wanted from them (`displayText()`). */
export function plainCells(engine: FormulaEngine, data: Iterable<[string, CellData]> | undefined): GridData {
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
    }
    out.set(key, copy);
  }
  return out;
}
