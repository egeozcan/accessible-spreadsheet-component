/** `ChartCells` over the engine: the same for the grid and for a workbook without one. */
import { cellKey } from '../types.js';
import type { ChartCells } from '../charts/source.js';
import type { LocaleDefinition } from '../locale/locale.js';
import { displayText, localArrayItemText, numberFormatOf } from './display.js';
import type { FormulaEngine } from './formula-engine.js';

/** `sheet` is the name of the sheet the formulas are on; a formula can be relative to `cell`. */
export function engineChartCells(
  engine: FormulaEngine,
  sheet: string,
  hidden: (sheet: string) => ReadonlySet<number> | undefined,
  locale: LocaleDefinition | null = null,
  hiddenCols?: (sheet: string) => ReadonlySet<number> | undefined
): ChartCells {
  return {
    evaluate: (formula) => engine.evaluateArray(formula, sheet, { blanks: true }),
    referenceOf: (formula) => engine.referenceOf(formula, sheet),
    layout(name, row, col) {
      const key = cellKey(row, col);
      const found = engine.arrayLayout(key, name);
      return found?.anchor === key ? found.layout : null;
    },
    text(name, row, col) {
      const key = cellKey(row, col);
      const cell = engine.getSheetData(name).get(key);
      return cell ? displayText(engine, key, cell, name, { locale: locale ?? undefined }) : '';
    },
    valueText: (value) => (value === undefined || typeof value === 'object' ? '' : localArrayItemText(value as string | number | boolean, locale)),
    format(name, row, col) {
      const key = cellKey(row, col);
      const cell = engine.getSheetData(name).get(key);
      return (cell && numberFormatOf(engine, key, cell, name)) ?? null;
    },
    hidden,
    ...(hiddenCols ? { hiddenCols } : {}),
  };
}
