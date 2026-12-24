/** A scenario summary as the cells of a sheet: values with their number formats, no formulas. */
import type { CellCoord, CellFormat, CellValue, NumberFormatOptions } from '../types.js';
import { cellKey } from '../types.js';
import type { CellWrite } from '../collab/operation-types.js';
import type { Command } from '../objects/command.js';
import { arrayToFormula } from '../utils/list.js';
import { literalCell } from '../utils/literal.js';
import type { ScenarioSummaryRow } from './scenarios.js';

const LABEL_WIDTH = 180;
const VALUE_WIDTH = 120;

/** A computed value as it is stored, so that it reads back as the same. */
function stored(value: CellValue): string {
  if (value !== null && typeof value === 'object') return 'error' in value ? value.error : arrayToFormula(value);
  return literalCell(value).rawValue;
}

/** What to write for the rows of a summary; `formatOf` gives the number format of a cell that is compared. */
export function summaryCells(rows: readonly ScenarioSummaryRow[], formatOf: (cell: CellCoord) => NumberFormatOptions | null): CellWrite[] {
  return rows.flatMap(({ kind, cells, cell }, row) => {
    const numberFormat = cell && formatOf(cell);
    return cells.flatMap((value, col): CellWrite[] => {
      const rawValue = stored(value);
      if (rawValue === '') return [];
      const format: CellFormat = {};
      if (kind === 'title' || kind === 'header' || kind === 'section') format.bold = true;
      if (kind === 'title') format.fontSize = 16;
      if (kind === 'header') format.textAlign = 'right';
      if (kind === 'comment') format.wrap = true;
      if (col > 0 && numberFormat) format.numberFormat = numberFormat;
      return [{ key: cellKey(row, col), value: rawValue, ...(Object.keys(format).length > 0 ? { format } : {}) }];
    });
  });
}

/** Write a summary into a new sheet. */
export function writeSummary(sheet: string, cells: CellWrite[], columns: number): Command {
  const widths = Array.from({ length: columns }, (_, col) => ({ col, width: col === 0 ? LABEL_WIDTH : VALUE_WIDTH }));
  return {
    sheet,
    plan: (view) =>
      view.sheet(sheet)
        ? [
            { type: 'setCells', sheet, cells },
            { type: 'setColumnWidths', sheet, columns: widths },
          ]
        : null,
  };
}
