/** A `WorkbookView` over workbook JSON, for testing commands without a grid. */
import type { CellCoord } from '../../types.js';
import { applyOperations } from '../../collab/apply.js';
import { sheetReader } from '../../collab/operations.js';
import type { Workbook, WorkbookSheet } from '../../engine/workbook.js';
import { sheetFilters } from '../../engine/sheet-filters.js';
import { entriesIn } from '../collection.js';
import type { Command, SheetView, WorkbookView } from '../command.js';

export function sheetView(sheet: WorkbookSheet): SheetView {
  return {
    ...sheetReader(sheet),
    name: sheet.name,
    rows: sheet.rows,
    cols: sheet.cols,
    cellsIn: (range) => entriesIn(Object.entries(sheet.cells), range),
    sizedLines: (axis) => Object.keys((axis === 'row' ? sheet.rowHeights : sheet.colWidths) ?? {}).map(Number),
    isFiltered: (table) => sheetFilters(sheet).some((f) => f.table === table),
  };
}

export function workbookView(workbook: Workbook, spilled: (sheet: string, cell: CellCoord) => boolean = () => false): WorkbookView {
  const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();
  return {
    sheet: (id) => {
      const sheet = workbook.sheets.find((s) => s.id === id);
      return sheet && sheetView(sheet);
    },
    sheets: () => workbook.sheets.map(sheetView),
    isNameTaken: (name) => (workbook.names ?? []).some((n) => same(n.name, name)) || workbook.sheets.some((s) => s.tables?.some((t) => same(t.name, name))),
    definedName: (name) => {
      const def = workbook.names?.find((n) => same(n.name, name));
      return def && { name: def.name, refersTo: def.refersTo, sheet: def.sheet ?? null };
    },
    isSpill: spilled,
    shown: () => undefined,
  };
}

/** The workbook after a command; itself when the command does nothing. */
export function run(workbook: Workbook, command: Command): Workbook {
  const ops = command.plan(workbookView(workbook));
  return ops ? applyOperations(workbook, [{ id: 't:1', ops, sequenced: false, source: 'user', applied: true }]) : workbook;
}

export function oneSheet(sheet: Partial<WorkbookSheet> = {}): Workbook {
  return { format: 'y11n-workbook', version: 3, sheets: [{ id: 's', name: 'S', rows: 20, cols: 10, cells: {}, ...sheet }] };
}

/** Ids in the order they are asked for: `n1`, `n2`, ... */
export function counter(prefix = 'n'): () => string {
  let n = 0;
  return () => `${prefix}${++n}`;
}
