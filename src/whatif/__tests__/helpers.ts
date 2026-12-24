/** A small workbook as commands read it: the grid's own view over an engine, without the grid. */
import { FormulaEngine } from '../../engine/formula-engine.js';
import { newSheetState } from '../../grid/state-types.js';
import { createWorkbookView } from '../../grid/workbook-view.js';
import type { Operation } from '../../collab/operation-types.js';
import type { WorkbookView } from '../../objects/command.js';
import { withObject, withoutObject } from '../../objects/collection.js';
import type { CellCoord, SelectionRange, SheetScenario } from '../../types.js';
import { refToCoord } from '../../types.js';
import { sheetOf } from '../../engine/__tests__/what-if-helpers.js';

export const at = (ref: string): CellCoord => {
  const { row, col } = refToCoord(ref);
  return { row, col };
};
export const area = (text: string): SelectionRange => {
  const [start, end] = text.split(':').map(at);
  return { start, end: end ?? start };
};

export interface TestBook {
  engine: FormulaEngine;
  view: WorkbookView;
  scenarios(): readonly SheetScenario[];
  /** Do what a command planned, as far as scenarios need it */
  apply(ops: Operation[] | null): void;
}

/** Sheets `main` (Main, 20 x 10) and `other` (Other sheet). */
export function testBook(cells: Record<string, string>, other: Record<string, string> = {}): TestBook {
  const engine = new FormulaEngine();
  const sheets = [newSheetState(1, 'main', 'Main', sheetOf(cells), 20, 10), newSheetState(2, 'other', 'Other sheet', sheetOf(other), 20, 10)];
  engine.replaceSheets(sheets.map(({ name, data, rows, cols }) => ({ name, data, rows, cols })), []);
  engine.recalculate();
  const view = createWorkbookView({
    sheets,
    engine,
    rows: (s) => s.rows,
    cols: (s) => s.cols,
    cells: (s) => s.data,
    widths: (s) => s.colWidths,
    frozen: () => ({ rows: 0, cols: 0 }),
    rules: () => [],
    filterRange: () => null,
  });
  // `scenarios` is not one of the grid's lists yet
  const objects = (s: (typeof sheets)[number]) => s.objects as unknown as { scenarios?: readonly SheetScenario[] };
  return {
    engine,
    view,
    scenarios: () => objects(sheets[0]).scenarios ?? [],
    apply(ops) {
      for (const op of ops ?? []) {
        const sheet = sheets.find((s) => 'sheet' in op && s.uid === op.sheet)!;
        const list = objects(sheet).scenarios ?? [];
        const put = (scenarios: readonly SheetScenario[]) => (sheet.objects = { ...sheet.objects, scenarios } as typeof sheet.objects);
        if (op.type === 'setObject') put(withObject(list, op.object as unknown as SheetScenario));
        else if (op.type === 'removeObject') put(withoutObject(list, op.id));
        else if (op.type === 'setCells') {
          for (const { key, value } of op.cells) sheet.data.set(key, { rawValue: value!, displayValue: value!, type: 'text' });
          engine.updateData(sheet.data, op.cells.map((c) => c.key));
          engine.recalculateAffected(op.cells.map((c) => c.key));
        } else throw new Error(op.type);
      }
    },
  };
}
