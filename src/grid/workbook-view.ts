/** `WorkbookView` over the grid's sheets: what commands and extensions read. */
import type { ConditionalFormatRule, GridData } from '../types.js';
import { displayText } from '../engine/display.js';
import type { FormulaEngine } from '../engine/formula-engine.js';
import { foldCase } from '../engine/values.js';
import type { SheetView, WorkbookView } from '../objects/command.js';
import { entriesIn } from '../objects/collection.js';
import { storedCell } from '../utils/cells.js';
import type { SheetState } from './state-types.js';

/** Where a sheet's current state is: for the sheet shown in the grid's own fields, for the others in `SheetState`. */
export interface ViewSource {
  readonly sheets: readonly SheetState[];
  readonly engine: FormulaEngine;
  rows(state: SheetState): number;
  cols(state: SheetState): number;
  cells(state: SheetState): GridData;
  widths(state: SheetState): Map<number, number>;
  frozen(state: SheetState): { rows: number; cols: number };
  rules(state: SheetState): readonly ConditionalFormatRule[];
}

/** Everything of it is read when it is asked for: a view says what its sheet holds now, shown or not. */
function sheetView(state: SheetState, source: ViewSource): SheetView {
  return {
    get id() {
      return state.uid;
    },
    get name() {
      return state.name;
    },
    get rows() {
      return source.rows(state);
    },
    get cols() {
      return source.cols(state);
    },
    cell: (key) => storedCell(source.cells(state).get(key)),
    cellsIn: (range) =>
      entriesIn(source.cells(state), range).flatMap(({ key, cell }) => {
        const stored = storedCell(cell);
        return stored ? [{ key, cell: stored }] : [];
      }),
    columnWidth: (col) => source.widths(state).get(col) ?? null,
    rowHeight: (row) => state.rowHeights.get(row) ?? null,
    sizedLines(axis) {
      const [sizes, count] = axis === 'row' ? [state.rowHeights, source.rows(state)] : [source.widths(state), source.cols(state)];
      return [...sizes.keys()].filter((line) => line < count).sort((a, b) => a - b);
    },
    defaultSizes: () => ({ rowHeight: state.defaultRowHeight, colWidth: state.defaultColWidth }),
    hidden: (axis) => (axis === 'row' ? state.hiddenRows : state.hiddenCols),
    frozen: () => source.frozen(state),
    rules: () => source.rules(state),
    meta: () => state.meta,
    objects: () => state.objects,
    isFiltered: (table) => state.filters.some((f) => f.table === table),
  };
}

export function createWorkbookView(source: ViewSource): WorkbookView {
  const find = (id: string) => source.sheets.find((s) => s.uid === id);
  // One view for a sheet as long as there is the sheet: cells being drawn ask for it several times each
  const views = new WeakMap<SheetState, SheetView>();
  const viewOf = (state: SheetState): SheetView => {
    let view = views.get(state);
    if (!view) views.set(state, (view = sheetView(state, source)));
    return view;
  };
  return {
    sheet(id) {
      const state = find(id);
      return state && viewOf(state);
    },
    sheets: () => source.sheets.map(viewOf),
    isNameTaken: (name) => source.engine.findTable(name) !== null || source.engine.hasName(name),
    definedName(name) {
      const key = foldCase(name);
      const def = source.engine.getNames().find((n) => foldCase(n.name) === key);
      if (!def) return undefined;
      return { name: def.name, refersTo: def.formula, sheet: source.sheets.find((s) => s.name === def.sheet)?.uid ?? null };
    },
    isSpill(id, { row, col }) {
      const state = find(id);
      return !!state && source.cells(state).get(`${row}:${col}`)?.spilledFrom !== undefined;
    },
    shown(id, { row, col }) {
      const state = find(id);
      const key = `${row}:${col}`;
      const cell = state && source.cells(state).get(key);
      if (!cell) return undefined;
      return { text: displayText(source.engine, key, cell, state.name), type: cell.type, format: cell.format };
    },
  };
}
