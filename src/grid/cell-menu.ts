/** The menu of a cell: what the grid itself offers, with what its features add. */
import type { MenuSection } from '../components/y11n-menu.js';
import type { Localization, Message } from '../i18n/messages.js';
import type { MenuStrings } from '../i18n/ns/menu.js';
import type { SelectionManager } from '../controllers/selection-manager.js';
import { type CellCoord, coordToRef } from '../types.js';
import { MENU_GROUPS, type MenuEntry, type MenuGroup, type MenuPart, type MenuTarget } from './objects-host.js';

export interface CellMenuState extends MenuTarget {
  cell: CellCoord;
  readOnly: boolean;
  /** Name of the sheet when it is protected */
  protectedSheet: string | null;
  /** Whether a selected cell can be changed */
  editable: boolean;
  /** Size of the sheet */
  rows: number;
  cols: number;
}

/** What the grid's own entries do. */
export interface CellMenuCommands {
  cut(): unknown;
  copy(): unknown;
  paste(): unknown;
  pasteSpecial(): unknown;
  insertRows(where: 'above' | 'below'): unknown;
  insertColumns(where: 'left' | 'right'): unknown;
  deleteRows(): unknown;
  deleteColumns(): unknown;
  describe(cell: CellCoord): unknown;
}

/** Every entry of a menu, to find a chosen one in. */
export type CellMenu = Array<MenuSection & { items: MenuEntry[] }>;

/** A menu whose entries are not divided; without entries it has no section. */
export const oneSection = (items: MenuEntry[]): CellMenu => (items.length > 0 ? [{ items }] : []);

const NAMES: Record<string, keyof MenuStrings> = {
  cut: 'cut', copy: 'copy', paste: 'paste', 'paste-special': 'pasteSpecial', 'insert-rows-above': 'insertRowsAbove', 'insert-rows-below': 'insertRowsBelow',
  'insert-columns-left': 'insertColumnsLeft', 'insert-columns-right': 'insertColumnsRight', 'delete-rows': 'deleteRows', 'delete-columns': 'deleteColumns', describe: 'describe',
};

function ownParts(state: CellMenuState, run: CellMenuCommands, l10n: Localization): MenuPart[] {
  const { menu: strings } = l10n.strings;
  const { range, whole } = state;
  const rows = range.end.row - range.start.row + 1;
  const cols = range.end.col - range.start.col + 1;
  const entry = (id: string, action: () => unknown, why: string | null = null, count = 1): MenuEntry => ({
    id,
    label: l10n.t(strings[NAMES[id]], { count }),
    run: () => void action(),
    ...(why === null ? {} : { disabled: true, description: why }),
  });
  const locked = lockedReason(state, l10n);
  const writable = state.readOnly ? locked : state.editable ? null : l10n.t(strings.cellsLocked);
  const except = (all: boolean, reason: Message) => locked ?? (all ? l10n.t(reason) : null);
  const lines = [
    ...(whole === 'cols'
      ? []
      : [
          entry('insert-rows-above', () => run.insertRows('above'), locked, rows),
          entry('insert-rows-below', () => run.insertRows('below'), locked, rows),
        ]),
    ...(whole === 'rows'
      ? []
      : [
          entry('insert-columns-left', () => run.insertColumns('left'), locked, cols),
          entry('insert-columns-right', () => run.insertColumns('right'), locked, cols),
        ]),
    ...(whole === 'cols' ? [] : [entry('delete-rows', () => run.deleteRows(), except(rows >= state.rows, strings.everyRow), rows)]),
    ...(whole === 'rows' ? [] : [entry('delete-columns', () => run.deleteColumns(), except(cols >= state.cols, strings.everyColumn), cols)]),
  ];
  return [
    {
      group: 'clipboard',
      entries: [
        entry('cut', () => run.cut(), writable),
        entry('copy', () => run.copy()),
        entry('paste', () => run.paste(), writable),
        entry('paste-special', () => run.pasteSpecial(), writable),
      ],
    },
    { group: 'lines', entries: lines },
    { group: 'describe', entries: [entry('describe', () => run.describe(state.cell))] },
  ];
}

/** Why nothing on the sheet can be changed, or null. */
function lockedReason({ readOnly, protectedSheet }: CellMenuState, l10n: Localization): string | null {
  if (readOnly) return l10n.t(l10n.strings.menu.readOnly);
  return protectedSheet === null ? null : l10n.t(l10n.strings.menu.sheetProtected, { sheet: protectedSheet });
}

/** @param own - The grid's own commands; null for those of the features alone (`cell-menu="objects"`) */
export function buildCellMenu(state: CellMenuState, own: CellMenuCommands | null, added: MenuPart[], l10n: Localization): CellMenu {
  const reason = lockedReason(state, l10n) ?? undefined;
  const objects = own ? added : added.filter(({ group = 'object' }) => group === 'object');
  // For whole rows and columns what can be done with them comes first, their size before inserting more
  const first = (group: MenuGroup) => state.whole !== null && group === 'lines';
  const ownOnes = own ? ownParts(state, own, l10n) : [];
  const parts = [...(state.whole ? [...objects, ...ownOnes] : [...ownOnes, ...objects])].filter((part) => part.entries.length > 0);
  return [...MENU_GROUPS.filter(first), ...MENU_GROUPS.filter((group) => !first(group))].flatMap((group) => {
    const found = parts.filter((part) => (part.group ?? 'object') === group);
    const unnamed = found.filter((part) => part.label === undefined);
    // Named things have a heading each; the rest of a group is one section
    return [...found.filter((part) => part.label !== undefined), ...(unnamed.length > 0 ? [{ entries: unnamed.flatMap((part) => part.entries) }] : [])];
  }).map(({ label, entries }: Pick<MenuPart, 'label' | 'entries'>) => ({
    label,
    items: entries.map((e) => (e.disabled && reason && !e.description ? { ...e, description: reason } : e)),
  }));
}

/** "Commands for B2", for the menu's name. */
export function cellMenuLabel({ cell, range }: Pick<CellMenuState, 'cell' | 'range'>, l10n: Localization): string {
  const single = range.start.row === range.end.row && range.start.col === range.end.col;
  return l10n.t(l10n.strings.menu.label, { ref: single ? coordToRef(cell) : `${coordToRef(range.start)}:${coordToRef(range.end)}` });
}

/**
 * The cell a right click is on; `dataset` is that of a cell or a header, or
 * of the corner. Outside the selection it moves the selection there: to a
 * cell, or a whole row or column.
 */
export function targetOf({ row, col, headerRow, headerCol }: DOMStringMap, sel: SelectionManager, size: { rows: number; cols: number }, moved: () => void): CellCoord {
  const { start, end } = sel.range;
  if (row !== undefined) {
    const cell = { row: Number(row), col: Number(col) };
    if (sel.isCellSelected(cell.row, cell.col)) return cell;
    sel.moveTo(cell.row, cell.col);
  } else if (headerRow !== undefined) {
    const line = Number(headerRow);
    if (start.col === 0 && end.col === size.cols - 1 && line >= start.row && line <= end.row) return sel.activeCell;
    sel.selectRows(line, line, { row: line, col: sel.activeCell.col });
  } else if (headerCol !== undefined) {
    const line = Number(headerCol);
    if (start.row === 0 && end.row === size.rows - 1 && line >= start.col && line <= end.col) return sel.activeCell;
    sel.selectColumns(line, line, { row: sel.activeCell.row, col: line });
  } else sel.selectAll();
  moved();
  return sel.activeCell;
}
