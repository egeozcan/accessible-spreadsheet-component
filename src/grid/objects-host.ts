/**
 * The seam between the grid and the features on it (tables, pivot tables,
 * charts). A feature is a `GridExtension`: the grid asks it what it adds and
 * has no feature branches of its own. What a feature may do to the grid is
 * `ObjectsHost`; nothing else of the grid is reachable from an extension.
 */
import type { TemplateResult } from 'lit';
import type { CellCoord, CellData, NumberFormatOptions, ObjectsChangeDetail, SelectionRange, SheetComment, SheetProtection, SheetSlicer, SheetTable } from '../types.js';
import { MAX_FORMULA_LENGTH } from '../engine/parser.js';
import { DEFAULT_WORKBOOK_LIMITS, workbookValidators } from '../engine/workbook.js';
import type { ObjectKind } from '../objects/kind.js';
import type { FormulaEngine } from '../engine/formula-engine.js';
import type { FormProblem } from '../components/modal.js';
import type { Localization } from '../i18n/messages.js';
import type { ChartCells } from '../charts/source.js';
import type { MergeIndex } from '../merges/merge.js';
import type { Command, SheetObjects, SheetView, WorkbookView } from '../objects/command.js';
import type { Operation } from '../collab/operation-types.js';
import type { SlicerSource } from '../slicers/source.js';
import type { StructureChange } from '../utils/references.js';
import type { TableFilter } from './filter-commands.js';
import type { Place, PlaceOptions } from './held-places.js';
import type { CellBox } from '../utils/beside.js';
import type { ShortcutId } from './shortcuts.js';
import type { CommandBatch } from './state-types.js';

export type { Place };

export interface RunOptions {
  /** Default: `user` (checked, can be vetoed) */
  source?: 'user' | 'programmatic';
  /** What to say once it is done */
  announce?: string | (() => string);
  /** The cells it writes were checked with the user's own change */
  vetted?: boolean;
  /** It changes another sheet than the one shown, which undo shows again */
  stays?: boolean;
  /** Called once it is done: at once, or when the server confirmed it */
  done?(): void;
}

/** A dialog or menu over the grid. Loaded when it is first needed. */
export interface HostDialog {
  /** Loads the element; the grid keeps the focus until it is there */
  load(): Promise<unknown>;
  /** Rendered again with the grid, so it always has the current state */
  render(): TemplateResult;
  /** Its element, which has `focusInitial()` */
  selector: string;
  /** Told when it was closed, also by something else than itself */
  closed?(): void;
  /** The cells it is for (`ObjectsHost.hold()`): when they are deleted, it closes and says why */
  about?: Place;
  /** What is said then, when more is lost than the dialog; `reason` is what happened to the cells */
  lost?(reason: string): string;
  /** Told when rows, columns or a sheet moved, or a sort their content; references in it are moved by its element (`Follows`) */
  followed?(): void;
}

/** Where the cells of the sheet shown are, in px from the first cell, and what of them is in view. */
export interface HostViewport {
  /** Changes whenever a value, format or filter on any sheet may have */
  readonly revision: number;
  /** The scrolled view, without its scrollbars; 0 before it has a size */
  readonly width: number;
  readonly height: number;
  readonly scrollLeft: number;
  readonly scrollTop: number;
  /** Width of the row headers and height of the column headers */
  readonly headers: { width: number; height: number };
  /** The frozen area, in px and in cells */
  readonly frozen: { width: number; height: number; rows: number; cols: number };
  /** Default sizes of the sheet; `top(row + 1) - top(row)` is what a row takes, 0 when it is hidden */
  readonly rowHeight: number;
  readonly colWidth: number;
  /** What it scrolls down by, in px: a row where rows snap, else 1 */
  readonly scrollStep: number;
  /** Where a column or row starts; the one after the last where the sheet ends */
  left(col: number): number;
  top(row: number): number;
  colAt(x: number): number;
  rowAt(y: number): number;
  /** Where a cell is in the view, headers included: a merged one as large as it is drawn, a hidden one without a size */
  box(cell: CellCoord): CellBox;
  /** Whether the focus is on a cell, or one is edited */
  readonly focused: boolean;
  /** Scroll by an amount (down: once it adds up to a `scrollStep`); false when it is at its end already */
  scrollBy(x: number, y: number): boolean;
}

export type DataMenuSection = 'whatIf';

export interface MenuEntry {
  id: string;
  label: string;
  /** Shown small under the label: why it is disabled. The grid says it itself for a read-only grid or protected sheet */
  description?: string;
  /** For a choice that is on or off */
  checked?: boolean;
  disabled?: boolean;
  /** Set apart from the entry before it */
  separate?: boolean;
  /** A part of the Data menu that can also be opened on its own (`openDataMenu('whatIf')`) */
  section?: DataMenuSection;
  run(): void;
}

/**
 * The groups of the cell menu, in their order: `object` is what the cell is
 * part of (a table), `lines` rows and columns.
 */
export const MENU_GROUPS = ['clipboard', 'object', 'lines', 'merge', 'comment', 'validation', 'format', 'describe'] as const;
export type MenuGroup = (typeof MENU_GROUPS)[number];

/** Entries of the cell menu that belong together. */
export interface MenuPart {
  /** Default: `object` */
  group?: MenuGroup;
  /** Heading over them, for what is named ("Table Sales") */
  label?: string;
  entries: MenuEntry[];
}

/** What the commands of the cell menu are for, beside the cell. */
export interface MenuTarget {
  range: SelectionRange;
  /** Whether whole rows or columns are selected, or all cells */
  whole: 'rows' | 'cols' | 'all' | null;
}

/** What a feature may ask of the grid. */
export interface ObjectsHost {
  /** Sheets, stored cells, objects and names, read only */
  readonly view: WorkbookView;
  /** The sheet shown. Cheaper than looking it up in `view` with `selection`, which cells being drawn should not */
  readonly sheet: SheetView;
  readonly l10n: Localization;
  readonly readOnly: boolean;
  /** Whether the grid is on a page */
  readonly connected: boolean;
  /** Whether the user can't change objects here: read-only, or the sheet is protected. `refuse()` says why */
  readonly locked: boolean;
  /** Who comments here (`currentUser`) */
  readonly user: SheetComment['author'] | null;
  /** Whether the user may write comments on the sheet shown, also in a read-only grid or on a protected sheet that allows it */
  readonly mayComment: boolean;
  /** The keys of a shortcut, or null when the page switched it off */
  shortcut(id: ShortcutId): string | null;
  /** Whether typing next to a table makes it grow (`autoExpandTables`) */
  readonly autoExpand: boolean;
  /** The sheet shown and what is selected on it. Of merged cells, their anchor is active */
  readonly selection: { sheet: string; range: SelectionRange; active: CellCoord };
  /** The merged cells of the sheet shown */
  readonly merges: MergeIndex;
  /** An id no other client makes */
  newId(): string;
  /** A cell of the sheet shown as the reader sees it, in their locale */
  text(cell: CellCoord): string;
  /** The names of a table's columns */
  columns(table: SheetTable): readonly string[];
  /** What formulas give: computed without writing it, and what the results on the sheets are */
  readonly computed: Pick<
    FormulaEngine,
    'evaluateArray' | 'arrayLayout' | 'blockedSpill' | 'getSheetData' | 'cellValue' | 'evaluateWith' | 'readWith' | 'referenceOf' | 'getNames'
  >;
  /**
   * Compute something in the time a calculation may take (`calcBudget`); null
   * when that was not enough. Work done bit by bit counts its milliseconds in
   * `spent`, and together gets no more than that.
   */
  within<T>(work: () => T, spent?: { ms: number }): T | null;
  readonly viewport: HostViewport;
  /** The workbook as charts read it: formulas are on `sheet`, texts in the reader's locale */
  chartCells(sheet: SheetView): ChartCells;
  /** The value of a formula entered in a cell of the sheet shown, as text to store */
  evaluate(formula: string, cell: CellCoord): string;
  /** What the user typed for a cell of the sheet shown as it is stored, or why it can't be */
  typed(text: string, cell: CellCoord): { value: string; problem?: string };
  /** A stored value as the user would edit it in a cell of the sheet shown */
  edited(rawValue: string, cell: CellCoord): string;
  /** Whether a row of the sheet shown is in view, frozen or not */
  isRowInView(row: number): boolean;

  /** Make a command: checked, applied (or proposed to the server), recorded for undo and sent to co-editors */
  run(command: Command, options?: RunOptions): boolean;
  /** Fires a cancelable event; false when a listener refused */
  allowed(event: string, detail: unknown): boolean;
  /** What would no longer mean the same if a table or name were renamed (a formula with a variable of that name), or undefined */
  renameConflict(from: string, to: string): string | undefined;
  /** Whether objects can't be changed now (read-only, protected sheet), which has been said */
  refuse(what?: 'cannotChangeObjects' | 'cannotChangeValidation' | 'cannotChangeComments'): boolean;
  /** Insert rows or columns into the sheet shown as the user does; `done` once they are there */
  insertCells(axis: 'row' | 'col', index: number, count: number, done: () => void): boolean;
  /** Add a sheet after the others and show it; `done` once it is there, with its id. `name` gets a number when it is taken */
  addSheet(sheet: { name: string; rows: number; cols: number }, source: 'user' | 'programmatic', done: (id: string) => void): boolean;
  /** The protection of a sheet, shown or not; null when it has none */
  protection(sheet: string): SheetProtection | null;
  /** Whether the user can't change a cell of a sheet, shown or not */
  isCellLocked(sheet: string, cell: CellCoord): boolean;
  /** The filter of a table of any sheet, also of one that has none yet; null when there is no such table */
  tableFilter(table: string): TableFilter | null;
  /** What a slicer filters, as the feature it is of sees it; null when it is gone */
  slicerSource(source: SheetSlicer['source']): SlicerSource | null;
  /** Give a table of the sheet shown a filter, or take it away, as the user does */
  filterTable(table: string, on: boolean): boolean;

  select(sheet: string, range: SelectionRange, active?: CellCoord): void;
  /** Put the focus on the active cell, scrolled into view */
  focusCells(): void;
  /** Undo or redo as the user does */
  history(step: 'undo' | 'redo'): void;
  announce(text: string): void;
  /** Say politely what a co-editor did */
  announceRemote(text: string): void;
  /**
   * Cells of the sheet shown that something open is for: they go along with
   * rows, columns and (`sorted`) content that move meanwhile. What a dialog
   * remembers of cells is kept this way, never as coordinates.
   */
  hold(range: SelectionRange, options?: PlaceOptions): Place;
  openDialog(dialog: HostDialog): Promise<boolean>;
  closeDialog(focus?: boolean): void;
  requestUpdate(): void;
}

/** A command and what to say once it is made. */
export interface Step {
  command: Command;
  announce?: RunOptions['announce'];
}

/** What a feature adds to a cell being drawn. */
export interface CellDecoration {
  classes?: string;
  /** Under the cell's own format, which wins */
  style?: Record<string, string>;
  graphic?: unknown;
  /** For screen readers, after the value */
  label?: string;
  /** The value is not one that belongs there (`aria-invalid`) */
  invalid?: boolean;
}

/** A value about to be written into a cell of the sheet shown. */
export interface InputWrite {
  key: string;
  rawValue: string;
}

/** What is wrong with one: refused (`stop`), asked about when it is typed (`warning`), or kept. */
export interface InputProblem {
  style: 'stop' | 'warning' | 'information';
  title?: string;
  message: string;
}

/** A value offered in a cell. */
export interface Choice {
  /** As the reader sees it */
  label: string;
  /** What is stored */
  rawValue: string;
  /** For a cell without a number format of its own */
  numberFormat?: NumberFormatOptions;
}

export interface Choices {
  /** The rule they come from: another one closes the picker */
  rule: object;
  /** Read when the picker opens */
  list(): readonly Choice[];
}

/** Cells pasted from a copy made in this grid. */
export interface PastedCells {
  mode: 'all' | 'validation' | 'comments';
  /** The sheet they were copied from, and its objects at the time */
  sheet: string;
  objects: SheetObjects;
  /** Whether what is on a copied cell goes with it: it was cut, and this is the first paste since. Null when nothing moves */
  moves: ((from: CellCoord) => boolean) | null;
  /** Without those the user can't change. Pasting only comments has them all: `mayComment` says whether they can be commented on */
  cells: ReadonlyArray<{ from: CellCoord; to: CellCoord }>;
}

/** A part of a paste: the command that makes it, and what of it was left out, to be said. */
export interface PastedPart {
  command?: Command;
  left?: string;
}

/** What is said with a cell. */
export interface Spoken {
  before?: string;
  after?: string;
  /** What the cell is part of is known from it: which formula it spilled from is left out */
  placed?: boolean;
}

/** A user's change of cells of the sheet shown, after its checks. */
export type UserEdit = Pick<CommandBatch, 'deltas' | 'operation'> & { sheet: string };

/**
 * What the grid asks of a feature. Several are combined by
 * `combineExtensions()`; everything is optional.
 */
export interface GridExtension {
  cell?(cell: CellCoord, data: CellData | undefined): CellDecoration | null;
  /** Said with the active cell: before its reference and value, and after them */
  announce?(cell: CellCoord, previous: CellCoord | null): Spoken | null;
  /** The headings of a cell, read by Alt+Shift+H */
  headings?(cell: CellCoord): string[] | null;
  /** What to show with a column's letter */
  columnHeading?(col: number): string | null;
  /** Before a user's change is applied: takes the part that needs a command of its own out of it */
  divert?(edit: UserEdit): Step[];
  /** After a user's change: what follows from it, each its own undo step */
  committed?(edit: UserEdit): Step[];
  /** After the user inserted or deleted rows or columns of a sheet */
  restructured?(change: StructureChange, sheet: SheetView): Step[];
  /** Why the user can't insert or delete these rows or columns, or null when they can */
  refuseStructure?(change: StructureChange): string | null;
  /** The cells, with a header row, that a sort or filter started from one cell covers */
  dataRegion?(cell: CellCoord): SelectionRange | null;
  /** A formula the user typed into a cell of the sheet shown, as it is stored */
  interpret?(formula: string, cell: CellCoord): string;
  /** How a picked range is written into a formula in `from`; null for a plain reference */
  reference?(range: SelectionRange, from: CellCoord | null): string | null;
  /** What is wrong with values the user is about to enter, by cell. `along` is made together with them */
  checkInput?(writes: readonly InputWrite[], along: readonly Command[]): ReadonlyMap<string, InputProblem> | null;
  /** The values to choose from in a cell */
  choices?(cell: CellCoord): Choices | null;
  /** What comes along with pasted cells, in the same undo step. The page was asked about it */
  pasted?(paste: PastedCells): PastedPart[];
  /** Commands for a cell and what is selected (right click, Shift+F10) */
  menu?(cell: CellCoord, target: MenuTarget): MenuPart | MenuPart[] | null;
  /** What it knows about a cell, for "Describe cell": each a phrase ("merged with B2 to C4", "2 comments") */
  describe?(cell: CellCoord): string[];
  /** Entries of the Insert menu */
  insert?(): MenuEntry[];
  /** Entries of the Data menu */
  data?(): MenuEntry[];
  /** Said after a sheet's name when the user shows it */
  sheetShown?(): string | null;
  /** The objects of a sheet changed, by anyone */
  objectsChanged?(sheet: string, before: SheetObjects, after: SheetObjects, source: ObjectsChangeDetail['source']): void;
  /** What undone or redone operations were about ("table Sales"), or null when it is not this feature's */
  names?(ops: readonly Operation[]): string | null;
  /** Whether something of it has the focus, which then stays there when a command is undone or redone */
  holdsFocus?(): boolean;
  /** The focus came to the cells or left them, or the view got another size */
  viewChanged?(): void;
  /** Answers for what is its own, so that a slicer can filter it */
  slicerSource?(source: SheetSlicer['source']): SlicerSource | null;
  /** Drawn over the cells */
  layer?(): TemplateResult | null;
  key?(e: KeyboardEvent): boolean;
}

type Hook<K extends keyof GridExtension> = NonNullable<GridExtension[K]>;

/** Several extensions as one, by fixed rules: each asked in order; merged, collected, or the first answer. */
export function combineExtensions(all: readonly GridExtension[]): Required<Omit<GridExtension, 'key' | 'layer' | 'menu'>> & {
  menu(cell: CellCoord, target: MenuTarget): MenuPart[];
  layers(): TemplateResult[];
  key(e: KeyboardEvent): boolean;
} {
  // Asked for every cell of every drawing: only those that have an answer
  const drawing = all.filter((e) => e.cell);
  const offering = all.filter((e) => e.choices);
  const first = <K extends keyof GridExtension>(name: K, ...args: Parameters<Hook<K>>): ReturnType<Hook<K>> | null => {
    for (const extension of all) {
      const result = (extension[name] as ((...a: unknown[]) => ReturnType<Hook<K>>) | undefined)?.apply(extension, args);
      if (result !== null && result !== undefined) return result;
    }
    return null;
  };
  const collect = <T>(results: Array<T[] | null | undefined>): T[] => results.flatMap((r) => r ?? []);
  const join = (texts: Array<string | undefined>, separator: string) => texts.filter(Boolean).join(separator) || undefined;
  return {
    cell(cell, data) {
      let only: CellDecoration | null = null;
      let more: CellDecoration[] | null = null;
      for (const extension of drawing) {
        const decoration = extension.cell!(cell, data);
        if (!decoration) continue;
        if (only) (more ??= [only]).push(decoration);
        else only = decoration;
      }
      if (!more) return only;
      const found = more;
      return {
        classes: join(found.map((d) => d.classes), ' '),
        style: Object.assign({}, ...found.map((d) => d.style)),
        graphic: found.map((d) => d.graphic),
        label: join(found.map((d) => d.label), ', '),
        invalid: found.some((d) => d.invalid),
      };
    },
    announce(cell, previous) {
      const found = all.flatMap((e) => e.announce?.(cell, previous) ?? []);
      return { before: join(found.map((a) => a.before), '. '), after: join(found.map((a) => a.after), ', '), placed: found.some((a) => a.placed) };
    },
    headings: (cell) => first('headings', cell),
    columnHeading: (col) => first('columnHeading', col),
    divert: (edit) => collect(all.map((e) => e.divert?.(edit))),
    committed: (edit) => collect(all.map((e) => e.committed?.(edit))),
    restructured: (change, sheet) => collect(all.map((e) => e.restructured?.(change, sheet))),
    refuseStructure: (change) => first('refuseStructure', change),
    dataRegion: (cell) => first('dataRegion', cell),
    interpret: (formula, cell) => all.reduce((text, e) => e.interpret?.(text, cell) ?? text, formula),
    reference: (range, from) => first('reference', range, from),
    checkInput: (writes, along) => first('checkInput', writes, along),
    choices(cell) {
      for (const extension of offering) {
        const choices = extension.choices!(cell);
        if (choices) return choices;
      }
      return null;
    },
    pasted: (paste) => collect(all.map((e) => e.pasted?.(paste))),
    menu: (cell, target) => all.flatMap((e) => e.menu?.(cell, target) ?? []),
    describe: (cell) => collect(all.map((e) => e.describe?.(cell))),
    insert: () => collect(all.map((e) => e.insert?.())),
    data: () => collect(all.map((e) => e.data?.())),
    sheetShown: () => all.map((e) => e.sheetShown?.()).filter(Boolean).join('. ') || null,
    names: (ops) => all.map((e) => e.names?.(ops)).filter(Boolean).join(', ') || null,
    objectsChanged: (...change) => all.forEach((e) => e.objectsChanged?.(...change)),
    holdsFocus: () => all.some((e) => e.holdsFocus?.() === true),
    viewChanged: () => all.forEach((e) => e.viewChanged?.()),
    slicerSource: (source) => first('slicerSource', source),
    layers: () => all.flatMap((e) => e.layer?.() ?? []),
    key: (e) => all.some((extension) => extension.key?.(e) === true),
  };
}

/** The first text of a dialog with more characters than can be stored, by the id of its field, as a problem to show there. */
export function tooLongText(l10n: Localization, ...texts: ReadonlyArray<readonly [field: string, text: string | undefined, max: number]>): FormProblem | null {
  const found = texts.find(([, text, max]) => text !== undefined && text.length > max);
  return found ? { field: found[0], text: l10n.t(l10n.strings.grid.fieldTooLong, { max: found[2], count: found[1]!.length }) } : null;
}

/** An object given through the API as it would be stored. Throws a `RangeError` that says what is wrong with it. */
export function checkedObject<T extends { id: string }>(
  kind: ObjectKind<T>,
  input: unknown,
  sheet: Pick<SheetView, 'rows' | 'cols'>,
  method: string
): T {
  const problems: string[] = [];
  const problem = (path: string, message: string) => void problems.push(`${path} ${message}`);
  const check = workbookValidators(DEFAULT_WORKBOOK_LIMITS, problem);
  const object = kind.normalize(input, { path: method, rows: sheet.rows, cols: sheet.cols, formulaLength: MAX_FORMULA_LENGTH, problem, check });
  if (!object || problems.length > 0) throw new RangeError(problems[0] ?? `${method}: not valid`);
  return object;
}
