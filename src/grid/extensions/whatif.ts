/** What-if analysis in the grid: goal seek, data tables and scenarios, and their dialogs. */
import { html } from 'lit';
import {
  type BeforeScenarioChangeDetail,
  type CellCoord,
  type CellValue,
  type NumberFormatOptions,
  type ScenarioCell,
  type SelectionRange,
  type SheetScenario,
  cellKey,
  coordToRef,
  formatNumber,
  parseKey,
} from '../../types.js';
import type { Operation } from '../../collab/operation-types.js';
import type { FormProblem } from '../../components/modal.js';
import type { DataTableDraft } from '../../components/y11n-data-table-dialog.js';
import type { GoalDraft, GoalSearch } from '../../components/y11n-goal-seek-dialog.js';
import type { ScenarioDraft, ScenarioField, ScenarioItem, ScenarioView } from '../../components/y11n-scenario-dialog.js';
import { localArrayItemText, localArrayText } from '../../engine/display.js';
import { cellGoal } from '../../engine/goal-cells.js';
import { sheetPrefix } from '../../engine/parser.js';
import { foldCase } from '../../engine/values.js';
import type { MessageParams } from '../../i18n/messages.js';
import type { WhatIfStrings } from '../../i18n/ns/whatif.js';
import { findObject } from '../../objects/collection.js';
import type { Command, SheetView } from '../../objects/command.js';
import { filledBlock } from '../../objects/region.js';
import { parseInput, parseLocalInput } from '../../utils/input-parse.js';
import { jsonClone } from '../../utils/json.js';
import { addScenario, changeScenario, removeScenario, showScenario } from '../../whatif/commands.js';
import { type DataTableInputs, type DataTableProblem, dataTable, isDataTable, readDataTable } from '../../whatif/data-table.js';
import { GOAL_SEEK_STEPS, type GoalSeekResult, goalSeek, goalSeekAsync } from '../../whatif/goal-seek.js';
import {
  MAX_SCENARIO_CELLS,
  MAX_SCENARIO_COMMENT,
  MAX_SCENARIO_NAME,
  SCENARIOS,
  cellList,
  scenarioCellsIn,
  scenarioNameProblem,
  scenarioSummary,
} from '../../whatif/scenarios.js';
import { summaryCells, writeSummary } from '../../whatif/summary-sheet.js';
import { type GridExtension, type MenuEntry, type ObjectsHost, type Place, type Spoken, checkedObject, tooLongText } from '../objects-host.js';

/** A cell, on the sheet shown unless `sheet` names another. */
export type SheetCell = CellCoord & { sheet?: string };

/** What `goalSeek()` searches. */
export interface GoalSeekOptions {
  /** The cell with the formula */
  cell: SheetCell;
  /** The value it should have */
  value: number;
  /** The cell to change: a number, or empty */
  changing: SheetCell;
  /** Write the solution into the changing cell, as one undo step, when there is one */
  apply?: boolean;
  /** Default 100 */
  maxSteps?: number;
  /** How near is near enough, relative to the numbers. Default 1e-9 */
  tolerance?: number;
}

/** A scenario as `addScenario()` takes it. */
export interface ScenarioInput {
  name: string;
  comment?: string;
  /** What to write into which cells: literals or formulas, at most 32 */
  cells: ScenarioCell[];
  /** Name of the sheet. Default: the one shown */
  sheet?: string;
}

/** What can be changed of a scenario. An empty comment removes it. */
export type ScenarioChanges = Partial<Pick<ScenarioInput, 'name' | 'comment' | 'cells'>>;

/** A result cell of a data table: where it is, and the inputs as references. */
interface DataTablePlace {
  anchor: CellCoord;
  size: { rows: number; cols: number };
  inputs: { row: string | null; col: string | null };
}

/** How often the number of steps is shown while searching, in ms. */
const PROGRESS_EVERY = 200;
/** Result cells a summary compares, as in Excel */
const MAX_RESULTS = 32;
/** Room left on the sheet of a summary */
const HEADROOM = { rows: 50, cols: 5 };

const same = (a: CellCoord, b: CellCoord): boolean => a.row === b.row && a.col === b.col;
const one = (cell: CellCoord): SelectionRange => ({ start: cell, end: cell });
const pause = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 0));

function writeCell(sheet: string, cells: Array<{ key: string; value: string }>): Command {
  return { sheet, plan: (view) => (view.sheet(sheet) ? [{ type: 'setCells', sheet, cells }] : null) };
}

export class WhatIfExtension implements GridExtension {
  constructor(private readonly _host: ObjectsHost) {}

  // ─── Reading ──────────────────────────────────────────

  private _t(key: keyof WhatIfStrings, params?: MessageParams): string {
    const { l10n } = this._host;
    return l10n.t(l10n.strings.whatif[key], params);
  }

  private get _sheet(): SheetView {
    return this._host.sheet;
  }

  private _sheetNamed(name: string): SheetView | undefined {
    const key = foldCase(name);
    return this._host.view.sheets().find((s) => foldCase(s.name) === key);
  }

  /** The cells a reference or name stands for, when they are on a sheet as it is. */
  private _cells(text: string): { sheet: SheetView; range: SelectionRange } | null {
    const wanted = text.trim();
    const found = wanted === '' ? null : this._host.computed.referenceOf(wanted, this._sheet.name);
    const sheet = found && this._sheetNamed(found.sheet);
    if (!found || !sheet || found.end.row >= sheet.rows || found.end.col >= sheet.cols) return null;
    return { sheet, range: { start: found.start, end: found.end } };
  }

  private _oneCell(text: string): { sheet: SheetView; cell: CellCoord } | null {
    const found = this._cells(text);
    return found && same(found.range.start, found.range.end) ? { sheet: found.sheet, cell: found.range.start } : null;
  }

  /** `C9`, or `Sheet2!C9` for a cell of a sheet that isn't shown. */
  private _ref(sheet: SheetView, cell: CellCoord): string {
    return `${sheet.id === this._sheet.id ? '' : sheetPrefix(sheet.name)}${coordToRef(cell)}`;
  }

  /** The defined names of a sheet's single cells, by key. */
  private _names(sheet: SheetView): Map<string, string> {
    const { computed } = this._host;
    const names = new Map<string, string>();
    for (const { name } of computed.getNames()) {
      const at = computed.referenceOf(name, sheet.name);
      if (at && foldCase(at.sheet) === foldCase(sheet.name) && same(at.start, at.end)) names.set(cellKey(at.start.row, at.start.col), name);
    }
    return names;
  }

  private _format(sheet: SheetView, cell: CellCoord): NumberFormatOptions | null {
    return this._host.chartCells(sheet).format(sheet.name, cell.row, cell.col);
  }

  /** A computed value as a cell would show it to the reader. */
  private _value(value: CellValue, format: NumberFormatOptions | null): string {
    const { l10n } = this._host;
    const locale = l10n.explicit ? l10n.locale : null;
    if (typeof value === 'number' && format) return formatNumber(value, format, locale ?? undefined);
    if (value === null || value === '') return this._t('blank');
    // Without the last digits of a search that got near enough
    if (typeof value === 'number') return localArrayItemText(Number(value.toPrecision(10)), locale);
    if (typeof value === 'object') return 'error' in value ? value.error : localArrayText(value, locale);
    return localArrayItemText(value, locale);
  }

  // ─── Menu ─────────────────────────────────────────────

  data(): MenuEntry[] {
    const section = 'whatIf';
    return [
      { id: 'goal-seek', section, label: this._t('goalSeek'), run: () => void this.openGoalSeek() },
      { id: 'data-table', section, label: this._t('dataTable'), disabled: this._host.readOnly, run: () => void this.openDataTable() },
      { id: 'scenarios', section, label: this._t('scenarios'), run: () => void this.openScenarios() },
    ];
  }

  names(ops: readonly Operation[]): string | null {
    const op = ops.find((o) => (o.type === 'setObject' || o.type === 'removeObject') && o.list === 'scenarios');
    if (!op) return null;
    return op.type === 'setObject' ? this._t('scenarioNamed', { name: (op.object as SheetScenario).name }) : this._t('scenarioUnnamed');
  }

  // ─── Goal seek ────────────────────────────────────────

  goalSeek({ cell, value, changing, apply, maxSteps, tolerance }: GoalSeekOptions): GoalSeekResult {
    if (typeof value !== 'number' || !Number.isFinite(value)) throw new RangeError('goalSeek: value must be a number');
    const place = (at: SheetCell, what: string) => {
      const sheet = at.sheet === undefined ? this._sheet : this._sheetNamed(at.sheet);
      if (!sheet) throw new RangeError(`goalSeek: there is no sheet "${at.sheet}"`);
      if (!(at.row >= 0 && at.row < sheet.rows && at.col >= 0 && at.col < sheet.cols)) throw new RangeError(`goalSeek: ${what} is outside the sheet`);
      return { id: sheet.id, key: cellKey(at.row, at.col), sheet: sheet.name };
    };
    const target = place(changing, 'changing');
    const problem = cellGoal(this._host.computed, { cell: place(cell, 'cell'), goal: value, changing: target, maxSteps, tolerance });
    if (problem === 'no-formula') throw new RangeError('goalSeek: cell has no formula');
    if (problem === 'changing-formula') throw new RangeError('goalSeek: changing is computed by a formula');
    if (problem === 'changing-text') throw new RangeError('goalSeek: changing does not hold a number');
    const result = goalSeek(problem);
    if (apply && result.found) this._host.run(writeCell(target.id, [{ key: target.key, value: String(result.x) }]), { source: 'programmatic' });
    return result;
  }

  /** What to search for a draft, or what is wrong with it. */
  private _goal(draft: GoalDraft) {
    const problem = (field: keyof GoalDraft, key: keyof WhatIfStrings, ref?: string) => ({ problem: { field: `goal-${field}`, text: this._t(key, { ref: ref ?? '' }) } });
    const cell = this._oneCell(draft.cell);
    if (!cell) return problem('cell', 'badCell');
    const { l10n } = this._host;
    const typed = draft.value.trim();
    const goal = Number((l10n.explicit ? parseLocalInput(typed, l10n.locale) : parseInput(typed))?.value ?? (typed || NaN));
    if (!Number.isFinite(goal)) return problem('value', 'badGoal');
    const changing = this._oneCell(draft.changing);
    if (!changing) return problem('changing', 'badCell');
    const [ref, changingRef] = [this._ref(cell.sheet, cell.cell), this._ref(changing.sheet, changing.cell)];
    if (changing.sheet.id !== this._sheet.id) return problem('changing', 'otherSheet', changingRef);
    const engineCell = (at: typeof cell) => ({ key: cellKey(at.cell.row, at.cell.col), sheet: at.sheet.name });
    const search = this._host.within(() => cellGoal(this._host.computed, { cell: engineCell(cell), goal, changing: engineCell(changing) }));
    if (!search) return { problem: { text: this._t('tooSlow') } };
    if (search === 'no-formula') return problem('cell', 'noFormula', ref);
    if (search === 'changing-formula') return problem('changing', 'changingFormula', changingRef);
    if (search === 'changing-text') return problem('changing', 'changingText', changingRef);
    return { search, cell, changing, ref, changingRef };
  }

  /** What a search came to, in words. */
  private _outcome({ found, x, value }: GoalSeekResult, goal: Extract<ReturnType<WhatIfExtension['_goal']>, { ref: string }>, noEffect: boolean): string {
    const { cell, changing, ref, changingRef } = goal;
    if (value === null) return this._t('goalNoNumber', { cell: ref, changing: changingRef });
    const texts = {
      cell: ref,
      changing: changingRef,
      x: this._value(x, this._format(changing.sheet, changing.cell)),
      value: this._value(value, this._format(cell.sheet, cell.cell)),
    };
    return this._t(found ? 'goalFound' : noEffect ? 'goalNoEffect' : 'goalClosest', texts);
  }

  /** Open the goal seek dialog, for the active cell when it has a formula. */
  openGoalSeek(): Promise<boolean> {
    const sheet = this._sheet;
    const { active } = this._host.selection;
    const formula = sheet.cell(cellKey(active.row, active.col))?.rawValue.startsWith('=');
    const start: GoalDraft = { cell: formula ? coordToRef(active) : '', value: '', changing: '' };
    let status = '';
    let problem: FormProblem | null = null;
    let search: GoalSearch | null = null;
    let kept: { at: Place; x: number } | null = null;
    /** What was found, in words, for its cells where they are now */
    let outcome: (() => string) | null = null;
    /** The search that is running or was the last: an older one has no say any more */
    let current = 0;
    const show = (next: { status?: string; problem?: FormProblem | null; search?: GoalSearch | null }) => {
      ({ status = '', problem = null, search = null } = next);
      outcome = null;
      this._host.requestUpdate();
    };

    const find = async (draft: GoalDraft): Promise<void> => {
      const id = ++current;
      const goal = this._goal(draft);
      kept = null;
      if ('problem' in goal) return show({ problem: goal.problem });
      const { revision } = this._host.viewport;
      let stopped: 'slow' | 'changed' | null = null;
      let shown = Date.now();
      const values = new Set<number | null>();
      show({ search: { state: 'searching', step: 0, max: GOAL_SEEK_STEPS } });
      const { f } = goal.search;
      const result = await goalSeekAsync(
        {
          ...goal.search,
          f: (x) => {
            const given = this._host.within(() => [f(x)]);
            if (!given) stopped = 'slow';
            return given?.[0] ?? null;
          },
        },
        {
          pause,
          onStep: ({ steps, value }) => {
            values.add(value);
            if (id !== current || Date.now() - shown < PROGRESS_EVERY) return;
            shown = Date.now();
            show({ status: this._t('goalSearching'), search: { state: 'searching', step: steps, max: GOAL_SEEK_STEPS } });
          },
          cancelled: () => {
            if (this._host.viewport.revision !== revision) stopped ??= 'changed';
            return stopped !== null || id !== current;
          },
        }
      );
      if (id !== current) return;
      if (!result) return show({ problem: { text: this._t(stopped === 'slow' ? 'tooSlow' : 'changedMeanwhile') } });
      // Nothing to keep when the changing cell makes no difference
      const useful = result.found || (result.value !== null && values.size > 1);
      const changing = this._host.hold(one(goal.changing.cell));
      const formula = goal.cell.sheet.id === sheet.id ? this._host.hold(one(goal.cell.cell)) : goal.cell;
      if (useful) kept = { at: changing, x: result.x };
      const said = () => {
        const now = { cell: { ...goal.cell, cell: formula.cell }, changing: { ...goal.changing, cell: changing.cell } };
        const refs = { ref: this._ref(now.cell.sheet, now.cell.cell), changingRef: this._ref(sheet, changing.cell) };
        return this._outcome(result, { ...goal, ...now, ...refs }, values.size === 1);
      };
      show({ status: said(), search: useful ? { state: result.found ? 'found' : 'closest' } : null });
      outcome = said;
    };

    const keep = (): void => {
      if (!kept || this._host.readOnly) return;
      const { x, at: { cell } } = kept;
      const text = this._t('goalKept', { ref: coordToRef(cell), x: this._value(x, this._format(sheet, cell)) });
      const key = cellKey(cell.row, cell.col);
      const there = sheet.cell(key)?.rawValue === String(x);
      if (!there && !this._host.run(writeCell(sheet.id, [{ key, value: String(x) }]))) {
        return show({ problem: { text: this._t('refused', { ref: coordToRef(cell) }) }, search });
      }
      this._host.select(sheet.id, one(cell));
      this._host.closeDialog();
      this._host.announce(text);
    };

    return this._host.openDialog({
      selector: 'y11n-goal-seek-dialog',
      load: () => import('../../components/y11n-goal-seek-dialog.js'),
      closed: () => void current++,
      followed: () => {
        if (outcome) status = outcome();
      },
      render: () => html`<y11n-goal-seek-dialog
        .l10n=${this._host.l10n}
        .start=${start}
        .lookOnly=${this._host.readOnly}
        .search=${search}
        .status=${status}
        .problem=${problem}
        @goal-find=${(e: CustomEvent<GoalDraft>) => void find(e.detail)}
        @goal-stop=${() => {
          current++;
          show({ status: this._t('goalStopped') });
        }}
        @goal-edit=${() => {
          current++;
          kept = null;
          show({});
        }}
        @goal-keep=${keep}
        @dialog-close=${() => this._host.closeDialog()}
      ></y11n-goal-seek-dialog>`,
    });
  }

  // ─── Data tables ──────────────────────────────────────

  /** The data table whose results a cell of the sheet shown is in. */
  private _table(cell: CellCoord | null): DataTablePlace | null {
    if (!cell) return null;
    const { computed } = this._host;
    const { name } = this._sheet;
    const cells = computed.getSheetData(name);
    const key = cellKey(cell.row, cell.col);
    const at = cells.get(key)?.spilledFrom ?? key;
    const stored = cells.get(at);
    if (!stored || !isDataTable(stored.rawValue)) return null;
    const inputs = readDataTable(stored.rawValue);
    return inputs && { anchor: parseKey(at), size: stored.spill ?? computed.blockedSpill(at, name) ?? { rows: 1, cols: 1 }, inputs };
  }

  /** What is put into the inputs for a result, and which formula it is of when there are several. */
  private _inputsAt({ anchor, size, inputs }: DataTablePlace, cell: CellCoord): { row?: string; col?: string; formula?: string } {
    const say = (ref: string | null, at: CellCoord) => (ref === null ? undefined : this._t('tableInput', { ref, value: this._host.text(at) || this._t('blank') }));
    const [above, left] = [{ row: anchor.row - 1, col: cell.col }, { row: cell.row, col: anchor.col - 1 }];
    const several = inputs.row === null ? size.cols > 1 : inputs.col === null && size.rows > 1;
    const formula = several ? this._t('tableResultOf', { ref: coordToRef(inputs.row === null ? above : left) }) : undefined;
    return { row: say(inputs.row, above), col: say(inputs.col, left), formula };
  }

  announce(cell: CellCoord, previous: CellCoord | null): Spoken | null {
    const place = this._table(cell);
    const before = this._table(previous);
    if (!place) return before && { before: this._t('tableLeft') };
    const now = this._inputsAt(place, cell);
    const entered = !before || !same(before.anchor, place.anchor);
    const was = entered ? {} : this._inputsAt(place, previous!);
    // Within it only what is another than before
    const parts = [entered ? this._t('tableEntered') : undefined, ...(['row', 'col', 'formula'] as const).map((part) => (now[part] === was[part] ? undefined : now[part]))];
    return { before: parts.filter(Boolean).join(', ') || undefined, placed: true };
  }

  headings(cell: CellCoord): string[] | null {
    const place = this._table(cell);
    if (!place) return null;
    const { row, col, formula } = this._inputsAt(place, cell);
    return [row, col, formula].filter((text) => text !== undefined);
  }

  menu(cell: CellCoord): { label: string; entries: MenuEntry[] } | null {
    const place = this._table(cell);
    if (!place) return null;
    const disabled = this._host.readOnly;
    return {
      label: this._t('tableMenuLabel'),
      entries: [
        { id: 'data-table-change', label: this._t('tableChange'), run: () => void this.openDataTable(cell) },
        { id: 'data-table-remove', label: this._t('tableRemove'), disabled, run: () => void this._removeTable(place) },
      ],
    };
  }

  private _removeTable({ anchor }: DataTablePlace): boolean {
    return this._host.run(writeCell(this._sheet.id, [{ key: cellKey(anchor.row, anchor.col), value: '' }]), { announce: this._t('tableRemoved') });
  }

  /** The results of a data table for `range`, without the values and formulas around them. */
  private _results(range: SelectionRange): SelectionRange {
    return { start: { row: range.start.row + 1, col: range.start.col + 1 }, end: range.end };
  }

  insertDataTable(sheet: SheetView, range: SelectionRange, inputs: DataTableInputs): CellCoord {
    const inside = ({ row, col }: CellCoord) => Number.isInteger(row) && Number.isInteger(col) && row >= 0 && col >= 0 && row < sheet.rows && col < sheet.cols;
    for (const cell of [range.start, range.end, inputs.row, inputs.col]) {
      if (cell && !inside(cell)) throw new RangeError('insertDataTable: a cell is outside the sheet');
    }
    const table = dataTable(this._host.view, sheet, range, inputs);
    if ('problem' in table) throw new RangeError(`insertDataTable: ${table.problem}`);
    this._host.run(writeCell(sheet.id, [{ key: cellKey(table.cell.row, table.cell.col), value: table.formula }]), { source: 'programmatic' });
    return { ...table.cell };
  }

  private _tableProblem(wrong: DataTableProblem, inputs: DataTableInputs): FormProblem {
    const problem = (field: keyof DataTableDraft, key: keyof WhatIfStrings, at?: SelectionRange): FormProblem => ({
      field: `data-table-${field}`,
      text: this._t(key, { ref: at ? (same(at.start, at.end) ? coordToRef(at.start) : `${coordToRef(at.start)}:${coordToRef(at.end)}`) : '' }),
    });
    switch (wrong.problem) {
      case 'too-small':
        return problem('range', 'tableTooSmall');
      case 'no-input':
        return problem('row', 'tableNoInput');
      case 'input-sheet':
        return problem(wrong.input, 'tableInputSheet', one(inputs[wrong.input]!));
      case 'input-inside':
        return problem(wrong.input, 'tableInputInside', one(inputs[wrong.input]!));
      case 'no-formula':
        return problem('range', inputs.row && inputs.col ? 'tableNoCorner' : inputs.row ? 'tableNoFormulasLeft' : 'tableNoFormulasAbove', wrong.range);
      case 'no-values':
        return problem(wrong.input, wrong.input === 'row' ? 'tableNoRowValues' : 'tableNoColValues', wrong.range);
      case 'occupied':
        // The range is of cells the sheet has, so there is always one in the way
        return problem('range', 'tableOccupied', 'cell' in wrong.room ? one(wrong.room.cell) : undefined);
    }
  }

  /** Write the data table of a draft; what is wrong with it, or null. */
  private _saveTable(draft: DataTableDraft, existing: DataTablePlace | null): FormProblem | null {
    const sheet = this._sheet;
    const area = this._cells(draft.range);
    if (!area || area.sheet.id !== sheet.id) return { field: 'data-table-range', text: this._t('badRange') };
    const inputs: DataTableInputs = {};
    for (const input of ['row', 'col'] as const) {
      if (draft[input].trim() === '') continue;
      const found = this._oneCell(draft[input]);
      if (!found) return { field: `data-table-${input}`, text: this._t('badCell') };
      inputs[input] = { ...found.cell, sheet: found.sheet.id };
    }
    const own = existing && ((cell: CellCoord) => {
      const at = this._table(cell)?.anchor;
      return at !== undefined && same(at, existing.anchor);
    });
    const table = dataTable(this._host.view, sheet, area.range, inputs, own ?? undefined);
    if ('problem' in table) return this._tableProblem(table, inputs);
    const cells = [{ key: cellKey(table.cell.row, table.cell.col), value: table.formula }];
    if (existing && !same(existing.anchor, table.cell)) cells.unshift({ key: cellKey(existing.anchor.row, existing.anchor.col), value: '' });
    const results = this._results(area.range);
    const announce = this._t(existing ? 'tableChanged' : 'tableCreated', { ref: `${coordToRef(results.start)}:${coordToRef(results.end)}` });
    if (sheet.cell(cells[0].key)?.rawValue !== table.formula && !this._host.run(writeCell(sheet.id, cells))) {
      return { text: this._t('refused', { ref: coordToRef(table.cell) }) };
    }
    this._host.select(sheet.id, results, table.cell);
    this._host.closeDialog();
    this._host.announce(announce);
    return null;
  }

  /** Open the data table dialog: for the one a cell is in (default: the active cell), or to create one from the selection. */
  openDataTable(cell: CellCoord = this._host.selection.active): Promise<boolean> {
    const existing = this._table(cell);
    if (this._host.readOnly && !existing) {
      this._host.refuse();
      return Promise.resolve(false);
    }
    const { range } = this._host.selection;
    const area = existing
      ? {
          start: { row: existing.anchor.row - 1, col: existing.anchor.col - 1 },
          end: { row: existing.anchor.row + existing.size.rows - 1, col: existing.anchor.col + existing.size.cols - 1 },
        }
      : same(range.start, range.end)
        ? filledBlock(this._sheet, range.start)
        : range;
    const start: DataTableDraft = {
      range: `${coordToRef(area.start)}:${coordToRef(area.end)}`,
      row: existing?.inputs.row ?? '',
      col: existing?.inputs.col ?? '',
    };
    let problem: FormProblem | null = null;
    const place = existing && this._host.hold(one(existing.anchor));
    return this._host.openDialog({
      about: place ?? undefined,
      selector: 'y11n-data-table-dialog',
      load: () => import('../../components/y11n-data-table-dialog.js'),
      render: () => html`<y11n-data-table-dialog
        .l10n=${this._host.l10n}
        .start=${start}
        .existing=${existing !== null}
        .readOnly=${this._host.readOnly}
        .problem=${problem}
        @data-table-save=${(e: CustomEvent<DataTableDraft>) => {
          problem = this._saveTable(e.detail, place && this._table(place.cell));
          this._host.requestUpdate();
        }}
        @data-table-remove=${() => {
          const table = this._table(place!.cell);
          if (!table || this._removeTable(table)) return this._host.closeDialog();
          problem = { text: this._t('refused', { ref: coordToRef(table.anchor) }) };
          this._host.requestUpdate();
        }}
        @dialog-close=${() => this._host.closeDialog()}
      ></y11n-data-table-dialog>`,
    });
  }

  // ─── Scenarios ────────────────────────────────────────

  private _scenario(id: string): { sheet: SheetView; scenario: SheetScenario } | null {
    for (const sheet of this._host.view.sheets()) {
      const scenario = findObject(sheet.objects().scenarios, id);
      if (scenario) return { sheet, scenario };
    }
    return null;
  }

  /** A sheet's scenarios as the user sees them: by name (they are stored by id). */
  private _sorted(sheet: SheetView): SheetScenario[] {
    return [...sheet.objects().scenarios].sort((a, b) => a.name.localeCompare(b.name, this._host.l10n.tag));
  }

  scenarios(sheet: SheetView): SheetScenario[] {
    return sheet.objects().scenarios.map(jsonClone);
  }

  addScenario(sheet: SheetView, { name, comment, cells }: ScenarioInput): string {
    const scenario = checkedObject(SCENARIOS, { id: this._host.newId(), name, comment, cells }, sheet, 'addScenario');
    if (!this._host.run(addScenario(this._host.view, sheet.id, scenario), { source: 'programmatic' })) {
      throw new RangeError(`addScenario: the sheet "${sheet.name}" has as many scenarios as it can have`);
    }
    return scenario.id;
  }

  updateScenario(id: string, { name, comment, cells }: ScenarioChanges): boolean {
    const found = this._scenario(id);
    if (!found) return false;
    const { sheet, scenario } = found;
    const next = checkedObject(
      SCENARIOS,
      { id, name: name ?? scenario.name, comment: comment ?? scenario.comment, cells: cells ?? scenario.cells },
      sheet,
      'updateScenario'
    );
    this._host.run(changeScenario(sheet.id, id, () => next), { source: 'programmatic' });
    return true;
  }

  removeScenario(id: string): boolean {
    const found = this._scenario(id);
    return found !== null && this._host.run(removeScenario(found.sheet.id, id), { source: 'programmatic' });
  }

  showScenario(id: string): boolean {
    const found = this._scenario(id);
    if (!found) return false;
    this._host.run(showScenario(found.sheet.id, id), { source: 'programmatic' });
    return true;
  }

  private _allowed(detail: BeforeScenarioChangeDetail): boolean {
    return this._host.allowed('before-scenario-change', detail);
  }

  /** A changing cell and what it gets, in words. */
  private _effect({ cells }: SheetScenario, names: ReadonlyMap<string, string>): string {
    const list = cells.map(({ cell, value }) =>
      this._t('scenarioCell', { ref: names.get(cellKey(cell.row, cell.col)) ?? coordToRef(cell), value: this._host.edited(value, cell) || this._t('blank') })
    );
    return this._t('scenarioCells', { cells: list.join(', ') });
  }

  /** The cells of the sheet shown that a list like `B2:B4, D1` names; what is wrong with it otherwise. */
  private _cellsIn(text: string, max: number, tooMany: keyof WhatIfStrings): ScenarioCell[] | string {
    const sheet = this._sheet;
    const ranges = text.split(/[,;]/).map((part) => part.trim()).filter(Boolean).map((part) => this._cells(part));
    if (ranges.length === 0 || ranges.some((found) => !found || found.sheet.id !== sheet.id)) return this._t('scenarioBadCells');
    const cells = scenarioCellsIn(sheet, ranges.map((found) => found!.range));
    return !cells || cells.length > max ? this._t(tooMany, { max }) : cells;
  }

  /** The changing cells a text names, with what they hold: in the scenario edited, or now. */
  private _fields(text: string, id: string | null): ScenarioField[] | string {
    const cells = this._cellsIn(text, MAX_SCENARIO_CELLS, 'scenarioTooManyCells');
    if (typeof cells === 'string') return cells;
    const names = this._names(this._sheet);
    const known = (id !== null && this._scenario(id)?.scenario.cells) || [];
    return cells.map(({ cell, value }) => {
      const ref = coordToRef(cell);
      const name = names.get(cellKey(cell.row, cell.col));
      const stored = known.find((k) => same(k.cell, cell))?.value ?? value;
      return { ref, label: name ? this._t('namedCell', { name, ref }) : ref, value: this._host.edited(stored, cell) };
    });
  }

  /** Save what the editor has: its problem, or the id of the scenario. */
  private _saveScenario(draft: ScenarioDraft): FormProblem | string {
    const sheet = this._sheet;
    const { id, comment } = draft;
    const name = draft.name.trim();
    const all = sheet.objects().scenarios;
    const before = id === null ? undefined : findObject(all, id);
    if (id !== null && !before) return { text: this._t('scenarioGone') };
    const wrong = scenarioNameProblem(name, all.filter((s) => s.id !== id));
    if (wrong) {
      const key = ({ empty: 'scenarioNameEmpty', 'too-long': 'scenarioNameTooLong', taken: 'scenarioNameTaken' } as const)[wrong];
      return { field: 'scenario-name', text: this._t(key, { name, max: MAX_SCENARIO_NAME }) };
    }
    const tooLong = tooLongText(this._host.l10n, ['scenario-comment', comment, MAX_SCENARIO_COMMENT]);
    if (tooLong) return tooLong;
    const cells = this._cellsIn(draft.cells, MAX_SCENARIO_CELLS, 'scenarioTooManyCells');
    if (typeof cells === 'string') return { field: 'scenario-cells', text: cells };
    for (const entry of cells) {
      const ref = coordToRef(entry.cell);
      const text = draft.values[ref];
      const stored = before?.cells.find((c) => same(c.cell, entry.cell))?.value ?? entry.value;
      if (text === undefined || text === this._host.edited(stored, entry.cell)) {
        // Not touched: exactly what it was
        entry.value = stored;
        continue;
      }
      const typed = this._host.typed(text, entry.cell);
      if (typed.problem) return { field: `scenario-value-${ref}`, text: typed.problem };
      entry.value = typed.value;
    }
    if (!before && all.length >= SCENARIOS.limit) return { text: this._t('scenarioTooMany') };
    const unchanged = { text: this._t('notChanged') };
    if (this._host.refuse() || !this._allowed({ action: before ? 'change' : 'create', sheet: sheet.name, id: before?.id, name })) return unchanged;
    const next: SheetScenario = { id: before?.id ?? this._host.newId(), name, ...(comment.trim() ? { comment } : {}), cells };
    if (!before) return this._host.run(addScenario(this._host.view, sheet.id, next)) ? next.id : unchanged;
    // False when it is as it was, which is fine
    this._host.run(changeScenario(sheet.id, next.id, () => next));
    return next.id;
  }

  /** Put a scenario's values into the cells; what came of it, in words. */
  private _showFromDialog(id: string): string {
    const found = this._scenario(id);
    if (!found) return this._t('scenarioGone');
    const { sheet, scenario } = found;
    const { name } = scenario;
    const command = showScenario(sheet.id, id);
    const count = scenario.cells.filter(({ cell, value }) => (sheet.cell(cellKey(cell.row, cell.col))?.rawValue ?? '') !== value).length;
    if (count === 0) return this._t('scenarioShownAlready', { name });
    return this._host.run(command) ? this._t('scenarioShown', { name, count }) : this._t('scenarioLocked', { name });
  }

  /** Write the summary on a new sheet; what is wrong, or null. */
  private _summarize(text: string): FormProblem | null {
    const sheet = this._sheet;
    const { computed } = this._host;
    const scenarios = this._sorted(sheet);
    const results = text.trim() === '' ? [] : this._cellsIn(text, MAX_RESULTS, 'summaryTooMany');
    if (typeof results === 'string') return { field: 'scenario-results', text: results };
    const names = this._names(sheet);
    const engineCell = ({ row, col }: CellCoord) => ({ key: cellKey(row, col), sheet: sheet.name });
    const rows = this._host.within(() =>
      scenarioSummary({
        scenarios,
        results: results.map(({ cell }) => cell),
        labels: {
          title: this._t('summaryHeading'),
          currentValues: this._t('summaryCurrent'),
          comment: this._t('summaryComment'),
          changingCells: this._t('summaryChangingCells'),
          resultCells: this._t('summaryResultCells'),
        },
        evaluate: (values, cells) =>
          computed.evaluateWith(values.map(({ cell, value }) => ({ ...engineCell(cell), rawValue: value })), cells.map(engineCell)),
        nameOf: ({ row, col }) => names.get(cellKey(row, col)),
      })
    );
    if (!rows) return { text: this._t('tooSlow') };
    const cells = summaryCells(rows, (cell) => this._format(sheet, cell));
    const columns = scenarios.length + 2;
    const added = this._host.addSheet({ name: this._t('summarySheet'), rows: rows.length + HEADROOM.rows, cols: columns + HEADROOM.cols }, 'user', (id) => {
      const name = this._host.view.sheet(id)!.name;
      this._host.run(writeSummary(id, cells, columns), { announce: this._t('summaryDone', { sheet: name, count: scenarios.length }) });
    });
    return added ? null : { text: this._t('summaryNoSheet') };
  }

  /** Open the scenarios of the sheet shown. */
  openScenarios(): Promise<boolean> {
    let view: ScenarioView = { kind: 'list' };
    let status = '';
    let problem: FormProblem | null = null;
    const show = (next: { view?: ScenarioView; status?: string; problem?: FormProblem | null }) => {
      ({ view = view, status = '', problem = null } = next);
      this._host.requestUpdate();
    };
    const tools = { fields: (cells: string, id: string | null) => this._fields(cells, id) };
    const items = (): ScenarioItem[] => {
      const names = this._names(this._sheet);
      return this._sorted(this._sheet).map((s) => ({ id: s.id, name: s.name, comment: s.comment ?? '', effect: this._effect(s, names) }));
    };

    const edit = (id: string | null): void => {
      const scenario = id === null ? null : this._scenario(id)?.scenario;
      if (scenario === undefined) return show({ problem: { text: this._t('scenarioGone') } });
      const { range, active } = this._host.selection;
      const selected = scenarioCellsIn(this._sheet, [range]) ?? [{ cell: active }];
      const draft: ScenarioDraft = {
        id,
        name: scenario?.name ?? '',
        cells: cellList((scenario?.cells ?? selected).map(({ cell }) => cell)),
        comment: scenario?.comment ?? '',
        values: {},
      };
      show({ view: { kind: 'edit', draft } });
    };
    const save = (draft: ScenarioDraft): void => {
      const saved = this._saveScenario(draft);
      if (typeof saved !== 'string') return show({ problem: saved });
      show({ view: { kind: 'list', selected: saved }, status: this._t(draft.id === null ? 'scenarioAdded' : 'scenarioSaved', { name: draft.name.trim() }) });
    };
    const remove = (id: string): void => {
      const found = this._scenario(id);
      if (!found) return show({});
      const { sheet, scenario } = found;
      const { name } = scenario;
      const done = !this._host.refuse() && this._allowed({ action: 'remove', sheet: sheet.name, id, name }) && this._host.run(removeScenario(sheet.id, id));
      show({ status: this._t(done ? 'scenarioDeleted' : 'notChanged', { name }) });
    };
    const summary = (results: string | undefined): void => {
      if (results === undefined) {
        const { active } = this._host.selection;
        const formula = this._sheet.cell(cellKey(active.row, active.col))?.rawValue.startsWith('=');
        return show({ view: { kind: 'summary', results: formula ? coordToRef(active) : '' } });
      }
      const wrong = this._summarize(results);
      if (wrong) show({ problem: wrong });
      else this._host.closeDialog();
    };

    return this._host.openDialog({
      selector: 'y11n-scenario-dialog',
      load: () => import('../../components/y11n-scenario-dialog.js'),
      render: () => html`<y11n-scenario-dialog
        .l10n=${this._host.l10n}
        .sheet=${this._sheet.name}
        .scenarios=${items()}
        .view=${view}
        .tools=${tools}
        .readOnly=${this._host.readOnly}
        .locked=${this._host.locked}
        .status=${status}
        .problem=${problem}
        @scenario-show=${(e: CustomEvent<{ id: string }>) => show({ status: this._showFromDialog(e.detail.id) })}
        @scenario-open=${(e: CustomEvent<{ id: string | null }>) => edit(e.detail.id)}
        @scenario-save=${(e: CustomEvent<ScenarioDraft>) => save(e.detail)}
        @scenario-remove=${(e: CustomEvent<{ id: string }>) => remove(e.detail.id)}
        @scenario-summary=${(e: CustomEvent<{ results?: string }>) => summary(e.detail.results)}
        @scenario-back=${() => show({ view: { kind: 'list' } })}
        @dialog-close=${() => this._host.closeDialog()}
      ></y11n-scenario-dialog>`,
    });
  }
}
