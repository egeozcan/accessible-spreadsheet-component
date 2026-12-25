/** Defined names as the user meets them: the Name Box's list and entries, and the name manager. */
import { html, nothing } from 'lit';
import '../../components/y11n-name-manager.js';
import { MAX_NAME_LENGTH } from '../storable.js';
import { lengthProblem } from '../validation.js';
import type { NameGoDetail, NameRemoveDetail, NameSaveDetail } from '../../components/y11n-name-manager.js';
import { type FormulaEngine, isValidName } from '../../engine/formula-engine.js';
import { sheetPrefix } from '../../engine/parser.js';
import { foldCase } from '../../engine/values.js';
import { type CellCoord, type DefinedName, type SelectionRange, colToLetter } from '../../types.js';
import { ManagerPopup, type PartHost } from './host.js';

/** Cells of a sheet, given by its name. */
export type NamedRange = SelectionRange & { sheet: string };

export interface NamesHost extends PartHost {
  readonly engine: Pick<FormulaEngine, 'getNames' | 'referenceOf' | 'findTable' | 'defineName' | 'removeName'>;
  /** Names of the sheets, in tab order */
  readonly sheets: string[];
  /** Name of the sheet shown, and what is selected on it */
  readonly sheetName: string;
  readonly selection: { range: SelectionRange };
  /** Whether the user can only look at the names */
  readonly namesLocked: boolean;
  /** Why a name can't be renamed, or undefined when it can */
  renameConflict(from: string, to: string): string | undefined;
  /** Rewrite a renamed name in every formula; gives its own definition rewritten the same way */
  renameEverywhere(from: string, to: string, definition: string): string;
  /** Change the names to `next` for the user, with `apply`; false when that was refused */
  changeNames(next: DefinedName[], apply: () => void, rename?: { from: string; to: string }): boolean;
  goToRange(target: NamedRange): boolean;
}

const same = (a: string, b: string): boolean => foldCase(a) === foldCase(b);

export class NamesPart extends ManagerPopup<NamesHost> {
  /** The ranges of the names that refer to cells; null until needed */
  private _ranges: Array<NamedRange & { name: string }> | null = null;
  private _sorted: { key: string; list: string[] } | null = null;

  constructor(host: NamesHost) {
    super(host, 'y11n-name-manager');
  }

  /** The cells that names refer to may have changed. */
  invalidate(): void {
    this._ranges = null;
  }

  all(): DefinedName[] {
    return this._host.engine.getNames().map((n) => ({ name: n.name, refersTo: n.formula, sheet: n.sheet }));
  }

  /** The names in alphabetical order, for the Name Box's suggestions. */
  list(): string[] {
    const names = this._host.engine.getNames().map((n) => n.name);
    const key = names.join('\n');
    if (this._sorted?.key !== key) {
      this._sorted = { key, list: names.sort((x, y) => x.localeCompare(y, undefined, { sensitivity: 'base' })) };
    }
    return this._sorted.list;
  }

  /** The name whose cells are exactly the selection, for the Name Box. */
  ofSelection(): string {
    const { engine, sheetName, selection } = this._host;
    if (!this._ranges) {
      this._ranges = [];
      for (const n of engine.getNames()) {
        const range = engine.referenceOf(n.name);
        if (range) this._ranges.push({ name: n.name, ...range });
      }
    }
    const { start, end } = selection.range;
    const match = this._ranges.find(
      (r) =>
        r.sheet === sheetName &&
        r.start.row === start.row &&
        r.start.col === start.col &&
        r.end.row === end.row &&
        r.end.col === end.col
    );
    return match?.name ?? '';
  }

  /** The selection as an absolute, sheet-qualified reference: `=Sheet1!$A$1:$B$3`. */
  private _selectionReference(): string {
    const { start, end } = this._host.selection.range;
    const abs = (c: CellCoord) => `$${colToLetter(c.col)}$${c.row + 1}`;
    const cells = start.row === end.row && start.col === end.col ? abs(start) : `${abs(start)}:${abs(end)}`;
    return `=${sheetPrefix(this._host.sheetName)}${cells}`;
  }

  /** What was entered in the Name Box: go to the cells it stands for, or name the selection. */
  enter(value: string): void {
    const { engine, sheetName, t } = this._host;
    const target = engine.referenceOf(value, sheetName);
    if (target) {
      if (!this._host.goToRange(target)) this._host.announce(t('outsideSheet', { name: value }));
      return;
    }
    const names = this.all();
    const existing = names.find((n) => same(n.name, value));
    if (existing) {
      this._host.announce(t('nameRefersTo', { name: existing.name, refersTo: existing.refersTo }));
      return;
    }
    if (!isValidName(value)) {
      this._host.announce(t('notReferenceOrName', { name: value }));
      return;
    }
    const refersTo = this._selectionReference();
    const problem = this._tooLong(value, refersTo);
    if (problem) {
      this._host.announce(problem);
      return;
    }
    const next = [...names, { name: value, refersTo, sheet: sheetName }];
    if (!this._host.changeNames(next, () => engine.defineName(value, refersTo, sheetName))) return;
    this._host.announce(t('namedSelection', { ref: refersTo.slice(1), name: value }));
    this._host.focusCell();
  }

  /** What to say of a name that can't be stored, or null. */
  private _tooLong(name: string, refersTo: string): string | null {
    if (name.length > MAX_NAME_LENGTH) return this._host.t('nameTooLong', { max: MAX_NAME_LENGTH });
    return lengthProblem(refersTo.startsWith('=') ? refersTo : `=${refersTo}`, this._host.l10n);
  }

  /** Save a name from the name manager: a new one, or `previous` changed. */
  save({ name, refersTo, previous, sheet: scope }: NameSaveDetail): void {
    const { engine, sheets, sheetName, t } = this._host;
    if (engine.findTable(name)) {
      this._report(t('nameIsTable', { name }));
      return;
    }
    const problem = this._tooLong(name, refersTo);
    if (problem) {
      this._report(problem);
      return;
    }
    const sheet = sheets.find((s) => same(s, scope ?? '')) ?? sheetName;
    const renamed = previous !== undefined && !same(previous, name) ? { from: previous, to: name } : undefined;
    const conflict = renamed && this._host.renameConflict(renamed.from, renamed.to);
    if (conflict) {
      this._report(t('nameNotRenamed', { previous: previous!, name, conflict }));
      return;
    }
    const next = this.all().filter((n) => !same(n.name, previous ?? name) && !same(n.name, name));
    next.push({ name, refersTo, sheet });
    const applied = this._host.changeNames(
      next,
      () => {
        if (previous !== undefined) engine.removeName(previous);
        // Formulas that use the name keep working under its new one, its own definition included (a recursive LAMBDA)
        engine.defineName(name, renamed ? this._host.renameEverywhere(renamed.from, name, refersTo) : refersTo, sheet);
      },
      renamed
    );
    this._report(t(!applied ? 'changeNotApplied' : previous === undefined ? 'nameAdded' : 'nameChanged', { name }));
  }

  private readonly _handleRemove = (e: CustomEvent<NameRemoveDetail>): void => {
    const { name } = e.detail;
    const next = this.all().filter((n) => !same(n.name, name));
    const applied = this._host.changeNames(next, () => this._host.engine.removeName(name));
    this._report(this._host.t(applied ? 'nameDeleted' : 'changeNotApplied', { name }));
  };

  private readonly _handleGo = (e: CustomEvent<NameGoDetail>): void => {
    const { name } = e.detail;
    const target = this._host.engine.referenceOf(name, this._host.sheetName);
    if (!target) {
      this._report(this._host.t('nameNotCells', { name }));
      return;
    }
    this.close(false);
    if (!this._host.goToRange(target)) this._host.announce(this._host.t('outsideSheet', { name }));
  };

  /** Say an outcome in the name manager. The same text twice in a row is announced again. */
  private _report(text: string): void {
    if (this._status !== text) {
      this._say(text);
      return;
    }
    this._say('');
    void this._host.updateComplete.then(() => this._say(text));
  }

  render(onSave: (e: CustomEvent<NameSaveDetail>) => void): unknown {
    if (!this.isOpen) return nothing;
    const { l10n, sheets, sheetName, namesLocked } = this._host;
    return html`<y11n-name-manager
      .l10n=${l10n}
      .names=${this.all()}
      .sheets=${sheets}
      active-sheet="${sheetName}"
      selection-ref="${this._selectionReference()}"
      .readOnly=${namesLocked}
      .status=${this._status}
      @name-save="${onSave}"
      @name-remove="${this._handleRemove}"
      @name-go="${this._handleGo}"
      @name-close="${() => this.close(true)}"
    ></y11n-name-manager>`;
  }
}
