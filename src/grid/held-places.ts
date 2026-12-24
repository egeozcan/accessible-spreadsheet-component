/**
 * Cells that something open over the grid is for: a dialog, a card, a menu,
 * an unsent comment. Rows and columns can move meanwhile, for a co-editor or
 * by a change of the user's own that waited for the server. A place is always
 * where its cells are now, and says so when they are gone. References in what
 * is typed in a dialog are rewritten as those of a stored formula are.
 */
import type { MoveText, TextKind } from '../components/follow.js';
import type { SortOperation, StructureOperation } from '../collab/operation-types.js';
import type { LocaleDefinition } from '../locale/locale.js';
import { inRange, moveRange } from '../objects/collection.js';
import type { CellCoord, SelectionRange } from '../types.js';
import { adjustRulesForStructureChange } from '../utils/conditional-format.js';
import { canonicalizeFormula } from '../utils/formula-locale.js';
import { adjustFormulaForStructureChange, renameSheetInFormula } from '../utils/references.js';
import { moveTypedReferences } from '../utils/typed-references.js';

/** What moves cells, or makes them go. */
export type PlaceChange =
  | StructureOperation
  | SortOperation
  | { type: 'removeSheet'; sheet: string }
  | { type: 'renameSheet'; sheet: string; from: string; name: string };

export interface PlaceOptions {
  /** One cell, which goes with its content when that is sorted */
  sorted?: boolean;
  /** Told once its cells are deleted */
  gone?(place: Place): void;
}

/** Cells of a sheet, by its id. It is kept up as long as someone keeps it. */
export type Place = Readonly<Pick<HeldPlace, 'sheet' | 'range' | 'cell' | 'gone'>>;

class HeldPlace {
  constructor(
    readonly sheet: string,
    private _range: SelectionRange,
    private readonly _options: PlaceOptions
  ) {}

  /** Where they are now, or were when they were deleted. */
  get range(): SelectionRange {
    return this._range;
  }

  /** The first of them. */
  get cell(): CellCoord {
    return this._range.start;
  }

  /** Why they are gone ("Ana deleted row 5"); empty while they are there */
  gone = '';

  /** Whether its cells are deleted by the change. */
  follow(change: PlaceChange): boolean {
    if (this.gone || change.sheet !== this.sheet) return false;
    if (change.type === 'removeSheet') return true;
    if (change.type === 'sort' && this._options.sorted) {
      const { row, col } = this._range.start;
      const from = inRange(change.range, row, col) ? change.order.indexOf(row) : -1;
      if (from >= 0) this._range = one({ row: change.targets[from], col });
    }
    if (change.type === 'structure') {
      const moved = moveRange(this._range, change);
      if (!moved) return true;
      this._range = moved;
    }
    return false;
  }

  /** The workbook was replaced: it stays where it is, if there is such a place. */
  fit(size: { rows: number; cols: number } | undefined): boolean {
    const { end } = this._range;
    return !this.gone && !(size && end.row < size.rows && end.col < size.cols);
  }

  lose(reason: string): void {
    this.gone = reason;
    this._options.gone?.(this);
  }
}

const one = (cell: CellCoord): SelectionRange => ({ start: cell, end: cell });

export class HeldPlaces {
  private _places: Array<WeakRef<HeldPlace>> = [];

  hold(sheet: string, range: SelectionRange, options: PlaceOptions = {}): Place {
    const place = new HeldPlace(sheet, range, options);
    this._places.push(new WeakRef(place));
    return place;
  }

  /** Move them all; those whose cells are gone are told why. */
  follow(change: PlaceChange, reason: () => string): void {
    this._each((place) => place.follow(change), reason);
  }

  /** The workbook was replaced by one with these sheets. */
  fit(sizeOf: (sheet: string) => { rows: number; cols: number } | undefined, reason: () => string): void {
    this._each((place) => place.fit(sizeOf(place.sheet)), reason);
  }

  private _each(isLost: (place: HeldPlace) => boolean, reason: () => string): void {
    const there = this._places.flatMap((ref) => ref.deref() ?? []);
    const lost = there.filter(isLost);
    for (const place of lost) place.lose(reason());
    this._places = this._places.filter((ref) => ref.deref()?.gone === '');
  }
}

/** What is typed between the separators of a list: `Data!A1:B3, 'a, b'!C2` */
const PARTS = /(?:'(?:[^']|'')*(?:'|$)|[^,;'])+/g;
/** What can be beside the reference in a part of a list: `#`, or the other end, which is still typed */
const UNENDED = /^\s*#?(?::[$\p{L}\p{N}]*)?\s*$/u;

/** What a change does to references typed in a dialog; null when it does nothing to any. */
export function movedText(change: PlaceChange, shown: string, nameOf: (sheet: string) => string | undefined, locale: LocaleDefinition | null): MoveText | null {
  if (change.type === 'sort' || change.type === 'removeSheet') return null;
  const move = (formula: string, sheet: string, at: SelectionRange | null): string => {
    if (change.type === 'renameSheet') return renameSheetInFormula(formula, change.from, change.name);
    const changedSheet = nameOf(change.sheet);
    // Written for the first of its cells: when that is deleted, for the first one left
    if (at && sheet === changedSheet) {
      const [rule] = adjustRulesForStructureChange([{ id: '', range: at, condition: { type: 'formula', formula } }], change, sheet);
      return rule?.condition.type === 'formula' ? rule.condition.formula : formula;
    }
    return adjustFormulaForStructureChange(formula, change, { formulaSheet: sheet, changedSheet });
  };
  return (text: string, kind: TextKind, { at = null, sheet = shown } = {}) => {
    if (kind === 'sheet') return change.type === 'renameSheet' && text === change.from ? change.name : text;
    const formula = /^\s*=/.test(text);
    if (!formula && kind === 'text') return text;
    const moved = (reference: string) => move(reference, sheet, at);
    if (formula || kind === 'formula') {
      const before = formula ? text.slice(0, text.indexOf('=')) : '';
      const typed = formula ? text.slice(before.length) : `=${text}`;
      const next = moveTypedReferences(typed, moved, [], locale ? canonicalizeFormula(typed, locale).text : typed).text;
      return before + (formula ? next : next.slice(1));
    }
    return text.replace(PARTS, (part) => {
      const around = moveTypedReferences(`=${part}`, () => '=').text.slice(1);
      // `A2 is ok` names no cell
      return UNENDED.test(around) ? moveTypedReferences(`=${part}`, moved).text.slice(1) : part;
    });
  };
}
