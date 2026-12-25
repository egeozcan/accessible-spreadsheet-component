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
import { moveRange } from '../objects/collection.js';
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
  /** They go with their content when that is sorted, and are gone when it is not side by side any more */
  sorted?: boolean;
  /** They are there again when what deleted them or took them apart is undone */
  returns?: boolean;
  /** Told once its cells are deleted */
  gone?(place: Place): void;
}

/** Cells of a sheet, by its id. It is kept up as long as someone keeps it. */
export type Place = Readonly<Pick<HeldPlace, 'sheet' | 'range' | 'cell' | 'gone'>>;

class HeldPlace {
  /** Where they were before the user's own changes that took some of them away, the last one last */
  private readonly _before: Taken[] = [];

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

  /** Whether nobody needs to tell it of changes any more. */
  get isOver(): boolean {
    return this.gone !== '' && this._before.length === 0;
  }

  /** Whether its cells are deleted by the change, or taken apart. `n`: the number of a change of the user's own, and of the one that undoes it. */
  follow(change: PlaceChange, n?: number): boolean {
    if (this.isOver || change.sheet !== this.sheet) return false;
    if (change.type === 'removeSheet') {
      this._before.length = 0;
      return !this.gone;
    }
    if (change.type === 'renameSheet') return false;
    const taken = this._before[this._before.length - 1];
    if (taken && taken.n === n) {
      this._before.pop();
      this._range = broughtBack(taken, change, this._range);
      this.gone = '';
      return false;
    }
    const before = this._range;
    const after = change.type === 'structure' ? moveRange(before, change) : this._options.sorted ? sortedRange(before, change) : before;
    for (const earlier of this._before) earlier.range = followed(earlier, change);
    if (this._options.returns && n !== undefined && !this.gone && (!after || isCut(before, change))) this._before.push({ n, change, range: before });
    if (after) this._range = after;
    return !after && !this.gone;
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

/** Where a sort takes the rows of a range; null when they are not side by side any more. */
export function sortedRange(range: SelectionRange, { range: sorted, targets, order }: SortOperation): SelectionRange | null {
  const { start, end } = range;
  if (end.col < sorted.start.col || start.col > sorted.end.col) return range;
  const moved = new Set(targets);
  // The first and the last that stay where they are, if any do
  let first = start.row;
  let last = end.row;
  while (first <= last && moved.has(first)) first++;
  while (first <= last && moved.has(last)) last--;
  if (first > last) [first, last] = [Infinity, -1];
  order.forEach((from, i) => {
    if (from < start.row || from > end.row) return;
    first = Math.min(first, targets[i]);
    last = Math.max(last, targets[i]);
  });
  return last - first === end.row - start.row ? { start: { row: first, col: start.col }, end: { row: last, col: end.col } } : null;
}

/** Cells that a change took away, all of them or some, and where they were before it. */
interface Taken {
  readonly n: number;
  readonly change: StructureOperation | SortOperation;
  range: SelectionRange;
}

const linesOf = ({ start, end }: SelectionRange, axis: 'row' | 'col'): [number, number] => [start[axis], end[axis]];

/** Whether a change deletes lines of a range. */
function isCut(range: SelectionRange, change: StructureOperation | SortOperation): boolean {
  if (change.type === 'sort' || change.kind !== 'delete') return false;
  const [first, last] = linesOf(range, change.axis);
  return change.index <= last && change.index + change.count > first;
}

/** Where cells that were taken away would be now, but for the lines deleted with them: those are known by where they were in the deletion. */
function followed({ change: by, range }: Taken, change: StructureOperation | SortOperation): SelectionRange {
  if (change.type === 'sort' || (by.type === 'structure' && by.axis === change.axis)) return range;
  return moveRange(range, change) ?? range;
}

/** A range once what took cells of it away is undone. */
function broughtBack({ change: by, range }: Taken, back: StructureOperation | SortOperation, now: SelectionRange): SelectionRange {
  if (by.type === 'sort' || back.type === 'sort') return range;
  const { axis, index, count } = by;
  const [first, last] = linesOf(range, axis);
  const [start, end] = linesOf(now, axis);
  const from = first >= index ? back.index + first - index : start;
  const to = last < index + count ? back.index + last - index : end + back.count;
  return axis === 'row'
    ? { start: { row: from, col: now.start.col }, end: { row: to, col: now.end.col } }
    : { start: { row: now.start.row, col: from }, end: { row: now.end.row, col: to } };
}

export class HeldPlaces {
  private _places: Array<WeakRef<HeldPlace>> = [];

  hold(sheet: string, range: SelectionRange, options: PlaceOptions = {}): Place {
    const place = new HeldPlace(sheet, range, options);
    this._places.push(new WeakRef(place));
    return place;
  }

  /** Move them all; those whose cells are gone are told why. `n`: see `HeldPlace.follow()`. */
  follow(change: PlaceChange, reason: () => string, n?: number): void {
    this._each((place) => place.follow(change, n), reason);
  }

  /** The workbook was replaced by one with these sheets. */
  fit(sizeOf: (sheet: string) => { rows: number; cols: number } | undefined, reason: () => string): void {
    this._each((place) => place.fit(sizeOf(place.sheet)), reason);
  }

  private _each(isLost: (place: HeldPlace) => boolean, reason: () => string): void {
    const there = this._places.flatMap((ref) => ref.deref() ?? []);
    const lost = there.filter(isLost);
    for (const place of lost) place.lose(reason());
    this._places = this._places.filter((ref) => ref.deref()?.isOver === false);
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
