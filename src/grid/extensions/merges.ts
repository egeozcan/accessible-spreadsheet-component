/** Merged cells in the grid: the commands and their question, what is said of them, what pastes and fills do to them. */
import { css, html } from 'lit';
import type { BeforeMergeChangeDetail, CellCoord, MergedRange, SelectionRange, SheetMerge } from '../../types.js';
import { cellKey, coordToRef, parseKey } from '../../types.js';
import type { Operation } from '../../collab/operation-types.js';
import type { MessageParams } from '../../i18n/messages.js';
import type { MergesStrings } from '../../i18n/ns/merges.js';
import { type MergeOptions, type MergeProblem, mergeCells, mergeProblem, unmergeCells, valuesLost } from '../../merges/commands.js';
import { MergeIndex, effectiveMerges } from '../../merges/merge.js';
import { type CellValue, type CutMerges, boundsOf, cutMerge, ontoMerges, placeMerges, withoutCovered } from '../../merges/writes.js';
import { rangesOverlap } from '../../objects/collection.js';
import type { Command, SheetView } from '../../objects/command.js';
import { hasOwn } from '../../utils/json.js';
import type { CellDecoration, GridExtension, MenuEntry, MenuPart, MenuTarget, ObjectsHost, Spoken } from '../objects-host.js';

/** The ways to merge, as menus and the toolbar offer them. */
export type MergeKind = 'center' | 'cells' | 'across';

const OPTIONS: Record<MergeKind, MergeOptions> = { center: { center: true }, cells: {}, across: { across: true } };

export class MergesExtension implements GridExtension {
  /** Values under merged cells, by merge, until something changes */
  private _hidden: { revision: number; list: readonly SheetMerge[]; counts: Map<string, number> } | null = null;

  constructor(private readonly _host: ObjectsHost) {}

  private _t(key: keyof MergesStrings, params?: MessageParams): string {
    const { l10n } = this._host;
    return l10n.t(l10n.strings.merges[key], params);
  }

  private get _sheet(): SheetView {
    return this._host.sheet;
  }

  /** A sentence about merged cells, with their first and last one. */
  says(key: keyof MergesStrings, { range }: Pick<SheetMerge, 'range'>): string {
    return this._t(key, { from: coordToRef(range.start), to: coordToRef(range.end) });
  }

  /** Why cells can't be merged. */
  private _why(problem: MergeProblem, range: SelectionRange): string {
    const table = problem === 'table' ? this._sheet.objects().tables.find((t) => rangesOverlap(t.range, range)) : undefined;
    return this._t(problem, { name: table?.name ?? '' });
  }

  // ─── Cells ────────────────────────────────────────────

  /** How many values the cells under a merge have: written there by code or a co-editor. */
  private _hides(cell: CellCoord): number {
    const { merges } = this._host;
    const merge = merges.mergeAt(cell);
    if (!merge) return 0;
    const { revision } = this._host.viewport;
    const list = this._sheet.objects().merges;
    if (this._hidden?.revision !== revision || this._hidden.list !== list) this._hidden = { revision, list, counts: new Map() };
    const { counts } = this._hidden;
    const known = counts.get(merge.id);
    if (known !== undefined) return known;
    const anchor = `${merge.anchor.row}:${merge.anchor.col}`;
    const count = this._sheet.cellsIn(merge.range).filter(({ key, cell: { rawValue } }) => key !== anchor && rawValue !== '').length;
    counts.set(merge.id, count);
    return count;
  }

  cell(cell: CellCoord): CellDecoration | null {
    const count = this._hides(cell);
    if (count === 0) return null;
    const label = this._t('hides', { count });
    return { graphic: html`<span class="ls-hides-mark" aria-hidden="true" title=${label}></span>`, label };
  }

  announce(cell: CellCoord): Spoken | null {
    const said = this.describe(cell);
    return said.length > 0 ? { after: said.join(', ') } : null;
  }

  describe(cell: CellCoord): string[] {
    const merge = this._host.merges.mergeAt(cell);
    if (!merge) return [];
    const count = this._hides(cell);
    return [this.says('merged', merge), ...(count > 0 ? [this._t('hides', { count })] : [])];
  }

  names(ops: readonly Operation[]): string | null {
    return ops.some((op) => (op.type === 'setObject' || op.type === 'removeObject') && op.list === 'merges') ? this._t('name') : null;
  }

  // ─── Commands of the user ─────────────────────────────

  menu(_cell: CellCoord, { range }: MenuTarget): MenuPart | null {
    const { merges, locked } = this._host;
    const cells = merges.growRange(range);
    const inside = merges.intersecting(cells);
    const one = merges.isOneMerge(cells) || (cells.start.row === cells.end.row && cells.start.col === cells.end.col);
    // Without a reason of its own, what is locked says that it is
    const unless = (why: string | null) => (locked ? { disabled: true } : why === null ? {} : { disabled: true, description: why });
    const kinds: MergeKind[] = one || cells.start.row === cells.end.row ? ['center', 'cells'] : ['center', 'cells', 'across'];
    const entries = kinds.map((kind): MenuEntry => {
      const problem = one ? null : mergeProblem(this._host.view, this._sheet.id, range, OPTIONS[kind]);
      return { id: `merge-${kind}`, label: this._t(kind), run: () => void this.mergeSelection(kind), ...unless(one ? this._t('single') : problem && this._why(problem, cells)) };
    });
    const hides = inside.some((merge) => this._hides(merge.range.start) > 0);
    entries.push({ id: 'unmerge', label: this._t(hides ? 'unmergeToShow' : 'unmerge'), run: () => void this.unmergeSelection(), ...unless(inside.length > 0 ? null : this._t('none')) });
    return { group: 'merge', entries };
  }

  private _allowed(action: BeforeMergeChangeDetail['action'], range: SelectionRange, cleared: number): boolean {
    const detail: BeforeMergeChangeDetail = { action, sheet: this._sheet.name, range: { start: { ...range.start }, end: { ...range.end } }, cleared };
    return this._host.allowed('before-merge-change', detail) || (this._host.announce(this._t('cancelled')), false);
  }

  /** Merge the selected cells, after a question when that clears values. */
  async mergeSelection(kind: MergeKind): Promise<boolean> {
    if (this._host.refuse()) return false;
    const { sheet } = this._host.selection;
    const range = this._host.merges.growRange(this._host.selection.range);
    const problem = mergeProblem(this._host.view, sheet, range, OPTIONS[kind]);
    if (problem) {
      this._host.announce(this._why(problem, range));
      return false;
    }
    const place = this._host.hold(range);
    const lost = () => valuesLost(this._host.view, sheet, place.range, OPTIONS[kind]);
    const count = lost();
    if (count === 0) return this._merge(range, kind, 0);
    return this._host.openDialog({
      about: place,
      selector: 'y11n-merge-dialog',
      load: () => import('../../components/y11n-merge-dialog.js'),
      render: () => html`<y11n-merge-dialog
        .l10n=${this._host.l10n}
        .count=${lost()}
        .across=${kind === 'across'}
        @merge-confirm=${() => {
          this._host.closeDialog();
          if (this._host.selection.sheet === sheet && !this._host.refuse()) this._merge(place.range, kind, lost());
        }}
        @dialog-close=${() => {
          this._host.closeDialog();
          this._host.announce(this._t('cancelled'));
        }}
      ></y11n-merge-dialog>`,
    });
  }

  private _merge(range: SelectionRange, kind: MergeKind, cleared: number): boolean {
    if (!this._allowed('merge', range, cleared)) return false;
    const count = range.end.row - range.start.row + 1;
    const announce = kind === 'across' && count > 1 ? this._t('doneAcross', { count }) : this.says('done', { range });
    const { sheet } = this._host.selection;
    const done = () => this._host.select(sheet, range, range.start);
    return this._host.run(mergeCells(sheet, range, OPTIONS[kind], () => this._host.newId()), { announce, done });
  }

  /** Take the merged cells of the selection apart. */
  unmergeSelection(): boolean {
    if (this._host.refuse()) return false;
    const { merges, selection } = this._host;
    const range = merges.growRange(selection.range);
    const count = merges.intersecting(range).length;
    if (count === 0) {
      this._host.announce(this._t('none'));
      return false;
    }
    if (!this._allowed('unmerge', range, 0)) return false;
    // Its cells stay selected, and are seen to be several again
    const done = () => this._host.select(selection.sheet, range, range.start);
    return this._host.run(unmergeCells(selection.sheet, range), { announce: this._t('unmerged', { count }), done });
  }

  // ─── What is written over them ────────────────────────

  /** Whether merging cells would hide or clear a value the user can't change, or leave theirs out. */
  private _hidesLocked(range: SelectionRange): boolean {
    const { id } = this._sheet;
    const locked = (cell: CellCoord) => this._host.isCellLocked(id, cell);
    return locked(range.start) || this._sheet.cellsIn(range).some(({ key, cell }) => cell.rawValue !== '' && locked(parseKey(key)));
  }

  /**
   * Values about to be pasted or filled, as they can be written. With
   * `ranges`, whole cells are: these become merged where they go, in place
   * of the merges there. Without them, and where the page keeps merges out,
   * merged cells stay as they are. `left` says which were left out.
   *
   * @returns Null when a part of merged cells would change, which has been said
   */
  place<T extends CellValue>(updates: readonly T[], ranges?: readonly SelectionRange[], cut: CutMerges | null = null): { updates: T[]; along: Command[]; left: string } | null {
    const { merges, view, locked } = this._host;
    if (merges.size === 0 && !ranges?.length) return { updates: [...updates], along: [], left: '' };
    const refused = (merge: SheetMerge) => (this._host.announce(this.says('partBlocked', merge)), null);
    const asTheyAre = (left: string) => {
      const onto = ontoMerges(merges, updates);
      return 'blocked' in onto ? refused(onto.blocked) : { updates: onto.updates, along: [], left };
    };
    const area = ranges && (updates.length > 1 || ranges.length > 0) ? boundsOf(updates) : null;
    if (!area) return asTheyAre('');
    const sheet = this._sheet;
    if (locked) return asTheyAre(ranges!.length > 0 ? this._t('notMergedProtected', { sheet: sheet.name }) : '');
    const part = cutMerge(merges, area);
    if (part) return refused(part);
    const { tables } = sheet.objects();
    const wanted = ranges!.filter((r) => !tables.some((t) => rangesOverlap(t.range, r)));
    const over = wanted.filter((r) => this._hidesLocked(r));
    const fitting = over.length > 0 ? wanted.filter((r) => !over.includes(r)) : wanted;
    const left = over.length === 0 ? '' : over.length === 1 ? this.says('notMergedLocked', { range: over[0] }) : this._t('notMergedLockedMany', { count: over.length });
    const leaving = cut && this._host.protection(cut.sheet) === null ? cut : null;
    const command = placeMerges(sheet.id, area, fitting, () => this._host.newId(), leaving);
    if (!command.plan(view)) return { updates: withoutCovered(updates, fitting), along: [], left };
    const known = (r: SelectionRange) => merges.isOneMerge(r);
    const cleared = fitting
      .filter((r) => !known(r))
      .reduce((n, r) => n + sheet.cellsIn(r).filter(({ key, cell }) => cell.rawValue !== '' && key !== cellKey(r.start.row, r.start.col)).length, 0);
    const detail: BeforeMergeChangeDetail = { action: 'paste', sheet: sheet.name, range: area, merges: fitting.map(({ start, end }) => ({ start: { ...start }, end: { ...end } })), cleared };
    if (!this._host.allowed('before-merge-change', detail)) return asTheyAre([left, this._t('notPasted')].filter(Boolean).join('. '));
    return { updates: withoutCovered(updates, fitting), along: [command], left };
  }

  // ─── API ──────────────────────────────────────────────

  merge(sheet: SheetView, range: SelectionRange, kind: MergeKind): boolean {
    const options = hasOwn(OPTIONS, kind) ? OPTIONS[kind] : null;
    if (!options) throw new RangeError(`mergeCells: "${String(kind)}" is no way to merge`);
    const problem = mergeProblem(this._host.view, sheet.id, range, options);
    if (problem) {
      const why = { outside: 'the range is not on the sheet', single: 'the range is a single cell', table: 'there is a table in the range', tooMany: 'the sheet would have too many merged cells' };
      throw new RangeError(`mergeCells: ${why[problem]}`);
    }
    return this._host.run(mergeCells(sheet.id, range, options, () => this._host.newId()), { source: 'programmatic' });
  }

  unmerge(sheet: SheetView, range: SelectionRange): boolean {
    return this._host.run(unmergeCells(sheet.id, range), { source: 'programmatic' });
  }

  list(sheet: SheetView): SelectionRange[] {
    return effectiveMerges(sheet.objects().merges)
      .map(({ range: { start, end } }) => ({ start: { ...start }, end: { ...end } }))
      .sort((a, b) => a.start.row - b.start.row || a.start.col - b.start.col);
  }

  at(sheet: SheetView, cell: CellCoord): MergedRange | null {
    const index = sheet.id === this._sheet.id ? this._host.merges : new MergeIndex(sheet.objects().merges, sheet);
    const merge = index.mergeAt(cell);
    if (!merge) return null;
    const { range: { start, end }, display, rows, cols } = merge;
    return { range: { start: { ...start }, end: { ...end } }, anchor: { ...start }, display: display && { ...display }, rows, cols };
  }
}

export const mergeStyles = css`
  /* Values under a merged cell: a corner that is folded back */
  .ls-hides-mark {
    position: absolute;
    left: 0;
    bottom: 0;
    width: 9px;
    height: 9px;
    border: solid var(--ls-hidden-values-mark, #c26a1a);
    border-width: 0 0 2px 2px;
    pointer-events: none;
  }
`;
