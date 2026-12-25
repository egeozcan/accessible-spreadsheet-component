/** Row heights, hidden rows and columns, and default sizes: what the user and the API do with them. */
import { type TemplateResult, html } from 'lit';
import type { SizeDialogSaveDetail, SizeDialogStart } from '../../components/y11n-size-dialog.js';
import type { Operation } from '../../collab/operation-types.js';
import type { MessageParams } from '../../i18n/messages.js';
import type { SizesStrings } from '../../i18n/ns/sizes.js';
import {
  type Axis,
  MAX_COL_WIDTH,
  MAX_ROW_HEIGHT,
  MAX_SIZED_ROWS,
  MIN_COL_WIDTH,
  MIN_ROW_HEIGHT,
  changeHidden,
  lineSize,
  setDefaultSizes,
  setEverySize,
  setRowHeights,
  showAll,
} from '../../lines/commands.js';
import type { Command, SheetView } from '../../objects/command.js';
import { type CellCoord, type RowResizeDetail, type VisibilityChangeDetail, colToLetter } from '../../types.js';
import { type LineAxis, type LineRange, addLines, effectiveLines, removeLines } from '../../utils/line-ranges.js';
import type { GridExtension, MenuEntry, MenuPart, MenuTarget, ObjectsHost, Spoken } from '../objects-host.js';

/** What it needs of the grid beside what every feature may use. */
export interface LinesHost {
  /** Where the rows or columns of the sheet shown are */
  axis(axis: Axis): LineAxis;
  /** Commits an edit; false when nothing can be changed now */
  ready(): boolean;
  /** Widths are the grid's own: resizing columns as the user does, or fitting them (`null`) */
  resizeColumns(cols: number[], width: number | null): void;
}

/** What the header of a row or column adds about hidden ones beside it. */
export interface HeadingEdges {
  classes: string;
  /** Said after "Row 9" */
  label: string;
  /** Shows them again when it is clicked */
  handle?: TemplateResult;
}

const NO_EDGES: HeadingEdges = { classes: '', label: '' };

const countOf = (ranges: readonly LineRange[]): number => ranges.reduce((sum, [from, to]) => sum + to - from + 1, 0);

export class LinesExtension implements GridExtension {
  constructor(
    private readonly _host: ObjectsHost,
    private readonly _lines: LinesHost
  ) {}

  private get _sheet(): string {
    return this._host.sheet.id;
  }

  private get _view(): SheetView {
    return this._host.view.sheet(this._sheet)!;
  }

  private _t(key: keyof SizesStrings, params?: MessageParams): string {
    const { l10n } = this._host;
    return l10n.t(l10n.strings.sizes[key], params);
  }

  // ─── API ──────────────────────────────────────────────

  private _checkLines(method: string, axis: Axis, index: number, count: number): void {
    const { count: size } = this._lines.axis(axis);
    if (!Number.isInteger(index) || index < 0 || !Number.isInteger(count) || count < 1 || index + count > size) {
      const what = axis === 'row' ? 'rows' : 'columns';
      throw new RangeError(`${method}: ${what} ${index} to ${index + count - 1} are not all in the grid (${size} ${what})`);
    }
  }

  setRowHeights(heights: Record<number, number | null>): boolean {
    const { count } = this._lines.axis('row');
    const rows = Object.entries(heights).map(([key, height]) => {
      const row = Number(key);
      if (!Number.isInteger(row) || row < 0 || row >= count) throw new RangeError(`setRowHeights: row ${key} is outside the grid (${count} rows)`);
      return { row, height: height === null ? null : this._checkSize('setRowHeights', `the height of row ${key}`, 'row', height) };
    });
    return this._host.run(setRowHeights(this._sheet, rows), { source: 'programmatic' });
  }

  private _checkSize(method: string, what: string, axis: Axis, size: number): number {
    if (typeof size === 'number' && Number.isFinite(size) && size > 0) return lineSize(axis, size);
    throw new RangeError(`${method}: ${what} must be a positive number or null`);
  }

  setDefaultSizes({ rowHeight, colWidth }: { rowHeight?: number | null; colWidth?: number | null }): boolean {
    const check = (what: string, axis: Axis, size: number | null | undefined) =>
      size === null || size === undefined ? size : this._checkSize('setDefaultSizes', what, axis, size);
    const sizes = { rowHeight: check('rowHeight', 'row', rowHeight), colWidth: check('colWidth', 'col', colWidth) };
    return this._host.run(setDefaultSizes(this._sheet, sizes), { source: 'programmatic' });
  }

  /** Take the heights set by hand away from rows. */
  fitRows(index: number, count: number): boolean {
    this._checkLines('fitRowsToContent', 'row', index, count);
    return this._host.run(setRowHeights(this._sheet, this._sizedRows(index, index + count - 1)), { source: 'programmatic' });
  }

  /** Hide or show rows or columns for the API. */
  changeHidden(method: string, axis: Axis, change: 'hide' | 'unhide', index: number, count: number): boolean {
    this._checkLines(method, axis, index, count);
    if (change === 'hide' && !this._leavesOne(axis, index, index + count - 1)) return false;
    return this._host.run(changeHidden(this._sheet, axis, change, [[index, index + count - 1]]), { source: 'programmatic' });
  }

  /** Whether a row (column) outside these is shown: the last one can't be hidden. */
  private _leavesOne(axis: Axis, from: number, to: number): boolean {
    const lines = this._lines.axis(axis);
    return lines.next(-1, 1) < from || lines.next(lines.count, -1) > to;
  }

  // ─── For the user ─────────────────────────────────────

  /** The selected rows or columns, both ends included: all of merged cells. */
  private _selected(axis: Axis): [from: number, to: number] {
    const { merges, selection } = this._host;
    const { start, end } = merges.growRange(selection.range);
    return axis === 'row' ? [start.row, end.row] : [start.col, end.col];
  }

  private _shown(axis: Axis, from: number, to: number, most = Infinity): number[] {
    const lines = this._lines.axis(axis);
    const out: number[] = [];
    for (let i = lines.next(from - 1, 1); i >= 0 && i <= to && out.length < most; i = lines.next(i, 1)) out.push(i);
    return out;
  }

  /** Commits an edit, then says why heights and hidden lines can't be changed now. */
  private _refuse(): boolean {
    if (!this._lines.ready()) return true;
    const { l10n, readOnly, locked } = this._host;
    const { grid } = l10n.strings;
    if (readOnly) this._host.announce(l10n.t(grid.readOnly));
    else if (locked) this._host.announce(l10n.t(grid.refusedSheetProtected, { refusal: this._t('cannotChange'), sheet: this._view.name }));
    return readOnly || locked;
  }

  private _sizedRows(from: number, to: number): Array<{ row: number; height: null }> {
    return this._view.sizedLines('row').filter((row) => row >= from && row <= to).map((row) => ({ row, height: null }));
  }

  /**
   * Set the height of the rows from `from` to `to` as the user does; null
   * lets them fit their content again. Of all rows it sets the default.
   */
  resizeRows(from: number, to: number, px: number | null): boolean {
    if (this._refuse()) return false;
    const { count } = this._lines.axis('row');
    const height = px === null ? null : lineSize('row', px);
    const every = count > 1 && from === 0 && to === count - 1;
    let rows: RowResizeDetail['rows'];
    if (height === null || every) rows = this._sizedRows(from, to);
    else {
      const shown = this._shown('row', from, to, MAX_SIZED_ROWS + 1);
      if (shown.length > MAX_SIZED_ROWS) {
        this._host.announce(this._t('tooManyRows', { max: MAX_SIZED_ROWS }));
        return false;
      }
      rows = shown.map((row) => ({ row, height }));
    }
    const detail: RowResizeDetail = { rows, source: 'user', ...(every && height !== null ? { defaultHeight: height } : {}) };
    if (!this._host.allowed('before-row-resize', detail)) {
      const { l10n } = this._host;
      this._host.announce(l10n.t(l10n.strings.grid.resizeCancelled));
      return false;
    }
    const one = from === to;
    const said = height === null ? (one ? 'rowFitted' : 'rowsFitted') : every ? 'everyRowSet' : one ? 'rowSet' : 'rowsSet';
    // Said also when nothing changes, as at the least height
    this._host.announce(this._t(said, { first: from + 1, last: to + 1, height: height ?? 0 }));
    return this._host.run(every && height !== null ? setEverySize(this._sheet, 'row', height) : setRowHeights(this._sheet, rows));
  }

  /** The rows a drag of one row's edge is for: all selected ones, when whole rows are and it is among them. */
  rowsWith(row: number): [from: number, to: number] {
    const [from, to] = this._selected('row');
    const [left, right] = this._selected('col');
    return left === 0 && right === this._lines.axis('col').count - 1 && row >= from && row <= to ? [from, to] : [row, row];
  }

  hideSelected(axis: Axis): boolean {
    if (this._refuse()) return false;
    const [from, to] = this._selected(axis);
    if (!this._leavesOne(axis, from, to)) {
      this._host.announce(this._t(axis === 'row' ? 'lastRow' : 'lastColumn'));
      return false;
    }
    const said = axis === 'row' ? (from === to ? 'rowHidden' : 'rowsHidden') : from === to ? 'columnHidden' : 'columnsHidden';
    return this._changeByUser(axis, 'hide', [[from, to]], this._t(said, this._named(axis, [from, to])));
  }

  /** Show what is hidden among the selected rows (columns), or right beside them. */
  unhideSelected(axis: Axis): boolean {
    if (this._refuse()) return false;
    const ranges = this._hiddenAt(axis, ...this._selected(axis));
    if (ranges.length === 0) {
      this._host.announce(this._t(axis === 'row' ? 'noHiddenRows' : 'noHiddenColumns'));
      return false;
    }
    return this._show(axis, ranges);
  }

  unhideAll(): boolean {
    if (this._refuse()) return false;
    const axes = (['row', 'col'] as const).filter((axis) => this._view.hidden(axis).length > 0);
    if (axes.length === 0) {
      this._host.announce(this._t('nothingHidden'));
      return false;
    }
    return axes.every((axis) => this._mayChange(axis, [])) && this._runVisibility(showAll(this._sheet, axes), this._t('allShown'));
  }

  private _show(axis: Axis, ranges: readonly LineRange[]): boolean {
    return this._changeByUser(axis, 'unhide', ranges, this._t(axis === 'row' ? 'rowsShown' : 'columnsShown', { count: countOf(ranges) }));
  }

  private _changeByUser(axis: Axis, change: 'hide' | 'unhide', ranges: readonly LineRange[], announce: string): boolean {
    const now = this._view.hidden(axis);
    const hidden = change === 'hide' ? addLines(now, ranges) : removeLines(now, ranges);
    return this._mayChange(axis, hidden) && this._runVisibility(changeHidden(this._sheet, axis, change, ranges), announce);
  }

  private _mayChange(axis: Axis, hidden: readonly LineRange[]): boolean {
    const detail: VisibilityChangeDetail = { axis, hidden: hidden.map(([from, to]) => [from, to]), source: 'user' };
    if (this._host.allowed('before-visibility-change', detail)) return true;
    this._host.announce(this._t('notChanged'));
    return false;
  }

  private _runVisibility(command: Command, announce: string): boolean {
    if (!this._host.run(command, { announce })) return false;
    // The focused cell may have been on one of them
    this._host.focusCells();
    return true;
  }

  // ─── What is hidden where ─────────────────────────────

  /** What is hidden by hand, as it counts. */
  private _hidden(axis: Axis): LineRange[] {
    const hidden = this._view.hidden(axis);
    return hidden.length === 0 ? [] : effectiveLines(hidden, this._lines.axis(axis).count);
  }

  private _hiddenAt(axis: Axis, from: number, to: number): LineRange[] {
    const within = this._hidden(axis).filter(([first, last]) => last >= from && first <= to);
    if (within.length > 0) return within;
    return [this._gap(axis, from, -1), this._gap(axis, to, 1)].filter((gap) => gap !== null);
  }

  /** What is hidden by hand between a line and the next one shown before (-1) or after (1) it. */
  private _gap(axis: Axis, line: number, dir: 1 | -1): LineRange | null {
    const hidden = this._hidden(axis);
    if (hidden.length === 0) return null;
    const lines = this._lines.axis(axis);
    const next = lines.next(line, dir);
    const [from, to] = dir === 1 ? [line + 1, (next < 0 ? lines.count : next) - 1] : [next + 1, line - 1];
    const found = from > to ? [] : hidden.filter(([first, last]) => last >= from && first <= to);
    return found.length === 0 ? null : [found[0][0], found[found.length - 1][1]];
  }

  private _named(axis: Axis, [from, to]: LineRange): { first: string; last: string } {
    const name = (line: number) => (axis === 'row' ? String(line + 1) : colToLetter(line));
    return { first: name(from), last: name(to) };
  }

  /** "rows 5 to 8 hidden" */
  private _saidGap(axis: Axis, gap: LineRange): string {
    const one = gap[0] === gap[1];
    return this._t(axis === 'row' ? (one ? 'gapRow' : 'gapRows') : one ? 'gapColumn' : 'gapColumns', this._named(axis, gap));
  }

  /** What the header of a row or column shows and says about hidden ones beside it. */
  heading(axis: Axis, line: number): HeadingEdges {
    const before = this._gap(axis, line, -1);
    const after = this._gap(axis, line, 1);
    if (!before && !after) return NO_EDGES;
    const isRow = axis === 'row';
    const labels = [
      before && this._t(isRow ? 'above' : 'left', { gap: this._saidGap(axis, before) }),
      after && this._t(isRow ? 'below' : 'right', { gap: this._saidGap(axis, after) }),
    ].filter((label) => label !== null);
    // A gap has one handle: in the header after it, or before it where the sheet ends
    const atEnd = after !== null && this._lines.axis(axis).next(line, 1) < 0;
    return {
      classes: `${before ? 'gap-before' : ''} ${after ? 'gap-after' : ''}`,
      label: `, ${labels.join(', ')}`,
      handle: html`${before ? this._handle(axis, before, 'before') : ''}${atEnd ? this._handle(axis, after, 'after') : ''}`,
    };
  }

  private _handle(axis: Axis, gap: LineRange, side: 'before' | 'after'): TemplateResult {
    const count = countOf(this._hidden(axis).filter(([from, to]) => from >= gap[0] && to <= gap[1]));
    // The header under it would be selected, or dragged
    const keep = (e: Event) => {
      e.preventDefault();
      e.stopPropagation();
    };
    const show = (e: Event) => {
      keep(e);
      if (!this._refuse()) this._show(axis, [gap]);
    };
    return html`<div
      class="ls-gap ${side}"
      aria-hidden="true"
      title="${this._t(axis === 'row' ? 'showRows' : 'showColumns', { count })}"
      @pointerdown="${(e: PointerEvent) => e.button === 0 && !e.ctrlKey && keep(e)}"
      @dblclick="${keep}"
      @click="${show}"
    ></div>`;
  }

  // ─── What the grid asks of a feature ──────────────────

  /** Moving over hidden rows or columns says so, once. */
  announce(cell: CellCoord, previous: CellCoord | null): Spoken | null {
    if (!previous) return null;
    const said = (['row', 'col'] as const).flatMap((axis) => {
      const [from, to] = [previous[axis], cell[axis]];
      if (Math.abs(from - to) < 2 || this._hidden(axis).length === 0) return [];
      const dir = to > from ? 1 : -1;
      const gap = this._lines.axis(axis).next(from, dir) === to ? this._gap(axis, from, dir) : null;
      return gap ? [this._saidGap(axis, gap)] : [];
    });
    return said.length > 0 ? { after: said.join(', ') } : null;
  }

  describe({ row, col }: CellCoord): string[] {
    return [this.heading('row', row), this.heading('col', col)].flatMap(({ label }) => (label ? [label.slice(2)] : []));
  }

  names(ops: readonly Operation[]): string | null {
    const names: Partial<Record<Operation['type'], keyof SizesStrings>> = {
      setRowHeights: 'undoneHeights',
      setHidden: 'undoneHidden',
      setDefaultSizes: 'undoneDefaults',
    };
    const found = new Set(ops.flatMap(({ type }) => names[type] ?? []));
    return found.size > 0 ? [...found].map((key) => this._t(key)).join(', ') : null;
  }

  menu(_cell: CellCoord, { whole }: MenuTarget): MenuPart | null {
    if (!whole) return null;
    const { locked } = this._host;
    const entry = (id: string, label: string, run: () => unknown, why: string | null = null): MenuEntry => ({
      id,
      label,
      run: () => void run(),
      // The menu itself says why nothing can be changed here
      ...(locked ? { disabled: true } : why === null ? {} : { disabled: true, description: why }),
    });
    const height = entry('row-height', this._t('rowHeight'), () => this.openDialog('row'));
    const width: MenuEntry = { id: 'column-width', label: this._t('columnWidth'), run: () => void this.openDialog('col') };
    if (whole === 'all') {
      const none = this._hidden('row').length === 0 && this._hidden('col').length === 0;
      return { group: 'lines', entries: [height, width, entry('unhide-all', this._t('unhideAll'), () => this.unhideAll(), none ? this._t('nothingHidden') : null)] };
    }
    const axis = whole === 'rows' ? 'row' : 'col';
    const isRow = axis === 'row';
    const [from, to] = this._selected(axis);
    const lines = this._lines.axis(axis);
    const count = lines.visibleIndex(to + 1) - lines.visibleIndex(from);
    const last = this._leavesOne(axis, from, to) ? null : this._t(isRow ? 'lastRow' : 'lastColumn');
    const none = this._hiddenAt(axis, from, to).length > 0 ? null : this._t(isRow ? 'noHiddenRows' : 'noHiddenColumns');
    return {
      group: 'lines',
      entries: [
        isRow ? height : width,
        isRow
          ? entry('fit-rows', this._t('fitContent'), () => this.resizeRows(from, to, null))
          : { id: 'fit-columns', label: this._t('fitContent'), run: () => this._lines.resizeColumns(this._shown('col', from, to), null) },
        entry(isRow ? 'hide-rows' : 'hide-columns', this._t(isRow ? 'hideRows' : 'hideColumns', { count }), () => this.hideSelected(axis), last),
        entry(isRow ? 'unhide-rows' : 'unhide-columns', this._t(isRow ? 'unhideRows' : 'unhideColumns'), () => this.unhideSelected(axis), none),
      ],
    };
  }

  /** Open the dialog for the height of the selected rows, or the width of the selected columns. */
  openDialog(axis: Axis): Promise<boolean> {
    if (axis === 'row' ? this._refuse() : !this._lines.ready()) return Promise.resolve(false);
    const start = this._dialogStart(axis);
    const save = ({ detail: { size } }: CustomEvent<SizeDialogSaveDetail>) => {
      this._host.closeDialog();
      const [from, to] = this._selected(axis);
      if (axis === 'row') this.resizeRows(from, to, size);
      else this._lines.resizeColumns(this._shown('col', from, to), size);
    };
    return this._host.openDialog({
      about: this._host.hold(this._host.selection.range),
      selector: 'y11n-size-dialog',
      load: () => import('../../components/y11n-size-dialog.js'),
      render: () => html`<y11n-size-dialog
        .l10n=${this._host.l10n}
        .start=${start}
        @size-save=${save}
        @dialog-close=${() => this._host.closeDialog()}
      ></y11n-size-dialog>`,
    });
  }

  private _dialogStart(axis: Axis): SizeDialogStart {
    const { viewport } = this._host;
    const at = (line: number) => (axis === 'row' ? viewport.top(line) : viewport.left(line));
    const sizes = new Set(this._shown(axis, ...this._selected(axis), MAX_SIZED_ROWS).map((line) => Math.round(at(line + 1) - at(line))));
    const limits = axis === 'row' ? { min: MIN_ROW_HEIGHT, max: MAX_ROW_HEIGHT } : { min: MIN_COL_WIDTH, max: MAX_COL_WIDTH };
    const size = axis === 'row' ? viewport.rowHeight : viewport.colWidth;
    return { axis, ...limits, size: sizes.size === 1 ? [...sizes][0] : null, default: Math.round(size) };
  }
}
