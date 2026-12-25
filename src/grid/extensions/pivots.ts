/** Pivot tables in the grid: their look, what is said in them, their dialog and the rows behind a number. */
import { css, html } from 'lit';
import {
  type BeforePivotChangeDetail,
  type CellCoord,
  type CellData,
  type NumberFormatOptions,
  type PivotTarget,
  type SheetPivot,
  type SheetSlicer,
  coordToRef,
  formatNumber,
  parseKey,
} from '../../types.js';
import type { FormProblem } from '../../components/modal.js';
import type { PivotDraft, PivotDraftCheck, PivotSourceColumn, PivotTools } from '../../components/y11n-pivot-dialog.js';
import type { MessageParams } from '../../i18n/messages.js';
import type { PivotStrings } from '../../i18n/ns/pivot.js';
import { numberFormatKind } from '../../formats/options.js';
import { type ArrayLayout, type LayoutGroup, type SpillFormats, layoutFormat } from '../../engine/arrays.js';
import { localArrayItemText } from '../../engine/display.js';
import { MAX_FORMULA_LENGTH, parseFormula, sheetPrefix } from '../../engine/parser.js';
import { type RangeValue, foldCase } from '../../engine/values.js';
import { findObject, inRange } from '../../objects/collection.js';
import type { SheetView } from '../../objects/command.js';
import { filledBlock, roomProblem } from '../../objects/region.js';
import { putPivot, removePivot, writeCells } from '../../pivot/commands.js';
import { detailsFormula, isPivotFormula, readPivot, remainingItemsFormula, writePivot } from '../../pivot/formula.js';
import { type PivotFilter, type PivotItem, type PivotModel, type PivotProblem, type PivotSource, type PivotSummary, columnOf, isShare, pivotProblem } from '../../pivot/model.js';
import { MAX_PIVOT_NAME, PIVOTS } from '../../pivot/pivot.js';
import { type SourceLookup, rangeSource, sourceFinder, tableSource } from '../../pivot/source.js';
import { type SlicerSource, columnFormula, columnOfFormula, sameField } from '../../slicers/source.js';
import { headerAndData } from '../../tables/table.js';
import { jsonEqual } from '../../utils/json.js';
import { type CellDecoration, type GridExtension, type MenuEntry, type ObjectsHost, type Place as HeldPlace, type Spoken, type Step, type UserEdit, checkedObject, tooLongText } from '../objects-host.js';

type Text = Exclude<keyof PivotStrings, 'areas' | 'groupings' | 'summaries' | 'summaryOf' | 'totals' | 'shares' | 'problems'>;

/** A cell in a pivot table: which part, counted from its first cell. */
interface Place {
  anchor: CellCoord;
  layout: ArrayLayout;
  row: number;
  col: number;
}

/** A pivot table as `getPivotTables()` and `getPivotTable()` give it. */
export interface PivotInfo {
  /** Name of its sheet */
  sheet: string;
  /** The cell with its formula */
  cell: CellCoord;
  formula: string;
  /** Its fields; null when the formula says something a model can't */
  model: PivotModel | null;
  /** What is stored beside the formula; null for one that was typed */
  options: { id: string; name: string; style: 'pivot' | 'none'; valueFormats: Array<NumberFormatOptions | null> } | null;
}

/** Room left around a pivot table on a sheet of its own, to grow into. */
const HEADROOM = { rows: 200, cols: 20 };
const PREVIEW = { rows: 12, cols: 8 };
/** Distinct values a filter lists */
const MAX_ITEMS = 10_000;
/** Cells of a details sheet that get their column's number format */
const MAX_FORMATTED = 20_000;

/** The summaries whose results are in the unit of the values. */
const IN_UNIT: ReadonlySet<PivotSummary> = new Set(['sum', 'average', 'max', 'min', 'median', 'stdev', 'stdevp']);

/** The control of the dialog to correct a problem of a model with. */
const CORRECT_AT: Partial<Record<PivotProblem['problem'], string>> = {
  noRows: 'area-rows',
  noValues: 'area-values',
  badSort: 'row-sort',
  nothingKept: 'area-filters',
};

export class PivotsExtension implements GridExtension {
  /** The pivot table whose commands were pointed out: once */
  private _hintedAt: string | null = null;

  constructor(private readonly _host: ObjectsHost) {}

  // ─── Reading ──────────────────────────────────────────

  private _t(key: Text, params?: MessageParams): string {
    const { l10n } = this._host;
    return l10n.t(l10n.strings.pivot[key], params);
  }

  private get _sheet(): SheetView {
    return this._host.sheet;
  }

  private _sheetNamed(name: string): SheetView | undefined {
    const key = foldCase(name);
    return this._host.view.sheets().find((s) => foldCase(s.name) === key);
  }

  private _place(cell: CellCoord | null, sheet = this._sheet): Place | null {
    const found = cell && this._host.computed.arrayLayout(`${cell.row}:${cell.col}`, sheet.name);
    if (!found) return null;
    const anchor = parseKey(found.anchor);
    return { anchor, layout: found.layout, row: cell.row - anchor.row, col: cell.col - anchor.col };
  }

  private _object(anchor: CellCoord, sheet = this._sheet): SheetPivot | undefined {
    return sheet.objects().pivots.find((p) => p.cell.row === anchor.row && p.cell.col === anchor.col);
  }

  private _label(value: unknown, format: NumberFormatOptions | null | undefined): string {
    return value === '' ? this._t('blank') : this._value(value, format);
  }

  /** The number formats of a pivot table's row labels and column labels. */
  private _labelFormats({ anchor, layout }: Place): { rows: SheetPivot['labelFormats']; columns: SheetPivot['labelFormats'] } {
    const all = this._object(anchor)?.labelFormats ?? [];
    return { rows: all.slice(0, layout.rowFields.length), columns: all.slice(layout.rowFields.length) };
  }

  /** A computed value as the reader sees it. */
  private _value(value: unknown, format: NumberFormatOptions | null | undefined): string {
    const { l10n } = this._host;
    const locale = l10n.explicit ? l10n.locale : undefined;
    if (typeof value === 'number' && format) return formatNumber(value, format, locale);
    return localArrayItemText((value ?? '') as string, locale ?? null);
  }

  // ─── What the grid shows and says ─────────────────────

  cell(cell: CellCoord, data: CellData | undefined): CellDecoration | null {
    if (data?.spilledFrom === undefined && !data?.spill) return null;
    const place = this._place(cell);
    if (!place) return null;
    const { layout, row, col } = place;
    const line = layout.rows[row - layout.headerRows] as LayoutGroup | undefined;
    const column = layout.cols[col - layout.labelCols] as LayoutGroup | undefined;
    // Said with the innermost label of a group's own total
    const subtotal = line ? !column && line.kind === 'subtotal' && col === line.depth - 1 : column?.kind === 'subtotal' && row - layout.labelRow === column.depth - 1;
    const label = subtotal ? this._t('subtotal') : undefined;
    if (this._object(place.anchor)?.style !== 'pivot') return label ? { label } : null;
    const classes = ['ls-pivot'];
    if (!line) classes.push('ls-pivot-header');
    else if (!column) classes.push('ls-pivot-label');
    if (line?.kind === 'subtotal' || column?.kind === 'subtotal') classes.push('ls-pivot-subtotal');
    if (line?.kind === 'grand') classes.push('ls-pivot-grand-row');
    if (column?.kind === 'grand' && layout.colFields.length > 0) classes.push('ls-pivot-grand-col');
    if (row === layout.headerRows - 1) classes.push('ls-pivot-rule');
    return { classes: classes.join(' '), label };
  }

  /** What a group is, with the labels that differ from those of the one before it. */
  private _group(group: LayoutGroup, formats: SheetPivot['labelFormats'], previous?: LayoutGroup): string {
    if (group.kind === 'grand') return String(group.labels[0] ?? '');
    let from = 0;
    if (previous) while (from < Math.min(group.depth - 1, previous.depth) && previous.labels[from] === group.labels[from]) from++;
    const text = group.labels.slice(from, group.depth).map((l, i) => this._label(l, formats[from + i])).join(', ');
    return group.kind === 'subtotal' ? this._t('subtotalOf', { label: text }) : text;
  }

  announce(cell: CellCoord, previous: CellCoord | null): Spoken | null {
    const place = this._place(cell);
    const before = this._place(previous);
    const same = place !== null && before !== null && before.anchor.row === place.anchor.row && before.anchor.col === place.anchor.col;
    if (!place) {
      if (!before) return null;
      const name = this._object(before.anchor)?.name;
      return { before: name ? this._t('left', { name }) : this._t('leftUnnamed') };
    }
    const { layout, row, col } = place;
    const parts: string[] = [];
    if (!same) {
      const name = this._object(place.anchor)?.name;
      const size = {
        rows: this._t('rowCount', { count: layout.headerRows + layout.rows.length }),
        columns: this._t('columnCount', { count: layout.labelCols + layout.cols.length }),
      };
      let entered = name ? this._t('entered', { name, ...size }) : this._t('enteredUnnamed', size);
      const at = `${cell.row}:${cell.col}`;
      this._hintedAt ??= at;
      if (this._hintedAt === at) entered += `, ${this._t('commandsHint')}`;
      parts.push(entered);
    }
    const from = same ? before : null;
    const line = layout.rows[row - layout.headerRows] as LayoutGroup | undefined;
    const column = layout.cols[col - layout.labelCols] as LayoutGroup | undefined;
    const wasLine = from ? (layout.rows[from.row - layout.headerRows] as LayoutGroup | undefined) : undefined;
    const wasColumn = from ? (layout.cols[from.col - layout.labelCols] as LayoutGroup | undefined) : undefined;
    const formats = this._labelFormats(place);
    if (line && column) {
      const fromValues = wasLine !== undefined && wasColumn !== undefined;
      if (!fromValues || from!.row !== row) parts.push(this._group(line, formats.rows, fromValues ? wasLine : undefined));
      if (layout.functions.length > 1 && (!fromValues || from!.row !== row)) parts.push(layout.functions[line.value]);
      if (!fromValues || from!.col !== col) {
        if (layout.colFields.length > 0) parts.push(this._group(column, formats.columns, fromValues ? wasColumn : undefined));
        parts.push(layout.values[column.value]);
      }
    } else if (line) {
      if (!from || from.col !== col || !wasLine) parts.push(layout.rowFields[col] ?? '');
      if (line.kind === 'subtotal' && col === line.depth - 1) return { before: join(parts), after: this._t('subtotal'), placed: true };
    } else if (column) {
      const level = row - layout.labelRow;
      if (level >= 0 && (!from || from.row !== row || !wasColumn)) parts.push(layout.colFields[level] ?? '');
    }
    return { before: join(parts), placed: true };
  }

  headings(cell: CellCoord): string[] | null {
    const place = this._place(cell);
    if (!place) return null;
    const { layout, row, col } = place;
    const line = layout.rows[row - layout.headerRows] as LayoutGroup | undefined;
    const column = layout.cols[col - layout.labelCols] as LayoutGroup | undefined;
    const out: string[] = [];
    const formats = this._labelFormats(place);
    if (line && column) {
      if (layout.colFields.length > 0) out.push(this._group(column, formats.columns));
      out.push(layout.values[column.value], this._group(line, formats.rows));
      if (layout.functions.length > 1) out.push(layout.functions[line.value]);
    } else if (line) out.push(layout.rowFields[col] ?? '');
    return out.filter((text) => text !== '');
  }

  /** Once its cell holds something else, what was beside the formula goes too. */
  committed(edit: UserEdit): Step[] {
    const sheet = this._sheet;
    const { pivots } = sheet.objects();
    if (pivots.length === 0) return [];
    const written = new Set(edit.deltas.map((d) => d.id));
    this._sayBlocked(edit, pivots);
    return pivots
      .filter(({ cell }) => written.has(`${cell.row}:${cell.col}`) && !isPivotFormula(sheet.cell(`${cell.row}:${cell.col}`)?.rawValue ?? ''))
      .map((pivot) => ({ command: removePivot(sheet.id, pivot.id, false) }));
  }

  /** Values typed over a pivot table leave no room for it: only its first cell shows that. */
  private _sayBlocked(edit: UserEdit, pivots: readonly SheetPivot[]): void {
    for (const { cell, name } of pivots) {
      const needs = this._host.computed.blockedSpill(`${cell.row}:${cell.col}`, this._sheet.name);
      const at = needs && edit.deltas.map((d) => ({ ...d, ...parseKey(d.id) })).find((d) => {
        const [row, col] = [d.row - cell.row, d.col - cell.col];
        return d.after !== '' && row >= 0 && col >= 0 && row + col > 0 && row < needs.rows && col < needs.cols;
      });
      if (at) this._host.announce(this._t('blocked', { name, ref: coordToRef(at) }));
    }
  }

  // ─── Sources ──────────────────────────────────────────

  private get _lookup(): SourceLookup {
    return {
      table: (name) => {
        const key = foldCase(name);
        for (const sheet of this._host.view.sheets()) {
          const table = sheet.objects().tables.find((t) => foldCase(t.name) === key);
          if (table) return { name: table.name, columns: this._host.columns(table) };
        }
        return null;
      },
      text: (name, row, col) => {
        const sheet = this._sheetNamed(name);
        return sheet && col < sheet.cols ? (this._host.view.shown(sheet.id, { row, col })?.text ?? '') : undefined;
      },
    };
  }

  /** The source a name or range typed for it means; what is wrong with it otherwise. */
  private _source(text: string): PivotSource | 'badSource' | 'emptySource' {
    let node;
    try {
      node = parseFormula(text.trim().replace(/^=/, ''));
    } catch {
      return 'badSource';
    }
    if (node.t === 'name') {
      const table = this._lookup.table(node.name);
      return table ? tableSource(table.name, table.columns) : 'badSource';
    }
    if (node.t !== 'ref' || (node.ref.kind !== 'range' && node.ref.kind !== 'cell')) return 'badSource';
    const sheet = node.ref.sheet === undefined ? this._sheet : this._sheetNamed(node.ref.sheet);
    const start = { row: node.ref.start.row, col: node.ref.start.col };
    const end = { row: node.ref.end.row, col: node.ref.end.col };
    if (!sheet || end.row >= sheet.rows || end.col >= sheet.cols) return 'badSource';
    if (end.row === start.row) return 'emptySource';
    const titles = Array.from({ length: end.col - start.col + 1 }, (_, i) => this._host.view.shown(sheet.id, { row: start.row, col: start.col + i })?.text ?? '');
    return rangeSource(sheet.name, { start, end }, titles);
  }

  /** What the values of a source's column look like, from the first of them. */
  private _columnFormat(source: PivotSource, column: number): { type: PivotSourceColumn['type']; format: NumberFormatOptions | null } {
    const node = parseFormula(source.reference(column, false));
    let at: { sheet: SheetView; row: number; last: number; col: number } | null = null;
    if (node.t === 'ref') {
      const sheet = this._sheetNamed(node.ref.sheet ?? '');
      if (sheet) at = { sheet, row: node.ref.start.row, last: node.ref.end.row, col: node.ref.start.col };
    } else {
      for (const sheet of this._host.view.sheets()) {
        const table = sheet.objects().tables.find((t) => foldCase(t.name) === foldCase(source.name));
        if (!table) continue;
        const { start, end } = headerAndData(table);
        at = { sheet, row: start.row + 1, last: end.row, col: start.col + column };
      }
    }
    for (let row = at?.row ?? 1; at && row <= Math.min(at.last, at.row + 200); row++) {
      const shown = this._host.view.shown(at.sheet.id, { row, col: at.col });
      if (!shown || shown.text === '' || shown.type === 'error') continue;
      if (shown.type !== 'number') return { type: 'text', format: null };
      const format = shown.format?.numberFormat ?? null;
      return { type: numberFormatKind(format) === 'date' ? 'date' : 'number', format };
    }
    return { type: 'text', format: null };
  }

  /** Number formats for a pivot table: its own where its fields are as before, else those of their columns. */
  private _formats(model: PivotModel, source: PivotSource, was?: { model: PivotModel | null; pivot: SheetPivot }): SpillFormats {
    const of = (field: string) => this._columnFormat(source, columnOf(source, field)).format;
    return {
      valueFormats: model.values.map(({ field, summary }, i) => {
        const before = was?.model?.values[i];
        const kept = before && before.field === field && before.summary === summary ? was!.pivot.valueFormats[i] : undefined;
        if (kept !== undefined) return kept;
        return isShare(summary) ? { type: 'percent', decimals: 1 } : IN_UNIT.has(summary) ? of(field) : null;
      }),
      labelFormats: [...model.rows, ...(model.columns ?? [])].map(({ field, by }) => (by === undefined || typeof by === 'object' ? of(field) : null)),
    };
  }

  // ─── API ──────────────────────────────────────────────

  private _info(sheet: SheetView, cell: CellCoord): PivotInfo | null {
    const formula = sheet.cell(`${cell.row}:${cell.col}`)?.rawValue ?? '';
    if (!isPivotFormula(formula)) return null;
    const pivot = this._object(cell, sheet);
    return {
      sheet: sheet.name,
      cell: { ...cell },
      formula,
      model: this._read(formula)?.model ?? null,
      options: pivot ? { id: pivot.id, name: pivot.name, style: pivot.style, valueFormats: pivot.valueFormats.map((f) => f && { ...f }) } : null,
    };
  }

  private _read(formula: string) {
    return readPivot(formula, sourceFinder(this._lookup));
  }

  /** The pivot tables made with the dialog or `insertPivotTable()`. */
  list(sheet: SheetView): PivotInfo[] {
    return sheet.objects().pivots.flatMap((p) => this._info(sheet, p.cell) ?? []);
  }

  /** The pivot table around a cell, also one that was typed. */
  at(sheet: SheetView, cell: CellCoord): PivotInfo | null {
    return this._info(sheet, this._place(cell, sheet)?.anchor ?? cell);
  }

  private _withCaptions(model: PivotModel): PivotModel {
    return { ...model, values: model.values.map((v) => ({ ...v, caption: v.caption || this._caption(v.summary, v.field) })) };
  }

  private _caption(summary: PivotSummary, field: string): string {
    const { l10n } = this._host;
    return l10n.t(l10n.strings.pivot.summaryOf[summary], { field });
  }

  private _nextName(): string {
    const taken = new Set(this._host.view.sheets().flatMap((s) => s.objects().pivots.map((p) => foldCase(p.name))));
    for (let i = 1; ; i++) {
      const name = `${this._t('namePrefix')}${i}`;
      if (!taken.has(foldCase(name))) return name;
    }
  }

  private _checked(method: string, model: PivotModel): { model: PivotModel; source: PivotSource; formula: string } {
    const source = this._source(model.source);
    if (typeof source === 'string') throw new RangeError(`${method}: "${model.source}" is not a table or a range with a header row`);
    const wrong = pivotProblem(model, source);
    if (wrong) throw new RangeError(`${method}: ${wrong.problem}${wrong.problem === 'unknownField' ? ` "${wrong.field}"` : ''}`);
    const named = this._withCaptions(model);
    return { model: named, source, formula: writePivot(named, source) };
  }

  insertFor(model: PivotModel, target: PivotTarget): { sheet: string; cell: CellCoord } {
    const { model: named, source, formula } = this._checked('insertPivotTable', model);
    const formats = this._formats(named, source);
    const object = (cell: CellCoord, size: Pick<SheetView, 'rows' | 'cols'>): SheetPivot =>
      checkedObject(
        PIVOTS,
        {
          id: this._host.newId(),
          name: target.name ?? this._nextName(),
          cell,
          valueFormats: target.valueFormats ?? formats.valueFormats,
          labelFormats: formats.labelFormats,
          style: target.style,
        },
        size,
        'insertPivotTable'
      );
    const put = (sheet: SheetView, cell: CellCoord) => {
      const pivot = object(cell, sheet);
      if (!this._host.run(putPivot(this._host.view, sheet.id, pivot, formula), { source: 'programmatic' })) {
        throw new RangeError(`insertPivotTable: the sheet "${sheet.name}" has as many pivot tables as it can have`);
      }
      return { sheet: sheet.name, cell: { ...cell } };
    };
    if (target.cell) {
      const sheet = target.sheet === undefined ? this._sheet : this._sheetNamed(target.sheet);
      if (!sheet) throw new RangeError(`insertPivotTable: there is no sheet "${target.sheet}"`);
      return put(sheet, target.cell);
    }
    // What is wrong is said before there is a sheet for it
    object({ row: 0, col: 0 }, { rows: 1, cols: 1 });
    const size = this._sizeOf(formula);
    let placed: { sheet: string; cell: CellCoord } | null = null;
    this._host.addSheet({ name: this._t('sheetName'), ...withHeadroom(size) }, 'programmatic', (id) => {
      placed = put(this._host.view.sheet(id)!, { row: 0, col: 0 });
    });
    return placed!;
  }

  updateFor(sheet: SheetView, cell: CellCoord, model: PivotModel, options: Omit<PivotTarget, 'cell' | 'sheet'>): boolean {
    const info = this.at(sheet, cell);
    if (!info) return false;
    const { model: named, source, formula } = this._checked('updatePivotTable', model);
    const pivot = checkedObject(PIVOTS, this._changed(sheet, info, named, source, options), sheet, 'updatePivotTable');
    return this._host.run(putPivot(this._host.view, sheet.id, pivot, formula), { source: 'programmatic' });
  }

  /** The object of a pivot table whose model changes. */
  private _changed(sheet: SheetView, info: PivotInfo, model: PivotModel, source: PivotSource, options: Omit<PivotTarget, 'cell' | 'sheet'>): SheetPivot {
    const known = this._object(info.cell, sheet);
    const formats = this._formats(model, source, known && { model: info.model, pivot: known });
    return {
      id: known?.id ?? this._host.newId(),
      name: options.name ?? known?.name ?? this._nextName(),
      cell: { ...info.cell },
      valueFormats: options.valueFormats ?? [...formats.valueFormats],
      labelFormats: [...formats.labelFormats],
      style: options.style ?? known?.style ?? 'pivot',
    };
  }

  private _sizeOf(formula: string): { rows: number; cols: number } {
    const result = this._host.computed.evaluateArray(formula, this._sheet.name, { blanks: true });
    return typeof result === 'string' ? { rows: 1, cols: 1 } : { rows: result.rows, cols: result.cols };
  }

  // ─── Commands ─────────────────────────────────────────

  private _allowed(action: BeforePivotChangeDetail['action'], sheet: string, pivot: string): boolean {
    return this._host.allowed('before-pivot-change', { action, sheet, pivot } satisfies BeforePivotChangeDetail);
  }

  /** The key of the pivot table's formula around a cell, also one that is only #SPILL! */
  private _anchorAt(cell: CellCoord): CellCoord | null {
    const anchor = this._place(cell)?.anchor ?? cell;
    return isPivotFormula(this._sheet.cell(`${anchor.row}:${anchor.col}`)?.rawValue ?? '') ? anchor : null;
  }

  menu(cell: CellCoord): { label: string; entries: MenuEntry[] } | null {
    const anchor = this._anchorAt(cell);
    if (!anchor) return null;
    const { locked } = this._host;
    const sheet = this._sheet;
    const pivot = this._object(anchor);
    const blocked = this._host.computed.blockedSpill(`${anchor.row}:${anchor.col}`, sheet.name);
    const room = blocked && roomProblem(this._host.view, sheet, anchor, blocked, (c) => c.row === anchor.row && c.col === anchor.col);
    const entries: MenuEntry[] = [
      { id: 'pivot-change', label: this._t('change'), run: () => void this.openDialog(cell) },
      { id: 'pivot-details', label: this._t('showDetails'), disabled: this._host.readOnly || !this._details(cell), run: () => void this.showDetails(cell) },
      { id: 'pivot-remove', label: this._t('remove'), disabled: locked, separate: true, run: () => void this._remove(anchor) },
    ];
    if (room && 'rows' in room) entries.unshift({ id: 'pivot-space', label: this._t('addSpace'), disabled: locked, run: () => void this._addSpace(room) });
    return { label: pivot?.name ?? this._t('menuLabel'), entries };
  }

  insert(): MenuEntry[] {
    return [{ id: 'pivotTable', label: this._t('insert'), disabled: this._host.readOnly, run: () => void this.openDialog(null) }];
  }

  /** Rows and columns at the end of the sheet shown. */
  private _addSpace({ rows, cols }: { rows: number; cols: number }, done?: () => void): boolean {
    const sheet = this._sheet;
    const finish = () => {
      this._host.announce(this._t('spaceAdded'));
      done?.();
    };
    const columns = () => (cols > 0 ? this._host.insertCells('col', sheet.cols, cols, finish) : (finish(), true));
    return rows > 0 ? this._host.insertCells('row', sheet.rows, rows, () => void columns()) : columns();
  }

  private _remove(anchor: CellCoord): boolean {
    const sheet = this._sheet;
    const pivot = this._object(anchor);
    const name = pivot?.name ?? '';
    if (this._host.refuse() || !this._allowed('remove', sheet.name, name)) return false;
    const command = pivot ? removePivot(sheet.id, pivot.id, true) : writeCells(sheet.id, [{ key: `${anchor.row}:${anchor.col}`, value: '' }]);
    return this._host.run(command, { announce: this._t('removed', { name }) });
  }

  // ─── Slicers ──────────────────────────────────────────

  slicerSource(from: SheetSlicer['source']): SlicerSource | null {
    if (!('pivot' in from)) return null;
    const sheet = this._host.view.sheet(from.sheet);
    const pivot = sheet && findObject(sheet.objects().pivots, from.pivot);
    if (!pivot) return null;
    const read = this._read(sheet.cell(`${pivot.cell.row}:${pivot.cell.col}`)?.rawValue ?? '');
    const host = this._host;
    const isLocked = () => host.readOnly || host.isCellLocked(sheet.id, pivot.cell);
    if (!read) {
      const none = { locked: true, fields: [], handmade: true, formula: () => '', field: () => null, values: () => [], selected: () => null, result: () => '', select: () => false };
      return { name: pivot.name, ...none };
    }
    const { model, source } = read;
    const at = (field: string) => columnOf(source, field);
    const filterOn = (field: string) => model.filters?.find((f) => at(f.field) === at(field));
    const header = (column: number) => {
      const node = parseFormula(source.reference(column, true));
      return node.t === 'ref' ? node.ref : null;
    };
    return {
      name: pivot.name,
      get locked() { return isLocked(); },
      fields: source.columns,
      formula: (field) => {
        const cell = header(at(field))?.start;
        if (!cell) return columnFormula(source.name, field);
        return `=${sheetPrefix(header(at(field))!.sheet ?? '')}${coordToRef(cell).replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2')}`;
      },
      field: (formula) => this._fieldOf(formula, source, header),
      values: (field) => {
        const present = new Set(this._distinct(remainingItemsFormula(model, source, field)).map(itemKey));
        return this._items(source, at(field)).map(({ value, text }) => ({ key: itemKey(value), text, hasRows: present.has(itemKey(value)) }));
      },
      selected: (field) => {
        const filter = filterOn(field);
        if (!filter) return null;
        const named = new Set([...filter.items.map(itemKey), ...(filter.blanks ? [itemKey(null)] : [])]);
        return filter.exclude ? new Set(this._items(source, at(field)).map(({ value }) => itemKey(value)).filter((key) => !named.has(key))) : named;
      },
      result: () => this._slicedResult(sheet, pivot),
      select: (field, keep, by) => this._slice(sheet, pivot, { model, source }, field, keep, by),
    };
  }

  /** The column a slicer's formula means: `=Sales[Region]`, or the cell of its header. */
  private _fieldOf(formula: string, source: PivotSource, header: (column: number) => { sheet?: string; start: CellCoord } | null): string | null {
    const named = columnOfFormula(formula);
    if (named) return foldCase(named.table) === foldCase(source.name) ? (source.columns.find((c) => sameField(c, named.column)) ?? null) : null;
    const node = parseFormula(formula.slice(1));
    if (node.t !== 'ref') return null;
    const { sheet, start } = node.ref;
    return (
      source.columns.find((_, i) => {
        const cell = header(i);
        return cell !== null && cell.start.row === start.row && cell.start.col === start.col && foldCase(cell.sheet ?? '') === foldCase(sheet ?? '');
      }) ?? null
    );
  }

  /** What a pivot table shows after a slicer changed it, also when it has no room or nothing is left. */
  private _slicedResult(sheet: SheetView, { name, cell }: SheetPivot): string {
    const key = `${cell.row}:${cell.col}`;
    const needs = this._host.computed.blockedSpill(key, sheet.name);
    const room = needs && roomProblem(this._host.view, sheet, cell, needs, (c) => c.row === cell.row && c.col === cell.col);
    if (room && 'cell' in room) return this._t('blocked', { name, ref: coordToRef(room.cell) });
    if (this._host.view.shown(sheet.id, cell)?.text === '#CALC!') return this._problem({ problem: 'nothingLeft' });
    const { l10n } = this._host;
    return l10n.t(l10n.strings.slicers.pivotChanged, { name });
  }

  /** Keep some values of a field: its filter in the formula, naming those left out when they are fewer. */
  private _slice(sheet: SheetView, pivot: SheetPivot, { model, source }: { model: PivotModel; source: PivotSource }, field: string, keep: ReadonlySet<string> | null, by: 'user' | 'programmatic'): boolean {
    const { l10n } = this._host;
    if (by === 'user') {
      if (this._host.readOnly) return this._host.refuse() && false;
      if (this._host.isCellLocked(sheet.id, pivot.cell)) {
        this._host.announce(l10n.t(l10n.strings.slicers.sheetProtected, { sheet: sheet.name, name: pivot.name }));
        return false;
      }
    }
    const column = columnOf(source, field);
    const filters = (model.filters ?? []).filter((f) => columnOf(source, f.field) !== column);
    if (keep) {
      const all = this._items(source, column).map(({ value }) => value);
      const exclude = keep.size > all.length / 2;
      const named = all.filter((value) => keep.has(itemKey(value)) !== exclude);
      const filter: PivotFilter = { field, items: named.filter((value) => value !== null) };
      if (named.includes(null)) filter.blanks = true;
      if (exclude) filter.exclude = true;
      if (named.length > 0) filters.push(filter);
    }
    const next = { ...model, filters };
    const formula = pivotProblem(next, source) ? '' : writePivot(next, source);
    const now = sheet.cell(`${pivot.cell.row}:${pivot.cell.col}`)?.rawValue;
    if (formula === now) return false;
    if (formula === '' || formula.length > MAX_FORMULA_LENGTH) {
      this._host.announce(this._t('notChanged'));
      return false;
    }
    if (by === 'user' && !this._allowed('change', sheet.name, pivot.name)) return false;
    return this._host.run(putPivot(this._host.view, sheet.id, pivot, formula), { source: by, stays: true });
  }

  // ─── The rows behind a number ─────────────────────────

  private _details(cell: CellCoord): { formula: string; source: PivotSource } | null {
    const place = this._place(cell);
    if (!place) return null;
    const { layout, row, col, anchor } = place;
    const line = layout.rows[row - layout.headerRows] as LayoutGroup | undefined;
    const column = layout.cols[col - layout.labelCols] as LayoutGroup | undefined;
    const read = line && column && this._read(this._sheet.cell(`${anchor.row}:${anchor.col}`)?.rawValue ?? '');
    if (!read) return null;
    const { model, source } = read;
    const named = (group: LayoutGroup, fields: PivotModel['rows']) =>
      fields.slice(0, group.depth).map((field, i) => ({ field, label: group.labels[i] as PivotItem }));
    return { formula: detailsFormula(model, source, [...named(line, model.rows), ...named(column, model.columns ?? [])]), source };
  }

  /** Show the rows behind the number in a cell on a new sheet: a formula, so they stay current. */
  showDetails(cell = this._host.selection.active): boolean {
    const details = this._details(cell);
    if (!details) {
      this._host.announce(this._t('noDetails'));
      return false;
    }
    const anchor = this._place(cell)!.anchor;
    if (!this._allowed('details', this._sheet.name, this._object(anchor)?.name ?? '')) return false;
    const { formula, source } = details;
    const size = this._sizeOf(formula);
    const formats = source.columns.map((_, i) => this._columnFormat(source, i).format);
    return this._host.addSheet({ name: this._t('detailsSheetName'), ...withHeadroom(size) }, 'user', (id) => {
      const rows = Math.min(size.rows, Math.floor(MAX_FORMATTED / Math.max(1, formats.length)));
      const cells = formats.flatMap((format, col) =>
        format ? Array.from({ length: Math.max(0, rows - 1) }, (_, i) => ({ key: `${i + 1}:${col}`, format: { numberFormat: format } })) : []
      );
      const sheet = this._host.view.sheet(id)!.name;
      this._host.run(writeCells(id, [{ key: '0:0', value: formula }, ...cells]), { announce: this._t('detailsShown', { sheet, count: size.rows - 1 }) });
    });
  }

  // ─── Dialog ───────────────────────────────────────────

  private _problem(wrong: PivotProblem | { problem: keyof PivotStrings['problems'] }, params?: MessageParams): string {
    const { l10n } = this._host;
    return l10n.t(l10n.strings.pivot.problems[wrong.problem], 'field' in wrong ? { field: wrong.field } : params);
  }

  private _target(text: string): { sheet: SheetView; cell: CellCoord } | null {
    try {
      const node = parseFormula(text.trim());
      if (node.t !== 'ref' || node.ref.kind !== 'cell') return null;
      const sheet = node.ref.sheet === undefined ? this._sheet : this._sheetNamed(node.ref.sheet);
      const { row, col } = node.ref.start;
      return sheet && row < sheet.rows && col < sheet.cols ? { sheet, cell: { row, col } } : null;
    } catch {
      return null;
    }
  }

  /** What is wrong with a draft, and what it gives. */
  private _check(draft: PivotDraft, existing: CellCoord | null): PivotDraftCheck {
    const source = this._source(draft.model.source);
    if (typeof source === 'string') return { problem: this._problem({ problem: source }), field: 'pivot-source' };
    const wrong = pivotProblem(draft.model, source);
    if (wrong) return { problem: this._problem(wrong), field: CORRECT_AT[wrong.problem] };
    const model = this._withCaptions(draft.model);
    const formula = writePivot(model, source);
    const result = this._host.computed.evaluateArray(formula, this._sheet.name, { blanks: true });
    if (typeof result === 'string') {
      const empty = result === '#CALC!' && model.filters !== undefined && model.filters.length > 0;
      return { formula, problem: empty ? this._problem({ problem: 'nothingLeft' }) : this._problem({ problem: 'failed' }, { error: result }), field: empty ? 'area-filters' : undefined };
    }
    const preview = this._preview(result, this._formats(model, source));
    const tooLong = tooLongText(this._host.l10n, ['pivot-name', draft.name.trim(), MAX_PIVOT_NAME]);
    if (tooLong) return { formula, preview, problem: tooLong.text, field: tooLong.field };
    if (draft.newSheet && !existing) return { formula, preview };
    const target = existing ? { sheet: this._sheet, cell: existing } : this._target(draft.cell);
    const field = existing ? undefined : 'pivot-cell';
    if (!target) return { formula, preview, problem: this._problem({ problem: 'badCell' }), field };
    const { sheet, cell } = target;
    if (!existing && sheet.objects().pivots.length >= PIVOTS.limit) return { formula, preview, problem: this._problem({ problem: 'tooMany' }), field };
    if (this._covers(source, sheet, cell, result)) return { formula, preview, problem: this._problem({ problem: 'inSource' }), field };
    const own = (c: CellCoord) => {
      if (!existing) return false;
      if (c.row === cell.row && c.col === cell.col) return true;
      const at = this._place(c, sheet)?.anchor;
      return at !== undefined && at.row === cell.row && at.col === cell.col;
    };
    const room = roomProblem(this._host.view, sheet, cell, result, own);
    if (!room) return { formula, preview };
    if ('cell' in room) return { formula, preview, problem: this._problem({ problem: 'inTheWay' }, { ref: coordToRef(room.cell) }), field };
    const needed = { rows: this._t('rowCount', { count: room.rows }), columns: this._t('columnCount', { count: room.cols }) };
    return { formula, preview, problem: this._problem({ problem: 'noFit' }, needed), field, space: sheet.id === this._sheet.id ? room : undefined };
  }

  /** Whether a pivot table would be over its own data. */
  private _covers(source: PivotSource, sheet: SheetView, cell: CellCoord, { rows, cols }: { rows: number; cols: number }): boolean {
    const table = sheet.objects().tables.find((t) => foldCase(t.name) === foldCase(source.name));
    let data = table?.range;
    if (!table) {
      const node = parseFormula(source.name);
      if (node.t !== 'ref' || foldCase(node.ref.sheet ?? '') !== foldCase(sheet.name)) return false;
      data = { start: node.ref.start, end: node.ref.end };
    }
    const end = { row: cell.row + rows - 1, col: cell.col + cols - 1 };
    return inRange(data!, cell.row, cell.col) || (cell.row <= data!.end.row && end.row >= data!.start.row && cell.col <= data!.end.col && end.col >= data!.start.col);
  }

  private _preview(result: RangeValue, formats: SpillFormats): PivotDraftCheck['preview'] {
    const layout = result.layout!;
    const rows = Array.from({ length: Math.min(result.rows, PREVIEW.rows) }, (_, row) =>
      Array.from({ length: Math.min(result.cols, PREVIEW.cols) }, (_, col) => this._value(result.get(row, col), layoutFormat(layout, formats, row, col)))
    );
    return { rows, headerRows: layout.headerRows, labelCols: layout.labelCols, size: { rows: result.rows, cols: result.cols } };
  }

  /** The distinct values of a source's column, ascending. */
  private _items(source: PivotSource, column: number): Array<{ value: PivotItem | null; text: string }> {
    const { format } = this._columnFormat(source, column);
    return this._distinct(`=SORT(UNIQUE(${source.reference(column, false)}))`).map((value) => ({ value, text: value === null ? '' : this._value(value, format) }));
  }

  private _distinct(formula: string): Array<PivotItem | null> {
    const values = this._host.computed.evaluateArray(formula, this._sheet.name, { blanks: true });
    if (typeof values === 'string') return [];
    return values.values
      .slice(0, MAX_ITEMS)
      .filter((value) => typeof value !== 'object')
      .map((value) => (value === undefined || value === '' ? null : (value as PivotItem)));
  }

  private _tools(existing: HeldPlace | null): PivotTools {
    return {
      source: (text) => {
        const source = this._source(text);
        if (typeof source === 'string') return this._problem({ problem: source });
        return { name: source.name, columns: source.columns.map((name, i) => ({ name, type: this._columnFormat(source, i).type })) };
      },
      items: (text, field) => {
        const source = this._source(text);
        const column = typeof source === 'string' ? -1 : columnOf(source, field);
        if (typeof source === 'string' || column < 0) return [];
        return this._items(source, column);
      },
      caption: (summary, field) => this._caption(summary, field),
      check: (draft) => this._check(draft, existing && existing.cell),
    };
  }

  /** What a new pivot table starts with: the data around the active cell. */
  private _start(): PivotDraft {
    const { active, range } = this._host.selection;
    const sheet = this._sheet;
    const table = sheet.objects().tables.find((t) => inRange(t.range, active.row, active.col));
    const single = range.start.row === range.end.row;
    const cells = single ? filledBlock(sheet, active) : range;
    const ref = `${sheetPrefix(sheet.name)}${coordToRef(cells.start)}:${coordToRef(cells.end)}`;
    const free = Math.min(cells.end.col + 2, sheet.cols - 1);
    return {
      name: this._nextName(),
      model: { source: table?.name ?? ref, rows: [], columns: [], values: [], filters: [] },
      newSheet: !this._host.locked,
      cell: `${coordToRef({ row: cells.start.row, col: free })}`,
      styled: true,
    };
  }

  /** Create a pivot table, or change the one around a cell (default: the active cell). */
  openDialog(cell: CellCoord | null = this._host.selection.active): Promise<boolean> {
    const existing = cell && this._anchorAt(cell);
    if (this._host.readOnly && !existing) {
      this._host.refuse();
      return Promise.resolve(false);
    }
    const sheet = this._sheet;
    const info = existing && this._info(sheet, existing);
    let start = this._start();
    if (info) {
      const model = info.model ?? { source: this._sourceIn(info.formula) ?? start.model.source, rows: [], values: [] };
      start = { ...start, model, name: info.options?.name ?? this._nextName(), newSheet: false, styled: info.options?.style !== 'none' };
    }
    const place = existing && this._host.hold({ start: existing, end: existing });
    const tools = this._tools(place);
    let status = '';
    let problem: FormProblem | null = null;
    return this._host.openDialog({
      about: place ?? undefined,
      selector: 'y11n-pivot-dialog',
      load: () => import('../../components/y11n-pivot-dialog.js'),
      render: () => html`<y11n-pivot-dialog
        .l10n=${this._host.l10n}
        .start=${start}
        .tools=${tools}
        .existing=${info !== null}
        .handmade=${info && !info.model ? info.formula : null}
        .readOnly=${info ? this._host.locked : this._host.readOnly}
        .status=${status}
        .problem=${problem}
        @pivot-save=${(e: CustomEvent<PivotDraft>) => {
          const now = place && this._info(this._sheet, place.cell);
          const outcome = now ? this._change(now, e.detail) : place ? this._t('notChanged') : this._create(e.detail);
          if (outcome === null) this._host.closeDialog();
          else {
            problem = { text: outcome };
            this._host.requestUpdate();
          }
        }}
        @pivot-space=${(e: CustomEvent<{ rows: number; cols: number }>) => {
          this._addSpace(e.detail, () => {
            status = this._t('spaceAdded');
            this._host.requestUpdate();
          });
        }}
        @dialog-close=${() => this._host.closeDialog()}
      ></y11n-pivot-dialog>`,
    });
  }

  /** The table a formula written by hand is about, to start again with. */
  private _sourceIn(formula: string): string | null {
    for (const sheet of this._host.view.sheets()) {
      for (const { name } of sheet.objects().tables) if (foldCase(formula).includes(`${foldCase(name)}[`)) return name;
    }
    return null;
  }

  /** Create a pivot table as chosen in the dialog; what is wrong with it, or null. */
  private _create(draft: PivotDraft): string | null {
    const { problem, formula, preview } = this._check(draft, null);
    if (problem || !formula || !preview) return problem ?? this._t('notChanged');
    const source = this._source(draft.model.source) as PivotSource;
    const model = this._withCaptions(draft.model);
    const target = draft.newSheet ? null : this._target(draft.cell);
    const name = draft.name.trim() || this._nextName();
    if (!draft.newSheet && this._host.refuse()) return this._t('notChanged');
    if (!this._allowed('create', target?.sheet.name ?? '', name)) return this._t('notChanged');
    const formats = this._formats(model, source);
    const put = (sheet: string, cell: CellCoord) => {
      const pivot: SheetPivot = {
        id: this._host.newId(),
        name,
        cell,
        valueFormats: [...formats.valueFormats],
        labelFormats: [...formats.labelFormats],
        style: draft.styled ? 'pivot' : 'none',
      };
      const ref = `${sheetPrefix(this._host.view.sheet(sheet)?.name ?? '')}${coordToRef(cell)}`;
      return this._host.run(putPivot(this._host.view, sheet, pivot, formula), {
        announce: this._t('created', { name, ref }),
        done: () => this._host.select(sheet, { start: cell, end: cell }),
      });
    };
    if (target) return put(target.sheet.id, target.cell) ? null : this._t('notChanged');
    const size = withHeadroom(preview.size);
    return this._host.addSheet({ name: this._t('sheetName'), ...size }, 'user', (id) => void put(id, { row: 0, col: 0 }))
      ? null
      : this._problem({ problem: 'noSheets' });
  }

  /** Change a pivot table as chosen in the dialog; what is wrong with it, or null. */
  private _change(info: PivotInfo, draft: PivotDraft): string | null {
    const { problem, formula } = this._check(draft, info.cell);
    if (problem || !formula) return problem ?? this._t('notChanged');
    const sheet = this._sheet;
    const source = this._source(draft.model.source) as PivotSource;
    const pivot = this._changed(sheet, info, this._withCaptions(draft.model), source, { name: draft.name.trim() || undefined, style: draft.styled ? 'pivot' : 'none' });
    if (formula === info.formula && jsonEqual(pivot, this._object(info.cell))) return null;
    if (this._host.refuse() || !this._allowed('change', sheet.name, pivot.name)) return this._t('notChanged');
    const announce = this._t('changed', { name: pivot.name });
    return this._host.run(putPivot(this._host.view, sheet.id, pivot, formula), { announce }) ? null : this._t('notChanged');
  }
}

/** What a slicer knows a value by. Texts are the same whatever their case, as in the formula. */
const itemKey = (value: PivotItem | null): string => (value === null ? '' : `${typeof value}:${foldCase(String(value))}`);

const join = (parts: string[]): string | undefined => parts.filter(Boolean).join(', ') || undefined;

function withHeadroom({ rows, cols }: { rows: number; cols: number }): { rows: number; cols: number } {
  return { rows: rows + HEADROOM.rows, cols: cols + HEADROOM.cols };
}

/** The look of pivot tables: weight and rules, which forced colours keep. */
export const pivotStyles = css`
  .ls-cell.ls-pivot-header,
  .ls-cell.ls-pivot-subtotal,
  .ls-cell.ls-pivot-grand-row,
  .ls-cell.ls-pivot-grand-col { font-weight: 700; }
  .ls-cell.ls-pivot-header { background-color: var(--ls-pivot-header-bg, var(--ls-header-bg, #f3f3f3)); }
  .ls-cell.ls-pivot-rule { border-bottom: 2px solid var(--ls-pivot-rule, currentColor); }
  .ls-cell.ls-pivot-subtotal { border-top: 1px solid var(--ls-pivot-rule, currentColor); }
  .ls-cell.ls-pivot-header.ls-pivot-subtotal { border-top: 0; }
  .ls-cell.ls-pivot-grand-row { border-top: 3px double var(--ls-pivot-rule, currentColor); }
  .ls-cell.ls-pivot-grand-col { border-left: 1px solid var(--ls-pivot-rule, currentColor); }
  .ls-cell.ls-pivot-header[aria-selected='true'] { box-shadow: inset 0 0 0 100vmax var(--_selection-bg); }

  @media (forced-colors: active) {
    .ls-cell.ls-pivot-rule { border-bottom-color: CanvasText; }
    .ls-cell.ls-pivot-subtotal,
    .ls-cell.ls-pivot-grand-row { border-top-color: CanvasText; }
    .ls-cell.ls-pivot-grand-col { border-left-color: CanvasText; }
  }
`;
