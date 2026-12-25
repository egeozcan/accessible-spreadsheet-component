/** Tables in the grid: growing, calculated columns, headers, totals, their look, what is said about them and their commands. */
import { css, html } from 'lit';
import {
  type AddTableOptions,
  type BeforeTableChangeDetail,
  type CellCoord,
  type SelectionRange,
  type SheetSlicer,
  type SheetTable,
  type TableChanges,
  type TableInfo,
} from '../../types.js';
import type { FormProblem } from '../../components/modal.js';
import type { TableDialogSaveDetail } from '../../components/y11n-table-dialog.js';
import type { MessageParams } from '../../i18n/messages.js';
import type { TablesStrings } from '../../i18n/ns/tables.js';
import { formatStruct } from '../../engine/parser.js';
import { findObject, inRange, rangesOverlap, sameRange } from '../../objects/collection.js';
import { filledBlock } from '../../objects/region.js';
import type { SheetView } from '../../objects/command.js';
import { headerText, headerValue } from '../../tables/columns.js';
import {
  columnsOf,
  convertToRange,
  createTable,
  fillColumn,
  fillNewRows,
  growTable,
  growTableTo,
  renameColumns,
  renameTable,
  resizeProblem,
  resizeTable,
  setTotal,
  setTotalsRow,
  startsCalculatedColumn,
  styleTable,
  tableRangeProblem,
  totalsRowIsFree,
} from '../../tables/commands.js';
import { type SlicerSource, columnFormula, columnOfFormula, sameField } from '../../slicers/source.js';
import { qualifyStructs } from '../../tables/rewrite.js';
import { columnIndex } from '../../tables/structured-refs.js';
import { DEFAULT_TABLE_STYLE, TABLES, dataRows, headerAndData, isTableName, nextTableName, rowPart } from '../../tables/table.js';
import { TABLE_TOTALS, type TableTotal, totalOf } from '../../tables/totals.js';
import { rangeToA1 } from '../../utils/conditional-format.js';
import { jsonClone } from '../../utils/json.js';
import { listItemsOf } from '../../utils/list.js';
import type { Operation } from '../../collab/operation-types.js';
import type { StructureChange } from '../../utils/references.js';
import { type CellDecoration, type GridExtension, type MenuEntry, type ObjectsHost, type Step, type UserEdit, checkedObject } from '../objects-host.js';

type Text = Exclude<keyof TablesStrings, 'styles' | 'totalNames' | 'problems'>;

type Action = BeforeTableChangeDetail['action'];

export class TablesExtension implements GridExtension {
  /** The cell where the way to a table's commands was said: once, in full as long as that cell is active */
  private _hintedAt: string | null = null;

  constructor(private readonly _host: ObjectsHost) {}

  // ─── Reading ──────────────────────────────────────────

  private _t(key: Text, params?: MessageParams): string {
    const { l10n } = this._host;
    return l10n.t(l10n.strings.tables[key], params);
  }

  private _total(total: TableTotal | 'custom'): string {
    const { l10n } = this._host;
    return l10n.t(l10n.strings.tables.totalNames[total]);
  }

  private get _sheet(): SheetView {
    return this._host.sheet;
  }

  private _at(cell: CellCoord | null): SheetTable | undefined {
    if (!cell) return undefined;
    const { tables } = this._sheet.objects();
    return tables.length === 0 ? undefined : tables.find((t) => inRange(t.range, cell.row, cell.col));
  }

  private _column(table: SheetTable, col: number): string {
    return this._host.columns(table)[col - table.range.start.col] ?? '';
  }

  private _describeTotal(table: SheetTable, cell: CellCoord): string {
    const column = this._column(table, cell.col);
    const total = totalOf(table, column, this._sheet.cell(`${cell.row}:${cell.col}`)?.rawValue ?? '');
    return total === 'none' || total === 'custom'
      ? this._t('totalsCell', { column })
      : this._t('columnTotal', { column, total: this._total(total) });
  }

  // ─── What the grid shows and says ─────────────────────

  cell({ row, col }: CellCoord): CellDecoration | null {
    const table = this._at({ row, col });
    if (!table) return null;
    const { range, style } = table;
    const part = rowPart(table, row);
    const classes = ['ls-table', `ls-table-${style.name}`];
    if (part === 'header') classes.push('ls-table-header');
    else if (part === 'totals') classes.push('ls-table-totals');
    else {
      if (style.bandedRows && (row - range.start.row) % 2 === 0) classes.push('ls-table-band');
      if (style.bandedColumns && (col - range.start.col) % 2 === 1) classes.push('ls-table-band');
    }
    if ((style.firstColumn && col === range.start.col) || (style.lastColumn && col === range.end.col)) classes.push('ls-table-strong');
    if (row === range.start.row) classes.push('ls-table-top');
    if (row === range.end.row) classes.push('ls-table-bottom');
    if (col === range.start.col) classes.push('ls-table-left');
    if (col === range.end.col) classes.push('ls-table-right');
    const label =
      part === 'header'
        ? this._t('columnHeader', { name: table.name })
        : part === 'totals'
          ? this._describeTotal(table, { row, col })
          : undefined;
    return { classes: classes.join(' '), label };
  }

  announce(cell: CellCoord, previous: CellCoord | null): { before?: string; after?: string } | null {
    const table = this._at(cell);
    const from = this._at(previous);
    const key = `${cell.row}:${cell.col}`;
    if (this._hintedAt !== null && this._hintedAt !== key) this._hintedAt = '';
    if (!table) return from ? { before: this._t('left', { name: from.name }) } : null;
    const before: string[] = [];
    if (table !== from) {
      const { first, last } = dataRows(table);
      let entered = this._t('entered', {
        name: table.name,
        rows: this._t('rowCount', { count: last - first + 1 }),
        columns: this._t('columnCount', { count: table.range.end.col - table.range.start.col + 1 }),
      });
      this._hintedAt ??= key;
      if (this._hintedAt === key) entered += `, ${this._t('commandsHint')}`;
      before.push(entered);
    }
    const part = rowPart(table, cell.row);
    if (part === 'header') return { before: before[0], after: this._t('columnHeader', { name: table.name }) };
    if (part === 'totals') before.push(this._describeTotal(table, cell));
    else if (table !== from || previous!.col !== cell.col) before.push(this._column(table, cell.col));
    return { before: before.join('. ') };
  }

  names(ops: readonly Operation[]): string | null {
    const names = new Set(
      ops.flatMap((op) =>
        op.type === 'setTable' ? op.table.name : op.type === 'removeTable' ? op.was.name : op.type === 'renameTable' ? op.to : op.type === 'renameTableColumn' ? op.tableName : []
      )
    );
    return [...names].map((name) => this._t('menuLabel', { name })).join(', ') || null;
  }

  headings(cell: CellCoord): string[] | null {
    const table = this._at(cell);
    if (!table) return null;
    const { start } = table.range;
    const out: string[] = [];
    if (cell.row !== start.row) {
      out.push(this._column(table, cell.col));
      if (cell.col !== start.col) out.push(this._host.text({ row: cell.row, col: start.col }));
    }
    return out;
  }

  columnHeading(col: number): string | null {
    const table = this._at(this._host.selection.active);
    if (!table || col < table.range.start.col || col > table.range.end.col) return null;
    return this._host.isRowInView(table.range.start.row) ? null : this._column(table, col);
  }

  // ─── What typing does ─────────────────────────────────

  divert(edit: UserEdit): Step[] {
    const sheet = this._sheet;
    if (sheet.objects().tables.length === 0) return [];
    const renames = new Map<SheetTable, Array<{ from: string; to: string }>>();
    edit.deltas = edit.deltas.flatMap((delta) => {
      const [row, col] = delta.id.split(':').map(Number);
      const table = delta.after === delta.before ? undefined : sheet.objects().tables.find((t) => row === t.range.start.row && inRange(t.range, row, col));
      if (!table) return [delta];
      const from = this._column(table, col);
      let to = headerText({ rawValue: delta.after, format: delta.formatAfter });
      if (to === '' && delta.after !== '') to = this._host.evaluate(delta.after, { row, col });
      to ||= `Column${col - table.range.start.col + 1}`;
      // The name it has already, written out
      if (to === from) return [{ ...delta, after: headerValue(from) }];
      renames.set(table, [...(renames.get(table) ?? []), { from, to }]);
      // A pasted format stays; one that typing gave (15%) has become the name's text
      return edit.operation !== 'edit' && 'formatAfter' in delta ? [{ ...delta, after: delta.before }] : [];
    });
    return [...renames].flatMap(([table, names]) => {
      if (!this._allowed('rename-column', table)) return [];
      const [{ from }] = names;
      const at = this._host.columns(table).indexOf(from);
      // Read back afterwards: a name another column has got a number
      const announce = () => this._t('columnRenamed', { previous: from, name: this._host.columns(this._find(table.id)?.table ?? table)[at] ?? '' });
      return [{ command: renameColumns(sheet.id, table.id, names), announce: names.length === 1 ? announce : undefined }];
    });
  }

  committed(edit: UserEdit): Step[] {
    if (!this._host.autoExpand || this._host.locked || (edit.operation !== 'edit' && edit.operation !== 'paste' && edit.operation !== 'fill')) return [];
    const sheet = this._sheet;
    const { tables, merges } = sheet.objects();
    if (tables.length === 0) return [];
    const steps: Step[] = [];
    const written = new Set(edit.deltas.filter((d) => d.before === '' && d.after !== '').map((d) => d.id));
    /** Whether cells next to a table were just written, and hold nothing else */
    const joins = (cells: SelectionRange): boolean => {
      if (cells.end.row >= sheet.rows || cells.end.col >= sheet.cols) return false;
      if ([...tables, ...merges].some((other) => rangesOverlap(other.range, cells))) return false;
      let any = false;
      for (let row = cells.start.row; row <= cells.end.row; row++) {
        for (let col = cells.start.col; col <= cells.end.col; col++) {
          if (written.has(`${row}:${col}`)) any = true;
          else if ((sheet.cell(`${row}:${col}`)?.rawValue ?? '') !== '' || this._host.view.isSpill(sheet.id, { row, col })) return false;
        }
      }
      return any;
    };
    for (const table of written.size > 0 ? tables : []) {
      const { start, end } = table.range;
      let rows = 0;
      const below = (row: number) => ({ start: { row, col: start.col }, end: { row, col: end.col } });
      while (!table.totalsRow && joins(below(end.row + 1 + rows))) rows++;
      let cols = 0;
      const beside = (col: number) => ({ start: { row: start.row, col }, end: { row: end.row, col } });
      while (joins(beside(end.col + 1 + cols))) cols++;
      if (rows + cols === 0 || !this._allowed('grow', table)) continue;
      const announce =
        rows > 0 ? this._t('grewRows', { name: table.name, count: rows }) : this._t('grewColumns', { name: table.name, count: cols });
      steps.push({ command: growTableTo(sheet.id, table.id, { row: end.row + rows, col: end.col + cols }), announce });
      this._addFill(steps, edit, sheet, { ...table, range: { start, end: { row: end.row + rows, col: end.col + cols } } });
    }
    if (steps.length === 0) for (const table of tables) this._addFill(steps, edit, sheet, table);
    return steps;
  }

  /** A formula typed into an empty (or already calculated) column of a table fills it. */
  private _addFill(steps: Step[], edit: UserEdit, sheet: SheetView, table: SheetTable): void {
    if (edit.operation !== 'edit' || edit.deltas.length !== 1) return;
    const [{ id, before, after }] = edit.deltas;
    const [row, col] = id.split(':').map(Number);
    if (!after.startsWith('=') || listItemsOf(after) !== null || !inRange(table.range, row, col)) return;
    if (!startsCalculatedColumn(sheet, table, { row, col }, before) || !this._allowed('fill', table)) return;
    const column = this._column(table, col) || `Column${col - table.range.start.col + 1}`;
    steps.push({ command: fillColumn(sheet.id, { row, col }), announce: this._t('columnFilled', { column }) });
  }

  restructured(change: StructureChange, sheet: SheetView): Step[] {
    if (change.axis !== 'row' || change.kind !== 'insert') return [];
    return sheet
      .objects()
      .tables.filter((table) => {
        const { first, last } = dataRows(table);
        return change.index <= last && change.index + change.count > first && change.index > table.range.start.row;
      })
      .map((table) => ({ command: fillNewRows(sheet.id, table.id, change) }));
  }

  refuseStructure({ axis, kind, index, count }: StructureChange): string | null {
    if (axis !== 'row' || kind !== 'delete') return null;
    const last = index + count - 1;
    for (const table of this._sheet.objects().tables) {
      const { start, end } = table.range;
      const data = dataRows(table);
      const whole = index <= start.row && last >= end.row;
      const header = index <= start.row && last >= start.row;
      if (!whole && (header || (index <= data.first && last >= data.last))) return this._t('cannotDeletePart', { name: table.name });
    }
    return null;
  }

  dataRegion(cell: CellCoord): SelectionRange | null {
    const table = this._at(cell);
    return table ? headerAndData(table) : null;
  }

  interpret(formula: string, cell: CellCoord): string {
    if (!formula.includes('[')) return formula;
    let table = this._at(cell);
    // Right of a table: the cell joins it once it is written
    if (!table && cell.col > 0 && this._host.autoExpand) table = this._at({ row: cell.row, col: cell.col - 1 });
    return table ? qualifyStructs(formula, table.name) : formula;
  }

  reference(range: SelectionRange, from: CellCoord | null): string | null {
    const table = this._at(range.start);
    if (!table) return null;
    const { start, end } = range;
    const { first, last } = dataRows(table);
    const names = { from: this._column(table, start.col), to: this._column(table, end.col) };
    const single = start.row === end.row && start.col === end.col;
    if (single && from && this._at(from) === table && from.row === start.row && start.row >= first && start.row <= last) {
      return table.name + formatStruct({ items: ['row'], ...names });
    }
    if (start.row !== first || end.row !== last || end.col > table.range.end.col) return null;
    if (start.col === table.range.start.col && end.col === table.range.end.col) return table.name;
    return table.name + formatStruct({ items: [], ...names });
  }

  // ─── Commands ─────────────────────────────────────────

  menu(cell: CellCoord): { label: string; entries: MenuEntry[] } | null {
    const table = this._at(cell);
    if (!table) return null;
    const { locked } = this._host;
    const { id } = table;
    const column = this._column(table, cell.col);
    const total = rowPart(table, cell.row) === 'totals' ? totalOf(table, column, this._sheet.cell(`${cell.row}:${cell.col}`)?.rawValue ?? '') : null;
    return {
      label: this._t('menuLabel', { name: table.name }),
      entries: [
        { id: 'table-add-row', label: this._t('addRow'), disabled: locked, run: () => void this.addRow(id) },
        { id: 'table-totals', label: this._t('totalsRow'), checked: table.totalsRow, disabled: locked, run: () => void this._toggleTotals(id) },
        { id: 'table-filter', label: this._t('filterButtons'), checked: this._isFiltered(table), run: () => void this._setFilterButtons(id, !this._isFiltered(table)) },
        ...(total === null
          ? []
          : TABLE_TOTALS.map((t, i) => ({
              id: `table-total-${t}`,
              label: this._t('totalIs', { total: this._total(t) }),
              checked: t === total,
              separate: i === 0,
              disabled: locked,
              run: () => void this._runSteps(table, this._changes(this._sheet.id, table, { totals: { [column]: t } })),
            }))),
        { id: 'table-options', label: this._t('options'), separate: true, run: () => void this.openDialog() },
        { id: 'table-convert', label: this._t('convert'), disabled: locked, run: () => void this.remove(id, 'user') },
      ],
    };
  }

  insert(): MenuEntry[] {
    return [{ id: 'table', label: this._t('insert'), disabled: this._host.locked, run: () => void this.openDialog() }];
  }

  private _allowed(action: Action, table: Pick<SheetTable, 'name'>): boolean {
    return this._host.allowed('before-table-change', { action, sheet: this._sheet.name, table: table.name });
  }

  private _isFiltered(table: SheetTable): boolean {
    return this._sheet.isFiltered(table.id);
  }

  private _find(id: string): { sheet: SheetView; table: SheetTable } | null {
    for (const sheet of this._host.view.sheets()) {
      const table = findObject(sheet.objects().tables, id);
      if (table) return { sheet, table };
    }
    return null;
  }

  slicerSource(source: SheetSlicer['source']): SlicerSource | null {
    const table = 'table' in source ? this._find(source.table)?.table : undefined;
    const filter = table && this._host.tableFilter(table.id);
    if (!filter) return null;
    const fields = this._host.columns(table);
    const at = (field: string) => fields.indexOf(field);
    return {
      name: table.name,
      fields,
      get locked() { return filter.locked; },
      formula: (field) => columnFormula(table.name, field),
      field: (formula) => {
        const column = columnOfFormula(formula)?.column;
        return fields.find((f) => column !== undefined && sameField(f, column)) ?? null;
      },
      values: (field) => {
        const { values, labels, present } = filter.values(at(field));
        return values.map((value) => ({ key: value, text: labels.get(value) ?? value, hasRows: present.has(value) }));
      },
      selected: (field) => filter.kept(at(field)),
      result: () => {
        const { l10n } = this._host;
        return l10n.t(l10n.strings.slicers.rowsShown, { count: this._host.tableFilter(table.id)?.rowsShown() ?? 0 });
      },
      select: (field, keep, by) => filter.keep(at(field), keep, by),
    };
  }

  /** The tables of a sheet, with their columns. */
  list(sheet: SheetView): TableInfo[] {
    return sheet.objects().tables.map((table) => ({ ...jsonClone(table), columns: [...this._host.columns(table)] }));
  }

  private _nextName(): string {
    return nextTableName(this._t('namePrefix'), (name) => this._host.view.isNameTaken(name));
  }

  /** Make a table for the host. Returns its id. */
  add(sheet: SheetView, given: SelectionRange, options: AddTableOptions): string {
    const table = checkedObject(
      TABLES,
      { id: this._host.newId(), name: options.name ?? this._nextName(), range: given, totalsRow: false, style: { ...DEFAULT_TABLE_STYLE, ...options.style } },
      sheet,
      'addTable'
    );
    const { range } = table;
    const problem = tableRangeProblem(this._host.view, sheet.id, range);
    if (problem) throw new RangeError(`addTable: ${rangeToA1(range)} can't be a table (${problem})`);
    if (options.name !== undefined && this._host.view.isNameTaken(options.name)) throw new RangeError(`addTable: the name "${options.name}" is taken`);
    this._host.run(createTable(sheet.id, table), { source: 'programmatic' });
    return table.id;
  }

  /** Change a table for the host. */
  update(id: string, given: TableChanges): boolean {
    const found = this._find(id);
    if (!found) return false;
    const { sheet, table } = found;
    const checked = checkedObject(
      TABLES,
      { ...table, name: given.name ?? table.name, range: given.range ?? table.range, style: { ...table.style, ...given.style } },
      sheet,
      'updateTable'
    );
    const changes: TableChanges = { ...given, style: checked.style, range: given.range && checked.range };
    if (changes.name !== undefined && changes.name !== table.name) {
      if (changes.name.toLowerCase() !== table.name.toLowerCase() && this._host.view.isNameTaken(changes.name)) {
        throw new RangeError(`updateTable: the name "${changes.name}" is taken`);
      }
      if (this._host.renameConflict(table.name, changes.name)) {
        throw new RangeError(`updateTable: a formula that uses "${table.name}" has a variable "${changes.name}"`);
      }
    }
    if (changes.range) {
      const problem = resizeProblem(this._host.view, sheet.id, table, changes.range);
      if (problem) throw new RangeError(`updateTable: ${rangeToA1(changes.range)} can't be the table's range (${problem})`);
    }
    for (const [column, total] of Object.entries(changes.totals ?? {})) {
      if (!TABLE_TOTALS.includes(total)) throw new RangeError(`updateTable: "${String(total)}" is not one of ${TABLE_TOTALS.join(', ')}`);
      if (columnIndex(columnsOf(sheet, checked), column) < 0) throw new RangeError(`updateTable: the table has no column "${column}"`);
    }
    for (const { command } of this._changes(sheet.id, table, changes)) this._host.run(command, { source: 'programmatic' });
    return true;
  }

  /** The commands that make changes, in an order in which each can be made. */
  private _changes(sheet: string, table: SheetTable, changes: TableChanges): Array<Step & { action: Action }> {
    const { id } = table;
    const steps: Array<Step & { action: Action }> = [];
    const name = changes.name ?? table.name;
    if (name !== table.name) steps.push({ action: 'rename', command: renameTable(sheet, id, name), announce: this._t('renamed', { previous: table.name, name }) });
    if (changes.totalsRow === false && table.totalsRow) steps.push({ action: 'totals', command: setTotalsRow(sheet, id, false, ''), announce: this._t('totalsOff', { name }) });
    if (changes.range && !sameRange(changes.range, table.range)) {
      steps.push({ action: 'resize', command: resizeTable(sheet, id, changes.range), announce: this._t('resized', { name, ref: rangeToA1(changes.range) }) });
    }
    if (changes.style && Object.entries(changes.style).some(([key, value]) => table.style[key as keyof SheetTable['style']] !== value)) {
      steps.push({ action: 'style', command: styleTable(sheet, id, changes.style), announce: this._t('restyled', { name }) });
    }
    if (changes.totalsRow && !table.totalsRow) {
      steps.push({ action: 'totals', command: setTotalsRow(sheet, id, true, this._t('totalLabel')), announce: this._t('totalsOn', { name }) });
    }
    for (const [column, total] of Object.entries(changes.totals ?? {})) {
      steps.push({ action: 'totals', command: setTotal(sheet, id, column, total), announce: this._t('totalChanged', { column, total: this._total(total) }) });
    }
    return steps;
  }

  /** Run a user's steps, each once the one before it is done. */
  private _runSteps(table: SheetTable, steps: Array<Step & { action: Action }>): boolean {
    const [step, ...rest] = steps;
    if (!step) return true;
    if (!this._allowed(step.action, table)) return false;
    return this._host.run(step.command, { announce: step.announce, done: () => void this._runSteps(table, rest) });
  }

  /** Turn a table into plain cells. */
  remove(id: string, source: 'user' | 'programmatic'): boolean {
    const found = this._find(id);
    if (!found) return false;
    const { sheet, table } = found;
    if (source === 'user' && (this._host.refuse() || !this._allowed('convert', table))) return false;
    return this._host.run(convertToRange(sheet.id, id), { source, announce: source === 'user' ? this._t('converted', { name: table.name }) : undefined });
  }

  /** "Add row": below the last one when that is free, otherwise with a sheet row inserted for it. */
  addRow(id = this._at(this._host.selection.active)?.id): boolean {
    const sheet = this._sheet;
    const table = id === undefined ? undefined : findObject(sheet.objects().tables, id);
    if (!table || this._host.refuse() || !this._allowed('grow', table)) return false;
    const row = dataRows(table).last + 1;
    /** Its last row, which can be elsewhere once the server took it */
    const added = () => {
      const now = findObject(sheet.objects().tables, table.id) ?? table;
      return { row: dataRows(now).last, col: now.range.start.col };
    };
    const goTo = () => this._host.select(sheet.id, { start: added(), end: added() });
    if (!table.totalsRow && totalsRowIsFree(this._host.view, sheet, table)) {
      const grown = growTable(sheet.id, table.id, { rows: 1 });
      return this._host.run(grown, { announce: () => this._t('rowAdded', { row: added().row + 1, name: table.name }), done: goTo });
    }
    return this._insertRow(sheet, table, row, () => {
      // Above a totals row, the new row is in the table already
      if (!table.totalsRow) this._host.run(growTable(sheet.id, table.id, { rows: 1 }));
      goTo();
      this._host.announce(this._t('rowInserted', { row: added().row + 1, name: table.name }));
    });
  }

  /** Insert a sheet row for a table, unless it would go through another table. */
  private _insertRow(sheet: SheetView, table: SheetTable | null, row: number, done: () => void): boolean {
    const other = sheet.objects().tables.find((t) => t.id !== table?.id && row > t.range.start.row && row <= t.range.end.row);
    if (other) {
      this._host.announce(this._t('cannotAddRow', { name: other.name }));
      return false;
    }
    return this._host.insertCells('row', row, 1, done);
  }

  private _toggleTotals(id: string): boolean {
    const sheet = this._sheet;
    const table = findObject(sheet.objects().tables, id);
    if (!table || this._host.refuse()) return false;
    const steps = this._changes(sheet.id, table, { totalsRow: !table.totalsRow });
    if (table.totalsRow || totalsRowIsFree(this._host.view, sheet, table)) return this._runSteps(table, steps);
    // As Excel does, what is below moves down for it
    return this._insertRow(sheet, table, table.range.end.row + 1, () => void this._runSteps(table, steps));
  }

  private _setFilterButtons(id: string, on: boolean): boolean {
    const table = findObject(this._sheet.objects().tables, id);
    if (!table || this._isFiltered(table) === on) return false;
    return this._host.filterTable(id, on);
  }

  // ─── Dialog ───────────────────────────────────────────

  /** Create a table from the selection, or change the one the active cell is in. */
  openDialog(): Promise<boolean> {
    const { selection } = this._host;
    const id = this._at(selection.active)?.id;
    if (id === undefined && this._host.refuse()) return Promise.resolve(false);
    const single = sameRange(selection.range, { start: selection.active, end: selection.active });
    const range = single ? filledBlock(this._sheet, selection.active) : selection.range;
    const name = this._nextName();
    let problem: FormProblem | null = null;
    const save = (e: CustomEvent<TableDialogSaveDetail>) => {
      const outcome = id === undefined ? this._create(e.detail) : this._edit(id, e.detail);
      if (outcome === null) this._host.closeDialog();
      else {
        problem = outcome;
        this._host.requestUpdate();
      }
    };
    return this._host.openDialog({
      selector: 'y11n-table-dialog',
      load: () => import('../../components/y11n-table-dialog.js'),
      render: () => {
        const sheet = this._sheet;
        const table = id === undefined ? undefined : findObject(sheet.objects().tables, id);
        const totals = (table ? this._host.columns(table) : []).map((column, i) => ({
          column,
          total: table?.totalsRow ? totalOf(table, column, sheet.cell(`${table.range.end.row}:${table.range.start.col + i}`)?.rawValue ?? '') : ('none' as const),
        }));
        return html`<y11n-table-dialog
          .l10n=${this._host.l10n}
          .table=${table ?? null}
          .suggestion=${{ name, range }}
          .columns=${totals}
          .filtered=${table ? this._isFiltered(table) : false}
          .readOnly=${this._host.locked}
          .problem=${problem}
          @table-save=${save}
          @table-convert=${() => {
            if (id !== undefined && this.remove(id, 'user')) this._host.closeDialog();
          }}
          @dialog-close=${() => this._host.closeDialog()}
        ></y11n-table-dialog>`;
      },
    });
  }

  private _problem(key: keyof TablesStrings['problems'], cells: SelectionRange): string {
    const { l10n, merges } = this._host;
    const [merge] = key === 'merged' ? merges.intersecting(cells) : [];
    return l10n.t(l10n.strings.tables.problems[key], { ref: rangeToA1(merge?.range ?? cells) });
  }

  private _nameProblem(name: string, previous: string | null): string | null {
    if (!isTableName(name)) return this._t('badName');
    const own = previous !== null && previous.toLowerCase() === name.toLowerCase();
    if (!own && this._host.view.isNameTaken(name)) return this._t('nameTaken', { name });
    const conflict = previous !== null && previous !== name && this._host.renameConflict(previous, name);
    return conflict ? this._t('nameConflict', { conflict }) : null;
  }

  private _wrong(name: string | null, range: keyof TablesStrings['problems'] | null, cells: SelectionRange): FormProblem | null {
    if (name) return { field: 'table-name', text: name };
    return range && { field: 'table-range', text: this._problem(range, cells) };
  }

  /** Create a table as asked for in the dialog; what is wrong with it, or null. */
  private _create(detail: TableDialogSaveDetail): FormProblem | null {
    const sheet = this._sheet;
    const { name, range, style, filter, totalsRow, hasHeaders } = detail;
    // Without a header row the range is all data, and one row is inserted above it
    const problem = tableRangeProblem(this._host.view, sheet.id, hasHeaders ? range : { start: range.start, end: { row: Math.max(range.end.row, range.start.row + 1), col: range.end.col } });
    const wrong = this._wrong(this._nameProblem(name, null), problem, range);
    if (wrong) return wrong;
    const failed = { text: this._t('notChanged') };
    if (this._host.refuse() || !this._allowed('create', { name })) return failed;
    const id = this._host.newId();
    const make = (cells: SelectionRange) => {
      const table: SheetTable = { id, name, range: cells, totalsRow: false, style };
      const place = this._host.hold(cells);
      return this._host.run(createTable(sheet.id, table), {
        done: () => {
          // One sentence for all of it: each part would replace the one before
          const parts = [this._t('created', { name, ref: rangeToA1(place.range) })];
          if (filter) this._setFilterButtons(id, true);
          if (totalsRow && this._toggleTotals(id)) parts.push(this._t('totalsOn', { name }));
          this._host.announce(parts.join('. '));
          this._host.select(sheet.id, { start: place.cell, end: place.cell });
        },
      });
    };
    if (hasHeaders) return make(range) ? null : failed;
    const data = this._host.hold(range);
    const withHeader = () => ({ start: { row: data.cell.row - 1, col: data.cell.col }, end: data.range.end });
    return this._insertRow(sheet, null, range.start.row, () => void make(withHeader())) ? null : failed;
  }

  /** Change a table as asked for in the dialog; what is wrong with it, or null. */
  private _edit(id: string, detail: TableDialogSaveDetail): FormProblem | null {
    const sheet = this._sheet;
    const table = findObject(sheet.objects().tables, id);
    if (!table) return { text: this._t('notChanged') };
    const { name, range, style, filter, totals } = detail;
    const problem = sameRange(range, table.range) ? null : resizeProblem(this._host.view, sheet.id, table, range);
    const wrong = this._wrong(this._nameProblem(name, table.name), problem, range);
    if (wrong) return wrong;
    const failed = { text: this._t('notChanged') };
    if (this._host.refuse()) return failed;
    this._setFilterButtons(id, filter);
    const steps = this._changes(sheet.id, table, { name, range, style, totals: table.totalsRow ? totals : undefined });
    if (detail.totalsRow === table.totalsRow) return this._runSteps(table, steps) ? null : failed;
    if (table.totalsRow) steps.push(...this._changes(sheet.id, table, { totalsRow: false }));
    if (steps.length > 0 && !this._runSteps(table, steps)) return failed;
    return table.totalsRow || this._toggleTotals(id) ? null : failed;
  }

}

/**
 * The look of tables: one accent per style. Bands mix a little of it into
 * the cell background, so they fit any theme; a unit test checks the
 * contrast. With forced colours the bands go (they say nothing) and lines
 * tell header, totals and edges apart.
 */
export const tableStyles = css`
  .ls-table-blue { --_t: var(--ls-table-blue, #1f5fa8); }
  .ls-table-green { --_t: var(--ls-table-green, #2b6e3f); }
  .ls-table-orange { --_t: var(--ls-table-orange, #a04a08); }
  .ls-table-purple { --_t: var(--ls-table-purple, #6a3fa0); }
  .ls-table-grey { --_t: var(--ls-table-grey, #505a66); }
  .ls-table-plain { --_t: currentColor; }

  .ls-cell.ls-table-band { background-color: color-mix(in srgb, var(--_t) 12%, var(--_cell-bg)); }
  .ls-cell.ls-table-strong,
  .ls-cell.ls-table-header,
  .ls-cell.ls-table-totals { font-weight: 700; }
  .ls-cell.ls-table-header { background-color: var(--_t); color: var(--ls-table-header-color, #fff); }
  .ls-cell.ls-table-plain.ls-table-header { background-color: var(--_cell-bg); color: inherit; border-bottom: 2px solid var(--_t); }
  .ls-cell.ls-table-totals { border-top: 3px double var(--_t); }
  .ls-cell.ls-table-bottom { border-bottom: 1px solid var(--_t); }
  .ls-cell.ls-table-right { border-right: 1px solid var(--_t); }
  /* The selection tint goes over the table's own colours, as over a cell's fill */
  .ls-cell.ls-table-header[aria-selected='true'],
  .ls-cell.ls-table-band[aria-selected='true'] { box-shadow: inset 0 0 0 100vmax var(--_selection-bg); }

  .ls-col-name {
    margin-left: 4px;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
    font-weight: 400;
  }

  @media (forced-colors: active) {
    .ls-cell.ls-table-header { border-bottom: 2px solid CanvasText; }
    .ls-cell.ls-table-totals { border-top: 3px double CanvasText; }
    .ls-cell.ls-table-top { border-top: 1px solid CanvasText; }
    .ls-cell.ls-table-bottom { border-bottom: 1px solid CanvasText; }
    .ls-cell.ls-table-left { border-left: 1px solid CanvasText; }
    .ls-cell.ls-table-right { border-right: 1px solid CanvasText; }
  }
`;
