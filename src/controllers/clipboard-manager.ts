import {
  type CellCoord,
  type CellData,
  type CellFormat,
  type GridData,
  type SelectionRange,
  type SheetMerge,
  cellKey,
  parseKey,
} from '../types.js';
import { parseDelimited, quoteDelimitedField } from '../utils/delimited.js';
import { shiftFormulaReferences } from '../utils/references.js';
import type { CopiedMerge } from '../merges/writes.js';
import { arrayToFormula } from '../utils/list.js';
import { RangeIndex } from '../objects/range-index.js';
import { literalFor } from '../utils/literal.js';
import { lineBreaks, plainBreaks } from '../utils/line-breaks.js';
import { randomUuid } from '../utils/ids.js';
import { formatToStyle, sanitizeFormat, styleReader, takeStyles } from './clipboard-format.js';

/** Chrome's option of `read()`; other browsers ignore it. */
type UnsanitizedClipboard = { read(options: { unsanitized: string[] }): Promise<ClipboardItems> };

/** Maps the index of a pasted row to the grid row it goes to (-1 drops it). */
export type RowMapper = (index: number) => number;

/** Every row of a range, ascending. */
function rangeRows(range: SelectionRange): number[] {
  const rows: number[] = [];
  for (let r = range.start.row; r <= range.end.row; r++) rows.push(r);
  return rows;
}

/** A single cell update produced by a paste operation. */
export interface PasteUpdate {
  /** Cell key in `"row:col"` format */
  id: string;
  /** Raw value to write to the cell */
  value: string;
  /** Optional format to apply (from HTML or internal paste) */
  format?: CellFormat;
}

/** Options for `ClipboardManager.paste()`. */
export interface PasteOptions {
  /**
   * Paste values instead of formulas: formulas copied from this grid paste
   * as the values they had when copied. Formats are still returned; callers
   * that paste values only drop them.
   */
  values?: boolean;
  /** Swap rows and columns: the first copied row becomes the first column. */
  transpose?: boolean;
  /** Source formulas actually cleared by Cut (a map: as they are now), checked after the async clipboard read. */
  movedFormulas?: () => ReadonlySet<string> | ReadonlyMap<string, string> | undefined;
  /** Told for each cell of a copy made here where it goes */
  placed?: (from: CellCoord, to: CellCoord) => void;
  /** Told for each merged cell that is pasted which cells it is to be, and which one it is a copy of when it was copied here */
  merged?: (range: SelectionRange, from?: SheetMerge) => void;
}

/** A merged cell among the rows and columns that are copied, counted from the first ones. */
interface TableSpan {
  row: number;
  col: number;
  rows: number;
  cols: number;
  merge?: SheetMerge;
}

/** The cells as merged ones are shown: the first copied cell of a merge has its content, those it covers have none. */
function asShown(data: GridData, merges: readonly CopiedMerge[]): GridData {
  if (merges.length === 0) return data;
  const shown: GridData = new Map(data);
  for (const { at, rows, cols, merge } of merges) {
    const { start, end } = merge.range;
    const content = data.get(cellKey(start.row, start.col));
    if (at.row !== start.row && content) {
      const { rawValue } = content;
      shown.set(cellKey(at.row, at.col), {
        ...content,
        rawValue: rawValue.startsWith('=') ? shiftFormulaReferences(rawValue, at.row - start.row, 0) : rawValue,
      });
    }
    if (rows * cols > data.size) {
      for (const key of data.keys()) {
        const { row, col } = parseKey(key);
        if (row >= start.row && row <= end.row && col >= start.col && col <= end.col) blank(shown, key, at);
      }
    } else {
      for (let row = start.row; row <= end.row; row++) for (let col = start.col; col <= end.col; col++) blank(shown, cellKey(row, col), at);
    }
  }
  return shown;
}

function blank(cells: GridData, key: string, except: CellCoord): void {
  const cell = cells.get(key);
  if (cell && cell.displayValue !== '' && key !== cellKey(except.row, except.col)) cells.set(key, { rawValue: '', displayValue: '', type: 'text', format: cell.format });
}

/** The text of a table cell with its line breaks: `<br>`, not those the source is wrapped with. */
function shownText(cell: Element): string {
  // A run of space with a line break in it is one space
  const wrapped = (space: string) => (/[\r\n]/.test(space) ? ' ' : space);
  const text = (node: Node): string => {
    if (node instanceof Element) return node.tagName === 'BR' ? '\n' : Array.from(node.childNodes, text).join('');
    return node.nodeType === Node.TEXT_NODE ? (node.nodeValue ?? '').replace(/[ \t\r\n\f]+/g, wrapped) : '';
  };
  return text(cell).replace(/ ?\n ?/g, '\n');
}

/** Swap the rows and columns of a ragged 2-D array, padding short rows with `empty`. */
function transposeRows<T>(rows: T[][], empty: () => T): T[][] {
  const width = rows.reduce((w, r) => Math.max(w, r.length), 0);
  return Array.from({ length: width }, (_, c) => rows.map((r) => (c < r.length ? r[c] : empty())));
}

/**
 * ClipboardManager - Handles copy, cut, and paste operations
 * using the system clipboard API with TSV and HTML table formats.
 */
/**
 * What to write into a cell so it holds what `cell` computed (or what was
 * spilled into it): several values as an array constant, anything else as a literal.
 */
export function computedLiteral(
  key: string,
  cell: CellData,
  valueOf?: (key: string, cell: CellData) => string
): string {
  if (cell.array) return arrayToFormula(cell.array);
  return literalFor(valueOf ? valueOf(key, cell) : cell.displayValue, cell.type);
}

export class ClipboardManager {
  /** Source range and data from the last internal copy/cut, used for reference adjustment on paste */
  private _copySourceRange: SelectionRange | null = null;
  /** The rows of `_copySourceRange` that were copied; null for all of them */
  private _copySourceRows: number[] | null = null;
  private _copySourceData: GridData | null = null;
  private _copySourceMerges: TableSpan[] = [];
  /** Computed values of the copied formula cells, for pasting values */
  private _copySourceValues: Map<string, string> | null = null;
  /** What a `paste` event brought along with Ctrl+V: it is there when the page may not read the clipboard itself */
  given: { html: string; text: string } | null = null;
  /** The last paste had nothing to go by, since the clipboard can't be read */
  unreadable = false;
  /** The TSV text we last wrote to the clipboard, used to detect external overwrites */
  private _lastWrittenText: string | null = null;
  /** Distinguish a cut from another clipboard entry with the very same displayed text. */
  private _cutMarker: string | null = null;
  /**
   * The text a cell shows the reader, written as `text/plain` and `<td>` text
   * so other spreadsheets in the reader's language read it (null: the
   * canonical `displayValue`). Cells whose raw value differs from it carry
   * the raw value in `data-raw`, so a paste into a grid stays exact.
   */
  textOf: ((key: string, cell: CellData) => string) | null = null;
  /**
   * What to store for a value pasted from outside, written in the reader's
   * locale (null: as it is). Excel's `x:num` is used when present.
   */
  readExternal: ((text: string) => string) | null = null;
  /** Convert external choice labels to stored text. Undefined means ordinary clipboard input. */
  readLabel: ((key: string, text: string) => string | undefined) | null = null;
  /** The merged cells of the sheet among some rows of a range, which a copy has too. */
  mergesOf: ((range: SelectionRange, rows: readonly number[]) => CopiedMerge[]) | null = null;

  /**
   * Copy the selected range to the system clipboard.
   * Writes two formats: `text/html` (table with inline styles and data-format attributes)
   * and `text/plain` (TSV). Falls back to text-only if ClipboardItem API is unavailable.
   *
   * @param data - The grid data to read cell values from
   * @param range - The rectangular range to copy
   * @param rows - The rows of the range to copy, ascending (default: all of
   *   them). Rows left out (e.g. hidden by a filter) are skipped, so the copy
   *   holds the remaining rows next to each other.
   * @param valueOf - The computed, unformatted value of a formula cell, kept
   *   so a later values-only paste can paste it (default: its display value)
   */
  async copy(
    data: GridData,
    range: SelectionRange,
    rows?: number[],
    valueOf?: (key: string, cell: CellData) => string
  ): Promise<void> {
    await this._write(data, range, rows, valueOf, false);
  }

  private async _write(
    cells: GridData,
    range: SelectionRange,
    rows: number[] | undefined,
    valueOf: ((key: string, cell: CellData) => string) | undefined,
    cut: boolean
  ): Promise<boolean> {
    this._copySourceRange = range;
    const copied = rows ?? rangeRows(range);
    this._copySourceRows = rows ?? null;
    const merges = this.mergesOf?.(range, copied) ?? [];
    const data = asShown(cells, merges);
    const spans = merges.map(({ at, rows, cols, merge }) => ({ row: copied.indexOf(at.row), col: at.col - range.start.col, rows, cols, merge }));
    this._copySourceMerges = spans;
    // Snapshot only the cells in the range so later mutations (e.g. cut) don't invalidate the data
    const snapshot: GridData = new Map();
    const values = new Map<string, string>();
    for (const r of copied) {
      for (let c = range.start.col; c <= range.end.col; c++) {
        const key = cellKey(r, c);
        const cell = data.get(key);
        if (cell && cell.spilledFrom !== undefined && cell.rawValue === '') {
          const { spilledFrom: _spilledFrom, ...rest } = cell;
          const value = computedLiteral(key, cell, valueOf);
          const [anchorRow, anchorCol] = cell.spilledFrom.split(':').map(Number);
          if (copied.includes(anchorRow) && anchorCol >= range.start.col && anchorCol <= range.end.col) {
            // Copied together with its formula: a paste leaves the cell to the formula, which
            // spills again; a values-only paste writes the value it had
            snapshot.set(key, { ...rest, rawValue: '' });
            values.set(key, value);
          } else {
            // On its own, a value spilled into the cell by another cell's formula is copied as a plain value
            snapshot.set(key, { ...rest, rawValue: value });
            values.set(key, value);
          }
        } else if (cell) {
          snapshot.set(key, { ...cell });
          if (cell.rawValue.startsWith('=')) {
            values.set(key, computedLiteral(key, cell, valueOf));
          }
        }
      }
    }
    this._copySourceData = snapshot;
    this._copySourceValues = values;
    const tsv = this.serializeRange(data, range, copied);
    this._lastWrittenText = tsv;
    this._cutMarker = cut ? randomUuid() : null;
    const htmlStr = this._serializeRangeAsHTML(data, range, copied, valueOf, spans);

    try {
      // Try writing both HTML and plain text using ClipboardItem
      const htmlBlob = new Blob([htmlStr], { type: 'text/html' });
      const textBlob = new Blob([tsv], { type: 'text/plain' });
      const item = new ClipboardItem({
        'text/html': htmlBlob,
        'text/plain': textBlob,
      });
      await navigator.clipboard.write([item]);
    } catch {
      // Fall back to text-only clipboard write
      if (this._copySourceData !== snapshot) return false;
      this._cutMarker = null;
      try {
        await navigator.clipboard.writeText(tsv);
      } catch {
        if (this._copySourceData !== snapshot) return false;
        // Copy can still use the in-memory snapshot with clipboard access
        // denied. A cut must never clear the source after a failed write.
        if (!this._fallbackCopy(tsv) && cut) {
          this._forgetCopy();
          return false;
        }
      }
    }
    return this._copySourceData === snapshot;
  }

  /**
   * Cut: copy to clipboard and return the cell keys that should be cleared by the caller.
   *
   * @param data - The grid data to read cell values from
   * @param range - The rectangular range to cut
   * @param rows - The rows of the range to cut (default: all), as for `copy()`
   * @param valueOf - As for `copy()`
   * @returns Cell keys (in `"row:col"` format), or none if the write failed or was superseded
   */
  async cut(
    data: GridData,
    range: SelectionRange,
    rows?: number[],
    valueOf?: (key: string, cell: CellData) => string
  ): Promise<string[]> {
    const cutRows = rows ?? rangeRows(range);
    const written = await this._write(data, range, cutRows, valueOf, true);
    if (!written) return [];
    const keys: string[] = [];
    for (const r of cutRows) {
      for (let c = range.start.col; c <= range.end.col; c++) {
        keys.push(cellKey(r, c));
      }
    }
    return keys;
  }

  private _forgetCopy(): void {
    this._copySourceRange = null;
    this._copySourceRows = null;
    this._copySourceData = null;
    this._copySourceMerges = [];
    this._copySourceValues = null;
    this._lastWrittenText = null;
    this._cutMarker = null;
  }

  /** What the `paste` event brought. It comes after the key press, which a refused read can be faster than; from a button or a menu there is none. */
  private async _givenByEvent(): Promise<{ html: string; text: string } | null> {
    if (!this.given) await new Promise((resolve) => setTimeout(resolve));
    return this.given;
  }

  private async _matchesClipboard(): Promise<boolean> {
    const marker = this._cutMarker;
    if (marker && navigator.clipboard?.read) {
      try {
        const [item] = await navigator.clipboard.read();
        if (!item?.types.includes('text/html')) return false;
        const html = await item.getType('text/html');
        return (await html.text()).includes(marker);
      } catch {
        // Some browsers allow only text reads.
      }
    }
    let currentText: string;
    try {
      currentText = await navigator.clipboard.readText();
    } catch {
      const given = await this._givenByEvent();
      // Nothing says what is on the clipboard: assume internal data is still valid
      if (!given) return true;
      if (marker) return given.html.includes(marker);
      currentText = given.text;
    }
    // Some platforms rewrite \n as \r\n
    const normalize = (t: string | null) => t?.replace(/\r\n?/g, '\n');
    return normalize(currentText) === normalize(this._lastWrittenText);
  }

  /**
   * Read from the system clipboard and return cell updates for pasting.
   * Priority chain: internal copy data (with formula reference adjustment)
   * -> HTML table -> plain text TSV.
   *
   * @param targetRow - 0-indexed row of the top-left paste destination
   * @param targetCol - 0-indexed column of the top-left paste destination
   * @param maxRows - Grid row count (for bounds clamping)
   * @param maxCols - Grid column count (for bounds clamping)
   * @param rowFor - The grid row the `i`-th pasted row goes to, or -1 to drop
   *   it (default: `targetRow + i`). Lets a paste skip rows hidden by a filter.
   *   With `transpose`, `i` counts the pasted (transposed) rows.
   * @param options - Paste values instead of formulas, or transpose
   * @returns Array of cell updates to apply, or null if clipboard is empty/inaccessible
   */
  async paste(
    targetRow: number,
    targetCol: number,
    maxRows: number,
    maxCols: number,
    rowFor?: RowMapper,
    options: PasteOptions = {}
  ): Promise<PasteUpdate[] | null> {
    const toRow = rowFor ?? ((i: number) => targetRow + i);
    this.unreadable = false;
    // Try internal paste with formula reference adjustment, but only if
    // the system clipboard still contains what we wrote (i.e. the user
    // hasn't copied something from an external app since the last copy).
    if (this._copySourceRange && this._copySourceData) {
      const snapshot = this._copySourceData;
      const matches = await this._matchesClipboard();
      if (snapshot !== this._copySourceData) return null;
      if (matches) return this._pasteInternal(targetRow, targetCol, maxRows, maxCols, toRow, options);
      this._forgetCopy();
    }

    const fromHtml = (htmlText: string): PasteUpdate[] | null => {
      const readLabel = this.readLabel;
      // HTML parsing sees source coordinates. Text handling depends on
      // the destination after transposition and skipping filtered rows.
      const spans: TableSpan[] = [];
      const parsed = this.parseHTMLTableWithFormat(
        htmlText,
        options.values,
        readLabel
          ? (r, c, text) => readLabel(cellKey(toRow(options.transpose ? c : r), targetCol + (options.transpose ? r : c)), text)
          : undefined,
        spans,
        // More of it has no place
        options.transpose ? { rows: maxCols - targetCol, cols: maxRows } : { rows: maxRows, cols: maxCols - targetCol }
      );
      if (!parsed) return null;
      this._placeMerges(spans, toRow, targetCol, maxRows, maxCols, options);
      const rows = options.transpose ? transposeRows(parsed, () => ({ value: '' })) : parsed;
      return this._applyParsedRowsWithFormat(rows, targetCol, maxRows, maxCols, toRow);
    };

    // Try reading HTML from clipboard first
    try {
      // As it was written, where the browser can: with Excel's style sheet and number formats. It is only parsed, never shown
      const items = await (navigator.clipboard as UnsanitizedClipboard).read({ unsanitized: ['text/html'] });
      for (const item of items) {
        if (item.types.includes('text/html')) {
          const blob = await item.getType('text/html');
          const pasted = fromHtml(await blob.text());
          if (pasted) return pasted;
        }
      }
    } catch {
      // clipboard.read() not available or denied; fall through to text
    }

    // Fall back to plain text / TSV
    let text: string;
    try {
      text = await navigator.clipboard.readText();
    } catch {
      const given = await this._givenByEvent();
      if (!given) {
        this.unreadable = true;
        return null;
      }
      const pasted = given.html && fromHtml(given.html);
      if (pasted) return pasted;
      text = given.text;
    }

    return this.parseTSV(text, targetRow, targetCol, maxRows, maxCols, toRow, options.transpose);
  }

  /**
   * Paste using internally stored copy data with formula reference adjustment.
   * Returns null if no internal data is available.
   */
  private _pasteInternal(
    targetRow: number,
    targetCol: number,
    maxRows: number,
    maxCols: number,
    rowFor: RowMapper = (i) => targetRow + i,
    options: PasteOptions = {}
  ): PasteUpdate[] | null {
    const srcRange = this._copySourceRange;
    const srcData = this._copySourceData;
    if (!srcRange || !srcData) return null;

    const srcRows = this._copySourceRows ?? rangeRows(srcRange);
    const moved = options.movedFormulas?.();
    const updates: PasteUpdate[] = [];

    srcRows.forEach((r, i) => {
      for (let c = srcRange.start.col; c <= srcRange.end.col; c++) {
        const j = c - srcRange.start.col;
        // Transposed, the i-th copied row becomes the i-th pasted column
        const newRow = rowFor(options.transpose ? j : i);
        const newCol = targetCol + (options.transpose ? i : j);
        if (newRow < 0 || newRow >= maxRows || newCol >= maxCols) continue;

        const key = cellKey(r, c);
        const cell = srcData.get(key);
        let value = cell?.rawValue ?? '';

        if (options.values && this._copySourceValues?.has(key)) {
          // What a formula showed (or spilled into this cell) when it was copied
          value = this._copySourceValues.get(key)!;
        } else if (value.startsWith('=')) {
          if (options.values) {
            value = cell?.displayValue ?? '';
          } else if (moved?.has(key)) {
            if ('get' in moved) value = moved.get(key)!;
          } else {
            // Each cell shifts its references by how far it actually moved,
            // which differs per row when copied or pasted rows skip hidden ones
            value = this.adjustFormulaReferences(value, newRow - r, newCol - c);
          }
        }

        options.placed?.({ row: r, col: c }, { row: newRow, col: newCol });
        const update: PasteUpdate = { id: cellKey(newRow, newCol), value };
        if (cell?.format) {
          update.format = { ...cell.format };
        }
        updates.push(update);
      }
    });
    this._placeMerges(this._copySourceMerges, rowFor, targetCol, maxRows, maxCols, options);

    return updates;
  }

  /** Tell where pasted merged cells go, as far as the sheet has room for them. */
  private _placeMerges(
    spans: readonly TableSpan[],
    rowFor: RowMapper,
    targetCol: number,
    maxRows: number,
    maxCols: number,
    { merged, transpose }: PasteOptions
  ): void {
    if (!merged) return;
    for (const span of spans) {
      const { row, col, rows, cols } = transpose ? { row: span.col, col: span.row, rows: span.cols, cols: span.rows } : span;
      const targets = Array.from({ length: rows }, (_, i) => rowFor(row + i)).filter((r) => r >= 0 && r < maxRows);
      const start = { row: targets[0], col: targetCol + col };
      const end = { row: targets[targets.length - 1], col: Math.min(targetCol + col + cols, maxCols) - 1 };
      if (targets.length === 0 || end.col < start.col || (start.row === end.row && start.col === end.col)) continue;
      merged({ start, end }, span.merge);
    }
  }

  /**
   * Parse an HTML string and extract table data with format information.
   * Prefers data-format (lossless) over inline styles (best-effort).
   *
   * `colspan`/`rowspan` are honoured the way Excel and Google Sheets write
   * merged ranges: the value lands in the merge's top-left slot and the other
   * slots it covers become empty cells, so later values keep their columns.
   * Which these are goes into `spans`.
   *
   * @param room - Rows and columns that are read; the rest is left out
   */
  parseHTMLTableWithFormat(
    html: string,
    values = false,
    readLabel?: (row: number, col: number, text: string) => string | undefined,
    spans: TableSpan[] = [],
    room = { rows: Infinity, cols: Infinity }
  ): Array<Array<{ value: string; format?: CellFormat }>> | null {
    const parser = new DOMParser();
    const { rest, css } = takeStyles(html);
    const doc = parser.parseFromString(rest, 'text/html');
    const table = doc.querySelector('table');
    if (!table) return null;

    const formatOf = styleReader(css);
    type ParsedCell = { value: string; format?: CellFormat };
    // `table.rows` / `tr.cells` skip rows and cells of nested tables
    const trElements = Array.from(table.rows).slice(0, room.rows);
    const grid: ParsedCell[][] = trElements.map(() => []);
    let cellCount = 0;
    // Formats whose font is in a style of their own cell
    const ownFonts: CellFormat[] = [];

    for (let r = 0; r < trElements.length; r++) {
      const row = grid[r];
      let col = 0;
      for (const el of Array.from(trElements[r].cells)) {
        // Skip slots already covered by a rowspan from a row above
        while (row[col]) col++;
        if (col >= room.cols) break;

        // data-raw holds the cell's formula; pasting values takes the shown text instead
        const raw = el.getAttribute('data-raw');
        const label = shownText(el);
        const exact = readLabel?.(r, col, label);
        const text = exact ?? label.trim();
        // data-spilled marks a value its (also copied) formula spills again; only a values paste writes it
        const spilled = el.hasAttribute('data-spilled') && !values;
        // data-value is the unformatted value behind a formula or a spilled cell
        const computed = el.getAttribute('data-value');
        let plain = computed ?? text;
        if (computed === null && this.readExternal && exact === undefined) {
          // From outside, in the reader's locale; Excel writes the number behind the text in x:num
          const xNum = el.getAttribute('x:num');
          plain = xNum && Number.isFinite(Number(xNum)) ? String(Number(xNum)) : this.readExternal(text);
        }
        const value = spilled ? '' : raw !== null && !(values && raw.startsWith('=')) ? raw : plain;

        // Try lossless data-format first, then parse inline styles
        let format: CellFormat | undefined;
        const dataFormat = el.getAttribute('data-format');
        if (dataFormat) {
          try {
            format = this._sanitizeFormat(JSON.parse(dataFormat));
          } catch {
            // Invalid JSON, ignore
          }
        }
        if (!format) {
          // Excel's formats are classes; a style of the cell's own goes before them
          const own = el.getAttribute('style') ?? '';
          format = formatOf(el.classList, own);
          if (format?.fontFamily !== undefined && /font-family/i.test(own)) ownFonts.push(format);
        }

        // The DOM clamps colSpan to 1..1000 and rowSpan to 0..65534;
        // rowspan="0" means "to the end of the table".
        const colSpan = Math.min(Math.max(1, el.colSpan), room.cols - col);
        const rowSpan = el.rowSpan === 0 ? trElements.length - r : Math.min(el.rowSpan, trElements.length - r);
        if (colSpan > 1 || rowSpan > 1) spans.push({ row: r, col, rows: Math.max(1, rowSpan), cols: colSpan });
        for (let dr = 0; dr < Math.max(1, rowSpan); dr++) {
          for (let dc = 0; dc < colSpan; dc++) {
            grid[r + dr][col + dc] = dr === 0 && dc === 0 ? { value, format } : { value: '' };
          }
        }
        col += colSpan;
        cellCount++;
      }
    }

    if (cellCount === 0) return null;
    // The same font in every cell is the default of the program it is from, which some browsers write into each
    if (cellCount > 1 && ownFonts.length === cellCount && ownFonts.every(({ fontFamily }) => fontFamily === ownFonts[0].fontFamily)) {
      for (const format of ownFonts) delete format.fontFamily;
    }
    // Fill holes left by ragged rows next to a rowspan, so every slot is a cell
    return grid.map((row) => Array.from(row, (cell) => cell ?? { value: '' }));
  }

  /**
   * Convert format-aware parsed rows into PasteUpdate array.
   */
  private _applyParsedRowsWithFormat(
    rows: Array<Array<{ value: string; format?: CellFormat }>>,
    targetCol: number,
    maxRows: number,
    maxCols: number,
    rowFor: RowMapper
  ): PasteUpdate[] {
    const updates: PasteUpdate[] = [];
    for (let r = 0; r < rows.length; r++) {
      const row = rowFor(r);
      for (let c = 0; c < rows[r].length; c++) {
        const col = targetCol + c;
        if (row >= 0 && row < maxRows && col < maxCols) {
          const { value, format } = rows[r][c];
          const update: PasteUpdate = { id: cellKey(row, col), value };
          if (format) update.format = format;
          updates.push(update);
        }
      }
    }
    return updates;
  }

  /**
   * Parse a TSV string and generate cell updates.
   * Handles RFC 4180-style quoting: fields containing tabs, newlines, or
   * double-quotes are wrapped in double-quotes, with internal quotes escaped
   * as `""`. This is the format Excel and Google Sheets use on the clipboard.
   *
   * @param text - The TSV text to parse
   * @param targetRow - 0-indexed row of the top-left paste destination
   * @param targetCol - 0-indexed column of the top-left paste destination
   * @param maxRows - Grid row count (for bounds clamping)
   * @param maxCols - Grid column count (for bounds clamping)
   * @param rowFor - The grid row the `i`-th pasted row goes to, or -1 to drop it
   * @param transpose - Swap rows and columns before mapping and reading each target
   * @returns Array of cell updates with keys and values
   */
  parseTSV(
    text: string,
    targetRow: number,
    targetCol: number,
    maxRows: number,
    maxCols: number,
    rowFor: RowMapper = (i) => targetRow + i,
    transpose = false
  ): Array<{ id: string; value: string }> {
    const parsed = parseDelimited(text, '\t');
    const rows = transpose ? transposeRows(parsed, () => '') : parsed;
    const updates: Array<{ id: string; value: string }> = [];

    for (let r = 0; r < rows.length; r++) {
      const cells = rows[r];
      const row = rowFor(r);
      for (let c = 0; c < cells.length; c++) {
        const col = targetCol + c;
        if (row >= 0 && row < maxRows && col < maxCols) {
          const id = cellKey(row, col);
          const value = this.readLabel?.(id, cells[c]) ?? this.readExternal?.(cells[c]) ?? cells[c];
          updates.push({ id, value });
        }
      }
    }

    return updates;
  }

  // ─── Reference Adjustment ─────────────────────────

  /**
   * Adjust cell references in a formula by the given row/col offset.
   * Absolute references (`$A$1`) are not adjusted.
   * Mixed references (`$A1`, `A$1`) only adjust the non-absolute component.
   * References inside string literals are left untouched.
   *
   * @param formula - The formula string (must start with "=")
   * @param rowOffset - Number of rows to shift relative references
   * @param colOffset - Number of columns to shift relative references
   * @returns The adjusted formula string, with `#REF!` for out-of-bounds refs
   */
  adjustFormulaReferences(formula: string, rowOffset: number, colOffset: number): string {
    return shiftFormulaReferences(formula, rowOffset, colOffset);
  }

  // ─── Serialization ──────────────────────────────────

  private serializeRange(data: GridData, range: SelectionRange, rows = rangeRows(range)): string {
    const lines: string[] = [];

    for (const r of rows) {
      const cols: string[] = [];
      for (let c = range.start.col; c <= range.end.col; c++) {
        const key = cellKey(r, c);
        const cell = data.get(key);
        const val = cell ? (this.textOf ? this.textOf(key, cell) : cell.displayValue) : '';
        cols.push(quoteDelimitedField(val, '\t'));
      }
      lines.push(cols.join('\t'));
    }

    return lines.join('\n');
  }

  /**
   * Convert a selection range to an HTML table string.
   * Includes inline styles for visual formatting and data-format for lossless round-trip.
   */
  private _serializeRangeAsHTML(
    data: GridData,
    range: SelectionRange,
    rowList = rangeRows(range),
    valueOf?: (key: string, cell: CellData) => string,
    spans: readonly TableSpan[] = []
  ): string {
    const rows: string[] = [];
    // A merge is one cell as large as it is, and those it covers are none
    const merged = new Map(spans.map((span) => [`${span.row}:${span.col}`, span]));
    const covered = new RangeIndex(spans.map(({ row, col, rows: h, cols: w }) => ({ start: { row, col }, end: { row: row + h - 1, col: col + w - 1 } })));

    for (const [i, r] of rowList.entries()) {
      const cells: string[] = [];
      for (let c = range.start.col; c <= range.end.col; c++) {
        const span = merged.get(`${i}:${c - range.start.col}`);
        if (!span && covered.at(i, c - range.start.col) >= 0) continue;
        const key = cellKey(r, c);
        const cell = data.get(key);
        const value = cell ? (this.textOf ? this.textOf(key, cell) : cell.displayValue) : '';
        const rawValue = cell?.rawValue ?? '';
        const attrs: string[] = [];
        if (span && span.cols > 1) attrs.push(`colspan="${span.cols}"`);
        if (span && span.rows > 1) attrs.push(`rowspan="${span.rows}"`);

        // Also when the shown text would read back as something else in the reader's locale
        if (rawValue && (rawValue !== value || lineBreaks(value) > 0 || (this.readExternal && this.readExternal(value) !== rawValue))) {
          attrs.push(`data-raw="${this._escapeHTML(rawValue)}"`);
        }
        // What a formula computed, or what was spilled into the cell, without its
        // number format: what a paste of values (or of a spilled value alone) writes
        if (cell && valueOf && (rawValue.startsWith('=') || (rawValue === '' && cell.spilledFrom !== undefined))) {
          const plain = computedLiteral(key, cell, valueOf);
          if (plain !== value || lineBreaks(value) > 0) attrs.push(`data-value="${this._escapeHTML(plain)}"`);
        }
        // A value spilled by a formula that is copied too: a paste into another
        // spreadsheet leaves the cell to that formula
        if (cell?.spilledFrom !== undefined && rawValue === '') {
          const [anchorRow, anchorCol] = cell.spilledFrom.split(':').map(Number);
          if (rowList.includes(anchorRow) && anchorCol >= range.start.col && anchorCol <= range.end.col) {
            attrs.push('data-spilled="true"');
          }
        }

        if (cell?.format) {
          const inlineStyle = this._formatToInlineStyle(cell.format);
          if (inlineStyle) {
            attrs.push(`style="${this._escapeHTML(inlineStyle)}"`);
          }
          attrs.push(`data-format="${this._escapeHTML(JSON.stringify(cell.format))}"`);
        }

        const attrStr = attrs.length > 0 ? ' ' + attrs.join(' ') : '';
        cells.push(`<td${attrStr}>${plainBreaks(this._escapeHTML(value)).replace(/\n/g, '<br>')}</td>`);
      }
      rows.push(`<tr>${cells.join('')}</tr>`);
    }

    const marker = this._cutMarker ? ` data-y11n-cut="${this._cutMarker}"` : '';
    return `<table${marker}>${rows.join('')}</table>`;
  }

  private _formatToInlineStyle(format: CellFormat): string {
    return formatToStyle(format);
  }

  private _sanitizeFormat(raw: unknown): CellFormat | undefined {
    return sanitizeFormat(raw);
  }

  /** Escape special HTML characters */
  private _escapeHTML(str: string): string {
    return str
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  // ─── Fallback ───────────────────────────────────────

  /** @deprecated Uses document.execCommand('copy') which is deprecated. Only used as a fallback when the Clipboard API is unavailable. */
  private _fallbackCopy(text: string): boolean {
    console.warn('y11n-spreadsheet: Clipboard API unavailable, using deprecated execCommand fallback.');
    const textarea = document.createElement('textarea');
    textarea.value = text;
    textarea.style.position = 'fixed';
    textarea.style.left = '-9999px';
    document.body.appendChild(textarea);
    textarea.select();
    try {
      return document.execCommand('copy');
    } catch {
      return false;
    } finally {
      document.body.removeChild(textarea);
    }
  }
}
