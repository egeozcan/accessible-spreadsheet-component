/**
 * Reads the sizes of rows and columns, and which are hidden. Only heights
 * set by hand are heights here: the others follow from the cells, there and
 * here.
 */
import { MAX_COLS } from '../../engine/parser.js';
import { type LineRange, fitLines, linesOf, normalizeLines, removeLines } from '../../utils/line-ranges.js';
import { DEFAULT_WIDTH, MAX_WIDTH, USUAL_DIGITS } from '../sizes.js';
import { GRID_COLUMN, GRID_ROW, digitsToPixels, pointsToPixels, widthToPixels } from '../units.js';
import type { SheetPart, SheetReading } from './sheet.js';
import { COST } from '../budget.js';
import { type XmlAttributes, boolAttr, children, indexAttr, numberAttr } from './xml.js';

const isDefault = (width: number) => Math.abs(width - DEFAULT_WIDTH) < 1e-4;
/** A size as the grid can have it, in px */
const size = (px: number) => Math.min(100_000, Math.max(1, px));

interface Sizes {
  /** Elements for columns, which wait for the number of columns: one may be for all 16,384 */
  cols: XmlAttributes[];
  heights: Map<number, number>;
  /** The rows the file names, where it hides all others */
  named: Set<number> | null;
  /** The digits Excel makes columns wide for, in a sheet that doesn't say how wide they are */
  digits: number | null;
}

const sizesOf = new WeakMap<SheetReading, Sizes>();

function sizesFor(sheet: SheetReading): Sizes {
  let sizes = sizesOf.get(sheet);
  if (!sizes) sizesOf.set(sheet, (sizes = { cols: [], heights: new Map(), named: null, digits: USUAL_DIGITS }));
  return sizes;
}

function wholeStyle(sheet: SheetReading, index: string | undefined): void {
  const style = index === undefined ? undefined : sheet.book.styles.cell(indexAttr(index));
  if (style && (style.format || style.unlocked || style.issues.length > 0)) sheet.add('column-styles');
}

async function readColumns(sheet: SheetReading, cols: readonly XmlAttributes[], count: number): Promise<void> {
  const { out } = sheet;
  const widths: Record<string, number> = {};
  const hidden: LineRange[] = [];
  let next = 0;
  // Each column once, however many elements a file has for it
  const sorted = cols.map((attrs) => ({ attrs, first: (indexAttr(attrs.min) ?? 1) - 1, last: (indexAttr(attrs.max) ?? 0) - 1 })).sort((a, b) => a.first - b.first);
  await sheet.book.pace.each(sorted, ({ attrs, first, last }) => {
    const from = Math.max(first, next);
    const to = Math.min(last, count - 1);
    next = Math.max(next, last + 1);
    if (from > to) return;
    const width = numberAttr(attrs.width);
    if (boolAttr(attrs.hidden) || width === 0) hidden.push([from, to]);
    if (width === undefined || width <= 0) return;
    const px = size(widthToPixels(width));
    if (out.defaultColWidth === undefined ? isDefault(width) : px === out.defaultColWidth && !boolAttr(attrs.customWidth)) return;
    // Bound: each column of the sheet once, for all elements together
    for (let col = from; col <= to; col++) widths[col] = px;
  });
  if (Object.keys(widths).length > 0) out.colWidths = widths;
  if (hidden.length > 0) out.hiddenCols = normalizeLines(hidden);
}

async function readRows(sheet: SheetReading, { heights, named }: Sizes, count: number): Promise<void> {
  const { out, hiddenRows } = sheet;
  const most = sheet.book.limits.cellsPerSheet;
  const rows: Record<string, number> = {};
  let kept = 0;
  let left = 0;
  await sheet.book.pace.each(heights, ([row, px]) => {
    if (row >= count || kept >= most) left++;
    else {
      rows[row] = px;
      kept++;
    }
  });
  if (kept > 0) out.rowHeights = rows;
  if (left > 0) sheet.add('row-heights', { count: left });

  // Those a filter hides are taken out again by `applyFilters()`
  const own = linesOf([...hiddenRows].sort((a, b) => a - b));
  const others = named ? removeLines([[0, count - 1]], linesOf([...named].sort((a, b) => a - b))) : [];
  const lines = fitLines(normalizeLines([...own, ...others]), count);
  await sheet.book.pace.each(lines.splice(most), ([from, to]) => sheet.add('hidden-rows', { count: to - from + 1 }));
  if (lines.length > 0) out.hiddenRows = lines;
}

export const SIZES: SheetPart = {
  elements: ['sheetFormatPr', 'cols'],

  async read(node, sheet) {
    const sizes = sizesFor(sheet);
    if (node.name === 'sheetFormatPr') {
      const { baseColWidth, defaultColWidth, defaultRowHeight, customHeight, zeroHeight } = node.attrs;
      const width = numberAttr(defaultColWidth);
      const height = numberAttr(defaultRowHeight);
      if (width !== undefined && width > 0) {
        sizes.digits = null;
        if (!isDefault(width)) sheet.out.defaultColWidth = size(widthToPixels(width));
      } else sizes.digits = Math.min(indexAttr(baseColWidth) ?? USUAL_DIGITS, MAX_WIDTH);
      if (boolAttr(customHeight) && height !== undefined && height > 0) sheet.out.defaultRowHeight = size(pointsToPixels(height));
      if (boolAttr(zeroHeight)) sizes.named = new Set();
      return;
    }
    sizes.cols = children(node, 'col').map((c) => c.attrs);
    await sheet.book.pace.each(sizes.cols, ({ min, max, style, outlineLevel }) => {
      const first = (indexAttr(min) ?? 1) - 1;
      const count = Math.min(indexAttr(max) ?? first + 1, MAX_COLS) - first;
      if (count < 1) return;
      if (Number(outlineLevel ?? 0) > 0) sheet.add('outline', { count });
      wholeStyle(sheet, style);
    });
  },

  readRow(row, attrs, sheet) {
    const { ht, customHeight, hidden, outlineLevel, customFormat, s } = attrs;
    if (ht !== undefined || hidden !== undefined) {
      sheet.budget.spend(COST.item);
      const height = numberAttr(ht);
      if (boolAttr(hidden) || height === 0) sheet.hiddenRows.add(row);
      if (boolAttr(customHeight) && height !== undefined && height > 0) sizesFor(sheet).heights.set(row, size(pointsToPixels(height)));
    }
    const named = sizesOf.get(sheet)?.named;
    if (named) {
      sheet.budget.spend(COST.item / 2);
      named.add(row);
    }
    if (Number(outlineLevel ?? 0) > 0) sheet.add('outline');
    if (boolAttr(customFormat)) wholeStyle(sheet, s);
  },

  async finish(sheet) {
    const { rows, cols } = sheet.size();
    const sizes = sizesFor(sheet);
    if (sizes.digits !== null) sheet.out.defaultColWidth = digitsToPixels(sizes.digits);
    await readColumns(sheet, sizes.cols, cols);
    await readRows(sheet, sizes, rows);
  },
};

/** How large a row or column is where it is shown, 0 where the file hides it: what lies over the cells is placed by it. */
export function shownSizes(sheet: SheetReading): { width(col: number): number; height(row: number): number } {
  const { out, hiddenRows } = sheet;
  const { rows, cols } = sheet.size();
  const flags = (count: number, lines: readonly LineRange[]) => {
    const hidden = new Uint8Array(count);
    // Bound: each line once, here and for all rows, made for a sheet when its first drawing asks
    for (const [from, to] of lines) hidden.fill(1, from, to + 1);
    return hidden;
  };
  const noRow = flags(rows, out.hiddenRows ?? []);
  // Bound: the rows, once for a sheet
  for (const row of hiddenRows) if (row < rows) noRow[row] = 1;
  const noCol = flags(cols, out.hiddenCols ?? []);
  const { colWidths = {}, rowHeights = {}, defaultColWidth = GRID_COLUMN, defaultRowHeight = GRID_ROW } = out;
  return {
    width: (col) => (noCol[col] ? 0 : (colWidths[col] ?? defaultColWidth)),
    height: (row) => (noRow[row] ? 0 : (rowHeights[row] ?? defaultRowHeight)),
  };
}
