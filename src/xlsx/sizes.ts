/** Widths of columns, and what rows and columns say about themselves. */
import { MAX_COLS } from '../engine/parser.js';
import type { SheetPart, SheetReading } from './reading.js';
import { GRID_COLUMN, pixelsToWidth, widthToPixels } from './units.js';
import type { SheetWriting } from './writing.js';
import { type XmlAttributes, boolAttr, children, element, indexAttr, numberAttr } from './xml.js';

const DEFAULT_WIDTH = pixelsToWidth(GRID_COLUMN);
const isDefault = (width: number | undefined) => width !== undefined && Math.abs(width - DEFAULT_WIDTH) < 1e-4;

/** Column elements that wait for the number of columns: one may be for all 16,384. */
const waiting = new WeakMap<SheetReading, XmlAttributes[]>();

function wholeStyle(sheet: SheetReading, index: string | undefined): void {
  const style = index === undefined ? undefined : sheet.book.styles.cell(indexAttr(index));
  if (style && (style.format || style.unlocked || style.issues.length > 0)) sheet.add('column-styles');
}

export const SIZES: SheetPart = {
  elements: ['sheetFormatPr', 'cols'],

  read(node, sheet) {
    if (node.name === 'sheetFormatPr') {
      const width = numberAttr(node.attrs.defaultColWidth);
      if ((width !== undefined && !isDefault(width)) || boolAttr(node.attrs.customHeight) || boolAttr(node.attrs.zeroHeight)) sheet.add('default-sizes');
      return;
    }
    const cols = children(node, 'col').map((c) => c.attrs);
    waiting.set(sheet, cols);
    for (const { min, max, hidden, style, outlineLevel } of cols) {
      const first = (indexAttr(min) ?? 1) - 1;
      const count = Math.min(indexAttr(max) ?? first + 1, MAX_COLS) - first;
      if (count < 1) continue;
      if (boolAttr(hidden)) sheet.add('hidden-columns', { count });
      if (Number(outlineLevel ?? 0) > 0) sheet.add('outline', { count });
      wholeStyle(sheet, style);
    }
  },

  readRow(row, attrs, sheet) {
    if (boolAttr(attrs.customHeight) && attrs.ht !== undefined) sheet.add('row-heights');
    if (boolAttr(attrs.hidden)) sheet.hiddenRows.add(row);
    if (Number(attrs.outlineLevel ?? 0) > 0) sheet.add('outline');
    if (boolAttr(attrs.customFormat)) wholeStyle(sheet, attrs.s);
  },

  finish(sheet) {
    if (sheet.hiddenRows.size > 0) sheet.add('hidden-rows', { count: sheet.hiddenRows.size });
    const last = sheet.size().cols;
    const widths: Record<string, number> = {};
    for (const { min, max, width: given } of waiting.get(sheet) ?? []) {
      const width = numberAttr(given);
      if (width === undefined || width <= 0 || isDefault(width)) continue;
      const px = Math.max(1, widthToPixels(width));
      for (let col = (indexAttr(min) ?? 1) - 1; col < Math.min(indexAttr(max) ?? 0, last); col++) if (col >= 0) widths[col] = px;
    }
    if (Object.keys(widths).length > 0) sheet.out.colWidths = widths;
  },
};

export function writeSizes(target: SheetWriting): void {
  target.element('sheetFormatPr', element('sheetFormatPr', { defaultColWidth: DEFAULT_WIDTH, defaultRowHeight: 15 }));
  const widths = Object.entries(target.sheet.colWidths ?? {})
    .map(([col, px]): [number, number] => [Number(col), px])
    .sort((a, b) => a[0] - b[0]);
  let cols = '';
  for (let i = 0; i < widths.length; ) {
    const [first, px] = widths[i];
    let last = first;
    while (++i < widths.length && widths[i][0] === last + 1 && widths[i][1] === px) last++;
    cols += element('col', { min: first + 1, max: last + 1, width: pixelsToWidth(px), customWidth: true });
  }
  if (cols) target.element('cols', `<cols>${cols}</cols>`);
}
