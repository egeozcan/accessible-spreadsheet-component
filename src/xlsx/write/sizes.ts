/** Writes the sizes of rows and columns, and which are hidden. */
import { type AttributeValues, attributes, element } from './xml.js';
import { DEFAULT_WIDTH, MAX_WIDTH } from '../sizes.js';
import { MAX_HEIGHT, USUAL_HEIGHT, pixelsToHeight } from './units.js';
import { pixelsToWidth } from '../units.js';
import type { SheetWriting } from './sheet.js';

export async function writeSizes(target: SheetWriting): Promise<void> {
  const { pace } = target.book;
  const { colWidths = {}, rowHeights = {}, defaultColWidth, defaultRowHeight, hiddenCols = [], hiddenRows = [], cols } = target.sheet;
  const widthFor = (px: number, col?: number): number => {
    const width = pixelsToWidth(px);
    if (width > MAX_WIDTH) target.add('column-widths', col === undefined ? {} : { row: 0, col });
    return Math.min(MAX_WIDTH, width);
  };
  const heightFor = (px: number, row?: number): number => {
    const height = pixelsToHeight(px);
    if (height > MAX_HEIGHT) target.add('row-heights', row === undefined ? {} : { row, col: 0 });
    return Math.min(MAX_HEIGHT, height);
  };
  const usual = defaultColWidth === undefined ? DEFAULT_WIDTH : widthFor(defaultColWidth);
  target.element(
    'sheetFormatPr',
    element('sheetFormatPr', {
      defaultColWidth: usual,
      defaultRowHeight: defaultRowHeight === undefined ? USUAL_HEIGHT : heightFor(defaultRowHeight),
      customHeight: defaultRowHeight === undefined ? undefined : true,
    })
  );

  // Neighbours that are alike are one element
  let xml = '';
  let from = 0;
  let last = '';
  let hidden = 0;
  for (let col = 0; col <= cols; col++) {
    if (pace.step()) await pace.pause();
    // Bound: once over them for all columns
    while (hidden < hiddenCols.length && hiddenCols[hidden][1] < col) hidden++;
    const px = colWidths[col];
    const isHidden = hidden < hiddenCols.length && hiddenCols[hidden][0] <= col;
    const width = px === undefined ? usual : widthFor(px, col);
    const attrs = col === cols || (px === undefined && !isHidden) ? '' : attributes({ width, hidden: isHidden || undefined, customWidth: px !== undefined || undefined });
    if (attrs === last) continue;
    if (last) xml += target.text(`<col${attributes({ min: from + 1, max: col })}${last}/>`);
    from = col;
    last = attrs;
  }
  if (xml) target.element('cols', `<cols>${xml}</cols>`);

  const shared: AttributeValues = { hidden: true };
  await pace.each(hiddenRows, async ([first, end]) => {
    for (let row = first; row <= end; row++) {
      if (pace.step()) await pace.pause();
      if (!target.rows.has(row)) target.row(row, shared);
    }
  });
  await pace.each(Object.entries(rowHeights), ([key, px]) => {
    const row = Number(key);
    target.row(row, { ...target.rows.get(row), ht: heightFor(px, row), customHeight: true });
  });
}
