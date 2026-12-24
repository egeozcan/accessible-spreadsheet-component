/** Writes widths of columns. */
import { element } from '../xml.js';
import { DEFAULT_WIDTH } from '../sizes.js';
import { pixelsToWidth } from '../units.js';
import type { SheetWriting } from './sheet.js';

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
