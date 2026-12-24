/** Writes sparklines, every cell and its source one by one. */
import { shiftFormulaReferences } from '../../utils/references.js';
import { coordToRef } from '../../types.js';
import { element } from '../xml.js';
import { referenceText } from '../references.js';
import { placeOfRanges } from '../memo.js';
import { DEFAULT_COLOR, EXTENSION, TYPES } from '../sparklines.js';
import { WORK } from '../budget.js';
import type { SheetWriting } from './sheet.js';
import { encodeXString, textElement } from './xml.js';
import { namesSource } from './rules.js';
import { cssToHex } from './colors.js';
import { NS } from './package.js';

export async function writeSparklines(target: SheetWriting): Promise<void> {
  const { sheet, book } = target;
  const cells = book.computed.chartCells(sheet.id);
  let xml = '';
  const { pace } = book;
  await pace.each(sheet.sparklines ?? [], async ({ id, range, source, type, markers, color, axis }) => {
    const { start, end } = range;
    let singles = '';
    let lost = 0;
    for (let row = start.row; row <= end.row; row++) {
      for (let col = start.col; col <= end.col; col++) {
        if (pace.step(WORK.cell + WORK.formula * source.length)) await pace.pause();
        const place = cells.referenceOf(shiftFormulaReferences(source, row - start.row, col - start.col));
        if (!place) lost++;
        else singles += target.text(element('x14:sparkline', {}, textElement('xm:f', encodeXString(referenceText(place, undefined, { row: false, col: false }))) + `<xm:sqref>${coordToRef({ row, col })}</xm:sqref>`));
      }
    }
    if (lost > 0) target.add('sparklines', { ...start, count: lost });
    if (singles === '') return;
    target.placed('sparklines', id, placeOfRanges([range]));
    if (namesSource(source)) target.add('fixed-sources', start);
    const read = color === undefined ? null : cssToHex(color);
    if (color !== undefined && !read?.solid) target.add('colors');
    const type14 = Object.keys(TYPES).find((key) => TYPES[key] === type);
    xml += element(
      'x14:sparklineGroup',
      {
        type: type === 'line' ? undefined : type14,
        displayEmptyCellsAs: 'gap',
        markers: markers || undefined,
        negative: type === 'winLoss' || undefined,
        minAxisType: axis === 'group' ? 'group' : undefined,
        maxAxisType: axis === 'group' ? 'group' : undefined,
      },
      element('x14:colorSeries', read ? { rgb: `FF${read.hex.toUpperCase()}` } : DEFAULT_COLOR) +
        element('x14:colorNegative', { rgb: 'FFD00000' }) +
        element('x14:sparklines', {}, singles)
    );
  });
  if (xml) target.extension(EXTENSION, element('x14:sparklineGroups', { 'xmlns:xm': NS.xm }, xml));
}
