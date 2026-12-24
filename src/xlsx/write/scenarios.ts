/** Writes scenarios. In a file they fill in values: a formula of ours goes in as what it gives. */
import { coordToRef } from '../../types.js';
import { attributes, element } from '../xml.js';
import { placeOfCell } from '../memo.js';
import { MAX_COMMENT } from '../scenarios.js';
import type { SheetWriting } from './sheet.js';
import { TakenNames } from './free-names.js';
import { WORK } from '../budget.js';
import { encodeXString } from './xml.js';

export async function writeScenarios(target: SheetWriting): Promise<void> {
  const { sheet, book } = target;
  const scenarios = sheet.scenarios ?? [];
  if (scenarios.length === 0) return;
  const cells = book.computed.chartCells(sheet.id);
  const taken = new TakenNames();
  const { pace } = book;
  let xml = '';
  await pace.each(scenarios, async ({ id, name: wanted, comment = '', cells: inputs }) => {
    const place = { ...inputs[0].cell, name: wanted };
    let simplified = comment.length > MAX_COMMENT;
    // Two people may each have added a "Best case"
    const name = taken.take(wanted, (n) => `${wanted} (${n + 1})`);
    if (name !== wanted) simplified = true;
    let values = '';
    await pace.each(inputs, ({ cell, value }) => {
      let val = value;
      if (value.startsWith('=')) {
        const result = cells.evaluate(value);
        val = typeof result === 'string' ? result : cells.valueText(result.get(0, 0));
        simplified = true;
      }
      values += target.text(element('inputCells', { r: coordToRef(cell), val: encodeXString(val) }));
    }, WORK.cell);
    if (simplified) target.add('scenario-details', place);
    target.placed('scenarios', id, placeOfCell(inputs[0].cell));
    target.text(comment + name);
    xml += `<scenario${attributes({ name: encodeXString(name), count: inputs.length, comment: comment ? encodeXString(comment.slice(0, MAX_COMMENT)) : undefined })}>${values}</scenario>`;
  }, WORK.cell);
  target.element('scenarios', `<scenarios current="0" show="0">${xml}</scenarios>`);
}
