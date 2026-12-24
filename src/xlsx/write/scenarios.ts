/** Writes scenarios. In a file they fill in values: a formula of ours goes in as what it gives. */
import { foldCase } from '../../engine/values.js';
import { coordToRef } from '../../types.js';
import { attributes, element } from '../xml.js';
import { placeOfCell } from '../memo.js';
import { MAX_COMMENT } from '../scenarios.js';
import type { SheetWriting } from './sheet.js';
import { encodeXString } from './xml.js';

export function writeScenarios(target: SheetWriting): void {
  const { sheet, book } = target;
  const scenarios = sheet.scenarios ?? [];
  if (scenarios.length === 0) return;
  const cells = book.computed.chartCells(sheet.id);
  const taken = new Set<string>();
  let xml = '';
  for (const { id, name: wanted, comment = '', cells: inputs } of scenarios) {
    const place = { ...inputs[0].cell, name: wanted };
    let simplified = comment.length > MAX_COMMENT;
    // Two people may each have added a "Best case"
    let name = wanted;
    for (let n = 2; taken.has(foldCase(name)); n++) name = `${wanted} (${n})`;
    taken.add(foldCase(name));
    if (name !== wanted) simplified = true;
    const values = inputs.map(({ cell, value }) => {
      let val = value;
      if (value.startsWith('=')) {
        const result = cells.evaluate(value);
        val = typeof result === 'string' ? result : cells.valueText(result.get(0, 0));
        simplified = true;
      }
      return element('inputCells', { r: coordToRef(cell), val: encodeXString(val) });
    });
    if (simplified) target.add('scenario-details', place);
    target.placed('scenarios', id, placeOfCell(inputs[0].cell));
    xml += `<scenario${attributes({ name: encodeXString(name), count: inputs.length, comment: comment ? encodeXString(comment.slice(0, MAX_COMMENT)) : undefined })}>${values.join('')}</scenario>`;
  }
  target.element('scenarios', `<scenarios current="0" show="0">${xml}</scenarios>`);
}
