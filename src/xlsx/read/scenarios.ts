/** Reads scenarios: named values for cells of the sheet. */
import type { ScenarioCell, SheetScenario } from '../../types.js';
import { MAX_SCENARIO_CELLS, MAX_SCENARIO_COMMENT, MAX_SCENARIO_NAME, SCENARIOS } from '../../whatif/scenarios.js';
import { hasOwn } from '../../utils/json.js';
import { daysOf } from '../number-formats.js';
import { DAYS_1904 } from './days.js';
import { type SheetPart, type SheetReading, parseCell } from './sheet.js';
import { boolAttr, children, decodeXString } from './xml.js';

const found = new WeakMap<SheetReading, SheetScenario[]>();

export const SCENARIOS_PART: SheetPart = {
  elements: ['scenarios'],

  async read(node, sheet) {
    const { limits, pace } = sheet.book;
    const most = Math.min(SCENARIOS.limit * 4, limits.objectsPerSheet);
    const out: SheetScenario[] = [];
    for (const scenario of children(node, 'scenario')) {
      if (pace.due) await pace.pause();
      const { attrs } = scenario;
      const name = decodeXString(attrs.name ?? '');
      const comment = decodeXString(attrs.comment ?? '');
      const inputs = children(scenario, 'inputCells');
      const seen = new Set<string>();
      const cells: ScenarioCell[] = [];
      for (const { attrs: input } of inputs) {
        const cell = parseCell(input.r);
        if (!cell || seen.has(`${cell.row}:${cell.col}`) || boolAttr(input.deleted) || cell.row >= limits.rows || cell.col >= limits.cols || cells.length >= MAX_SCENARIO_CELLS) continue;
        seen.add(`${cell.row}:${cell.col}`);
        cells.push({ cell, value: decodeXString(input.val ?? '').slice(0, limits.formulaLength) });
      }
      const place = { ...cells[0]?.cell, name };
      if (cells.length === 0 || name.trim() === '' || out.length >= most) {
        sheet.add('scenarios', place);
        continue;
      }
      // Who made it, and whether others may see or change it on a protected sheet
      if (cells.length < inputs.length || attrs.user || boolAttr(attrs.hidden) || boolAttr(attrs.locked) || name.length > MAX_SCENARIO_NAME || comment.length > MAX_SCENARIO_COMMENT) sheet.add('scenario-details', place);
      cells.forEach(({ cell }) => sheet.uses(cell.row, cell.col));
      out.push({ id: `scenario${String(out.length + 1).padStart(4, '0')}`, name: name.slice(0, MAX_SCENARIO_NAME), ...(comment ? { comment: comment.slice(0, MAX_SCENARIO_COMMENT) } : {}), cells });
    }
    found.set(sheet, out);
  },

  finish(sheet) {
    const out = found.get(sheet) ?? [];
    if (sheet.book.date1904) {
      for (const input of out.flatMap((s) => s.cells)) {
        const key = `${input.cell.row}:${input.cell.col}`;
        const options = hasOwn(sheet.out.cells, key) ? sheet.out.cells[key].format?.numberFormat : undefined;
        const value = input.value.trim() === '' ? NaN : Number(input.value);
        if (options && daysOf(options)?.(value)) input.value = String(value + DAYS_1904);
      }
    }
    if (out.length > 0) sheet.out.scenarios = out;
  },
};
