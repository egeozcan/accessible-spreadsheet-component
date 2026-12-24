/** Setting and removing validation rules, as commands. */
import type { SelectionRange, SheetValidation } from '../types.js';
import type { Operation } from '../collab/operation-types.js';
import { findObject, moveRange } from '../objects/collection.js';
import type { Command, WorkbookView } from '../objects/command.js';
import { followObject } from '../objects/follow.js';
import { MAX_VALIDATION_RANGES, VALIDATIONS, carve } from './rule.js';

/** Operations that take ranges out of the rules of a sheet, all but the one with the id `except`; null when a rule would get too many parts. */
function takeOut(list: readonly SheetValidation[], sheet: string, ranges: readonly SelectionRange[], except?: string): Operation[] | null {
  const ops: Operation[] = [];
  for (const rule of list) {
    if (rule.id === except) continue;
    const rest = ranges.reduce<SheetValidation | null>((left, cut) => left && carve(left, cut), rule);
    if (rest === rule) continue;
    if (rest && rest.ranges.length > MAX_VALIDATION_RANGES) return null;
    ops.push(rest ? { type: 'setObject', sheet, list: 'validations', object: rest } : { type: 'removeObject', sheet, list: 'validations', id: rule.id });
  }
  return ops;
}

/** Put a rule on its cells, in place of what others say about them; one with its id is replaced. */
export function setValidation(view: WorkbookView, sheetId: string, rule: SheetValidation): Command {
  return {
    sheet: sheetId,
    plan(current) {
      const sheet = current.sheet(sheetId);
      const object = sheet && VALIDATIONS.fit(rule, sheet.rows, sheet.cols);
      if (!object) return null;
      const list = sheet.objects().validations;
      const carved = takeOut(list, sheetId, object.ranges, object.id);
      if (!carved || (!findObject(list, object.id) && list.length >= VALIDATIONS.limit)) return null;
      return [...carved, { type: 'setObject', sheet: sheetId, list: 'validations', object }];
    },
    follow(sheet, change) {
      const moved = followObject(VALIDATIONS, rule, view, sheetId, sheet, change);
      return moved && setValidation(view, sheetId, moved);
    },
  };
}

/** Change a rule as it is when the command is made ("apply to all cells with this rule"); its cells stay. */
export function changeValidation(sheetId: string, ruleId: string, change: (rule: SheetValidation) => SheetValidation): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const rule = findObject(view.sheet(sheetId)?.objects().validations ?? [], ruleId);
      if (!rule) return null;
      const object = { ...change(rule), id: rule.id, ranges: rule.ranges };
      return [{ type: 'setObject', sheet: sheetId, list: 'validations', object }];
    },
  };
}

/** Take the validation out of a range. */
export function removeValidation(sheetId: string, range: SelectionRange): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const list = view.sheet(sheetId)?.objects().validations ?? [];
      const ops = takeOut(list, sheetId, [range]);
      return ops && ops.length > 0 ? ops : null;
    },
    follow(sheet, change) {
      if (sheet !== sheetId) return this;
      const moved = moveRange(range, change);
      return moved && removeValidation(sheetId, moved);
    },
  };
}
