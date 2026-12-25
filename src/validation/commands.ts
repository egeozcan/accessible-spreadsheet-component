/** Setting and removing validation rules, as commands. */
import type { CellCoord, SelectionRange, SheetValidation } from '../types.js';
import type { Operation } from '../collab/operation-types.js';
import { findObject, moveRange, rangeWithout, withObject } from '../objects/collection.js';
import type { Command, WorkbookView } from '../objects/command.js';
import { followObject } from '../objects/follow.js';
import { jsonEqual } from '../utils/json.js';
import { MAX_VALIDATION_RANGES, VALIDATIONS, carve, onRanges } from './rule.js';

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

/** Remove a rule from all of its cells. */
export function removeRule(sheetId: string, ruleId: string): Command {
  return {
    sheet: sheetId,
    plan: (view) =>
      findObject(view.sheet(sheetId)?.objects().validations ?? [], ruleId)
        ? [{ type: 'removeObject', sheet: sheetId, list: 'validations', id: ruleId }]
        : null,
  };
}

/** Cells as few rectangles: runs in a row, then equal runs of rows that follow each other. */
export function asRanges(cells: readonly CellCoord[]): SelectionRange[] {
  const sorted = [...cells].sort((a, b) => a.row - b.row || a.col - b.col);
  const runs: SelectionRange[] = [];
  for (const { row, col } of sorted) {
    const last = runs[runs.length - 1];
    if (last && last.end.row === row && col <= last.end.col + 1) last.end = { row, col: Math.max(col, last.end.col) };
    else runs.push({ start: { row, col }, end: { row, col } });
  }
  const out: SelectionRange[] = [];
  const above = new Map<string, SelectionRange>();
  for (const run of runs) {
    const columns = `${run.start.col}:${run.end.col}`;
    const over = above.get(columns);
    if (over && over.end.row === run.start.row - 1) over.end = run.end;
    else {
      out.push(run);
      above.set(columns, run);
    }
  }
  return out;
}

/** A rule and the cells it is pasted on, which it didn't have. */
export interface PastedRule {
  rule: SheetValidation;
  cells: CellCoord[];
  /** For the new rule there is when the copied one isn't on this sheet as it was */
  id: string;
}

/**
 * Paste rules on cells, in place of what others say about them. A rule that
 * is still on the sheet gets the cells added: its formulas move along with
 * its cells anyway. `cleared` are cells that lose theirs.
 */
export function pasteValidations(sheetId: string, pasted: readonly PastedRule[], cleared: readonly CellCoord[] = []): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const sheet = view.sheet(sheetId);
      if (!sheet) return null;
      const before = sheet.objects().validations;
      let list = before;
      const cut = (ranges: readonly SelectionRange[], except?: string) => {
        list = list.flatMap((rule) => {
          if (rule.id === except) return [rule];
          const rest = ranges.reduce<SheetValidation | null>((left, range) => left && carve(left, range), rule);
          return rest ? [rest] : [];
        });
      };
      if (cleared.length > 0) cut(asRanges(cleared));
      for (const { rule, cells, id } of pasted) {
        const ranges = asRanges(cells);
        const there = findObject(list, rule.id);
        // Whatever it was changed to since is what the cells get too
        const next = there
          ? { ...there, ranges: [...there.ranges, ...ranges.flatMap((range) => there.ranges.reduce<SelectionRange[]>((left, own) => left.flatMap((part) => rangeWithout(part, own)), [range]))] }
          : onRanges(rule, ranges);
        cut(ranges, rule.id);
        list = withObject(list, there ? next : { ...next, id });
      }
      if (list.length > VALIDATIONS.limit || list.some((rule) => rule.ranges.length > MAX_VALIDATION_RANGES)) return null;
      const ops: Operation[] = [];
      for (const rule of before) if (!findObject(list, rule.id)) ops.push({ type: 'removeObject', sheet: sheetId, list: 'validations', id: rule.id });
      for (const rule of list) {
        const old = findObject(before, rule.id);
        if (old !== rule && !(old && jsonEqual(old, rule))) ops.push({ type: 'setObject', sheet: sheetId, list: 'validations', object: rule });
      }
      return ops.length > 0 ? ops : null;
    },
  };
}
