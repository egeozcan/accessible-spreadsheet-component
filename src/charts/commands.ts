/** What a user does with charts and sparklines, as commands. */
import type { SelectionRange, SheetChart, SheetSparkline } from '../types.js';
import type { Operation } from '../collab/operation-types.js';
import { findObject, rangesOverlap } from '../objects/collection.js';
import type { Command, WorkbookView } from '../objects/command.js';
import { type StructureChange, adjustFormulaForStructureChange, shiftFormulaReferences } from '../utils/references.js';
import { CHARTS } from './chart.js';
import { SPARKLINES } from './sparkline.js';

/** Its source after rows or columns moved on another sheet. */
function followSource<T extends { source: string }>(object: T, view: WorkbookView, on: string, changed: string, change: StructureChange): T {
  const scope = { formulaSheet: view.sheet(on)?.name, changedSheet: view.sheet(changed)?.name };
  return { ...object, source: adjustFormulaForStructureChange(object.source, change, scope) };
}

export function addChart(view: WorkbookView, sheetId: string, chart: SheetChart): Command {
  return {
    sheet: sheetId,
    plan(current) {
      const sheet = current.sheet(sheetId);
      if (!sheet || (sheet.objects().charts.length >= CHARTS.limit && !findObject(sheet.objects().charts, chart.id))) return null;
      return [{ type: 'setObject', sheet: sheetId, list: 'charts', object: CHARTS.fit(chart, sheet.rows, sheet.cols)! }];
    },
    follow(sheet, change) {
      const moved = sheet === sheetId ? CHARTS.adjust(chart, change, view.sheet(sheetId)?.name ?? '') : followSource(chart, view, sheetId, sheet, change);
      return moved && addChart(view, sheetId, moved);
    },
  };
}

/** Change a chart as it is when the command is made, so that only what `change` touches is replaced. */
export function changeChart(sheetId: string, chartId: string, change: (chart: SheetChart) => SheetChart): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const sheet = view.sheet(sheetId);
      const chart = findObject(sheet?.objects().charts ?? [], chartId);
      if (!sheet || !chart) return null;
      const next = CHARTS.fit(change(chart), sheet.rows, sheet.cols)!;
      return next === chart ? null : [{ type: 'setObject', sheet: sheetId, list: 'charts', object: next }];
    },
  };
}

export function removeChart(sheetId: string, chartId: string): Command {
  return {
    sheet: sheetId,
    plan: (view) => (findObject(view.sheet(sheetId)?.objects().charts ?? [], chartId) ? [{ type: 'removeObject', sheet: sheetId, list: 'charts', id: chartId }] : null),
  };
}

/** What is left of a range when another is taken out of it: up to four ranges. */
export function rangeWithout(range: SelectionRange, cut: SelectionRange): SelectionRange[] {
  if (!rangesOverlap(range, cut)) return [range];
  const { start, end } = range;
  const top = Math.max(start.row, cut.start.row);
  const bottom = Math.min(end.row, cut.end.row);
  const parts: SelectionRange[] = [];
  if (start.row < cut.start.row) parts.push({ start, end: { row: cut.start.row - 1, col: end.col } });
  if (start.col < cut.start.col) parts.push({ start: { row: top, col: start.col }, end: { row: bottom, col: cut.start.col - 1 } });
  if (end.col > cut.end.col) parts.push({ start: { row: top, col: cut.end.col + 1 }, end: { row: bottom, col: end.col } });
  if (end.row > cut.end.row) parts.push({ start: { row: cut.end.row + 1, col: start.col }, end });
  return parts;
}

/** Operations that take the sparklines out of a range; those partly in it keep the rest. */
function clearSparklines(list: readonly SheetSparkline[], sheetId: string, range: SelectionRange, newId: () => string, except?: string): Operation[] {
  return list.flatMap((group): Operation[] => {
    if (group.id === except || !rangesOverlap(group.range, range)) return [];
    const [first, ...rest] = rangeWithout(group.range, range).map((part, i): SheetSparkline => ({
      ...group,
      id: i === 0 ? group.id : newId(),
      range: part,
      source: shiftFormulaReferences(group.source, part.start.row - group.range.start.row, part.start.col - group.range.start.col),
    }));
    if (!first) return [{ type: 'removeObject', sheet: sheetId, list: 'sparklines', id: group.id }];
    return [first, ...rest].map((object) => ({ type: 'setObject', sheet: sheetId, list: 'sparklines', object }));
  });
}

/** Add sparklines, or change a group of them, in place of any others in their cells. */
export function putSparklines(view: WorkbookView, sheetId: string, sparklines: SheetSparkline, newId: () => string): Command {
  return {
    sheet: sheetId,
    plan(current) {
      const sheet = current.sheet(sheetId);
      const object = sheet && SPARKLINES.fit(sparklines, sheet.rows, sheet.cols);
      if (!sheet || !object) return null;
      const list = sheet.objects().sparklines;
      const cleared = clearSparklines(list, sheetId, object.range, newId, object.id);
      if (!findObject(list, object.id) && list.length >= SPARKLINES.limit) return null;
      return [...cleared, { type: 'setObject', sheet: sheetId, list: 'sparklines', object }];
    },
    follow(sheet, change) {
      const moved = sheet === sheetId ? SPARKLINES.adjust(sparklines, change, view.sheet(sheetId)?.name ?? '') : followSource(sparklines, view, sheetId, sheet, change);
      return moved && putSparklines(view, sheetId, moved, newId);
    },
  };
}

export function removeSparklines(sheetId: string, range: SelectionRange, newId: () => string): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const list = view.sheet(sheetId)?.objects().sparklines;
      const ops = list && clearSparklines(list, sheetId, range, newId);
      return ops && ops.length > 0 ? ops : null;
    },
  };
}
