/** What a user does with scenarios, as commands. */
import type { SheetScenario } from '../types.js';
import type { CellWrite, Operation, RemoveObjectOperation } from '../collab/operation-types.js';
import { findObject } from '../objects/collection.js';
import type { Command, WorkbookView } from '../objects/command.js';
import { adjustFormulaForStructureChange } from '../utils/references.js';
import { SCENARIOS } from './scenarios.js';

const setScenario = (sheet: string, object: SheetScenario): Operation => ({ type: 'setObject', sheet, list: 'scenarios', object });
const dropScenario = (sheet: string, id: string): RemoveObjectOperation => ({ type: 'removeObject', sheet, list: 'scenarios', id });

/** Add a scenario to a sheet. `view` tells the names of the sheets its formulas refer to. */
export function addScenario(view: WorkbookView, sheetId: string, scenario: SheetScenario): Command {
  return {
    sheet: sheetId,
    plan(current) {
      const sheet = current.sheet(sheetId);
      const object = sheet && SCENARIOS.fit(scenario, sheet.rows, sheet.cols);
      if (!object) return null;
      const scenarios = sheet.objects().scenarios;
      if (scenarios.length >= SCENARIOS.limit && !findObject(scenarios, object.id)) return null;
      return [setScenario(sheetId, object)];
    },
    follow(sheet, change) {
      const scope = { formulaSheet: view.sheet(sheetId)?.name, changedSheet: view.sheet(sheet)?.name };
      const moved =
        sheet === sheetId
          ? SCENARIOS.adjust(scenario, change, scope.formulaSheet ?? '')
          : SCENARIOS.mapFormulas(scenario, (formula) => adjustFormulaForStructureChange(formula, change, scope));
      return moved && addScenario(view, sheetId, moved);
    },
  };
}

/** Change a scenario as it is when the command is made, so that only what `change` touches is replaced. */
export function changeScenario(sheetId: string, scenarioId: string, change: (scenario: SheetScenario) => SheetScenario): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const sheet = view.sheet(sheetId);
      const scenario = findObject(sheet?.objects().scenarios ?? [], scenarioId);
      if (!sheet || !scenario) return null;
      const next = SCENARIOS.fit(change(scenario), sheet.rows, sheet.cols);
      return !next || next === scenario ? null : [setScenario(sheetId, next)];
    },
  };
}

export function removeScenario(sheetId: string, scenarioId: string): Command {
  return {
    sheet: sheetId,
    plan: (view) => (findObject(view.sheet(sheetId)?.objects().scenarios ?? [], scenarioId) ? [dropScenario(sheetId, scenarioId)] : null),
  };
}

/** Write a scenario's values into its cells: an edit like any other. Null when they are there already. */
export function showScenario(sheetId: string, scenarioId: string): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const sheet = view.sheet(sheetId);
      const cells = findObject(sheet?.objects().scenarios ?? [], scenarioId)?.cells.flatMap(({ cell, value }): CellWrite[] => {
        const key = `${cell.row}:${cell.col}`;
        return (sheet!.cell(key)?.rawValue ?? '') === value ? [] : [{ key, value }];
      });
      return cells?.length ? [{ type: 'setCells', sheet: sheetId, cells }] : null;
    },
  };
}
