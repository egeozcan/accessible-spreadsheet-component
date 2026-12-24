/** What a user does with scenarios, as commands. */
import type { SheetScenario } from '../types.js';
import type { CellWrite, Operation, RemoveObjectOperation, SetObjectOperation } from '../collab/operation-types.js';
import { findObject } from '../objects/collection.js';
import type { Command, SheetView, WorkbookView } from '../objects/command.js';
import { adjustFormulaForStructureChange } from '../utils/references.js';
import { SCENARIOS } from './scenarios.js';

// The kind is not in `sheet-objects.ts` yet, so the shared types don't know its list. These two
// functions are all that has to change when it is: `sheet.objects().scenarios`, and no casts.
function scenariosOf(sheet: SheetView | undefined): readonly SheetScenario[] {
  return (sheet?.objects() as { scenarios?: readonly SheetScenario[] } | undefined)?.scenarios ?? [];
}

const list = 'scenarios' as unknown as SetObjectOperation['list'];
const setScenario = (sheet: string, scenario: SheetScenario): Operation => ({ type: 'setObject', sheet, list, object: scenario as unknown as SetObjectOperation['object'] });
const dropScenario = (sheet: string, id: string): RemoveObjectOperation => ({ type: 'removeObject', sheet, list, id });

/** Add a scenario to a sheet. `view` tells the names of the sheets its formulas refer to. */
export function addScenario(view: WorkbookView, sheetId: string, scenario: SheetScenario): Command {
  return {
    sheet: sheetId,
    plan(current) {
      const sheet = current.sheet(sheetId);
      const object = sheet && SCENARIOS.fit(scenario, sheet.rows, sheet.cols);
      if (!object) return null;
      const scenarios = scenariosOf(sheet);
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
      const scenario = findObject(scenariosOf(sheet), scenarioId);
      if (!sheet || !scenario) return null;
      const next = SCENARIOS.fit(change(scenario), sheet.rows, sheet.cols);
      return !next || next === scenario ? null : [setScenario(sheetId, next)];
    },
  };
}

export function removeScenario(sheetId: string, scenarioId: string): Command {
  return {
    sheet: sheetId,
    plan: (view) => (findObject(scenariosOf(view.sheet(sheetId)), scenarioId) ? [dropScenario(sheetId, scenarioId)] : null),
  };
}

/** Write a scenario's values into its cells: an edit like any other. Null when they are there already. */
export function showScenario(sheetId: string, scenarioId: string): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const sheet = view.sheet(sheetId);
      const cells = findObject(scenariosOf(sheet), scenarioId)?.cells.flatMap(({ cell, value }): CellWrite[] => {
        const key = `${cell.row}:${cell.col}`;
        return (sheet!.cell(key)?.rawValue ?? '') === value ? [] : [{ key, value }];
      });
      return cells?.length ? [{ type: 'setCells', sheet: sheetId, cells }] : null;
    },
  };
}
