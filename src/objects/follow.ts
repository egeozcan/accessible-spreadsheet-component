/** Objects a command holds, after rows or columns changed: what `Command.follow()` of the kinds has in common. */
import { type StructureChange, adjustFormulaForStructureChange } from '../utils/references.js';
import type { WorkbookView } from './command.js';
import type { ObjectKind } from './kind.js';

/**
 * An object that is to go on the sheet `on`, after the sheet `changed` had
 * rows or columns inserted or deleted; null when what it is on was deleted.
 */
export function followObject<T extends { id: string }>(
  kind: ObjectKind<T>,
  object: T,
  view: WorkbookView,
  on: string,
  changed: string,
  change: StructureChange
): T | null {
  const formulaSheet = view.sheet(on)?.name;
  if (changed === on) return kind.adjust(object, change, formulaSheet ?? '');
  const scope = { formulaSheet, changedSheet: view.sheet(changed)?.name };
  return kind.mapFormulas(object, (formula) => adjustFormulaForStructureChange(formula, change, scope));
}
