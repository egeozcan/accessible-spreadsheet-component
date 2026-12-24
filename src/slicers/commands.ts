/** Adding, changing and removing slicers, as commands. */
import type { SheetSlicer } from '../types.js';
import { findObject } from '../objects/collection.js';
import type { Command, WorkbookView } from '../objects/command.js';
import { followObject } from '../objects/follow.js';
import { SLICERS } from './slicer.js';

/** Add slicers as one step: as many as were chosen in the dialog. */
export function addSlicers(view: WorkbookView, sheetId: string, slicers: readonly SheetSlicer[]): Command {
  return {
    sheet: sheetId,
    plan(current) {
      const sheet = current.sheet(sheetId);
      const list = sheet?.objects().slicers ?? [];
      const added = slicers.filter(({ id }) => !findObject(list, id)).length;
      if (!sheet || slicers.length === 0 || list.length + added > SLICERS.limit) return null;
      return slicers.map((slicer) => ({ type: 'setObject', sheet: sheetId, list: 'slicers', object: SLICERS.fit(slicer, sheet.rows, sheet.cols)! }));
    },
    follow(sheet, change) {
      const moved = slicers.flatMap((slicer) => followObject(SLICERS, slicer, view, sheetId, sheet, change) ?? []);
      return moved.length > 0 ? addSlicers(view, sheetId, moved) : null;
    },
  };
}

export function addSlicer(view: WorkbookView, sheetId: string, slicer: SheetSlicer): Command {
  return addSlicers(view, sheetId, [slicer]);
}

/** Change a slicer as it is when the command is made, so that only what `change` touches is replaced. */
export function changeSlicer(sheetId: string, slicerId: string, change: (slicer: SheetSlicer) => SheetSlicer): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const sheet = view.sheet(sheetId);
      const slicer = findObject(sheet?.objects().slicers ?? [], slicerId);
      if (!sheet || !slicer) return null;
      const next = SLICERS.fit(change(slicer), sheet.rows, sheet.cols)!;
      return next === slicer ? null : [{ type: 'setObject', sheet: sheetId, list: 'slicers', object: next }];
    },
  };
}

export function removeSlicer(sheetId: string, slicerId: string): Command {
  return {
    sheet: sheetId,
    plan(view) {
      const slicer = findObject(view.sheet(sheetId)?.objects().slicers ?? [], slicerId);
      return slicer ? [{ type: 'removeObject', sheet: sheetId, list: 'slicers', id: slicerId }] : null;
    },
  };
}
