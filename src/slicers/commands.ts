/** Adding, changing and removing slicers, as commands. */
import type { SheetSlicer } from '../types.js';
import { findObject } from '../objects/collection.js';
import type { Command, WorkbookView } from '../objects/command.js';
import { followObject } from '../objects/follow.js';
import { SLICERS } from './slicer.js';

export function addSlicer(view: WorkbookView, sheetId: string, slicer: SheetSlicer): Command {
  return {
    sheet: sheetId,
    plan(current) {
      const sheet = current.sheet(sheetId);
      const list = sheet?.objects().slicers ?? [];
      if (!sheet || (list.length >= SLICERS.limit && !findObject(list, slicer.id))) return null;
      return [{ type: 'setObject', sheet: sheetId, list: 'slicers', object: SLICERS.fit(slicer, sheet.rows, sheet.cols)! }];
    },
    follow(sheet, change) {
      const moved = followObject(SLICERS, slicer, view, sheetId, sheet, change);
      return moved && addSlicer(view, sheetId, moved);
    },
  };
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
