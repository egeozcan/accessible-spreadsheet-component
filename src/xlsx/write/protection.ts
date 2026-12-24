/** Writes whether a sheet is protected. */
import { element } from '../xml.js';
import type { SheetWriting } from './sheet.js';

export function writeProtection(target: SheetWriting): void {
  const { protection } = target.sheet;
  if (!protection) return;
  const { allowFilter, allowComments } = protection;
  // To Excel, comments are objects like charts are: it lets one change all of them or none
  target.element('sheetProtection', element('sheetProtection', { sheet: true, objects: allowComments ? undefined : true, scenarios: true, autoFilter: allowFilter ? false : undefined }));
  if (allowComments) target.add('protection-comments');
}
