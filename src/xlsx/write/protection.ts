/** Writes whether a sheet is protected. */
import { element } from '../xml.js';
import type { SheetWriting } from './sheet.js';

export function writeProtection(target: SheetWriting): void {
  const { protection } = target.sheet;
  if (protection) target.element('sheetProtection', element('sheetProtection', { sheet: true, objects: true, scenarios: true, autoFilter: protection.allowFilter ? false : undefined }));
}
