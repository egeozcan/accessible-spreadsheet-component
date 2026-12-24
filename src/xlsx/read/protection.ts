/** Reads whether a sheet is protected. Cells say themselves whether they are locked (`styles.ts`). */
import type { SheetPart } from './sheet.js';
import { boolAttr } from './xml.js';

/** What protection forbids unless it says otherwise, and we always forbid. */
const FORBIDDEN = ['formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'insertHyperlinks', 'deleteColumns', 'deleteRows', 'sort', 'pivotTables'];
/** What it allows unless it says otherwise, and we always allow. */
const ALLOWED = ['selectLockedCells', 'selectUnlockedCells'];

export const PROTECTION: SheetPart = {
  elements: ['sheetProtection', 'protectedRanges'],
  read({ name, attrs }, sheet) {
    if (name === 'protectedRanges') return sheet.add('protection-options');
    if (attrs.password !== undefined || attrs.hashValue !== undefined) sheet.add('sheet-passwords');
    if (!boolAttr(attrs.sheet)) return;
    // The attributes say what is protected: 0 is what may be done
    sheet.out.protection = boolAttr(attrs.autoFilter, true) ? {} : { allowFilter: true };
    if (FORBIDDEN.some((key) => !boolAttr(attrs[key], true)) || ALLOWED.some((key) => boolAttr(attrs[key]))) sheet.add('protection-options');
  },
};
