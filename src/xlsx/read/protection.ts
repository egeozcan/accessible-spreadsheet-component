/** Reads whether a sheet is protected. Cells say themselves whether they are locked (`styles.ts`). */
import type { SheetPart, SheetReading } from './sheet.js';
import { boolAttr } from './xml.js';

/** What protection forbids unless it says otherwise, and we always forbid. */
const FORBIDDEN = ['formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'insertHyperlinks', 'deleteColumns', 'deleteRows', 'sort', 'pivotTables'];
/** What it allows unless it says otherwise, and we always allow. */
const ALLOWED = ['selectLockedCells', 'selectUnlockedCells'];

/** What files leave open, which we protect: said when there is something it is about. */
const open = new WeakMap<SheetReading, { objects: boolean; scenarios: boolean }>();

export const PROTECTION: SheetPart = {
  elements: ['sheetProtection', 'protectedRanges'],
  read({ name, attrs }, sheet) {
    if (name === 'protectedRanges') return sheet.add('protection-options');
    if (attrs.password !== undefined || attrs.hashValue !== undefined) sheet.add('sheet-passwords');
    if (!boolAttr(attrs.sheet)) return;
    // The attributes say what is protected: 0 is what may be done
    sheet.out.protection = { ...(boolAttr(attrs.autoFilter, true) ? {} : { allowFilter: true }), ...(boolAttr(attrs.objects) ? {} : { allowComments: true }) };
    open.set(sheet, { objects: !boolAttr(attrs.objects), scenarios: !boolAttr(attrs.scenarios) });
    if (FORBIDDEN.some((key) => !boolAttr(attrs[key], true)) || ALLOWED.some((key) => boolAttr(attrs[key]))) sheet.add('protection-options');
  },

  finish(sheet) {
    const { objects, scenarios } = open.get(sheet) ?? {};
    // Who may comment may change charts and slicers too
    if ((objects && !sheet.memo?.allowComments && (sheet.out.charts ?? sheet.out.slicers)) || (scenarios && sheet.out.scenarios)) sheet.add('protection-options');
  },
};
