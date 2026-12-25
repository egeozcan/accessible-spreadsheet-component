/**
 * The shape of a string table: every message the grid and its parts show,
 * by part. `enStrings` and `trStrings` are both typed by it, so a message
 * missing from a table fails to compile.
 */
import type { GridStrings } from './ns/grid.js';
import type { ToolbarStrings } from './ns/toolbar.js';
import type { ConditionalStrings } from './ns/conditional.js';
import type { ConditionalDialogStrings } from './ns/conditionalDialog.js';
import type { NameManagerStrings } from './ns/nameManager.js';
import type { SheetTabsStrings } from './ns/sheetTabs.js';
import type { FormulaBarStrings } from './ns/formulaBar.js';
import type { SheetNamesStrings } from './ns/sheetNames.js';
import type { CollabStrings } from './ns/collab.js';
import type { MergesStrings } from './ns/merges.js';
import type { SlicersStrings } from './ns/slicers.js';
import type { TablesStrings } from './ns/tables.js';
import type { PivotStrings } from './ns/pivot.js';
import type { ChartsStrings } from './ns/charts.js';
import type { WhatIfStrings } from './ns/whatif.js';
import type { FormatStrings } from './ns/format.js';
import type { MenuStrings } from './ns/menu.js';
import type { SizesStrings } from './ns/sizes.js';
import type { CommentStrings } from './ns/comments.js';
import type { ValidationStrings } from './ns/validation.js';

export type {
  GridStrings,
  ToolbarStrings,
  ConditionalStrings,
  ConditionalDialogStrings,
  NameManagerStrings,
  SheetTabsStrings,
  FormulaBarStrings,
  SheetNamesStrings,
  CollabStrings,
  TablesStrings,
  PivotStrings,
  ChartsStrings,
  MergesStrings,
  SlicersStrings,
  WhatIfStrings,
  CommentStrings,
  FormatStrings,
  MenuStrings,
  SizesStrings,
  ValidationStrings,
};

export interface SpreadsheetStrings {
  /** The grid: announcements, status bar, menus, find bar, Paste Special, messages */
  grid: GridStrings;
  /** `<y11n-toolbar>` */
  toolbar: ToolbarStrings;
  /** Conditional-format rule descriptions, icon-set and period names (announced as cell labels) */
  conditional: ConditionalStrings;
  /** The conditional-format rule manager */
  conditionalDialog: ConditionalDialogStrings;
  /** The defined-names dialog */
  nameManager: NameManagerStrings;
  /** The sheet tabs */
  sheetTabs: SheetTabsStrings;
  /** The formula bar and Name Box */
  formulaBar: FormulaBarStrings;
  /** Why a sheet name is refused */
  sheetNames: SheetNamesStrings;
  /** Co-editors' changes, undo while others edit, the user's changes the server refused */
  collab: CollabStrings;
  /** Tables: announcements, commands and their dialog */
  tables: TablesStrings;
  /** Pivot tables: announcements, commands and their dialog */
  pivot: PivotStrings;
  /** Charts and sparklines: `<y11n-chart>`, announcements, commands and dialogs */
  charts: ChartsStrings;
  /** Slicers: what is on them, announcements, commands and their dialog */
  merges: MergesStrings;
  slicers: SlicersStrings;
  /** Goal seek, data tables and scenarios: announcements, commands and dialogs */
  whatif: WhatIfStrings;
  /** Cell formats: values said in words, a format described, the Format cells dialog */
  format: FormatStrings;
  /** The menu of a cell */
  menu: MenuStrings;
  /** Row heights, column widths, hidden rows and columns */
  sizes: SizesStrings;
  /** Comments: their card, the list of all, what cells and menus say */
  comments: CommentStrings;
  /** Data validation: what rules say, its dialog, values that break a rule */
  validation: ValidationStrings;
}

/** Messages to replace, by part: `{ grid: { editCommitted: 'Saved' } }`. */
export type SpreadsheetStringsOverride = {
  [K in keyof SpreadsheetStrings]?: Partial<SpreadsheetStrings[K]>;
};
