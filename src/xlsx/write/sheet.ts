/** What the parts of a workbook are written into: the file as a whole, and one worksheet of it. */
import type { HeadlessWorkbook } from '../../engine/headless.js';
import type { Workbook, WorkbookSheet } from '../../engine/workbook.js';
import type { ChartAnchor, SheetTable } from '../../types.js';
import { isObjectId } from '../../objects/kind.js';
import type { CommentMemo, RecalledList, SheetMemo } from '../memo.js';
import type { Report, ReportPlace, XlsxReportCode } from '../report.js';
import type { Pace } from '../pace.js';
import { type AttributeValues, element } from '../xml.js';
import type { Issue } from '../styles.js';
import { type PackageWriter, NS } from './package.js';
import type { StyleWriter } from './styles.js';
import type { StringWriter } from './strings.js';
import type { FileNames } from './names.js';

export interface BookWriting {
  readonly workbook: Workbook;
  /** Of the part of the workbook itself */
  readonly path: string;
  readonly pkg: PackageWriter;
  readonly report: Report;
  readonly pace: Pace;
  readonly styles: StyleWriter;
  readonly strings: StringWriter;
  readonly names: FileNames;
  /** The workbook computed */
  readonly computed: HeadlessWorkbook;
  /** The tables of all sheets by their ids, with their numbers in the file */
  readonly tables: ReadonlyMap<string, BookTable>;
  /** Pivot tables so far */
  pivots: number;
}

export interface BookTable {
  table: SheetTable;
  sheet: WorkbookSheet;
  number: number;
  /** Whether a slicer filters it */
  sliced: boolean;
}

/** The children of `<worksheet>` in the order they have to be in (ECMA-376 18.3.1.99, CT_Worksheet). */
export const WORKSHEET_ORDER = [
  'sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter', 'sortState',
  'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter',
  'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls',
  'webPublishItems', 'tableParts', 'extLst',
] as const;
export type WorksheetElement = (typeof WORKSHEET_ORDER)[number];

export interface DrawnSlicer {
  name: string;
  anchor: ChartAnchor;
}

export class SheetWriting {
  /** Attributes of rows, such as whether they are hidden */
  readonly rows = new Map<number, AttributeValues>();
  /** Names the sheet's parts need for themselves */
  readonly ownNames: Array<{ name: string; text: string; /** Of the workbook, not of the sheet */ global?: true }> = [];
  /** Ids of what was written and where it is in the file */
  readonly ids: NonNullable<SheetMemo['ids']> = {};
  /** The text of the parts related to this one, in the order they are read, for `SheetMemo.hash` */
  readonly related: string[] = [];
  /** What the file doesn't say of each comment, in the order they are written */
  readonly comments: CommentMemo[] = [];
  /** Tables whose filter is only there because Excel wants one under a slicer */
  readonly unfiltered: string[] = [];
  /** Slicers written, to be drawn over the cells */
  readonly slicers: DrawnSlicer[] = [];
  private readonly _elements = new Map<WorksheetElement, string>();
  private readonly _extensions: string[] = [];

  constructor(
    readonly book: BookWriting,
    readonly sheet: WorkbookSheet,
    readonly path: string
  ) {}

  add(code: XlsxReportCode, place?: ReportPlace): void {
    this.book.report.add(code, this.sheet.name, place);
  }

  /** Say that something was written, in the order of the file. `place` as `PLACES` of `../read/recall.ts` finds it. */
  placed(list: RecalledList, id: string, place: string): void {
    // Some ids may be any text
    (this.ids[list] ??= []).push([isObjectId(id) ? id : '', place]);
  }

  addIssues(issues: readonly Issue[], instead?: XlsxReportCode): void {
    for (const issue of issues) this.add(instead ?? issue.code, { name: issue.name });
  }

  /** Put XML where it belongs among the children of the worksheet; more of the same follows what is there. */
  element(name: WorksheetElement, xml: string): void {
    this._elements.set(name, (this._elements.get(name) ?? '') + xml);
  }

  /** Content of `<extLst>`, by the address that says what it is. */
  extension(uri: string, xml: string, namespaces = ''): void {
    this._extensions.push(`<ext uri="${uri}" xmlns:x14="${NS.x14}"${namespaces}>${xml}</ext>`);
  }

  /** Relate the worksheet to another part. */
  relate(type: string, target: string): string {
    return this.book.pkg.relate(this.path, type, target);
  }

  xml(): string {
    if (this._extensions.length > 0) this._elements.set('extLst', `<extLst>${this._extensions.join('')}</extLst>`);
    return element('worksheet', { xmlns: NS.main, 'xmlns:r': NS.r }, WORKSHEET_ORDER.map((name) => this._elements.get(name) ?? '').join(''));
  }
}
