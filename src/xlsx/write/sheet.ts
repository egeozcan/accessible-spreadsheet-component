/** What the parts of a workbook are written into: the file as a whole, and one worksheet of it. */
import type { HeadlessWorkbook } from '../../engine/headless.js';
import type { Workbook, WorkbookSheet } from '../../engine/workbook.js';
import type { ChartAnchor, SelectionRange, SheetTable } from '../../types.js';
import { isObjectId } from '../../objects/kind.js';
import type { RecalledList, SheetMemo } from '../memo.js';
import { COST } from '../budget.js';
import type { Report, ReportPlace, XlsxReportCode } from '../report.js';
import type { Pace } from '../pace.js';
import { type AttributeValues, attributes } from '../xml.js';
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
  /** Whether what files have no place for is kept (`keepDetails`) */
  readonly whole: boolean;
  /** Whether there are dynamic array formulas, which need `metadata.xml` */
  dynamic: boolean;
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
  /** The text of the parts related to this one, in the order they are read, for the hash of what `keepDetails` keeps */
  readonly related: string[] = [];
  /** Ids of comments, which the file has others for */
  readonly comments: string[] = [];
  /** Cells whose number format is that of a pivot table, not their own; for `keepDetails` */
  readonly pivotCells: SelectionRange[] = [];
  /** Slicers written, to be drawn over the cells */
  readonly slicers: DrawnSlicer[] = [];
  private readonly _elements = new Map<WorksheetElement, string>();
  private readonly _extensions: string[] = [];

  /** Bytes counted for what is gone when the sheet is written */
  private _own = 0;

  constructor(
    readonly book: BookWriting,
    readonly sheet: WorkbookSheet,
    readonly path: string
  ) {}

  /** Count memory that is taken until the sheet is written. */
  spend(bytes: number): void {
    this.book.pace.budget.spend(bytes);
    this._own += bytes;
  }

  /** The sheet is written: only its ids are kept. */
  done(): void {
    this.book.pace.budget.release(this._own);
    this._own = 0;
  }

  /** Count the XML of something, of which there may be any number, and give it back. */
  text(xml: string): string {
    this.spend(COST.text + 2 * xml.length);
    return xml;
  }

  /** Keep the text of a related part, when its hash is wanted. */
  relatedPart(...xml: string[]): void {
    if (!this.book.whole) return;
    this.related.push(...xml.map((text) => this.text(text)));
  }

  /** A cell whose number format is a pivot table's; cells come row by row. */
  pivotCell(row: number, col: number): void {
    if (!this.book.whole) return;
    const last = this.pivotCells[this.pivotCells.length - 1];
    if (last && last.end.row === row && last.end.col === col - 1) last.end.col = col;
    else {
      this.spend(COST.range);
      this.pivotCells.push({ start: { row, col }, end: { row, col } });
    }
  }

  /** Attributes of a row, for one without cells too. */
  row(row: number, attrs: AttributeValues): void {
    if (!this.rows.has(row)) this.spend(COST.item);
    this.rows.set(row, attrs);
  }

  add(code: XlsxReportCode, place?: ReportPlace): void {
    this.book.report.add(code, this.sheet.name, place);
  }

  /** Say that something was written, in the order of the file. `place` as `PLACES` of `../read/recall.ts` finds it. */
  placed(list: RecalledList, id: string, place: string): void {
    this.book.pace.budget.spend(COST.item);
    // Some ids may be any text
    (this.ids[list] ??= []).push([isObjectId(id) ? id : '', place]);
  }

  addIssues(issues: readonly Issue[], instead?: XlsxReportCode): void {
    // Bound: one for each side of a format
    for (const issue of issues) this.add(instead ?? issue.code, { name: issue.name });
  }

  /** Put XML where it belongs among the children of the worksheet; more of the same follows what is there. */
  element(name: WorksheetElement, xml: string): void {
    this._elements.set(name, (this._elements.get(name) ?? '') + this.text(xml));
  }

  /** Content of `<extLst>`, by the address that says what it is. */
  extension(uri: string, xml: string, namespaces = ''): void {
    this._extensions.push(this.text(`<ext uri="${uri}" xmlns:x14="${NS.x14}"${namespaces}>${xml}</ext>`));
  }

  /** Relate the worksheet to another part. */
  relate(type: string, target: string): string {
    return this.book.pkg.relate(this.path, type, target);
  }

  /** The worksheet in pieces. @param cells - The content of `<sheetData>`, made as it is asked for */
  async *xml(cells: AsyncIterable<string>): AsyncGenerator<string> {
    if (this._extensions.length > 0) this._elements.set('extLst', `<extLst>${this._extensions.join('')}</extLst>`);
    yield `<worksheet${attributes({ xmlns: NS.main, 'xmlns:r': NS.r })}>`;
    // Bound: the elements there are
    for (const name of WORKSHEET_ORDER) {
      if (name === 'sheetData') {
        yield '<sheetData>';
        yield* cells;
        yield '</sheetData>';
      } else yield this._elements.get(name) ?? '';
    }
    yield '</worksheet>';
  }
}
