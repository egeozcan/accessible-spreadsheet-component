/** Reads slicers on tables. Those on pivot tables and timelines are reported: a pivot table is read as its values. */
import type { SheetSlicer } from '../../types.js';
import { formatStruct } from '../../engine/parser.js';
import { DEFAULT_SLICER_SIZE, MAX_SLICER_COLUMNS, MIN_SLICER_SIZE, SLICERS } from '../../slicers/slicer.js';
import { PIVOT_SLICERS, TABLE_SLICERS, USUAL_STYLE } from '../slicers.js';
import { drawnAt } from './drawings.js';
import { type BookReading, type SheetPart, type SheetReading, collect } from './sheet.js';
import { tableByNumber } from './tables.js';
import { type XmlAttributes, boolAttr, child, children, decodeXString, indexAttr } from './xml.js';

const MOST = SLICERS.limit * 4;

interface Cache {
  xml: string;
  /** Of a slicer on a table */
  table?: XmlAttributes;
}

/** The caches of the workbook by their names. */
const ofBook = new WeakMap<BookReading, Promise<Map<string, Cache>>>();

async function readCaches({ pkg, pace, relations }: BookReading): Promise<Map<string, Cache>> {
  const out = new Map<string, Cache>();
  await pace.each(relations, async ({ type, target, external }) => {
    const xml = type === 'slicerCache' && !external ? await pkg.text(target) : null;
    if (xml === null) return;
    const root = await pkg.parse(xml, ['extLst']);
    const table = children(child(root, 'extLst'), 'ext').flatMap((ext) => child(ext, 'tableSlicerCache') ?? [])[0];
    out.set(decodeXString(root.attrs.name ?? ''), { xml, table: table?.attrs });
  });
  return out;
}

interface Found {
  attrs: XmlAttributes;
  cache?: Cache;
}

const found = new WeakMap<SheetReading, Found[]>();

export const SLICERS_PART: SheetPart = {
  extensions: [TABLE_SLICERS, PIVOT_SLICERS],
  relations: ['slicer'],

  async prepare(sheet) {
    const { book } = sheet;
    await book.pace.each(sheet.relations, async ({ type, target, external }) => {
      const xml = type === 'slicer' && !external ? await book.pkg.text(target) : null;
      if (xml === null) return;
      let known = ofBook.get(book);
      if (!known) ofBook.set(book, (known = readCaches(book)));
      const caches = await known;
      const slicers = children(await book.pkg.parse(xml, []), 'slicer').map(({ attrs }): Found => ({ attrs, cache: caches.get(decodeXString(attrs.cache ?? '')) }));
      sheet.relatedText(xml, ...new Set(slicers.flatMap((s) => s.cache?.xml ?? [])));
      collect(found, sheet, slicers);
    });
  },

  // The tables of all sheets are known by then
  async finish(sheet) {
    const { pace } = sheet.book;
    const out: SheetSlicer[] = [];
    await pace.each(found.get(sheet) ?? [], async ({ attrs, cache }) => {
      const { name = '', caption, columnCount, showCaption, style } = attrs;
      const source = tableByNumber(sheet.book, cache?.table?.tableId);
      const column = source?.columns[source.columnIds.get(cache?.table?.column ?? '') ?? -1];
      const title = decodeXString(caption ?? name);
      const anchor = await drawnAt(sheet, decodeXString(name), MIN_SLICER_SIZE, DEFAULT_SLICER_SIZE);
      if (!source || column === undefined || !anchor || out.length >= MOST) {
        sheet.add('slicers', { ...(anchor ? { row: anchor.row, col: anchor.col } : {}), name: title });
        return;
      }
      if ((style ?? USUAL_STYLE) !== USUAL_STYLE || !boolAttr(showCaption, true)) sheet.add('slicer-details', { row: anchor.row, col: anchor.col, name: title });
      out.push({
        id: `slicer${out.length + 1}`,
        source: { table: source.table.id },
        field: `=${source.table.name}${formatStruct({ items: [], from: column, to: column })}`,
        ...(title !== column && title !== '' ? { title: title.slice(0, 255) } : {}),
        anchor,
        columns: Math.min(MAX_SLICER_COLUMNS, Math.max(1, indexAttr(columnCount) ?? 1)),
        sort: cache?.table?.sortOrder === 'descending' ? 'descending' : 'ascending',
      });
    });
    if (out.length > 0) sheet.out.slicers = out;
  },
};
