/**
 * Writes slicers on tables: how each looks (`xl/slicers/slicer1.xml`), what
 * those of one column share (`xl/slicerCaches/slicerCache1.xml`, part of the
 * workbook), and a name for it, without which Excel takes the file for
 * damaged. Where they lie is in the drawing. Slicers on our pivot tables,
 * which are formulas in the file, have no place in it.
 */
import type { SheetSlicer } from '../../types.js';
import { parseFormula } from '../../engine/parser.js';
import { foldCase } from '../../engine/values.js';
import { columnNames } from '../../tables/columns.js';
import { columnIndex } from '../../tables/structured-refs.js';
import { TABLE_SLICERS } from '../slicers.js';
import { placeOfCell } from '../memo.js';
import { attributes, element } from '../xml.js';
import { columnAttribute } from './tables.js';
import { encodeXString } from './xml.js';
import { NS } from './package.js';
import type { BookTable, BookWriting, SheetWriting } from './sheet.js';

const X15 = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
const RELATIONS = 'http://schemas.microsoft.com/office/2007/relationships';
/** Height of a button in EMU */
const BUTTON = 241300;

interface Cache {
  name: string;
  xml: string;
  sort: SheetSlicer['sort'];
}

interface BookSlicers {
  /** By table and column */
  caches: Map<string, Cache>;
  relations: string[];
  /** Names of slicers and caches so far, folded */
  taken: Set<string>;
}

const ofBook = new WeakMap<BookWriting, BookSlicers>();

function slicersOf(book: BookWriting): BookSlicers {
  let found = ofBook.get(book);
  if (!found) ofBook.set(book, (found = { caches: new Map(), relations: [], taken: new Set((book.workbook.names ?? []).map((n) => foldCase(n.name))) }));
  return found;
}

function freeName(wanted: string, taken: Set<string>, between: string): string {
  let name = wanted;
  for (let n = 1; taken.has(foldCase(name)); n++) name = `${wanted}${between}${n}`;
  taken.add(foldCase(name));
  return name;
}

/** The table a slicer filters and which of its columns, or null when either is gone. */
function columnOf({ source, field }: SheetSlicer, { tables, names: fileNames }: BookWriting): { on: BookTable; index: number; name: string; text: string } | null {
  const on = 'table' in source ? tables.get(source.table) : undefined;
  if (!on) return null;
  const { start, end } = on.table.range;
  const names = columnNames(Array.from({ length: end.col - start.col + 1 }, (_, i) => on.sheet.cells[`${start.row}:${start.col + i}`]));
  try {
    const node = parseFormula(field.slice(1));
    const index = node.t === 'struct' && node.ref.from !== undefined ? columnIndex(names, node.ref.from) : -1;
    return index < 0 ? null : { on, index, name: names[index], text: fileNames.columnFor(on.table.name, names[index])! };
  } catch {
    return null;
  }
}

export async function writeSlicers(target: SheetWriting): Promise<void> {
  const { sheet, book } = target;
  const { pkg } = book;
  const all = slicersOf(book);
  const caches = new Set<string>();
  let xml = '';
  for (const slicer of sheet.slicers ?? []) {
    const place = columnOf(slicer, book);
    if (!place) {
      target.add('slicers', { row: slicer.anchor.row, col: slicer.anchor.col, name: slicer.title });
      continue;
    }
    const { on, index, text } = place;
    // What reading takes for the column's name
    const column = text.replace(/\n/g, ' ');
    const key = `${on.number}:${index}`;
    let cache = all.caches.get(key);
    if (!cache) {
      const name = freeName(`Slicer_${column.replace(/[^\p{L}\p{N}_]/gu, '_').slice(0, 200)}`, all.taken, '');
      const { sort } = slicer;
      const content =
        `<slicerCacheDefinition${attributes({ xmlns: NS.x14, 'xmlns:x': NS.main, name, sourceName: columnAttribute(text) })}><extLst><x:ext uri="{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}" xmlns:x15="${X15}">` +
        element('x15:tableSlicerCache', { tableId: on.number, column: index + 1, sortOrder: sort === 'descending' ? sort : undefined }) +
        '</x:ext></extLst></slicerCacheDefinition>';
      const path = pkg.path('xl/slicerCaches/slicerCache#.xml');
      await pkg.add(path, 'application/vnd.ms-excel.slicerCache+xml', content);
      all.relations.push(pkg.relate(book.path, `${RELATIONS}/slicerCache`, path));
      target.ownNames.push({ name, text: '#N/A', global: true });
      all.caches.set(key, (cache = { name, xml: content, sort }));
    }
    // Slicers of one column are sorted alike in Excel
    if (cache.sort !== slicer.sort) target.add('slicer-details', { name: slicer.title ?? column });
    caches.add(cache.xml);
    const name = freeName(slicer.title ?? column, all.taken, ' ');
    xml += element('slicer', { name: encodeXString(name), cache: cache.name, caption: encodeXString(slicer.title ?? column), columnCount: slicer.columns > 1 ? slicer.columns : undefined, rowHeight: BUTTON });
    target.slicers.push({ name, anchor: slicer.anchor });
    target.placed('slicers', slicer.id, placeOfCell(slicer.anchor));
  }
  if (xml === '') return;
  const content = element('slicers', { xmlns: NS.x14, 'xmlns:x': NS.main }, xml);
  const path = pkg.path('xl/slicers/slicer#.xml');
  await pkg.add(path, 'application/vnd.ms-excel.slicer+xml', content);
  target.related.push(content, ...caches);
  const id = target.relate(`${RELATIONS}/slicer`, path);
  target.extension(TABLE_SLICERS, `<x14:slicerList>${element('x14:slicer', { 'r:id': id })}</x14:slicerList>`, ` xmlns:x15="${X15}"`);
}

/** What the workbook says of slicers: the content of an `<ext>`, or nothing. */
export function slicerCachesXml(book: BookWriting): string {
  const { relations } = slicersOf(book);
  if (relations.length === 0) return '';
  const list = relations.map((id) => element('x14:slicerCache', { 'r:id': id })).join('');
  return `<ext uri="{46BE6895-7355-4A93-B00E-2C351335B9C9}" xmlns:x15="${X15}"><x15:slicerCaches xmlns:x14="${NS.x14}">${list}</x15:slicerCaches></ext>`;
}
