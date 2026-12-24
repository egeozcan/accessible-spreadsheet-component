/** Sparklines, both ways: an extension of a worksheet that has every cell and its source one by one. */
import { type CellCoord, type SheetSparkline, coordToRef } from '../types.js';
import { SPARKLINES } from '../charts/sparkline.js';
import { shiftFormulaReferences } from '../utils/references.js';
import { cssToHex } from './colors.js';
import { NS } from './package.js';
import { type SheetPart, type SheetReading, parseCell } from './reading.js';
import { type SheetRange, readReference, referenceText } from './references.js';
import type { SheetWriting } from './writing.js';
import { type XmlNode, boolAttr, child, children, element, encodeXString, numberAttr, textElement } from './xml.js';

const EXTENSION = '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}';
const TYPES: Readonly<Record<string, SheetSparkline['type']>> = { line: 'line', column: 'column', stacked: 'winLoss' };
/** The colour of Excel's own, which stands for the one the grid gives */
const DEFAULT_COLOR = { theme: 4, tint: -0.499984740745262 };
/** What can be marked that isn't here */
const MARKS = ['high', 'low', 'first', 'last', 'displayXAxis', 'displayHidden', 'rightToLeft', 'dateAxis'];

interface Single {
  cell: CellCoord;
  source: SheetRange;
}

/** Whether going from one cell to the next moves the source along (`relative`), leaves it (`fixed`), or neither. */
function step(a: Single, b: Single): { row: 'relative' | 'fixed'; col: 'relative' | 'fixed' } | null {
  if (a.source.sheet !== b.source.sheet) return null;
  const [rows, cols] = [b.cell.row - a.cell.row, b.cell.col - a.cell.col];
  const along = (axis: 'row' | 'col', by: number) => {
    const from = b.source.start[axis] - a.source.start[axis];
    if (b.source.end[axis] - a.source.end[axis] !== from) return null;
    return from === by ? 'relative' : from === 0 ? 'fixed' : null;
  };
  const row = along('row', rows);
  const col = along('col', cols);
  return row && col && { row, col };
}

interface Block {
  first: Single;
  end: CellCoord;
  fixed: { row: boolean; col: boolean };
}

/** Cells whose sources follow each other as those of one range do. */
function blocks(singles: Single[]): Block[] {
  const sorted = [...singles].sort((a, b) => a.cell.col - b.cell.col || a.cell.row - b.cell.row);
  const columns: Block[] = [];
  let last: Single | undefined;
  for (const single of sorted) {
    const block = columns[columns.length - 1];
    const next = last && last.cell.col === single.cell.col && last.cell.row + 1 === single.cell.row ? step(last, single) : null;
    const one = block?.first === last;
    if (next && (one || block.fixed.row === (next.row === 'fixed'))) {
      block.fixed.row = next.row === 'fixed';
      block.end = single.cell;
    } else columns.push({ first: single, end: single.cell, fixed: { row: false, col: false } });
    last = single;
  }
  const out: Block[] = [];
  /** The blocks that end at a column, by their first and last row */
  const open = new Map<string, Block>();
  for (const block of columns) {
    const key = `${block.first.cell.row}:${block.end.row}`;
    const before = open.get(key);
    const next = before && before.end.col + 1 === block.first.cell.col && before.fixed.row === block.fixed.row ? step({ cell: { row: before.first.cell.row, col: before.end.col }, source: lastColumn(before) }, block.first) : null;
    if (before && next && (before.first.cell.col === before.end.col || before.fixed.col === (next.col === 'fixed'))) {
      before.fixed.col = next.col === 'fixed';
      before.end = block.end;
    } else {
      out.push(block);
      open.set(key, block);
    }
  }
  return out;
}

/** The source of the first cell in the last column of a block. */
function lastColumn({ first, end, fixed }: Block): SheetRange {
  const by = fixed.col ? 0 : end.col - first.cell.col;
  const { sheet, start, end: to } = first.source;
  return { sheet, start: { row: start.row, col: start.col + by }, end: { row: to.row, col: to.col + by } };
}

function readGroup(group: XmlNode, sheet: SheetReading, out: SheetSparkline[]): void {
  const { attrs } = group;
  const singles: Single[] = [];
  let lost = 0;
  for (const spark of children(child(group, 'sparklines'), 'sparkline')) {
    const cell = parseCell(child(spark, 'sqref')?.text.trim());
    const source = readReference(sheet, child(spark, 'f')?.text);
    const { rows, cols } = sheet.size();
    if (cell && source && cell.row < rows && cell.col < cols) singles.push({ cell, source });
    else lost++;
  }
  const type = Object.prototype.hasOwnProperty.call(TYPES, attrs.type ?? 'line') ? TYPES[attrs.type ?? 'line'] : 'line';
  const color = child(group, 'colorSeries');
  const usual = color?.attrs.theme === '4' && Math.abs((numberAttr(color.attrs.tint) ?? 0) - DEFAULT_COLOR.tint) < 0.001;
  const hex = usual ? null : sheet.book.styles.color(color);
  const together = attrs.minAxisType === 'group' && attrs.maxAxisType === 'group';
  const own = (attrs.minAxisType ?? 'individual') === 'individual' && (attrs.maxAxisType ?? 'individual') === 'individual';
  if ((!together && !own) || MARKS.some((mark) => boolAttr(attrs[mark])) || (type !== 'winLoss' && boolAttr(attrs.negative)) || (attrs.displayEmptyCellsAs ?? 'zero') !== 'gap') sheet.add('sparkline-details');
  for (const { first, end, fixed } of blocks(singles)) {
    if (out.length >= SPARKLINES.limit) {
      lost += (end.row - first.cell.row + 1) * (end.col - first.cell.col + 1);
      continue;
    }
    out.push({
      id: `spark${out.length + 1}`,
      range: { start: first.cell, end },
      source: `=${referenceText(first.source, sheet.name, fixed)}`,
      type,
      markers: type === 'line' && boolAttr(attrs.markers),
      axis: together ? 'group' : 'own',
      ...(hex ? { color: `#${hex}` } : {}),
    });
  }
  if (lost > 0) sheet.add('sparklines', { count: lost });
}

const groups = new WeakMap<SheetReading, XmlNode[]>();

export const SPARKLINES_PART: SheetPart = {
  extensions: [EXTENSION],
  read(node, sheet) {
    const found = children(child(node, 'sparklineGroups'), 'sparklineGroup');
    groups.set(sheet, [...(groups.get(sheet) ?? []), ...found]);
    for (const group of found) {
      for (const spark of children(child(group, 'sparklines'), 'sparkline')) {
        const cell = parseCell(child(spark, 'sqref')?.text.trim());
        if (cell) sheet.claim({ start: cell, end: cell });
      }
    }
  },
  finish(sheet) {
    const out: SheetSparkline[] = [];
    for (const group of groups.get(sheet) ?? []) readGroup(group, sheet, out);
    if (out.length > 0) sheet.out.sparklines = out;
  },
};

export async function writeSparklines(target: SheetWriting): Promise<void> {
  const { sheet, book } = target;
  const cells = book.computed.chartCells(sheet.id);
  let xml = '';
  for (const { range, source, type, markers, color, axis } of sheet.sparklines ?? []) {
    const { start, end } = range;
    let singles = '';
    let lost = 0;
    for (let row = start.row; row <= end.row; row++) {
      for (let col = start.col; col <= end.col; col++) {
        const place = cells.referenceOf(shiftFormulaReferences(source, row - start.row, col - start.col));
        if (!place) lost++;
        else singles += element('x14:sparkline', {}, textElement('xm:f', encodeXString(referenceText(place, undefined, { row: false, col: false }))) + `<xm:sqref>${coordToRef({ row, col })}</xm:sqref>`);
      }
      if (book.pace.due) await book.pace.pause();
    }
    if (lost > 0) target.add('sparklines', { ...start, count: lost });
    if (singles === '') continue;
    const read = color === undefined ? null : cssToHex(color);
    if (color !== undefined && !read?.solid) target.add('colors');
    const type14 = Object.keys(TYPES).find((key) => TYPES[key] === type);
    xml += element(
      'x14:sparklineGroup',
      {
        type: type === 'line' ? undefined : type14,
        displayEmptyCellsAs: 'gap',
        markers: markers || undefined,
        negative: type === 'winLoss' || undefined,
        minAxisType: axis === 'group' ? 'group' : undefined,
        maxAxisType: axis === 'group' ? 'group' : undefined,
      },
      element('x14:colorSeries', read ? { rgb: `FF${read.hex.toUpperCase()}` } : DEFAULT_COLOR) +
        element('x14:colorNegative', { rgb: 'FFD00000' }) +
        element('x14:sparklines', {}, singles)
    );
  }
  if (xml) target.extension(EXTENSION, element('x14:sparklineGroups', { 'xmlns:xm': NS.xm }, xml));
}
