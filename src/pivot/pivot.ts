/** The object beside a pivot table's formula: its name, number formats and style. */
import type { NumberFormatOptions, SheetPivot } from '../types.js';
import { field, isRecord } from '../objects/collection.js';
import { fieldReader } from '../objects/fields.js';
import type { NormalizeContext, ObjectKind } from '../objects/kind.js';
import { type StructureChange, shiftIndex } from '../utils/references.js';

export const MAX_PIVOT_NAME = 255;
/** Fields a pivot table may have a number format for. */
const MAX_FIELDS = 256;

function normalize(input: unknown, ctx: NormalizeContext): SheetPivot | null {
  if (!isRecord(input)) return ctx.problem(ctx.path, 'must be an object'), null;
  const read = fieldReader(input, ctx);
  const id = read.id();
  const name = read.text('name', MAX_PIVOT_NAME) ?? '';
  const style = read.oneOf('style', ['pivot', 'none'], 'pivot');
  const cell = field(input, 'cell');
  const at = isRecord(cell) ? { row: field(cell, 'row'), col: field(cell, 'col') } : {};
  const inside = (v: unknown, size: number): v is number => Number.isInteger(v) && (v as number) >= 0 && (v as number) < size;
  const row = at.row;
  const col = at.col;
  if (!inside(row, ctx.rows) || !inside(col, ctx.cols)) return ctx.problem(`${ctx.path}.cell`, 'must be a cell of the sheet'), null;
  const formats = (key: 'valueFormats' | 'labelFormats'): Array<NumberFormatOptions | null> | null => {
    const list = field(input, key) ?? [];
    if (!Array.isArray(list) || list.length > MAX_FIELDS) {
      return ctx.problem(`${ctx.path}.${key}`, `must be a list of at most ${MAX_FIELDS} entries`), null;
    }
    return list.map((f, i) => (f === null ? null : (ctx.check.numberFormat(f, `${ctx.path}.${key}[${i}]`) ?? null)));
  };
  const valueFormats = formats('valueFormats');
  const labelFormats = formats('labelFormats');
  if (id === undefined || style === undefined || !valueFormats || !labelFormats) return null;
  return { id, name, cell: { row, col }, valueFormats, labelFormats, style };
}

function adjust(pivot: SheetPivot, change: StructureChange): SheetPivot | null {
  const isRow = change.axis === 'row';
  const from = isRow ? pivot.cell.row : pivot.cell.col;
  const to = shiftIndex(from, change);
  if (to === null) return null;
  if (to === from) return pivot;
  return { ...pivot, cell: isRow ? { row: to, col: pivot.cell.col } : { row: pivot.cell.row, col: to } };
}

export const PIVOTS: ObjectKind<SheetPivot> = {
  key: 'pivots',
  limit: 128,
  lastWriterWins: true,
  normalize,
  adjust,
  fit: (pivot, rows, cols) => (pivot.cell.row < rows && pivot.cell.col < cols ? pivot : null),
  mapFormulas: (pivot) => pivot,
};
