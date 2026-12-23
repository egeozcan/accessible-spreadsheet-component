/** Sparklines as stored: one entry for a range of cells, its source relative to the first of them. */
import type { SheetSparkline } from '../types.js';
import { field, isRecord, moveRange } from '../objects/collection.js';
import { fieldReader } from '../objects/fields.js';
import type { NormalizeContext, ObjectKind } from '../objects/kind.js';
import { type StructureChange, adjustFormulaForStructureChange, shiftFormulaReferences } from '../utils/references.js';

function normalize(input: unknown, ctx: NormalizeContext): SheetSparkline | null {
  if (!isRecord(input)) return ctx.problem(ctx.path, 'must be an object'), null;
  const read = fieldReader(input, ctx);
  const id = read.id();
  const range = ctx.check.range(field(input, 'range'), `${ctx.path}.range`, ctx.rows, ctx.cols);
  const source = read.formula('source');
  const type = read.oneOf('type', ['line', 'column', 'winLoss'] as const, 'line');
  const axis = read.oneOf('axis', ['own', 'group'] as const, 'own');
  if (id === undefined || !range || source === undefined || type === undefined || axis === undefined) return null;
  const out: SheetSparkline = { id, range, source, type, markers: read.flag('markers') ?? false, axis };
  const color = read.color('color');
  if (color !== undefined) out.color = color;
  return out;
}

function adjust(sparkline: SheetSparkline, change: StructureChange, sheet: string): SheetSparkline | null {
  const range = moveRange(sparkline.range, change);
  if (!range) return null;
  // The source is written for the first cell: when that is deleted, for the first one left
  const start = change.axis === 'row' ? sparkline.range.start.row : sparkline.range.start.col;
  const first = change.kind === 'delete' && start >= change.index && start < change.index + change.count ? change.index + change.count : start;
  const offset = first - start;
  const anchored =
    offset === 0
      ? sparkline.source
      : shiftFormulaReferences(sparkline.source, change.axis === 'row' ? offset : 0, change.axis === 'col' ? offset : 0);
  const source = adjustFormulaForStructureChange(anchored, change, { formulaSheet: sheet });
  if (range === sparkline.range && source === sparkline.source) return sparkline;
  return { ...sparkline, range, source };
}

export const SPARKLINES: ObjectKind<SheetSparkline> = {
  key: 'sparklines',
  limit: 1024,
  lastWriterWins: true,
  normalize,
  adjust,
  fit(sparkline, rows, cols) {
    const { start, end } = sparkline.range;
    if (end.row < rows && end.col < cols) return sparkline;
    if (start.row >= rows || start.col >= cols) return null;
    return { ...sparkline, range: { start, end: { row: Math.min(end.row, rows - 1), col: Math.min(end.col, cols - 1) } } };
  },
  mapFormulas(sparkline, map) {
    const source = map(sparkline.source, sparkline.range.start);
    return source === sparkline.source ? sparkline : { ...sparkline, source };
  },
};
