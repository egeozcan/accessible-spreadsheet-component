/** Slicers as stored: checking them, and what rows, columns and renamed things do to them. */
import type { SheetSlicer } from '../types.js';
import { fitAnchor, moveAnchor, readAnchor } from '../objects/anchor.js';
import { field, isRecord } from '../objects/collection.js';
import { fieldReader } from '../objects/fields.js';
import { type NormalizeContext, type ObjectKind, isObjectId } from '../objects/kind.js';
import { adjustFormulaForStructureChange } from '../utils/references.js';

/** Smallest size of a slicer, in px: its title and one button. */
export const MIN_SLICER_SIZE = 80;
export const DEFAULT_SLICER_SIZE = { width: 192, height: 240 };
export const MAX_SLICER_COLUMNS = 20;
export const MAX_SLICER_TITLE = 255;

function source(value: unknown, path: string, ctx: NormalizeContext): SheetSlicer['source'] | undefined {
  const table = isRecord(value) ? field(value, 'table') : undefined;
  const pivot = isRecord(value) ? field(value, 'pivot') : undefined;
  const sheet = isRecord(value) ? field(value, 'sheet') : undefined;
  if (isObjectId(table) && pivot === undefined) return { table };
  if (isObjectId(pivot) && table === undefined && isObjectId(sheet)) return { pivot, sheet };
  return ctx.problem(path, 'must have the id of a table, or of a pivot table and its sheet'), undefined;
}

function normalize(input: unknown, ctx: NormalizeContext): SheetSlicer | null {
  if (!isRecord(input)) return ctx.problem(ctx.path, 'must be an object'), null;
  const read = fieldReader(input, ctx);
  const id = read.id();
  const from = source(field(input, 'source'), `${ctx.path}.source`, ctx);
  const by = read.formula('field');
  const title = read.text('title', MAX_SLICER_TITLE);
  const anchor = readAnchor(field(input, 'anchor'), `${ctx.path}.anchor`, ctx, MIN_SLICER_SIZE);
  const columns = field(input, 'columns') === undefined ? 1 : read.number('columns', 1, MAX_SLICER_COLUMNS);
  const sort = read.oneOf('sort', ['ascending', 'descending'] as const, 'ascending');
  if (columns !== undefined && !Number.isInteger(columns)) return ctx.problem(`${ctx.path}.columns`, 'must be a whole number'), null;
  if (id === undefined || !from || by === undefined || !anchor || columns === undefined || sort === undefined) return null;
  return { id, source: from, field: by, ...(title ? { title } : {}), anchor, columns, sort };
}

/**
 * The slicer with its field rewritten. The field of a table stays a
 * structured reference: when the table is turned into plain cells the slicer
 * waits for it, since undoing that brings the table back.
 */
function withField(slicer: SheetSlicer, map: (formula: string) => string): SheetSlicer {
  const next = map(slicer.field);
  if (next === slicer.field || (slicer.field.includes('[') && !next.includes('['))) return slicer;
  return { ...slicer, field: next };
}

export const SLICERS: ObjectKind<SheetSlicer> = {
  key: 'slicers',
  limit: 64,
  lastWriterWins: true,
  normalize,
  adjust(slicer, change, sheet) {
    const next = withField(slicer, (f) => adjustFormulaForStructureChange(f, change, { formulaSheet: sheet }));
    const anchor = moveAnchor(slicer.anchor, change);
    return anchor === slicer.anchor ? next : { ...next, anchor };
  },
  fit(slicer, rows, cols) {
    const anchor = fitAnchor(slicer.anchor, rows, cols);
    return anchor === slicer.anchor ? slicer : { ...slicer, anchor };
  },
  mapFormulas: (slicer, map) => withField(slicer, (f) => map(f)),
};
