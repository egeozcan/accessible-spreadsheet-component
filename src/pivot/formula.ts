/**
 * A pivot table's model as a `GROUPBY` or `PIVOTBY` formula, and back. The
 * formula is written so that Excel computes the same. Reading accepts only
 * what writing gives: `readPivot()` writes what it read again and compares,
 * so a formula somebody changed is never taken for something it is not.
 */
import { type Node, type RefInfo, parseFormula } from '../engine/parser.js';
import { isErrorCode } from '../engine/values.js';
import {
  type PivotField,
  type PivotFilter,
  type PivotGrouping,
  type PivotItem,
  type PivotModel,
  type PivotSource,
  type PivotSummary,
  type PivotTotals,
  type PivotValue,
  type PivotValueSort,
  PIVOT_SHARES,
  columnOf,
  normalizePivot,
} from './model.js';

const FUNCTIONS: Record<PivotSummary, string> = {
  sum: 'SUM',
  average: 'AVERAGE',
  count: 'COUNTA',
  countNumbers: 'COUNT',
  max: 'MAX',
  min: 'MIN',
  product: 'PRODUCT',
  median: 'MEDIAN',
  stdev: 'STDEV.S',
  stdevp: 'STDEV.P',
  var: 'VAR.S',
  varp: 'VAR.P',
  distinct: 'LAMBDA(x,ROWS(UNIQUE(x)))',
  shareOfSum: 'PERCENTOF',
  shareOfCount: 'LAMBDA(x,y,ROWS(x)/ROWS(y))',
};

const text = (s: string) => `"${s.replace(/"/g, () => '""')}"`;
const literal = (v: PivotItem) => (typeof v === 'string' ? text(v) : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v));
const stack = (parts: string[]) => (parts.length === 1 ? parts[0] : `HSTACK(${parts.join(',')})`);

function grouped(cells: string, by: PivotGrouping | undefined): string {
  if (by === undefined) return cells;
  const group = typeof by === 'object' ? `FLOOR(${cells},${by.size})` : by === 'quarter' ? `"Q"&ROUNDUP(MONTH(${cells})/3,0)` : `${by.toUpperCase()}(${cells})`;
  // An empty cell has no year: without this it would be a date in 1899
  return `IF(ISBLANK(${cells}),"",${group})`;
}

function totalDepth(totals: PivotTotals, levels: number): number {
  const depth = totals === 'none' ? 0 : totals.startsWith('grand') ? 1 : levels;
  return totals.endsWith('First') ? -depth : depth;
}

function sortOrder(fields: PivotField[], sort: PivotValueSort | undefined): string {
  if (sort) return String((fields.length + 1 + sort.value) * (sort.descending ? -1 : 1));
  if (!fields.some((f) => f.descending)) return '';
  const order = fields.map((f, i) => (f.descending ? -(i + 1) : i + 1));
  return order.length === 1 ? String(order[0]) : `{${order.join(',')}}`;
}

function condition({ items, blanks, exclude }: PivotFilter, cells: string): string {
  const parts: string[] = [];
  if (items.length > 0) parts.push(`ISNUMBER(XMATCH(${cells},{${items.map(literal).join(';')}}))`);
  if (blanks) parts.push(`ISBLANK(${cells})`);
  if (exclude) return `NOT(${parts.join('+')})`;
  return parts.length > 1 ? `(${parts.join('+')})` : parts[0];
}

/** The formula of a model `pivotProblem()` has nothing against. */
export function writePivot(model: PivotModel, source: PivotSource): string {
  const m = normalizePivot(model, source);
  const cells = (field: string, header = false) => source.reference(columnOf(source, field), header);
  const field = ({ field: name, by, caption }: PivotField | (PivotValue & { by?: undefined })) =>
    caption === undefined ? cells(name, true) : `VSTACK(${text(caption)},${grouped(cells(name), by)})`;
  const functions = m.values.map((v) => FUNCTIONS[v.summary]);
  const args = [stack(m.rows.map(field))];
  if (m.columns.length > 0) args.push(stack(m.columns.map(field)));
  args.push(stack(m.values.map(field)), functions.every((f) => f === functions[0]) ? functions[0] : stack(functions), '3');
  args.push(String(totalDepth(m.rowTotals, m.rows.length)), sortOrder(m.rows, m.rowSort));
  if (m.columns.length > 0) args.push(String(totalDepth(m.columnTotals, m.columns.length)), sortOrder(m.columns, m.columnSort));
  args.push(m.filters.length === 0 ? '' : `VSTACK(TRUE,${m.filters.map((f) => condition(f, cells(f.field))).join('*')})`);
  if (m.shareOf && m.shareOf !== 'column') args.push(String(PIVOT_SHARES.indexOf(m.shareOf)));
  while (args[args.length - 1] === '') args.pop();
  return `=${m.columns.length > 0 ? 'PIVOTBY' : 'GROUPBY'}(${args.join(',')})`;
}

/**
 * A formula for the rows behind a number of a pivot table: those its filters
 * keep that belong to the groups named (field by field, with its label).
 */
export function detailsFormula(model: PivotModel, source: PivotSource, groups: ReadonlyArray<{ field: PivotField; label: PivotItem }>): string {
  const cells = (field: string) => source.reference(columnOf(source, field), false);
  const conditions = [
    ...(model.filters ?? []).map((f) => condition(f, cells(f.field))),
    // Rows whose label is an error are a group too, and equal to nothing
    ...groups.map(({ field, label }) => {
      const labels = grouped(cells(field.field), field.by);
      const same = typeof label === 'string' && isErrorCode(label) ? `ERROR.TYPE(${labels})=ERROR.TYPE(${label})` : `${labels}=${literal(label)}`;
      return `IFERROR(${same},FALSE)`;
    }),
  ];
  const rows = conditions.length > 0 ? `FILTER(${source.whole('data')},${conditions.join('*')})` : source.whole('data');
  // A blank cell in an array would show as 0
  return `=LET(rows,VSTACK(${source.whole('header')},${rows}),IF(rows="","",rows))`;
}

/** A formula for the distinct values of a field in the rows that the filters of the other fields keep; an error when there are none. */
export function remainingItemsFormula(model: PivotModel, source: PivotSource, field: string): string {
  const cells = (name: string) => source.reference(columnOf(source, name), false);
  const others = (model.filters ?? []).filter((f) => columnOf(source, f.field) !== columnOf(source, field));
  const rows = others.length > 0 ? `FILTER(${cells(field)},${others.map((f) => condition(f, cells(f.field))).join('*')})` : cells(field);
  return `=UNIQUE(${rows})`;
}

// ─── Reading ────────────────────────────────────────────

/** One column of a source as a formula names it. */
export interface PivotReference {
  table?: { name: string; column: string };
  /** A column of cells below a header (`first` is the header's row) */
  cells?: { sheet: string | undefined; col: number; first: number; last: number };
}

/** Finds the source that has all the columns a formula names, or null. */
export type FindSource = (references: PivotReference[]) => { source: PivotSource; columnOf(reference: PivotReference): number } | null;

class NotAPivot extends Error {}

function no(): never {
  throw new NotAPivot();
}

type Call = Extract<Node, { t: 'call' }>;

function call(node: Node | null | undefined, name: string, count?: number): Array<Node | null> {
  if (node?.t !== 'call' || node.name.toUpperCase() !== name || (count !== undefined && node.args.length !== count)) return no();
  return node.args;
}

function isCall(node: Node | null | undefined, name: string): node is Call {
  return node?.t === 'call' && node.name.toUpperCase() === name;
}

function constant(node: Node | null | undefined): PivotItem {
  if (node?.t === 'num' || node?.t === 'str' || node?.t === 'bool') return node.v;
  if (node?.t === 'unary' && node.op === '-' && node.x.t === 'num') return -node.x.v;
  return no();
}

function integer(node: Node | null | undefined): number {
  const v = constant(node);
  return typeof v === 'number' ? v : no();
}

function rangeReference(ref: RefInfo, header: boolean): PivotReference {
  const { start, end } = ref;
  if ((ref.kind !== 'range' && ref.kind !== 'cell') || start.col !== end.col) return no();
  return { cells: { sheet: ref.sheet, col: start.col, first: header ? start.row : start.row - 1, last: end.row } };
}

/** The column a node names, with its header or without. */
function reference(node: Node | null | undefined, header: boolean): PivotReference {
  if (node?.t === 'ref') return rangeReference(node.ref, header);
  if (node?.t !== 'struct' || node.table === null || node.ref.from === undefined || node.ref.to !== node.ref.from) return no();
  return { table: { name: node.table, column: node.ref.from } };
}

const unstack = (node: Node | null | undefined): Array<Node | null> => (isCall(node, 'HSTACK') ? node.args : [node ?? no()]);

interface ReadField {
  reference: PivotReference;
  by?: PivotGrouping;
  caption?: string;
}

function readField(node: Node | null): ReadField {
  if (!isCall(node, 'VSTACK')) return { reference: reference(node, true) };
  const [title, all] = node.args;
  // The formula is written again and compared, so the test of the IF needs no look here
  const values = isCall(all, 'IF') ? all.args[2] : all;
  if (title?.t !== 'str' || !values) return no();
  const field = (cells: Node | null, by?: PivotGrouping): ReadField => ({
    reference: reference(cells, false),
    caption: title.v,
    ...(by === undefined ? {} : { by }),
  });
  if (values.t === 'bin' && values.op === '&') {
    const [quotient] = call(values.r, 'ROUNDUP', 2);
    return quotient?.t === 'bin' ? field(call(quotient.l, 'MONTH', 1)[0], 'quarter') : no();
  }
  if (isCall(values, 'FLOOR')) return field(values.args[0], { size: integer(values.args[1]) });
  const period = (['year', 'month', 'day'] as const).find((by) => isCall(values, by.toUpperCase()));
  return period ? field(call(values, period.toUpperCase(), 1)[0], period) : field(values);
}

function readSummary(node: Node | null): PivotSummary {
  const found = (Object.keys(FUNCTIONS) as PivotSummary[]).find((key) => sameNode(node, parseFormula(FUNCTIONS[key])));
  return found ?? no();
}

function readTotals(node: Node | null | undefined): PivotTotals {
  const depth = integer(node);
  if (depth === 0) return 'none';
  return `${Math.abs(depth) === 1 ? 'grand' : 'all'}${depth < 0 ? 'First' : ''}` as PivotTotals;
}

function readSort(node: Node | null | undefined, fields: ReadField[]): { sort?: PivotValueSort; descending: boolean[] } {
  if (!node) return { descending: [] };
  const list = node.t === 'array' ? node.rows[0].map(integer) : [integer(node)];
  if (list.length === 1 && Math.abs(list[0]) > fields.length) {
    return { sort: { value: Math.abs(list[0]) - fields.length - 1, ...(list[0] < 0 ? { descending: true } : {}) }, descending: [] };
  }
  return { descending: fields.map((_, i) => list.includes(-(i + 1))) };
}

function readFilters(node: Node | null | undefined): Array<Omit<PivotFilter, 'field'> & { reference: PivotReference }> {
  if (!node) return [];
  const [, product] = call(node, 'VSTACK', 2);
  const factors: Node[] = [];
  let rest = product ?? no();
  while (rest.t === 'bin' && rest.op === '*') {
    factors.unshift(rest.r);
    rest = rest.l;
  }
  return [rest, ...factors].map((factor) => {
    const exclude = isCall(factor, 'NOT');
    const kept = exclude ? (factor.args[0] ?? no()) : factor;
    const parts = kept.t === 'bin' && kept.op === '+' ? [kept.l, kept.r] : [kept];
    const blank = parts.find((p) => isCall(p, 'ISBLANK')) as Call | undefined;
    const matched = parts.find((p) => isCall(p, 'ISNUMBER')) as Call | undefined;
    const [cells, items] = matched ? call(matched.args[0], 'XMATCH', 2) : [blank?.args[0], null];
    if (matched && items?.t !== 'array') no();
    return {
      reference: reference(cells, false),
      items: items?.t === 'array' ? items.rows.map((row) => constant(row[0])) : [],
      ...(blank ? { blanks: true } : {}),
      ...(exclude ? { exclude: true } : {}),
    };
  });
}

/** Whether two formulas are the same but for spaces and the case of names. */
function sameNode(a: unknown, b: unknown): boolean {
  if (typeof a === 'string' && typeof b === 'string') return a === b || a.toUpperCase() === b.toUpperCase();
  if (typeof a !== 'object' || typeof b !== 'object' || a === null || b === null) return a === b;
  const left = a as Record<string, unknown>;
  const right = b as Record<string, unknown>;
  const keys = Object.keys(left);
  return keys.length === Object.keys(right).length && keys.every((key) => key in right && sameNode(left[key], right[key]));
}

function parsed(formula: string): Node | null {
  try {
    return parseFormula(formula);
  } catch {
    return null;
  }
}

/** Whether a formula is a pivot table: a `GROUPBY` or `PIVOTBY`, however it is written. */
export function isPivotFormula(raw: string): boolean {
  if (!/^=\s*(GROUPBY|PIVOTBY)\s*\(/i.test(raw)) return false;
  const node = parsed(raw.slice(1));
  return isCall(node, 'GROUPBY') || isCall(node, 'PIVOTBY');
}

/** The model of a pivot table's formula; null when it says something a model can't. */
export function readPivot(raw: string, find: FindSource): { model: PivotModel; source: PivotSource } | null {
  const node = isPivotFormula(raw) ? (parsed(raw.slice(1)) as Call) : null;
  if (!node) return null;
  try {
    const args = [...node.args];
    const pivot = node.name.toUpperCase() === 'PIVOTBY';
    const rows = unstack(args.shift()).map(readField);
    const columns = pivot ? unstack(args.shift()).map(readField) : [];
    const values = unstack(args.shift()).map(readField);
    const functions = unstack(args.shift()).map(readSummary);
    args.shift();
    const rowTotals = readTotals(args.shift());
    const rowSort = readSort(args.shift(), rows);
    const columnTotals = pivot ? readTotals(args.shift()) : 'none';
    const columnSort = pivot ? readSort(args.shift(), columns) : { descending: [] };
    const filters = readFilters(args.shift());
    const share = args.shift();
    const found = find([...rows, ...columns, ...values, ...filters].map((f) => f.reference));
    if (!found) return null;
    const name = (r: PivotReference) => found.source.columns[found.columnOf(r)] ?? no();
    const field = (descending: boolean[]) => ({ reference: r, by, caption }: ReadField, i: number): PivotField => ({
      field: name(r),
      ...(by === undefined ? {} : { by }),
      ...(caption === undefined ? {} : { caption }),
      ...(descending[i] ? { descending: true } : {}),
    });
    const model = normalizePivot(
      {
        source: found.source.name,
        rows: rows.map(field(rowSort.descending)),
        columns: columns.map(field(columnSort.descending)),
        values: values.map((v, i) => ({ field: name(v.reference), summary: functions[functions.length === 1 ? 0 : i] ?? no(), caption: v.caption })),
        filters: filters.map(({ reference: r, ...rest }) => ({ field: name(r), ...rest })),
        rowTotals,
        columnTotals,
        rowSort: rowSort.sort,
        columnSort: columnSort.sort,
        shareOf: share ? PIVOT_SHARES[integer(share)] : undefined,
      },
      found.source
    );
    const written = parsed(writePivot(model, found.source).slice(1));
    return sameNode(written, node) ? { model, source: found.source } : null;
  } catch (e) {
    if (e instanceof NotAPivot) return null;
    throw e;
  }
}
