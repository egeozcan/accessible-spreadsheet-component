/**
 * What GROUPBY and PIVOTBY compute: rows grouped by one or more fields (and
 * columns by others), values aggregated per group, totals and headers. Pure:
 * it gets values and functions to call, and returns an array with a
 * description of what its rows and columns are (`ArrayLayout`).
 */
import type { ArrayLayout, LayoutGroup } from './arrays.js';
import { checkArraySize } from './arrays.js';
import { compareForSort } from './functions.js';
import { RangeValue, foldText, isErrorCode, toBoolean, toNumber, toText } from './values.js';
import { room, tick } from './watch.js';

export interface AggregateFunction {
  /** What its column is called: `SUM`, or the label given for it */
  label: string;
  /** It takes the values its result is a share of as a second argument (PERCENTOF) */
  wantsTotal: boolean;
  /** Errors are returned as their code */
  call(values: RangeValue, total?: RangeValue): unknown;
}

export interface GroupRequest {
  rowFields: RangeValue;
  /** Null for GROUPBY */
  colFields: RangeValue | null;
  values: RangeValue;
  functions: AggregateFunction[];
  /** The functions were given as a column: their results are below each other */
  stacked: boolean;
  /** Names were given for the functions, so they are shown even for one */
  labelled: boolean;
  /** 0 none, 1 there are but don't show, 2 none but make some, 3 there are, show them */
  headers: number | undefined;
  rowTotals: number | undefined;
  rowSort: number[] | undefined;
  colTotals: number | undefined;
  colSort: number[] | undefined;
  filter: RangeValue | undefined;
  /** Rows of fields side by side without a hierarchy between them (`field_relationship` 1) */
  flat: boolean;
  /** What a share is of: 0 its column, 1 its row, 2 everything, 3 the parent column, 4 the parent row */
  relativeTo: number;
  words: { total: string; grandTotal: string };
  /** Called often: throws when the evaluation has run too long */
  check(): void;
}

/** A group: the rows whose fields start with its labels. */
interface Group {
  labels: unknown[];
  parent: Group | null;
  children: Group[];
  rows: number[];
}

interface Entry {
  kind: LayoutGroup['kind'];
  group: Group;
}

interface Axis {
  root: Group;
  /** Levels: the number of fields */
  depth: number;
  entries: Entry[];
  /** The leaf group of each data row, by row number */
  leaf: Map<number, Group>;
  totalLabel: string;
}

/** About how many bytes the notes about a row and a group take */
const ROW = 60;
const GROUP = 700;

const fail = (code = '#VALUE!'): never => {
  throw new Error(code);
};

/** Values that are one group: text ignoring case, numbers and text apart, blank and "" together. */
function groupKey(v: unknown): string {
  if (v === undefined || v === '') return '';
  if (typeof v === 'string') return `s${foldText(v)}`;
  if (v instanceof RangeValue) return `a${toText(v)}`;
  return `${typeof v}${v}`;
}

function buildTree(fields: RangeValue, rows: number[], check: () => void): { root: Group; leaf: Map<number, Group> } {
  const root: Group = { labels: [], parent: null, children: [], rows };
  const leaf = new Map<number, Group>();
  const byKey = new Map<Group, Map<string, Group>>([[root, new Map()]]);
  let groups = 0;
  rows.forEach((row, n) => {
    if (n % 1000 === 0) {
      check();
      room(ROW * rows.length + GROUP * groups);
    }
    let group = root;
    tick(3 * fields.cols);
    for (let level = 0; level < fields.cols; level++) {
      const value = fields.get(row, level);
      const children = byKey.get(group)!;
      const key = groupKey(value);
      let child = children.get(key);
      if (!child) {
        child = { labels: [...group.labels, value ?? ''], parent: group, children: [], rows: [] };
        children.set(key, child);
        byKey.set(child, new Map());
        group.children.push(child);
        groups++;
      }
      child.rows.push(row);
      group = child;
    }
    leaf.set(row, group);
  });
  return { root, leaf };
}

/** A label for sorting: blanks go last, as in SORT. */
const sortable = (group: Group, level: number): unknown => (group.labels[level] === '' ? undefined : group.labels[level]);

/** Put groups in order. `valueOf` is the aggregated value of a group in a values column, for sorting by it. */
function sortTree(root: Group, depth: number, sort: number[], flat: boolean, valueOf: (group: Group, column: number) => unknown): Group[] {
  const directions = Array.from({ length: depth }, (_, level) => {
    const by = sort.find((s) => Math.abs(s) === level + 1);
    return by !== undefined && by < 0 ? -1 : 1;
  });
  const byValue = sort.find((s) => Math.abs(s) > depth);
  if (byValue !== undefined && sort.length > 1) fail();
  const column = byValue === undefined ? -1 : Math.abs(byValue) - depth - 1;
  const cache = new Map<Group, unknown>();
  const value = (g: Group) => {
    if (!cache.has(g)) cache.set(g, valueOf(g, column));
    return cache.get(g);
  };
  const leaves: Group[] = [];
  const order = (a: Group, b: Group, level: number) => compareForSort(sortable(a, level), sortable(b, level), directions[level]);
  const compare = (a: Group, b: Group): number =>
    (byValue === undefined ? 0 : compareForSort(value(a), value(b), byValue < 0 ? -1 : 1)) || order(a, b, a.labels.length - 1);
  const visit = (group: Group): void => {
    if (group.children.length === 0) leaves.push(group);
    group.children.sort(compare);
    group.children.forEach(visit);
  };
  visit(root);
  if (flat) {
    // Every field counts on its own, in the order asked for, the rest left to right
    const levels = [...sort.filter((s) => Math.abs(s) <= depth).map((s) => Math.abs(s) - 1)];
    for (let level = 0; level < depth; level++) if (!levels.includes(level)) levels.push(level);
    leaves.sort((a, b) => {
      if (byValue !== undefined) return compareForSort(value(a), value(b), byValue < 0 ? -1 : 1);
      for (const level of levels) {
        const c = order(a, b, level);
        if (c !== 0) return c;
      }
      return 0;
    });
  }
  return leaves;
}

function makeAxis(
  request: GroupRequest,
  fields: RangeValue,
  rows: number[],
  totals: number | undefined,
  sort: number[] | undefined,
  valueOf: (group: Group, column: number) => unknown,
  valueColumns: number
): Axis {
  const depth = fields.cols;
  const { flat } = request;
  const total = totals ?? (flat || depth === 1 ? 1 : 2);
  const subtotals = Math.abs(total) - 1;
  if (subtotals > 0 && (flat || subtotals >= depth)) fail();
  for (const s of sort ?? []) if (s === 0 || Math.abs(s) > depth + valueColumns) fail();
  const { root, leaf } = buildTree(fields, rows, request.check);
  const leaves = sortTree(root, depth, sort ?? [], flat, valueOf);
  const entries: Entry[] = [];
  const first = total < 0;
  const grand: Entry = { kind: 'grand', group: root };
  if (total !== 0 && first) entries.push(grand);
  if (flat) for (const group of leaves) entries.push({ kind: 'item', group });
  else {
    const visit = (group: Group, level: number): void => {
      if (level === depth) {
        entries.push({ kind: 'item', group });
        return;
      }
      const own: Entry | null = level > 0 && level <= subtotals ? { kind: 'subtotal', group } : null;
      if (own && first) entries.push(own);
      for (const child of group.children) visit(child, level + 1);
      if (own && !first) entries.push(own);
    };
    visit(root, 0);
  }
  if (total !== 0 && !first) entries.push(grand);
  return { root, depth, entries, leaf, totalLabel: subtotals > 0 ? request.words.grandTotal : request.words.total };
}

/** The labels of an entry, one per level. */
function labelsOf(entry: Entry, axis: Axis): unknown[] {
  const labels = entry.kind === 'grand' ? [axis.totalLabel] : [...entry.group.labels];
  while (labels.length < axis.depth) labels.push('');
  return labels;
}

export function computeGroups(request: GroupRequest): RangeValue {
  const { rowFields, colFields, values, functions, stacked, check } = request;
  const all = values.rows;
  if (rowFields.rows !== all || (colFields && colFields.rows !== all) || functions.length === 0) fail();
  if (request.headers !== undefined && ![0, 1, 2, 3].includes(request.headers)) fail();
  if (![0, 1, 2, 3, 4].includes(request.relativeTo)) fail();

  // Headers: said, or seen (text above a number)
  const seen = all > 1 && typeof values.get(0, 0) === 'string' && !isErrorCode(values.get(0, 0)) && typeof values.get(1, 0) === 'number';
  const hasHeader = request.headers === undefined ? seen : request.headers === 1 || request.headers === 3;
  const deep = rowFields.cols > 1 || (colFields?.cols ?? 0) > 1;
  const showFields = request.headers === undefined ? hasHeader && deep : request.headers >= 2;
  const name = (fields: RangeValue, col: number, made: string) => (hasHeader ? toText(fields.get(0, col)) : request.headers === 2 ? `${made} ${col + 1}` : '');
  const names = (fields: RangeValue, made: string) => Array.from({ length: fields.cols }, (_, c) => name(fields, c, made));
  const rowNames = names(rowFields, 'Row Field');
  const colNames = colFields ? names(colFields, 'Column Field') : [];
  const valueNames = names(values, 'Value');

  // The rows that count
  const from = hasHeader ? 1 : 0;
  const { filter } = request;
  const skip = filter && filter.rows === all ? 0 : from;
  if (filter && (filter.cols !== 1 || (filter.rows !== all && filter.rows !== all - from))) fail();
  const rows: number[] = [];
  for (let row = from; row < all; row++) {
    if (filter) {
      const keep = filter.get(row - skip, 0);
      if (isErrorCode(keep)) fail(keep);
      if (!toBoolean(keep)) continue;
    }
    rows.push(row);
  }
  if (rows.length === 0) fail('#CALC!');

  // One function goes for every value column and one column to every function; as many of both are pairs
  const n = values.cols;
  const m = functions.length;
  if (n > 1 && m > 1 && n !== m) fail();
  const paired = n > 1 && n === m && !stacked;
  const uses = stacked
    ? functions.map((fn) => ({ fn, columns: Array.from({ length: n }, (_, c) => c) }))
    : [{ fn: null, columns: [] as number[] }];
  const across = stacked
    ? Array.from({ length: n }, (_, column) => ({ column, fn: null as AggregateFunction | null }))
    : Array.from({ length: Math.max(n, m) }, (_, i) => ({ column: n === 1 ? 0 : i, fn: functions[m === 1 ? 0 : i] as AggregateFunction | null }));

  // Values of a set of rows, as the functions get them
  const pick = (of: number[], column: number) => {
    tick(of.length);
    return RangeValue.column(of.map((row) => values.get(row, column)));
  };
  const everything = across.map(() => undefined as RangeValue | undefined);
  const call = (fn: AggregateFunction, column: number, subset: number[], total: () => RangeValue) => {
    check();
    const result = fn.wantsTotal ? fn.call(pick(subset, column), total()) : fn.call(pick(subset, column));
    if (!(result instanceof RangeValue)) return result;
    return result.values.length === 1 ? result.values[0] : '#CALC!';
  };
  const valueOf = (group: Group, i: number) => {
    const { column, fn } = across[i];
    return call(fn ?? functions[0], column, group.rows, () => (everything[i] ??= pick(rows, column)));
  };

  const rowAxis = makeAxis(request, rowFields, rows, request.rowTotals, request.rowSort, valueOf, across.length);
  const colAxis = colFields ? makeAxis({ ...request, flat: false }, colFields, rows, request.colTotals, request.colSort, valueOf, across.length) : null;
  const colEntries: Entry[] = colAxis ? colAxis.entries : [{ kind: 'grand', group: rowAxis.root }];

  // What is above the numbers
  const functionRow = !stacked && (m > 1 || request.labelled) && !(paired && showFields);
  const functionCol = stacked && (m > 1 || request.labelled);
  const labelCols = rowAxis.depth + (functionCol ? 1 : 0);
  const header: unknown[][] = [];
  const blanks = (count: number): unknown[] => new Array(count).fill('');
  const cols = labelCols + colEntries.length * across.length;
  const bodyRows = rowAxis.entries.length * uses.length;
  checkArraySize(bodyRows + 6, cols);
  if (colAxis) {
    if (showFields) header.push([...blanks(labelCols), ...colNames, ...blanks(cols)].slice(0, cols));
    for (let level = 0; level < colAxis.depth; level++) {
      header.push([...blanks(labelCols), ...colEntries.flatMap((entry) => across.map(() => labelsOf(entry, colAxis)[level]))]);
    }
  }
  const valueRow = colEntries.flatMap(() => across.map(({ column }) => valueNames[column]));
  if (showFields) header.push([...rowNames, ...blanks(labelCols - rowNames.length), ...valueRow]);
  if (functionRow) header.push([...blanks(labelCols), ...colEntries.flatMap(() => across.map(({ fn }) => fn!.label))]);

  // The rows of a group on one axis, by the groups of the other they belong to
  const buckets = new Map<Group, Map<Group, number[]>>();
  const cut = (rowGroup: Group, keep: boolean): Map<Group, number[]> => {
    const known = buckets.get(rowGroup);
    if (known) return known;
    const by = new Map<Group, number[]>();
    if (colAxis) {
      tick(rowGroup.rows.length * (colAxis.depth + 1));
      for (const row of rowGroup.rows) {
        for (let g: Group | null = colAxis.leaf.get(row)!; g; g = g.parent) {
          const list = by.get(g);
          if (list) list.push(row);
          else by.set(g, [row]);
        }
      }
    } else by.set(rowAxis.root, rowGroup.rows);
    if (keep) buckets.set(rowGroup, by);
    return by;
  };
  const colRoot = colAxis ? colAxis.root : rowAxis.root;
  const totals = new Map<Group, Map<Group, Map<number, RangeValue>>>();
  /** The values a share is of */
  const totalFor = (rowGroup: Group, colGroup: Group, column: number, own: Map<Group, number[]>): RangeValue => {
    const relative = colAxis ? request.relativeTo : 2;
    const r = relative === 1 || relative === 3 ? rowGroup : relative === 4 ? (rowGroup.parent ?? rowGroup) : rowAxis.root;
    const c = relative === 0 || relative === 4 ? colGroup : relative === 3 ? (colGroup.parent ?? colGroup) : colRoot;
    const inRow = totals.get(r) ?? new Map<Group, Map<number, RangeValue>>();
    totals.set(r, inRow);
    const inCell = inRow.get(c) ?? new Map<number, RangeValue>();
    inRow.set(c, inCell);
    let total = inCell.get(column);
    if (!total) inCell.set(column, (total = pick((r === rowGroup ? own : cut(r, true)).get(c) ?? [], column)));
    return total;
  };

  const out: unknown[] = header.flat();
  for (const entry of rowAxis.entries) {
    check();
    const own = cut(entry.group, false);
    const labels = labelsOf(entry, rowAxis);
    for (const use of uses) {
      out.push(...labels);
      if (functionCol) out.push(use.fn!.label);
      for (const colEntry of colEntries) {
        const subset = own.get(colEntry.group);
        for (const { column, fn } of across) {
          // Nothing in this group: an empty cell, not a zero
          out.push(subset ? (call(fn ?? use.fn!, column, subset, () => totalFor(entry.group, colEntry.group, column, own)) ?? 0) : '');
        }
      }
    }
    // A row's own totals are not needed for another row, unless it is a parent
    if (entry.kind === 'item') totals.delete(entry.group);
  }

  const describe = (entry: Entry, axis: Axis): Omit<LayoutGroup, 'value'> => ({
    kind: entry.kind,
    labels: labelsOf(entry, axis),
    depth: entry.group.labels.length,
  });
  const caption = (column: number, fn: AggregateFunction | null) => {
    const field = valueNames[column];
    if (!fn || (m === 1 && !request.labelled) || (paired && field !== '')) return field || (fn?.label ?? '');
    return field === '' ? fn.label : `${field}, ${fn.label}`;
  };
  const layout: ArrayLayout = {
    headerRows: header.length,
    labelCols,
    labelRow: colAxis && showFields ? 1 : 0,
    rowFields: rowNames,
    colFields: colNames,
    values: across.map(({ column, fn }) => caption(column, fn)),
    functions: stacked ? functions.map((f) => f.label) : [],
    rows: rowAxis.entries.flatMap((entry) => uses.map((_, i) => ({ ...describe(entry, rowAxis), value: i }))),
    cols: colEntries.flatMap((entry) =>
      across.map((_, i) => ({ ...(colAxis ? describe(entry, colAxis) : { kind: 'item' as const, labels: [], depth: 0 }), value: i }))
    ),
  };
  const result = new RangeValue(out, header.length + bodyRows, cols);
  result.layout = layout;
  return result;
}

/** A list of numbers in an argument such as `sort_order`. */
export function numberList(value: unknown): number[] | undefined {
  if (value === undefined) return undefined;
  const list = value instanceof RangeValue ? value.values : [value];
  return list.map((v) => {
    const n = Math.trunc(toNumber(v));
    if (!Number.isFinite(n)) fail();
    return n;
  });
}

/** Where the number for a value field and items of fields is in a pivot result; null when it shows none. */
export function pivotCell(
  layout: ArrayLayout,
  value: string,
  items: ReadonlyArray<{ field: string; item: unknown }>
): { row: number; col: number } | null {
  const same = (a: unknown, b: unknown) => groupKey(a) === groupKey(b);
  const names = [...layout.rowFields, ...layout.colFields];
  if (items.some(({ field }) => !names.some((name) => same(name, field)))) return null;
  /** The group with exactly the items asked for: a total where a field is not */
  const find = (groups: LayoutGroup[], fields: string[], accept: (group: LayoutGroup) => boolean) =>
    groups.findIndex((group) => {
      if (!accept(group)) return false;
      return fields.every((name, level) => {
        const asked = items.find((i) => same(i.field, name));
        const open = level >= group.depth;
        return asked ? !open && same(group.labels[level], asked.item) : open;
      });
    });
  const isValue = (name: string | undefined) => name !== undefined && (same(name, value) || same(name.split(', ')[0], value));
  const row = find(layout.rows, layout.rowFields, (g) => layout.functions.length === 0 || g.value === 0);
  const col = find(layout.cols, layout.colFields, (g) => isValue(layout.values[g.value]));
  return row < 0 || col < 0 ? null : { row: layout.headerRows + row, col: layout.labelCols + col };
}
