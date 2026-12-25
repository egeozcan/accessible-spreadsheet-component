/**
 * The kinds of objects a sheet can have beside its cells, in one list.
 * Storage, operations, structure changes and undo go through this module
 * and the kinds; adding a kind means adding it here.
 */
import type {
  NumberFormatOptions,
  SharedObjectKind,
  SheetChart,
  SheetComment,
  SheetMerge,
  SheetPivot,
  SheetScenario,
  SheetSlicer,
  SheetSparkline,
  SheetTable,
  SheetValidation,
} from './types.js';
import { CHARTS } from './charts/chart.js';
import { SPARKLINES } from './charts/sparkline.js';
import { COMMENTS } from './comments/comment.js';
import { MERGES } from './merges/merge.js';
import { field, mapObjects, normalizeObjects } from './objects/collection.js';
import type { SheetObjects } from './objects/command.js';
import { type NormalizeContext, type ObjectKind, type SortMove, rowsAfterSort } from './objects/kind.js';
import { PIVOTS } from './pivot/pivot.js';
import { SLICERS } from './slicers/slicer.js';
import { TABLES } from './tables/table.js';
import { jsonClone } from './utils/json.js';
import type { StructureChange } from './utils/references.js';
import { VALIDATIONS } from './validation/rule.js';
import { SCENARIOS } from './whatif/scenarios.js';

interface ObjectTypes {
  tables: SheetTable;
  pivots: SheetPivot;
  charts: SheetChart;
  sparklines: SheetSparkline;
  merges: SheetMerge;
  validations: SheetValidation;
  comments: SheetComment;
  slicers: SheetSlicer;
  scenarios: SheetScenario;
}

export type { SheetObjects };

export type ObjectKey = keyof ObjectTypes;
export type SheetObject = ObjectTypes[ObjectKey];

/** The same lists as a stored sheet has them: left out when empty. */
export type StoredSheetObjects = { [K in ObjectKey]?: ObjectTypes[K][] };

const KINDS: { readonly [K in ObjectKey]: ObjectKind<ObjectTypes[K]> } = {
  tables: TABLES,
  pivots: PIVOTS,
  charts: CHARTS,
  sparklines: SPARKLINES,
  merges: MERGES,
  validations: VALIDATIONS,
  comments: COMMENTS,
  slicers: SLICERS,
  scenarios: SCENARIOS,
};

export const OBJECT_KEYS = Object.keys(KINDS) as ObjectKey[];
/** The event fired when a sheet's list of a kind changed. */
export const OBJECT_EVENTS: Readonly<Record<ObjectKey, string>> = {
  tables: 'table-change',
  pivots: 'pivot-change',
  charts: 'chart-change',
  sparklines: 'chart-change',
  merges: 'merge-change',
  validations: 'validation-change',
  comments: 'comment-change',
  slicers: 'slicer-change',
  scenarios: 'scenario-change',
};
export const NO_OBJECTS: SheetObjects = Object.freeze({
  tables: [],
  pivots: [],
  charts: [],
  sparklines: [],
  merges: [],
  validations: [],
  comments: [],
  slicers: [],
  scenarios: [],
});

/** A kind by its key, its objects as `SheetObject`s: what callers that treat all kinds alike use. */
export function objectKind(key: ObjectKey): ObjectKind<SheetObject> {
  return KINDS[key] as unknown as ObjectKind<SheetObject>;
}

export function isSharedKind(key: unknown): key is SharedObjectKind {
  return typeof key === 'string' && OBJECT_KEYS.includes(key as ObjectKey) && KINDS[key as ObjectKey].lastWriterWins;
}

/** The objects with one list replaced; the same when it is the same list. */
export function withList(objects: SheetObjects, key: ObjectKey, list: readonly SheetObject[]): SheetObjects {
  return objects[key] === list ? objects : ({ ...objects, [key]: list } as SheetObjects);
}

function mapLists(objects: SheetObjects, map: (key: ObjectKey, list: readonly SheetObject[]) => readonly SheetObject[]): SheetObjects {
  let out = objects;
  for (const key of OBJECT_KEYS) out = withList(out, key, map(key, objects[key]));
  return out;
}

/** The objects of the sheet whose rows or columns changed (`sheet` is its name); the same when none is affected. */
export function adjustSheetObjects(objects: SheetObjects, change: StructureChange, sheet: string): SheetObjects {
  return mapLists(objects, (key, list) => mapObjects(list, (o) => objectKind(key).adjust(o, change, sheet)));
}

/** Rewrite the formulas the objects hold; the same objects when nothing changes. */
export function mapSheetObjectFormulas(
  objects: SheetObjects,
  map: (formula: string, at?: { row: number; col: number }) => string
): SheetObjects {
  return mapLists(objects, (key, list) => mapObjects(list, (o) => objectKind(key).mapFormulas(o, map)));
}

/** The objects of a sheet after a sort on it: those that go with a cell's content; the same when none does. */
export function permuteSheetObjects(objects: SheetObjects, sort: SortMove): SheetObjects {
  const rowAfter = rowsAfterSort(sort);
  return mapLists(objects, (key, list) => {
    const kind = objectKind(key);
    return kind.permute ? mapObjects(list, (o) => kind.permute!(o, rowAfter)) : list;
  });
}

/** The objects on a sheet of another size (its data was replaced); the same when all fit. */
export function fitSheetObjects(objects: SheetObjects, rows: number, cols: number): SheetObjects {
  return mapLists(objects, (key, list) => mapObjects(list, (o) => objectKind(key).fit(o, rows, cols)));
}

/** What version 2 of the workbook format knows; the other kinds came with version 3. */
const VERSION_2 = new Set<ObjectKey>(['tables', 'pivots', 'charts', 'sparklines']);

/** The version of the workbook format it takes to store the objects. */
export function objectsVersion(objects: SheetObjects): 1 | 2 | 3 {
  if (objects === NO_OBJECTS) return 1;
  if (OBJECT_KEYS.some((key) => objects[key].length > 0 && !VERSION_2.has(key))) return 3;
  // A pivot table may have a number format that version 2 doesn't know
  const isNew = (format: NumberFormatOptions | null) => format?.type === 'custom';
  if (objects.pivots.some((p) => p.valueFormats.some(isNew) || p.labelFormats.some(isNew))) return 3;
  return OBJECT_KEYS.some((key) => objects[key].length > 0) ? 2 : 1;
}

/** A stored sheet's objects. */
export function objectsOf(sheet: StoredSheetObjects): SheetObjects {
  if (!OBJECT_KEYS.some((key) => sheet[key]?.length)) return NO_OBJECTS;
  return mapLists(NO_OBJECTS, (key) => sheet[key] ?? NO_OBJECTS[key]);
}

/** Put one list of objects into a stored sheet. The objects are shared with it: they are never changed. */
export function storeList(sheet: StoredSheetObjects, key: ObjectKey, list: readonly SheetObject[]): void {
  if (list.length > 0) (sheet as Record<string, unknown>)[key] = [...list];
  else delete sheet[key];
}

/** Put objects into a stored sheet: copies, lists left out when empty. */
export function storeObjects(sheet: StoredSheetObjects, objects: SheetObjects): void {
  for (const key of OBJECT_KEYS) {
    if (objects[key].length > 0) (sheet as Record<string, unknown>)[key] = jsonClone(objects[key]);
    else delete sheet[key];
  }
}

/** The objects in an input sheet, checked; at most `max(kind)` of each. */
export function readObjects(input: Record<string, unknown>, ctx: NormalizeContext, max: (limit: number) => number): SheetObjects {
  return mapLists(NO_OBJECTS, (key) => {
    const kind = objectKind(key);
    const list = normalizeObjects(kind, field(input, key), { ...ctx, path: `${ctx.path}.${key}` }, max(kind.limit));
    return list.length > 0 ? list : NO_OBJECTS[key];
  });
}
