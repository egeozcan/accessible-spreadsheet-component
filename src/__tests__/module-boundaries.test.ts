// @vitest-environment node
/**
 * The layers of the source tree. A module imports from its own layer or a
 * lower one, never a higher one, so a feature (tables, pivots, merges, ...) can be
 * read, tested and removed without the grid, and the features don't know
 * each other. What broke this order before the test existed is listed, and
 * the lists may only get shorter.
 */
import { describe, expect, it } from 'vitest';

const SOURCES = Object.fromEntries(
  Object.entries(
    import.meta.glob<string>(['../**/*.ts', '!../**/__tests__/**'], { eager: true, query: '?raw', import: 'default' })
  ).map(([path, text]) => [path.slice(3), text])
);

/** First match wins. */
const LAYERS: Array<[number, RegExp]> = [
  [1, /^(types\.ts|locale\/|i18n\/|utils\/|formats\/|objects\/|engine\/(parser|values|calc-locale|arrays|watch)\.ts|collab\/operation-types\.ts)/],
  [2, /^(tables|pivot|charts|merges|validation|comments|slicers|whatif|lines)\//],
  [3, /^sheet-objects\.ts/],
  [4, /^(engine|collab|xlsx)\//],
  [5, /^(directives|controllers|components)\//],
  [6, /^(grid\/|y11n-spreadsheet\.ts)/],
  [7, /^[^/]+\.ts/],
];

/** Imports of a higher layer that are allowed: `importer > imported`. Only ever remove lines. */
const UPWARD: readonly string[] = [
  // The toolbar calls its target's public API (type only)
  'components/y11n-toolbar.ts > y11n-spreadsheet.ts',
];

/** Modules that import each other. Only ever remove lines. */
const CYCLES: readonly string[] = [
  'engine/functions-datetime.ts + engine/functions-distributions.ts + engine/functions-financial.ts + engine/functions-logical-info.ts + engine/functions-math.ts + engine/functions-stats.ts + engine/functions-text.ts + engine/functions.ts',
];

const layerOf = (file: string): number => LAYERS.find(([, pattern]) => pattern.test(file))![0];

interface Edge {
  from: string;
  to: string;
  typeOnly: boolean;
}

function resolveSpec(from: string, spec: string): string {
  const parts = from.split('/').slice(0, -1);
  for (const part of spec.split('/')) {
    if (part === '..') parts.pop();
    else if (part !== '.') parts.push(part);
  }
  return parts.join('/').replace(/\.js$/, '.ts');
}

const EDGES: Edge[] = Object.entries(SOURCES).flatMap(([from, text]) =>
  [
    ...text.matchAll(/^\s*(?:import|export)\s+(type\s+)?(?:[^'";]*?\bfrom\s*)?['"](\.[^'"]+)['"]/gm),
    // `import('./x.js').Name` in a type
    ...text.matchAll(/\bimport\(\s*(?=['"][^'"]+['"]\s*\)(\.[A-Z])?)['"](\.[^'"]+)['"]/g),
  ].map((m) => ({ from, to: resolveSpec(from, m[2]), typeOnly: Boolean(m[1]) }))
);

/** Groups of modules that reach each other, through imports that are not types only. */
function cycles(): string[] {
  const next = new Map<string, string[]>();
  for (const { from, to, typeOnly } of EDGES) if (!typeOnly && from !== to) next.set(from, [...(next.get(from) ?? []), to]);
  const index = new Map<string, number>();
  const low = new Map<string, number>();
  const stack: string[] = [];
  const found: string[] = [];
  const visit = (file: string): void => {
    index.set(file, index.size);
    low.set(file, index.get(file)!);
    stack.push(file);
    for (const to of next.get(file) ?? []) {
      if (!index.has(to)) visit(to);
      if (stack.includes(to)) low.set(file, Math.min(low.get(file)!, low.get(to)!));
    }
    if (low.get(file) !== index.get(file)) return;
    const group = stack.splice(stack.indexOf(file));
    if (group.length > 1) found.push(group.sort().join(' + '));
  };
  for (const file of Object.keys(SOURCES).sort()) if (!index.has(file)) visit(file);
  return found.sort();
}

describe('module boundaries', () => {
  it('knows every import', () => {
    expect(EDGES.length).toBeGreaterThan(200);
    expect(EDGES.filter((e) => SOURCES[e.to] === undefined)).toEqual([]);
  });

  it('imports only from its own layer or a lower one', () => {
    const upward = EDGES.filter((e) => layerOf(e.to) > layerOf(e.from)).map((e) => `${e.from} > ${e.to}`);
    expect([...new Set(upward)].sort()).toEqual([...UPWARD]);
  });

  it('gives the number formats only the types of types.ts, whose formatNumber() is theirs', () => {
    expect(EDGES.filter((e) => e.from.startsWith('formats/') && e.to === 'types.ts' && !e.typeOnly)).toEqual([]);
  });

  it('keeps the features apart', () => {
    const feature = (file: string) => /^(tables|pivot|charts|merges|validation|comments|slicers|whatif|lines)\//.exec(file)?.[1];
    expect(EDGES.filter((e) => feature(e.from) && feature(e.to) && feature(e.from) !== feature(e.to))).toEqual([]);
    // Their grid extensions too: what they share is in `objects-host.ts`
    const extension = (file: string) => /^grid\/extensions\/([a-z-]+)\.ts/.exec(file)?.[1];
    expect(EDGES.filter((e) => extension(e.from) && extension(e.to))).toEqual([]);
  });

  it('gives the extensions the grid only through their host', () => {
    const reach = EDGES.filter((e) => e.from.startsWith('grid/extensions/') && /^(y11n-spreadsheet\.ts|grid\/(?!objects-host))/.test(e.to));
    expect(reach).toEqual([]);
  });

  it('gives the Excel converter to its entry alone, which nothing imports', () => {
    const reach = EDGES.filter((e) => (e.to.startsWith('xlsx/') && !e.from.startsWith('xlsx/') && e.from !== 'xlsx.ts') || e.to === 'xlsx.ts');
    expect(reach).toEqual([]);
  });

  // `readXlsx()` and `writeXlsx()` load only their own half
  it('keeps reading and writing Excel files apart', () => {
    const half = (file: string) => /^xlsx\/(read|write)\//.exec(file)?.[1];
    const crossing = EDGES.filter((e) => e.from.startsWith('xlsx/') && half(e.to) !== undefined && half(e.to) !== half(e.from));
    expect(crossing).toEqual([]);
    const entry = SOURCES['xlsx.ts'];
    expect(entry).not.toMatch(/from '\.\/xlsx\/(read|write)\//);
    for (const name of ['read', 'write']) expect(entry).toContain(`await import('./xlsx/${name}/book.js')`);
  });

  // They are half of what such an entry would load
  it('gives the messages of the whole grid to the grid alone', () => {
    for (const entry of ['engine.ts', 'chart.ts', 'xlsx.ts']) {
      const reached = new Set([entry]);
      for (const file of reached) for (const e of EDGES) if (e.from === file && !e.typeOnly) reached.add(e.to);
      expect([...reached].filter((file) => /^i18n\/(messages|strings)/.test(file))).toEqual([]);
    }
  });

  it('has no cycles', () => {
    expect(cycles()).toEqual([...CYCLES]);
  });

  // Only ever lowered: a feature goes into its own module, and the component wires it.
  // Merging the Excel parity work may raise it, to 12,500 at most.
  it('keeps the component from growing', () => {
    expect(SOURCES['y11n-spreadsheet.ts'].split('\n').length - 1).toBeLessThanOrEqual(12_100);
  });
});
