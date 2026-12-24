/** Lookups in a list that is asked about again give what going through it gives, value by value. */
import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { FormulaEngine, type GridData, RangeValue } from '../../engine.js';
import { compileWildcard, wildcardMatches } from '../functions.js';
import { ValueIndex, dropIndexes, growsFrom } from '../value-index.js';
import { calcConventionsFor } from '../calc-locale.js';
import { foldText, isErrorCode, swapCalcConventions } from '../values.js';

// ─── What the functions did before there was an index ──

type List = readonly unknown[];

function same(cell: unknown, lookup: unknown, wildcards: boolean): boolean {
  if (typeof cell === 'number' || typeof lookup === 'number') return typeof cell === 'number' && typeof lookup === 'number' && cell === lookup;
  if (typeof cell === 'boolean' || typeof lookup === 'boolean') return cell === lookup;
  if (cell === undefined || lookup === undefined) return cell === lookup;
  const tokens = wildcards ? compileWildcard(String(lookup)) : null;
  if (tokens) return !isErrorCode(String(cell)) && wildcardMatches(tokens, String(cell));
  return foldText(String(cell)) === foldText(String(lookup));
}

function compare(a: unknown, b: unknown): number {
  if (a === undefined || b === undefined) return NaN;
  if (typeof a === 'number' && typeof b === 'number') return a - b;
  if (typeof a === 'number' || typeof b === 'number' || typeof a === 'boolean' || typeof b === 'boolean') return NaN;
  const [x, y] = [foldText(String(a)), foldText(String(b))];
  return x < y ? -1 : x > y ? 1 : 0;
}

function match(keys: List, lookup: unknown, type: number): number {
  if (lookup === undefined) lookup = 0;
  if (type === 0) return keys.findIndex((key) => same(key, lookup, true));
  let found = -1;
  for (let i = 0; i < keys.length; i++) {
    const cmp = compare(keys[i], lookup);
    if (type === 1 && cmp > 0) break;
    if (type === 1 ? cmp <= 0 : cmp >= 0) found = i;
  }
  return found;
}

function xmatch(keys: List, lookup: unknown, mode: number, search: number): number {
  let best = -1;
  for (let step = 0; step < keys.length; step++) {
    const i = search < 0 ? keys.length - 1 - step : step;
    const key = keys[i];
    if (lookup === undefined) {
      if (key === undefined) return i;
      if (mode === -1 && typeof key === 'number' && (best === -1 || key > (keys[best] as number))) best = i;
      continue;
    }
    if (mode === 2 || typeof lookup === 'boolean' || typeof key === 'boolean') {
      if (mode === 2 ? same(key, lookup, true) : key === lookup) return i;
      continue;
    }
    const cmp = compare(key, lookup);
    if (cmp === 0) return i;
    if (((mode === -1 && cmp < 0) || (mode === 1 && cmp > 0)) && (best === -1 || compare(key, keys[best]) * mode < 0)) best = i;
  }
  return best;
}

function lookupIn(keys: List, lookup: unknown): number {
  let found = -1;
  for (let i = 0; i < keys.length; i++) {
    const key = keys[i];
    if (isErrorCode(key) || typeof key !== typeof lookup) continue;
    const cmp = typeof key === 'boolean' ? Number(key) - Number(lookup) : compare(key, lookup);
    if (cmp > 0) break;
    if (cmp <= 0) found = i;
  }
  return found;
}

// ─── Values and calls ──────────────────────────────────

const nested = new RangeValue([1, 'a'], 2, 1);
const value = fc.oneof(
  fc.constantFrom<unknown>(undefined, '', ' ', true, false, 'TRUE', 0, -0, 1, 2.5, 1e21, '1', ' 1', 'a', 'A', 'a*', '?', 'ab', 'İ', 'i', 'ı', '#N/A', '#DIV/0!', 'Infinity', nested),
  fc.integer({ min: -4, max: 4 }),
  fc.string({ maxLength: 2 })
);
const lists = fc.oneof(
  fc.array(value, { minLength: 32, maxLength: 60 }),
  // In order, as those of approximate matches should be
  fc.array(fc.integer({ min: -40, max: 40 }), { minLength: 32, maxLength: 60 }).map((l): unknown[] => l.sort((a, b) => a - b)),
  fc.array(fc.string({ maxLength: 2 }), { minLength: 32, maxLength: 60 }).map((l): unknown[] => l.sort((a, b) => (foldText(a) < foldText(b) ? -1 : 1))),
  fc.array(fc.integer({ min: -40, max: 40 }), { minLength: 32, maxLength: 60 }).map((l): unknown[] => l.sort((a, b) => b - a))
);

/** A built-in called with values: its result, or its error. */
function caller(calcLocale?: string) {
  const engine = new FormulaEngine({ calcLocale });
  const given = new Map<string, unknown>();
  engine.registerFunction('GIVEN', (_ctx, name) => given.get(String(name)) ?? new RangeValue([undefined], 1, 1));
  const row = (list: List, across: boolean) => new RangeValue(list as unknown[], across ? 1 : list.length, across ? list.length : 1);
  return { engine, given, row };
}

/** Something computed the way the engine of a locale compares texts. */
function inLocale<T>(locale: string | undefined, work: () => T): T {
  const outer = swapCalcConventions(calcConventionsFor(locale));
  try {
    return work();
  } finally {
    swapCalcConventions(outer);
  }
}

const N = 200;

describe('lookups in a list that is asked about again', () => {
  it.each([undefined, 'tr-TR'])('find what going through it finds (%s)', (locale) => {
    const { engine, given, row } = caller(locale);
    const at = (formula: string) => {
      const found = engine.evaluateValue(formula);
      return found === '#N/A' ? -1 : (found as number) - 1;
    };
    // The value is given as a cell, where a blank is a blank and an error stays one
    const data: GridData = new Map();
    engine.setData(data);
    fc.assert(
      fc.property(lists, fc.array(value, { minLength: 4, maxLength: 12 }), fc.boolean(), fc.nat(28), (list, asked, across, less) => {
        given.set('list', row(list, across));
        // One that this one is the start of was asked about too, or one that it starts with
        const longer = [...list, 'zz', 7, true, undefined];
        given.set('longer', row(longer, across));
        given.set('shorter', row(list.slice(0, Math.max(32, list.length - less)), across));
        growsFrom((given.get('shorter') as RangeValue).values, list);
        growsFrom(list, longer);
        for (const wanted of [...asked, ...asked]) {
          if (isErrorCode(wanted) || wanted instanceof RangeValue) continue;
          given.set('wanted', wanted === undefined ? undefined : new RangeValue([wanted], 1, 1));
          for (const name of ['list', 'longer', 'shorter']) {
            const keys = (given.get(name) as RangeValue).values;
            const flat = keys.flatMap((k) => (k instanceof RangeValue ? k.values : [k]));
            const call = (f: string, ...rest: unknown[]) => [f, name, wanted, ...rest, at(`=${f}(INDEX(GIVEN("wanted"),1,1),GIVEN("${name}")${rest.map((r) => `,${r}`).join('')})`)];
            for (const type of [0, 1, -1]) expect(call('MATCH', type)).toEqual(['MATCH', name, wanted, type, inLocale(locale, () => match(keys, wanted, type))]);
            for (const mode of [0, 1, -1, 2]) {
              for (const search of [1, -1]) expect(call('XMATCH', mode, search)).toEqual(['XMATCH', name, wanted, mode, search, inLocale(locale, () => xmatch(flat, wanted, mode, search))]);
            }
          }
        }
      }),
      { numRuns: N }
    );
  });

  it('find the same row in every function that has them', () => {
    fc.assert(
      fc.property(lists, fc.array(value, { minLength: 3, maxLength: 8 }), fc.boolean(), (list, asked, across) => {
        const { engine, given } = caller();
        const table = list.flatMap((key, i) => [key, i]);
        const down = new RangeValue(table, list.length, 2);
        given.set('table', across ? new RangeValue([...list, ...list.map((_, i) => i)], 2, list.length) : down);
        given.set('keys', new RangeValue(list as unknown[], across ? 1 : list.length, across ? list.length : 1));
        given.set('places', new RangeValue(list.map((_, i) => i), across ? 1 : list.length, across ? list.length : 1));
        for (const wanted of [...asked, ...asked]) {
          if (wanted === undefined || isErrorCode(wanted) || wanted instanceof RangeValue) continue;
          given.set('wanted', new RangeValue([wanted], 1, 1));
          const shown = (formula: string) => [formula, wanted, engine.evaluateValue(`=IFNA(${formula},-1)`)];
          const is = (formula: string, place: number) => expect(shown(formula)).toEqual([formula, wanted, place]);
          const w = 'INDEX(GIVEN("wanted"),1,1)';
          const f = across ? 'HLOOKUP' : 'VLOOKUP';
          is(`${f}(${w},GIVEN("table"),2,FALSE)`, match(list, wanted, 0));
          is(`${f}(${w},GIVEN("table"),2)`, match(list, wanted, 1));
          is(`LOOKUP(${w},GIVEN("keys"),GIVEN("places"))`, lookupIn(list, wanted));
          is(`LOOKUP(${w},GIVEN("table"))`, lookupIn(list, wanted));
          for (const mode of [0, 1, -1, 2]) for (const search of [1, -1]) is(`XLOOKUP(${w},GIVEN("keys"),GIVEN("places"),-1,${mode},${search})`, xmatch(list, wanted, mode, search));
        }
      }),
      { numRuns: N }
    );
  });

  it('are the same after a change, and in ranges that grow', () => {
    const data: GridData = new Map();
    const set = (key: string, rawValue: string) => data.set(key, { rawValue, displayValue: '', type: 'text' });
    const rows = 120;
    for (let r = 0; r < rows; r++) {
      set(`${r}:0`, `Item ${(r * 7) % rows}`);
      set(`${r}:1`, String(r));
      set(`${r}:3`, `=MATCH("item ${r}",A$1:A$${rows},0)`);
      set(`${r}:4`, `=IFNA(MATCH(A${r + 1},A$1:A${r + 1},0),"none")`);
      set(`${r}:5`, `=VLOOKUP("ITEM ${r}",A$1:B$${rows},2,FALSE)`);
      set(`${r}:6`, `=MATCH(${r}+0.5,B$1:B$${rows})`);
    }
    const engine = new FormulaEngine();
    engine.setData(data);
    engine.recalculate();
    const column = (col: number) => Array.from({ length: rows }, (_, r) => data.get(`${r}:${col}`)!.displayValue);
    const places = () => Array.from({ length: rows }, (_, r) => String(Array.from({ length: rows }, (_, i) => data.get(`${i}:0`)!.rawValue).indexOf(`Item ${r}`) + 1));
    expect(column(3)).toEqual(places());
    expect(column(4)).toEqual(Array.from({ length: rows }, (_, r) => String(r + 1)));
    expect(column(5)).toEqual(places().map((p) => String(Number(p) - 1)));
    expect(column(6)).toEqual(Array.from({ length: rows }, (_, r) => String(r + 1)));
    const [a, b] = [data.get('3:0')!.rawValue, data.get('90:0')!.rawValue];
    set('3:0', b);
    set('90:0', a);
    engine.recalculateAffected(['3:0', '90:0']);
    expect(column(3)).toEqual(places());
    expect(column(5)).toEqual(places().map((p) => String(Number(p) - 1)));
  });

  it('go on without an index that was given up for its memory', () => {
    const { engine, given } = caller();
    given.set('list', new RangeValue(Array.from({ length: 100 }, (_, i) => `k${i}`), 100, 1));
    const found = () => engine.evaluateValue('=MATCH("k70",GIVEN("list"),0)');
    expect([found(), found(), found()]).toEqual([71, 71, 71]);
    dropIndexes();
    expect([found(), found(), found()]).toEqual([71, 71, 71]);
  });
});

it('sees what a host function changed in the array it returns each time', () => {
  for (const wrap of [(live: unknown[]) => live, (live: unknown[]) => new RangeValue(live, live.length, 1)]) {
    const live = Array.from({ length: 40 }, (_, i) => `SYM${i + 1}`);
    const engine = new FormulaEngine();
    engine.registerFunction('WATCHLIST', () => wrap(live), { volatile: true });
    const data: GridData = new Map();
    ['=MATCH("NEW",WATCHLIST(),0)', '=XLOOKUP("NEW",WATCHLIST(),WATCHLIST(),"none")', '=MATCH("SYM5",WATCHLIST(),0)'].forEach((rawValue, i) =>
      data.set(`${i}:0`, { rawValue, displayValue: '', type: 'text' })
    );
    engine.setData(data);
    const shown = () => {
      engine.recalculate();
      return [...data.values()].map((cell) => cell.displayValue);
    };
    expect(shown()).toEqual(['#N/A', 'none', '5']);
    live[4] = 'NEW';
    expect(shown()).toEqual(['5', 'NEW', '#N/A']);
    live.reverse();
    expect(shown()).toEqual(['36', 'NEW', '#N/A']);
  }
});

describe('ValueIndex', () => {
  it('covers more of a list that grows', () => {
    const list = ['a', 1, 'b', 'A', 1, undefined, true, 'c'];
    const index = new ValueIndex();
    index.cover(list, 3);
    expect([index.position('a', 3, true), index.position(1, 3, true), index.position(true, 3)]).toEqual([0, 1, -1]);
    index.cover(list, 8);
    expect([index.position('a', 8, true), index.position('a', 3, true), index.position(1, 8, true), index.position(true, 8), index.position(undefined, 8)]).toEqual([3, 0, 4, 6, 5]);
    expect([index.lastBelow('b', 8), index.lastBelow('b', 2), index.lastBelow(0, 8), index.nearest('bb', true, false), index.nearest('bb', false, false)]).toEqual([3, 0, -1, 7, 2]);
  });
});
