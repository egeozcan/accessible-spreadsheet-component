/**
 * Conformance harness. Every `conformance/*.json` file is a list of cases
 * `{ f, e, src, grid?, skip? }` run against a fresh engine:
 *   f     the formula
 *   e     the value Excel gives: number, string, boolean, an error code such
 *         as "#N/A", null (blank), or rows of those for an array result
 *   src   where e comes from: "excel" (computed by Excel itself), "docs" (a
 *         worked example from Microsoft documentation) or "expected" (the
 *         author's knowledge of Excel, not yet checked against it)
 *   grid  cells added to / overriding the default grid, by A1 reference
 *   at    the cell the formula is in, by A1 reference
 *   on    a sheet with tables from `SHEETS`
 *   skip  a reason this case is a known gap (reported, not run)
 *   tables tables by name: `{ Sales: 'A1:C4' }`, with `+totals` after the range for a
 *         totals row
 * Numbers match within 1e-9 relative (a zero expectation: within 1e-12).
 */
/// <reference types="vite/client" />
import { describe, it, expect } from 'vitest';
import { FormulaEngine, RangeValue } from '../formula-engine.js';
import { type GridData, type SheetTable, cellKey, refToCoord } from '../../types.js';
import { DEFAULT_TABLE_STYLE } from '../../tables/table.js';

/** The grid every case sees unless it says otherwise. */
export const DEFAULT_GRID: Record<string, string> = {
  A1: '1', A2: '2', A3: '3', A4: '4', A5: '5',
  B1: 'a', B2: 'b', B3: 'c',
  C1: '10', C2: '20', C3: '30',
  D1: '=1/0',
  E1: 'apple', E2: 'Banana', E3: 'cherry',
};

/** Sheets with tables that cases name (`on`), instead of repeating them. */
const SHEETS = {
  sales: {
    grid: {
      A1: 'Item', B1: 'Qty', C1: 'Unit price', D1: 'Total#', E1: '',
      A2: 'Pen', B2: '2', C2: '1.5', D2: '=B2*C2', E2: '',
      A3: 'Ink', B3: '3', C3: '4', D3: '=B3*C3', E3: '',
      A4: 'Pad', B4: '5', C4: '2', D4: '=B4*C4',
      A5: 'Total', B5: '=SUBTOTAL(109,Sales[Qty])', D5: "=SUBTOTAL(109,Sales[Total'#])",
    } as Record<string, string>,
    tables: { Sales: 'A1:D5+totals' } as Record<string, string>,
  },
  orders: {
    grid: {
      A1: 'Region', B1: 'Item', C1: 'Year', D1: 'Amount',
      A2: 'North', B2: 'Pen', C2: '2023', D2: '10',
      A3: 'North', B3: 'Ink', C3: '2024', D3: '20',
      A4: 'South', B4: 'Pen', C4: '2023', D4: '5',
      A5: 'South', B5: 'Pen', C5: '2024', D5: '15',
      A6: 'north', B6: 'Ink', C6: '2023', D6: '7',
      E1: '', E2: '', E3: '',
    } as Record<string, string>,
    tables: { Orders: 'A1:D6' } as Record<string, string>,
  },
};

type Case = { f: string; e: unknown; src: 'excel' | 'docs' | 'expected'; grid?: Record<string, string>; tables?: Record<string, string>; on?: keyof typeof SHEETS; at?: string; skip?: string };

function makeData(entries: Record<string, string>): GridData {
  const data: GridData = new Map();
  for (const [ref, raw] of Object.entries(entries)) {
    const { row, col } = refToCoord(ref);
    const isNum = raw.trim() !== '' && !isNaN(Number(raw));
    data.set(cellKey(row, col), { rawValue: raw, displayValue: raw, type: isNum ? 'number' : 'text' });
  }
  return data;
}

function plain(value: unknown): unknown {
  if (value instanceof RangeValue) {
    return Array.from({ length: value.rows }, (_, r) => value.getRow(r).map(plain));
  }
  return value === undefined ? null : value;
}

function same(actual: unknown, expected: unknown): boolean {
  if (Array.isArray(expected)) {
    return (
      Array.isArray(actual) &&
      actual.length === expected.length &&
      expected.every((row, r) => (row as unknown[]).length === (actual[r] as unknown[]).length &&
        (row as unknown[]).every((x, c) => same((actual[r] as unknown[])[c], x)))
    );
  }
  if (typeof expected === 'number' && typeof actual === 'number') {
    // Relative for anything nonzero (a missing tail like 1e-45 must not pass as 0);
    // a zero expectation allows only floating-point noise
    if (expected === 0) return Math.abs(actual) <= 1e-12;
    return Math.abs(actual - expected) <= 1e-9 * Math.abs(expected);
  }
  if (typeof expected === 'string' && typeof actual === 'string') return actual === expected;
  return actual === expected;
}

const fixtures = import.meta.glob<Case[]>('./conformance/*.json', { eager: true, import: 'default' });
const files = Object.keys(fixtures).sort();
const seen = new Set<string>();

for (const file of files) {
  const cases = fixtures[file];
  describe(`conformance: ${file.replace('./conformance/', '')}`, () => {
    it('has well-formed, unique cases', () => {
      for (const c of cases) {
        expect(typeof c.f, JSON.stringify(c)).toBe('string');
        expect(c.f.startsWith('='), c.f).toBe(true);
        expect('e' in c, c.f).toBe(true);
        expect(['excel', 'docs', 'expected'], c.f).toContain(c.src);
        const id = c.f + '|' + JSON.stringify([c.grid ?? {}, c.tables ?? {}, c.on ?? '', c.at ?? '']);
        expect(seen.has(id), `duplicate case ${c.f}`).toBe(false);
        seen.add(id);
      }
    });
    for (const c of cases) {
      const run = c.skip ? it.skip : it;
      run(`${c.f}${c.skip ? ' — ' + c.skip : ''}`, () => {
        const engine = new FormulaEngine();
        const sheet = c.on ? SHEETS[c.on] : undefined;
        engine.setData(makeData({ ...DEFAULT_GRID, ...sheet?.grid, ...c.grid, ...(c.at ? { [c.at]: c.f } : {}) }));
        const tables = c.tables ?? sheet?.tables;
        if (tables) {
          const list = Object.entries(tables).map(([name, text]): SheetTable => {
            const [a, b] = text.split('+')[0].split(':').map(refToCoord);
            return { id: name, name, range: { start: a, end: b }, totalsRow: text.endsWith('+totals'), style: { ...DEFAULT_TABLE_STYLE } };
          });
          engine.setTables(list);
        }
        if (tables || c.at) engine.recalculate();
        // A formula in a cell is read back through a reference to it
        const f = c.at ? `=${c.at}${Array.isArray(c.e) ? '#' : ''}` : c.f;
        const actual = plain(engine.evaluateValue(f));
        expect(same(actual, c.e), `${c.f}: expected ${JSON.stringify(c.e)}, got ${JSON.stringify(actual)}`).toBe(true);
      });
    }
  });
}
