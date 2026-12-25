// @vitest-environment node
import { describe, expect, it } from 'vitest';
import type { CellFormat } from '../../types.js';
import { applyOperations } from '../../collab/apply.js';
import { WORKBOOK_VERSION, type Workbook, WorkbookError, type WorkbookSheet, parseWorkbook, requiredVersion } from '../workbook.js';
import { filtersAfterStructureChange, filtersAfterTableChange, sheetFilters, storeSheetFilters } from '../sheet-filters.js';

/** What release 2.3 wrote, a workbook a line: with objects, without them, and the first after two rows were inserted. */
const [FILE] = Object.values(import.meta.glob<string>('./fixtures/release-2.3.txt', { eager: true, query: '?raw', import: 'default' }));
const [WITH_OBJECTS, PLAIN, INSERTED] = FILE.trim().split('\n');

const range = (r1: number, c1: number, r2: number, c2: number) => ({ start: { row: r1, col: c1 }, end: { row: r2, col: c2 } });
const anchor = { row: 0, col: 0, width: 200, height: 200 };
const table = (id: string, col: number, totalsRow = false) => ({ id, name: `T_${id}`, range: range(0, col, 5, col + 1), totalsRow });
const minimal = (sheet: object = {}): Record<string, unknown> => ({
  format: 'y11n-workbook',
  version: 3,
  sheets: [{ id: 's1', name: 'Sheet1', rows: 20, cols: 10, cells: {}, ...sheet }],
});
const read = (sheet: object) => parseWorkbook(minimal(sheet)).sheets[0];
const paths = (sheet: object): string[] => {
  try {
    read(sheet);
  } catch (e) {
    if (e instanceof WorkbookError) return e.problems.map((p) => p.path);
    throw e;
  }
  return [];
};

const NEW: Array<[string, object]> = [
  ['row heights', { rowHeights: { 2: 60 } }],
  ['a default row height', { defaultRowHeight: 40 }],
  ['a default column width', { defaultColWidth: 60 }],
  ['hidden rows', { hiddenRows: [[1, 2]] }],
  ['hidden columns', { hiddenCols: [[1, 1]] }],
  ['two filters', { tables: [table('a', 0)], filter: { range: range(8, 0, 9, 1), columns: [] }, tableFilters: [{ table: 'a', columns: [] }] }],
  ['a merge', { merges: [{ id: 'm', range: range(1, 1, 2, 2) }] }],
  ['a validation rule', { validations: [{ id: 'v', ranges: [range(1, 1, 2, 2)], type: 'list', values: ['a'] }] }],
  ['a comment', { comments: [{ id: 'c', cell: { row: 1, col: 1 }, author: { name: 'Ann' }, text: 'Hi', at: '2026-01-05T14:30:00Z' }] }],
  ['a slicer', { slicers: [{ id: 'x', source: { table: 'a' }, field: '=T_a[Column1]', anchor }] }],
  ['a scenario', { scenarios: [{ id: 'b', name: 'Best case', cells: [{ cell: { row: 1, col: 1 }, value: '=A1' }] }] }],
  ['comments on a protected sheet', { protection: { allowComments: true } }],
  ['a border', { cells: { '0:0': { rawValue: '1', format: { borders: { top: { style: 'thin' } } } } } }],
  ['a font', { cells: { '0:0': { rawValue: '1', format: { fontFamily: 'Arial' } } } }],
  ['an indent', { cells: { '0:0': { rawValue: '1', format: { indent: 2 } } } }],
  ['a format code', { cells: { '0:0': { rawValue: '1', format: { numberFormat: { type: 'custom', code: '0.0' } } } } }],
  [
    'a format code of a pivot table',
    { pivots: [{ id: 'p', cell: { row: 0, col: 0 }, valueFormats: [{ type: 'custom', code: '0.0' }], labelFormats: [] }] },
  ],
];

describe('what release 2.3 wrote', () => {
  it('is written again byte for byte', () => {
    for (const text of [WITH_OBJECTS, PLAIN]) expect(JSON.stringify(parseWorkbook(JSON.parse(text)))).toBe(text);
    expect([WITH_OBJECTS, PLAIN].map((text) => (JSON.parse(text) as Workbook).version)).toEqual([2, 1]);
  });

  it('is changed byte for byte as it was', () => {
    const op = { type: 'structure', sheet: 'data', axis: 'row', kind: 'insert', index: 1, count: 2 } as const;
    const after = applyOperations(JSON.parse(WITH_OBJECTS) as Workbook, { id: 'a:1', sequenced: true, source: 'user', applied: true, ops: [op] });
    expect(JSON.stringify(after)).toBe(INSERTED);
  });
});

describe('version 3', () => {
  it.each(NEW)('is what %s takes, and it comes back as it was', (_label, sheet) => {
    const book = parseWorkbook(minimal(sheet));
    expect(book.version).toBe(WORKBOOK_VERSION);
    expect(book.sheets[0]).toMatchObject(JSON.parse(JSON.stringify(sheet)) as object);
    expect(parseWorkbook(JSON.parse(JSON.stringify(book)))).toEqual(book);
  });

  it('is not taken by a workbook that uses nothing of it', () => {
    expect(parseWorkbook(minimal()).version).toBe(1);
    expect(parseWorkbook(minimal({ tables: [table('a', 0)], protection: { allowComments: false } })).version).toBe(2);
    expect(parseWorkbook(minimal({ hiddenRows: [], rowHeights: {}, merges: [] })).version).toBe(1);
  });

  it('looks through the cells of a sheet once', () => {
    const { sheets } = parseWorkbook(minimal());
    let reads = 0;
    const cells: WorkbookSheet['cells'] = {
      '0:0': {
        rawValue: '1',
        get format(): CellFormat {
          reads++;
          return { bold: true };
        },
      },
    };
    const sheet = { ...sheets[0], cells };
    expect(requiredVersion([sheet])).toBe(1);
    expect(requiredVersion([{ ...sheet, name: 'Other' }])).toBe(1);
    expect(reads).toBe(1);
  });
});

describe('reading what is new', () => {
  it('sorts and joins hidden lines', () => {
    expect(read({ hiddenRows: [[7, 8], [1, 2], [3, 3]] }).hiddenRows).toEqual([[1, 3], [7, 8]]);
  });

  it.each([
    ['a height of no row', { rowHeights: { 20: 40 } }, 'sheets[0].rowHeights["20"]'],
    ['a height of zero', { rowHeights: { 2: 0 } }, 'sheets[0].rowHeights["2"]'],
    ['a default size as text', { defaultRowHeight: '40px' }, 'sheets[0].defaultRowHeight'],
    ['hidden rows outside', { hiddenRows: [[1, 20]] }, 'sheets[0].hiddenRows[0]'],
    ['hidden columns the wrong way round', { hiddenCols: [[3, 1]] }, 'sheets[0].hiddenCols[0]'],
    ['hidden rows as numbers', { hiddenRows: [1, 2] }, 'sheets[0].hiddenRows[0]'],
    ['a merge of one cell', { merges: [{ id: 'm', range: range(1, 1, 1, 1) }] }, 'sheets[0].merges[0].range'],
    ['a filter of no table', { tableFilters: [{ table: 'a', columns: [] }] }, 'sheets[0].tableFilters[0].table'],
    [
      'two filters of one table',
      { tables: [table('a', 0)], filter: { range: range(0, 0, 5, 1), columns: [] }, tableFilters: [{ table: 'a', columns: [] }] },
      'sheets[0].tableFilters[0].table',
    ],
    ['a criterion outside the table', { tables: [table('a', 0)], tableFilters: [{ table: 'a', columns: [{ col: 5, values: [] }] }] }, 'sheets[0].tableFilters[0].columns[0].col'],
    ['a flag of the protection', { protection: { allowComments: 1 } }, 'sheets[0].protection.allowComments'],
  ])('refuses %s', (_label, sheet, path) => {
    expect(paths(sheet)).toContain(path);
  });

  it('bounds the objects of a kind by four times what a user may add, and by the host', () => {
    const merges = Array.from({ length: 300 }, (_, i) => ({ id: `s${i}`, source: { table: 'a' }, field: '=T_a[x]', anchor }));
    expect(paths({ slicers: merges })).toEqual(['sheets[0].slicers']);
    expect(() => parseWorkbook(minimal({ slicers: merges.slice(0, 20) }), { objectsPerSheet: 10 })).toThrow(/at most 10/);
  });
});

describe('several filters of a sheet', () => {
  const one = [{ col: 0, values: ['x'] }];

  it('are stored as one filter while there is only one', () => {
    const sheet = read({ tables: [table('a', 0, true)], tableFilters: [{ table: 'a', columns: one }] });
    expect(sheet.tableFilters).toBeUndefined();
    expect(sheet.filter).toEqual({ range: range(0, 0, 4, 1), columns: one });
    expect(sheetFilters(sheet)).toEqual([{ table: 'a', range: range(0, 0, 4, 1), columns: one }]);
    expect(parseWorkbook(minimal({ tables: [table('a', 0)], tableFilters: [{ table: 'a', columns: one }] })).version).toBe(2);
  });

  it('keep the one on plain cells in `filter`, and a table’s given there beside others with them', () => {
    const tables = [table('a', 0), table('b', 3)];
    const sheet = read({ tables, filter: { range: range(0, 3, 5, 4), columns: [] }, tableFilters: [{ table: 'a', columns: one }] });
    expect(sheet.filter).toBeUndefined();
    expect(sheet.tableFilters).toEqual([{ table: 'a', columns: one }, { table: 'b', columns: [] }]);
    expect(read(JSON.parse(JSON.stringify(sheet)) as object)).toEqual(sheet);
  });

  it('follow rows and columns, each its table', () => {
    const { tables } = read({ tables: [table('a', 0), table('b', 3)] });
    const filters = [
      { table: null, range: range(8, 0, 12, 3), columns: [{ col: 3, values: ['q'] }] },
      { table: 'a', range: range(0, 0, 5, 1), columns: one },
      { table: 'b', range: range(0, 3, 5, 4), columns: [{ col: 4, values: ['z'] }] },
    ];
    const [, b] = tables!;
    const moved = { ...b, range: range(0, 2, 5, 3) };
    // Column 1 goes, and with it part of a; b moves
    const after = filtersAfterStructureChange(filters, { axis: 'col', kind: 'delete', index: 1, count: 1 }, tables!, [{ ...tables![0], range: range(0, 0, 5, 0) }, moved]);
    expect(after).toEqual([
      { table: null, range: range(8, 0, 12, 2), columns: [{ col: 2, values: ['q'] }] },
      { table: 'a', range: range(0, 0, 5, 0), columns: one },
      { table: 'b', range: range(0, 2, 5, 3), columns: [{ col: 3, values: ['z'] }] },
    ]);
  });

  it('leave the table that becomes plain cells its filter when there is no other on plain cells', () => {
    const { tables } = read({ tables: [table('a', 0), table('b', 3)] });
    const a = { table: 'a', range: range(0, 0, 5, 1), columns: one };
    const b = { table: 'b', range: range(0, 3, 5, 4), columns: [] };
    expect(filtersAfterTableChange([a, b], [tables![1]])).toEqual([{ ...a, table: null }, b]);
    const free = { table: null, range: range(8, 0, 9, 1), columns: [] };
    expect(filtersAfterTableChange([free, a, b], [tables![1]])).toEqual([free, b]);
    const sheet = {};
    storeSheetFilters(sheet, []);
    expect(sheet).toEqual({});
  });
});
