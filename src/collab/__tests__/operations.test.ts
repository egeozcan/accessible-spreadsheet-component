// @vitest-environment node
import { describe, expect, it } from 'vitest';
import {
  DEFAULT_OPERATION_LIMITS,
  OperationError,
  type LwwOperation,
  type Operation,
  type Transaction,
  invertOperation,
  isSequenced,
  parseOperations,
  transformContext,
  transformOperation,
} from '../operations.js';
import { OPERATIONS_VERSION } from '../operation-types.js';
import { applyOperations } from '../apply.js';
import { OBJECT_KEYS, isSharedKind } from '../../sheet-objects.js';
import { compactOperations, freshOperations } from '../batch.js';
import { workbookView } from '../../objects/__tests__/view.js';
import type { Workbook, WorkbookSheet } from '../../engine/workbook.js';

const LAST_WRITER_WINS = [
  'setCells',
  'setColumnWidths',
  'setRowHeights',
  'setHidden',
  'setDefaultSizes',
  'setFrozen',
  'setConditionalFormats',
  'setSheetMeta',
  'setObject',
  'removeObject',
];

const tx = (ops: unknown[], extra: Record<string, unknown> = {}): Record<string, unknown> => ({
  id: 'client-1:7',
  sequenced: ops.some((op) => !LAST_WRITER_WINS.includes((op as Operation | null)?.type ?? 'setCells')),
  ops,
  ...extra,
});

/** One operation of every type, as a client would send them. */
const EVERY_OP: Operation[] = [
  { type: 'setCells', sheet: 's1', cells: [{ key: '0:0', value: '=B1*2', format: { bold: true } }, { key: '1:1', format: null }, { key: '2:2', value: '' }] },
  { type: 'setColumnWidths', sheet: 's1', columns: [{ col: 0, width: 120 }, { col: 3, width: null }] },
  { type: 'setFrozen', sheet: 's1', rows: 1, cols: 0 },
  {
    type: 'setConditionalFormats',
    sheet: 's1',
    rules: [
      {
        id: 'big',
        range: { start: { row: 1, col: 1 }, end: { row: 9, col: 1 } },
        condition: { type: 'cellValue', operator: 'greaterThan', value: 10 },
        format: { backgroundColor: '#ffc7ce' },
      },
    ],
  },
  { type: 'setSheetMeta', sheet: 's1', meta: { binding: { table: 'orders' } } },
  { type: 'setSheetMeta', sheet: 's1', meta: null },
  { type: 'structure', sheet: 's1', axis: 'row', kind: 'insert', index: 2, count: 3 },
  {
    type: 'sort',
    sheet: 's1',
    range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
    keys: [{ col: 1, direction: 'descending' }],
    hasHeader: true,
    targets: [1, 2, 3],
    order: [3, 1, 2],
  },
  { type: 'addSheet', sheet: 's2', name: 'Data', index: 1, rows: 10, cols: 4, local: true, meta: { source: 'x' } },
  { type: 'addSheet', sheet: 's3', name: 'Copy', index: 2, rows: 5, cols: 5, cells: { '0:0': { rawValue: '1', format: { italic: true } } } },
  { type: 'removeSheet', sheet: 's3' },
  { type: 'renameSheet', sheet: 's1', name: 'Orders' },
  { type: 'moveSheet', sheet: 's2', index: 0 },
  { type: 'setName', name: 'Rate', refersTo: '=0.19', sheet: null },
  { type: 'setName', name: 'Sales', refersTo: '=Orders!B2:B9', sheet: 's1' },
  { type: 'removeName', name: 'Rate' },
  { type: 'renameName', name: 'Sales', newName: 'Revenue' },
  { type: 'setCells', sheet: 's1', cells: [{ key: '0:0', borders: { top: { style: 'thin' } } }, { key: '1:1', format: { bold: true }, borders: null }] },
  { type: 'setRowHeights', sheet: 's1', rows: [{ row: 0, height: 40 }, { row: 3, height: null }] },
  { type: 'setHidden', sheet: 's1', axis: 'row', ranges: [[1, 2], [5, 5]] },
  { type: 'setHidden', sheet: 's1', axis: 'col', ranges: [] },
  { type: 'setDefaultSizes', sheet: 's1', rowHeight: 24, colWidth: null },
  { type: 'setObject', sheet: 's1', list: 'merges', object: { id: 'm', range: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } } } },
  { type: 'setObject', sheet: 's1', list: 'validations', object: { id: 'v', ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }], type: 'list', values: ['a', 'b'] } },
  { type: 'setObject', sheet: 's1', list: 'comments', object: { id: 'c', cell: { row: 1, col: 1 }, author: { name: 'Ada' }, text: 'Why?', at: '2026-01-05T10:00:00Z' } },
  {
    type: 'setObject',
    sheet: 's1',
    list: 'slicers',
    object: { id: 'l', source: { table: 't' }, field: '=T[City]', anchor: { row: 0, col: 0, dx: 0, dy: 0, width: 100, height: 100 }, columns: 1, sort: 'ascending' },
  },
  { type: 'setObject', sheet: 's1', list: 'scenarios', object: { id: 'b', name: 'Best case', cells: [{ cell: { row: 0, col: 0 }, value: '=B1*2' }] } },
  { type: 'removeObject', sheet: 's1', list: 'comments', id: 'c' },
];

describe('OPERATIONS_VERSION', () => {
  it('is 3, for what merges, validation, comments, slicers and scenarios added', () => {
    expect(OPERATIONS_VERSION).toBe(3);
    // As old clients know them: `sheet-objects.ts` and this list change together with the version
    expect([...new Set(EVERY_OP.flatMap((op) => (op.type === 'setObject' ? [op.list] : [])))]).toEqual(OBJECT_KEYS.filter((key) => isSharedKind(key) && !['pivots', 'charts', 'sparklines'].includes(key)));
  });
});

describe('isSequenced', () => {
  it('separates last-writer-wins operations from sequenced ones', () => {
    const sequenced = EVERY_OP.filter(isSequenced).map((op) => op.type);
    expect(new Set(sequenced)).toEqual(
      new Set(['structure', 'sort', 'addSheet', 'removeSheet', 'renameSheet', 'moveSheet', 'setName', 'removeName', 'renameName'])
    );
    expect(EVERY_OP.filter((op) => !isSequenced(op)).map((op) => op.type)).toEqual([
      'setCells',
      'setColumnWidths',
      'setFrozen',
      'setConditionalFormats',
      'setSheetMeta',
      'setSheetMeta',
      'setCells',
      'setRowHeights',
      'setHidden',
      'setHidden',
      'setDefaultSizes',
      'setObject',
      'setObject',
      'setObject',
      'setObject',
      'setObject',
      'removeObject',
    ]);
  });
});

describe('parseOperations', () => {
  it('reads back every operation it is given, as is', () => {
    const parsed = parseOperations(JSON.parse(JSON.stringify(tx(EVERY_OP))));
    expect(parsed.ops).toEqual(EVERY_OP.map((op) => (op.type === 'setConditionalFormats' ? expect.objectContaining({ type: op.type }) : op)));
    expect(parsed).toMatchObject({ id: 'client-1:7', sequenced: true, source: 'remote', applied: true });
  });

  it('keeps source and applied when given', () => {
    const parsed = parseOperations(tx([EVERY_OP[0]], { source: 'undo', applied: false }));
    expect(parsed).toMatchObject({ source: 'undo', applied: false, sequenced: false });
  });

  it('drops unknown fields, at every level', () => {
    const parsed = parseOperations({
      ...tx([{ type: 'setCells', sheet: 's1', extra: 1, cells: [{ key: '0:0', value: 'x', displayValue: 'y', format: { bold: true, onclick: 'x' } }] }]),
      evil: true,
    });
    expect(parsed).toEqual({
      id: 'client-1:7',
      sequenced: false,
      source: 'remote',
      applied: true,
      ops: [{ type: 'setCells', sheet: 's1', cells: [{ key: '0:0', value: 'x', format: { bold: true } }] }],
    });
  });

  it('treats an empty format as removing the format', () => {
    const parsed = parseOperations(tx([{ type: 'setCells', sheet: 's1', cells: [{ key: '0:0', format: {} }] }]));
    expect(parsed.ops[0]).toEqual({ type: 'setCells', sheet: 's1', cells: [{ key: '0:0', format: null }] });
  });

  it('makes borders inside a format a part of their own: how clients before version 3 write them', () => {
    const borders = { top: { style: 'thin' } };
    const parsed = parseOperations(tx([{ type: 'setCells', sheet: 's1', cells: [{ key: '0:0', format: { bold: true, borders } }, { key: '0:1', borders: {} }] }]));
    expect(parsed.ops[0]).toEqual({ type: 'setCells', sheet: 's1', cells: [{ key: '0:0', format: { bold: true }, borders }, { key: '0:1', borders: null }] });
  });

  it('reads own properties only: __proto__ in the input is data', () => {
    const json = JSON.parse('{"id":"c:1","sequenced":false,"ops":[{"type":"setCells","sheet":"s1","cells":[{"key":"0:0","value":"1","__proto__":{"format":{"bold":true}}}]}]}');
    expect(parseOperations(json).ops[0]).toEqual({ type: 'setCells', sheet: 's1', cells: [{ key: '0:0', value: '1' }] });
  });

  const long = 'x'.repeat(DEFAULT_OPERATION_LIMITS.rawValueLength + 1);
  const cells = (n: number) => Array.from({ length: n }, (_, i) => ({ key: `${i}:0`, value: '1' }));
  const HOSTILE: Array<[string, unknown, string]> = [
    ['not an object', 'ops', ''],
    ['a list', [], ''],
    ['no id', { sequenced: false, ops: [EVERY_OP[0]] }, 'id'],
    ['an id that is not clientId:n', tx([EVERY_OP[0]], { id: 'a b:1' }), 'id'],
    ['sequenced not boolean', tx([EVERY_OP[0]], { sequenced: 'yes' }), 'sequenced'],
    ['an unknown source', tx([EVERY_OP[0]], { source: 'server' }), 'source'],
    ['applied not boolean', tx([EVERY_OP[0]], { applied: 1 }), 'applied'],
    ['no ops', tx([]), 'ops'],
    ['ops not a list', { id: 'c:1', sequenced: false, ops: {} }, 'ops'],
    ['too many ops', tx(Array(DEFAULT_OPERATION_LIMITS.operations + 1).fill(EVERY_OP[2])), 'ops'],
    ['sequenced ops in an unsequenced transaction', tx([EVERY_OP[6]], { sequenced: false }), 'sequenced'],
    ['an op that is not an object', tx([null]), 'ops[0]'],
    ['an unknown op', tx([{ type: 'eval', sheet: 's1' }]), 'ops[0].type'],
    ['a prototype op type', tx([{ type: 'constructor', sheet: 's1' }]), 'ops[0].type'],
    ['a bad sheet id', tx([{ type: 'setFrozen', sheet: '../x', rows: 0, cols: 0 }]), 'ops[0].sheet'],
    ['a sheet id too long', tx([{ type: 'setFrozen', sheet: 'a'.repeat(65), rows: 0, cols: 0 }]), 'ops[0].sheet'],
    ['setCells without cells', tx([{ type: 'setCells', sheet: 's1', cells: [] }]), 'ops[0].cells'],
    ['a bad cell key', tx([{ type: 'setCells', sheet: 's1', cells: [{ key: 'A1', value: '1' }] }]), 'ops[0].cells[0].key'],
    ['a cell key past the limit', tx([{ type: 'setCells', sheet: 's1', cells: [{ key: `${DEFAULT_OPERATION_LIMITS.rows}:0`, value: '1' }] }]), 'ops[0].cells[0].key'],
    ['a key written twice', tx([{ type: 'setCells', sheet: 's1', cells: [{ key: '0:0', value: '1' }, { key: '0:0', value: '2' }] }]), 'ops[0].cells[1].key'],
    ['a write of nothing', tx([{ type: 'setCells', sheet: 's1', cells: [{ key: '0:0' }] }]), 'ops[0].cells[0]'],
    ['a value that is not text', tx([{ type: 'setCells', sheet: 's1', cells: [{ key: '0:0', value: 5 }] }]), 'ops[0].cells[0].value'],
    ['a value too long', tx([{ type: 'setCells', sheet: 's1', cells: [{ key: '0:0', value: long }] }]), 'ops[0].cells[0].value'],
    ['a formula too long', tx([{ type: 'setCells', sheet: 's1', cells: [{ key: '0:0', value: '=' + '1+'.repeat(DEFAULT_OPERATION_LIMITS.formulaLength) }] }]), 'ops[0].cells[0].value'],
    ['a color that is CSS', tx([{ type: 'setCells', sheet: 's1', cells: [{ key: '0:0', format: { textColor: 'red; background: url(x)' } }] }]), 'ops[0].cells[0].format.textColor'],
    ['decimals out of range', tx([{ type: 'setCells', sheet: 's1', cells: [{ key: '0:0', format: { numberFormat: { type: 'number', decimals: 1000 } } }] }]), 'ops[0].cells[0].format.numberFormat.decimals'],
    ['a format that is a list', tx([{ type: 'setCells', sheet: 's1', cells: [{ key: '0:0', format: [] }] }]), 'ops[0].cells[0].format'],
    ['too many cell entries', tx([{ type: 'setCells', sheet: 's1', cells: cells(DEFAULT_OPERATION_LIMITS.cellEntries + 1) }]), 'ops[0].cells'],
    [
      'too many cell entries over several ops',
      tx([
        { type: 'setCells', sheet: 's1', cells: cells(DEFAULT_OPERATION_LIMITS.cellEntries) },
        { type: 'setCells', sheet: 's1', cells: cells(1) },
      ]),
      'ops[1].cells',
    ],
    ['a width of zero', tx([{ type: 'setColumnWidths', sheet: 's1', columns: [{ col: 0, width: 0 }] }]), 'ops[0].columns[0].width'],
    ['a width of Infinity (as JSON cannot, but data can)', tx([{ type: 'setColumnWidths', sheet: 's1', columns: [{ col: 0, width: Infinity }] }]), 'ops[0].columns[0].width'],
    ['a column twice', tx([{ type: 'setColumnWidths', sheet: 's1', columns: [{ col: 1, width: 10 }, { col: 1, width: 20 }] }]), 'ops[0].columns[1].col'],
    ['a negative frozen count', tx([{ type: 'setFrozen', sheet: 's1', rows: -1, cols: 0 }]), 'ops[0].rows'],
    ['a fractional frozen count', tx([{ type: 'setFrozen', sheet: 's1', rows: 0, cols: 1.5 }]), 'ops[0].cols'],
    ['rules not a list', tx([{ type: 'setConditionalFormats', sheet: 's1', rules: {} }]), 'ops[0].rules'],
    ['a rule without an id', tx([{ type: 'setConditionalFormats', sheet: 's1', rules: [{ range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, condition: { type: 'blanks' } }] }]), 'ops[0].rules[0].id'],
    [
      'two rules with one id',
      tx([
        {
          type: 'setConditionalFormats',
          sheet: 's1',
          rules: [
            { id: 'a', range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, condition: { type: 'blanks' } },
            { id: 'a', range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, condition: { type: 'blanks' } },
          ],
        },
      ]),
      'ops[0].rules[1].id',
    ],
    ['a rule with a bad condition', tx([{ type: 'setConditionalFormats', sheet: 's1', rules: [{ id: 'a', range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, condition: { type: 'script' } }] }]), 'ops[0].rules[0]'],
    ['a rule range past the limit', tx([{ type: 'setConditionalFormats', sheet: 's1', rules: [{ id: 'a', range: { start: { row: 0, col: 0 }, end: { row: DEFAULT_OPERATION_LIMITS.rows, col: 0 } }, condition: { type: 'blanks' } }] }]), 'ops[0].rules[0].range'],
    ['a data bar colour that is not a colour', tx([{ type: 'setConditionalFormats', sheet: 's1', rules: [{ id: 'a', range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, condition: { type: 'dataBar', color: 'url(x)' } }] }]), 'ops[0].rules[0].condition.color'],
    ['too many rules', tx([{ type: 'setConditionalFormats', sheet: 's1', rules: Array(DEFAULT_OPERATION_LIMITS.conditionalFormatsPerSheet + 1).fill({}) }]), 'ops[0].rules'],
    ['meta left out', tx([{ type: 'setSheetMeta', sheet: 's1' }]), 'ops[0].meta'],
    ['meta not an object', tx([{ type: 'setSheetMeta', sheet: 's1', meta: 'x' }]), 'ops[0].meta'],
    ['meta too big', tx([{ type: 'setSheetMeta', sheet: 's1', meta: { x: 'y'.repeat(DEFAULT_OPERATION_LIMITS.metaBytes) } }]), 'ops[0].meta'],
    ['meta that is not JSON', tx([{ type: 'setSheetMeta', sheet: 's1', meta: { n: 1n } }]), 'ops[0].meta'],
    ['an unknown axis', tx([{ type: 'structure', sheet: 's1', axis: 'z', kind: 'insert', index: 0, count: 1 }]), 'ops[0].axis'],
    ['an unknown kind', tx([{ type: 'structure', sheet: 's1', axis: 'row', kind: 'move', index: 0, count: 1 }]), 'ops[0].kind'],
    ['a count of zero', tx([{ type: 'structure', sheet: 's1', axis: 'row', kind: 'insert', index: 0, count: 0 }]), 'ops[0].count'],
    ['an index past the limit', tx([{ type: 'structure', sheet: 's1', axis: 'col', kind: 'insert', index: DEFAULT_OPERATION_LIMITS.cols + 1, count: 1 }]), 'ops[0].index'],
    ['a sort key outside the range', tx([{ ...EVERY_OP[7], keys: [{ col: 5, direction: 'ascending' }] }]), 'ops[0].keys[0].col'],
    ['a sort key direction', tx([{ ...EVERY_OP[7], keys: [{ col: 0, direction: 'up' }] }]), 'ops[0].keys[0].direction'],
    ['sort targets including the header', tx([{ ...EVERY_OP[7], targets: [0, 1, 2], order: [0, 1, 2] }]), 'ops[0].targets'],
    ['sort targets out of order', tx([{ ...EVERY_OP[7], targets: [2, 1, 3], order: [1, 2, 3] }]), 'ops[0].targets'],
    ['a sort order that is not a permutation', tx([{ ...EVERY_OP[7], order: [1, 1, 2] }]), 'ops[0].order'],
    ['a sort order of another length', tx([{ ...EVERY_OP[7], order: [1, 2] }]), 'ops[0].order'],
    ['hasHeader not boolean', tx([{ ...EVERY_OP[7], hasHeader: 'no' }]), 'ops[0].hasHeader'],
    ['a sheet name with a colon', tx([{ type: 'renameSheet', sheet: 's1', name: 'a:b' }]), 'ops[0].name'],
    ['an empty sheet name', tx([{ type: 'addSheet', sheet: 's9', name: ' ', index: 0, rows: 1, cols: 1 }]), 'ops[0].name'],
    ['a new sheet of no rows', tx([{ type: 'addSheet', sheet: 's9', name: 'X', index: 0, rows: 0, cols: 1 }]), 'ops[0].rows'],
    ['a new sheet with a cell outside it', tx([{ type: 'addSheet', sheet: 's9', name: 'X', index: 0, rows: 2, cols: 2, cells: { '5:0': { rawValue: '1' } } }]), 'ops[0].cells["5:0"]'],
    ['a new sheet with a cell without rawValue', tx([{ type: 'addSheet', sheet: 's9', name: 'X', index: 0, rows: 2, cols: 2, cells: { '0:0': { value: '1' } } }]), 'ops[0].cells["0:0"].rawValue'],
    ['local that is not true', tx([{ type: 'addSheet', sheet: 's9', name: 'X', index: 0, rows: 2, cols: 2, local: 'yes' }]), 'ops[0].local'],
    ['a move to a negative index', tx([{ type: 'moveSheet', sheet: 's1', index: -1 }]), 'ops[0].index'],
    ['a name that is a cell reference', tx([{ type: 'setName', name: 'A1', refersTo: '=1', sheet: null }]), 'ops[0].name'],
    ['a name without a sheet field', tx([{ type: 'setName', name: 'Rate', refersTo: '=1' }]), 'ops[0].sheet'],
    ['a name refersTo too long', tx([{ type: 'setName', name: 'Rate', refersTo: '='.repeat(DEFAULT_OPERATION_LIMITS.formulaLength + 1), sheet: null }]), 'ops[0].refersTo'],
    ['a rename to an invalid name', tx([{ type: 'renameName', name: 'Rate', newName: '1x' }]), 'ops[0].newName'],
    ['a border style that is none', tx([{ type: 'setCells', sheet: 's1', cells: [{ key: '0:0', borders: { top: { style: 'wavy' } } }] }]), 'ops[0].cells[0].borders.top'],
    ['a height of zero', tx([{ type: 'setRowHeights', sheet: 's1', rows: [{ row: 0, height: 0 }] }]), 'ops[0].rows[0].height'],
    ['a row twice', tx([{ type: 'setRowHeights', sheet: 's1', rows: [{ row: 1, height: 10 }, { row: 1, height: 20 }] }]), 'ops[0].rows[1].row'],
    ['too many row heights', tx([{ type: 'setRowHeights', sheet: 's1', rows: Array.from({ length: DEFAULT_OPERATION_LIMITS.cellEntries + 1 }, (_, row) => ({ row, height: 9 })) }]), 'ops[0].rows'],
    ['hidden lines of an unknown axis', tx([{ type: 'setHidden', sheet: 's1', axis: 'z', ranges: [] }]), 'ops[0].axis'],
    ['hidden lines past the limit', tx([{ type: 'setHidden', sheet: 's1', axis: 'row', ranges: [[0, DEFAULT_OPERATION_LIMITS.rows]] }]), 'ops[0].ranges[0]'],
    ['hidden lines the wrong way round', tx([{ type: 'setHidden', sheet: 's1', axis: 'row', ranges: [[1, 2], [5, 4]] }]), 'ops[0].ranges[1]'],
    ['default sizes of nothing', tx([{ type: 'setDefaultSizes', sheet: 's1' }]), 'ops[0]'],
    ['a negative default size', tx([{ type: 'setDefaultSizes', sheet: 's1', rowHeight: -1 }]), 'ops[0].rowHeight'],
    ['a merge of one cell', tx([{ type: 'setObject', sheet: 's1', list: 'merges', object: { id: 'm', range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } } } }]), 'ops[0].object.range'],
    ['a table as a shared object', tx([{ type: 'setObject', sheet: 's1', list: 'tables', object: {} }]), 'ops[0].list'],
    ['a removal of an invalid name', tx([{ type: 'removeName', name: '' }]), 'ops[0].name'],
  ];

  it.each(HOSTILE)('rejects %s', (_label, json, path) => {
    let error: unknown;
    try {
      parseOperations(json);
    } catch (e) {
      error = e;
    }
    expect(error).toBeInstanceOf(OperationError);
    expect((error as OperationError).problems.map((p) => p.path)).toContain(path);
  });

  it('reports every problem, up to 100', () => {
    const ops = Array.from({ length: 150 }, () => ({ type: 'setFrozen', sheet: '!', rows: -1, cols: 0 }));
    try {
      parseOperations(tx(ops, { sequenced: false }));
      expect.unreachable();
    } catch (e) {
      expect((e as OperationError).problems).toHaveLength(100);
      expect((e as OperationError).message).toMatch(/^Invalid transaction: ops\[0\]\.sheet: .*\(and 97 more\)$/);
    }
  });

  it('takes limits', () => {
    const json = tx([{ type: 'setCells', sheet: 's1', cells: cells(3) }]);
    expect(() => parseOperations(json, { cellEntries: 2 })).toThrow(OperationError);
    expect(() => parseOperations(json, { cellEntries: 3 })).not.toThrow();
    expect(() => parseOperations(tx([EVERY_OP[2], EVERY_OP[2]]), { operations: 1 })).toThrow(/at most 1 operations/);
  });

  it('accepts 50,000 cell entries by default', () => {
    expect(parseOperations(tx([{ type: 'setCells', sheet: 's1', cells: cells(50_000) }])).ops[0]).toMatchObject({ type: 'setCells' });
  });
});

// ─── transformOperation / invertOperation ───────────────

const base: Workbook = {
  format: 'y11n-workbook',
  version: 3,
  sheets: [
    {
      id: 'a',
      name: 'Main',
      rows: 10,
      cols: 6,
      cells: {
        '0:0': { rawValue: 'x', format: { bold: true } },
        '3:1': { rawValue: '5' },
        '5:2': { rawValue: '=B4*2' },
      },
      frozenRows: 2,
      colWidths: { '2': 90 },
      conditionalFormats: [
        { id: 'r', range: { start: { row: 2, col: 0 }, end: { row: 6, col: 0 } }, condition: { type: 'formula', formula: '=A3>B$1' } },
      ],
      meta: { k: 1 },
      rowHeights: { '4': 50 },
      hiddenRows: [[7, 8]],
      defaultColWidth: 80,
      merges: [{ id: 'm', range: { start: { row: 7, col: 3 }, end: { row: 8, col: 4 } } }],
      comments: [{ id: 'c', cell: { row: 1, col: 0 }, author: { name: 'Ada' }, text: 'Why?', at: '2026-01-05T10:00:00Z' }],
    },
    { id: 'b', name: 'Other sheet', rows: 10, cols: 6, cells: { '0:0': { rawValue: '=Main!B4+A1' } } },
  ],
  names: [{ name: 'Total', refersTo: '=Main!$B$4', sheet: 'a' }],
};

const ctx = transformContext(base);

const lww = (op: LwwOperation): Transaction => ({ id: 'c:1', ops: [op], sequenced: false, source: 'remote', applied: true });
const seq = (op: Operation): Transaction => ({ id: 'c:2', ops: [op], sequenced: true, source: 'remote', applied: true });

describe('transformOperation', () => {
  it('moves cell writes over inserted rows, and rewrites formulas in them', () => {
    const op: LwwOperation = { type: 'setCells', sheet: 'a', cells: [{ key: '1:0', value: 'top' }, { key: '4:1', value: '=B4+Other!B4' }] };
    const over: Operation = { type: 'structure', sheet: 'a', axis: 'row', kind: 'insert', index: 2, count: 2 };
    expect(transformOperation(op, over, ctx)).toEqual({
      type: 'setCells',
      sheet: 'a',
      cells: [{ key: '1:0', value: 'top' }, { key: '6:1', value: '=B6+Other!B4' }],
    });
  });

  it('drops writes to deleted cells, and the whole op when nothing is left', () => {
    const over: Operation = { type: 'structure', sheet: 'a', axis: 'col', kind: 'delete', index: 1, count: 2 };
    const op: LwwOperation = { type: 'setCells', sheet: 'a', cells: [{ key: '0:1', value: 'gone' }, { key: '0:4', format: null }] };
    expect(transformOperation(op, over, ctx)).toEqual({ type: 'setCells', sheet: 'a', cells: [{ key: '0:2', format: null }] });
    expect(transformOperation({ ...op, cells: [op.cells[0]] }, over, ctx)).toBeNull();
  });

  it('rewrites formulas written on another sheet that refer to the changed one', () => {
    const op: LwwOperation = { type: 'setCells', sheet: 'b', cells: [{ key: '4:1', value: '=Main!B4+B4' }] };
    const over: Operation = { type: 'structure', sheet: 'a', axis: 'row', kind: 'insert', index: 0, count: 1 };
    expect(transformOperation(op, over, ctx)).toEqual({ type: 'setCells', sheet: 'b', cells: [{ key: '4:1', value: '=Main!B5+B4' }] });
  });

  it('moves widths, frozen panes and rules with the structure of their sheet only', () => {
    const cols: Operation = { type: 'structure', sheet: 'a', axis: 'col', kind: 'insert', index: 0, count: 1 };
    expect(transformOperation({ type: 'setColumnWidths', sheet: 'a', columns: [{ col: 2, width: 50 }] }, cols, ctx)).toEqual({
      type: 'setColumnWidths',
      sheet: 'a',
      columns: [{ col: 3, width: 50 }],
    });
    expect(transformOperation({ type: 'setColumnWidths', sheet: 'b', columns: [{ col: 2, width: 50 }] }, cols, ctx)).toEqual({
      type: 'setColumnWidths',
      sheet: 'b',
      columns: [{ col: 2, width: 50 }],
    });
    expect(transformOperation({ type: 'setFrozen', sheet: 'a', rows: 1, cols: 2 }, cols, ctx)).toEqual({ type: 'setFrozen', sheet: 'a', rows: 1, cols: 3 });
    const rules = base.sheets[0].conditionalFormats!;
    expect(transformOperation({ type: 'setConditionalFormats', sheet: 'a', rules }, cols, ctx)).toEqual({
      type: 'setConditionalFormats',
      sheet: 'a',
      rules: [{ ...rules[0], range: { start: { row: 2, col: 1 }, end: { row: 6, col: 1 } }, condition: { type: 'formula', formula: '=B3>C$1' } }],
    });
    const deleteAll: Operation = { type: 'structure', sheet: 'a', axis: 'col', kind: 'delete', index: 0, count: 6 };
    expect(transformOperation({ type: 'setColumnWidths', sheet: 'a', columns: [{ col: 2, width: 50 }] }, deleteAll, ctx)).toBeNull();
  });

  it('makes a write after a sort follow its row', () => {
    const over: Operation = {
      type: 'sort',
      sheet: 'a',
      range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
      keys: [{ col: 0, direction: 'ascending' }],
      hasHeader: false,
      targets: [0, 1, 2, 3],
      order: [3, 2, 1, 0],
    };
    const op: LwwOperation = { type: 'setCells', sheet: 'a', cells: [{ key: '0:1', value: '=A1' }, { key: '0:4', value: 'outside' }, { key: '9:0', value: 'below' }] };
    expect(transformOperation(op, over, ctx)).toEqual({
      type: 'setCells',
      sheet: 'a',
      cells: [{ key: '3:1', value: '=A4' }, { key: '0:4', value: 'outside' }, { key: '9:0', value: 'below' }],
    });
  });

  it('drops operations on a removed sheet', () => {
    expect(transformOperation({ type: 'setSheetMeta', sheet: 'a', meta: null }, { type: 'removeSheet', sheet: 'a' }, ctx)).toBeNull();
    const other: LwwOperation = { type: 'setFrozen', sheet: 'b', rows: 1, cols: 1 };
    expect(transformOperation(other, { type: 'removeSheet', sheet: 'a' }, ctx)).toBe(other);
  });

  it('rewrites formulas over sheet and name renames; other ops leave it alone', () => {
    const op: LwwOperation = { type: 'setCells', sheet: 'b', cells: [{ key: '0:0', value: '=Main!A1+Total+SUM(Total)' }, { key: '0:1', value: 'Main!A1' }] };
    expect(transformOperation(op, { type: 'renameSheet', sheet: 'a', name: 'My data' }, ctx)).toEqual({
      ...op,
      cells: [{ key: '0:0', value: "='My data'!A1+Total+SUM(Total)" }, op.cells[1]],
    });
    expect(transformOperation(op, { type: 'renameName', name: 'total', newName: 'Grand' }, ctx)).toEqual({
      ...op,
      cells: [{ key: '0:0', value: '=Main!A1+Grand+SUM(Grand)' }, op.cells[1]],
    });
    for (const over of [
      { type: 'addSheet', sheet: 'c', name: 'C', index: 0, rows: 1, cols: 1 },
      { type: 'moveSheet', sheet: 'a', index: 1 },
      { type: 'setName', name: 'X', refersTo: '=1', sheet: null },
      { type: 'removeName', name: 'Total' },
      { type: 'setFrozen', sheet: 'b', rows: 0, cols: 0 },
    ] as Operation[]) {
      expect(transformOperation(op, over, ctx)).toBe(op);
    }
  });

  it('refuses to transform a sequenced operation', () => {
    expect(() => transformOperation({ type: 'removeSheet', sheet: 'a' } as unknown as LwwOperation, { type: 'removeSheet', sheet: 'b' }, ctx)).toThrow(TypeError);
  });

  /**
   * The property transformOperation exists for: applying a write and then
   * the structural op it raced with gives what applying the op and then the
   * transformed write gives, for the cells the write did not lose.
   */
  const OVERS: Operation[] = [
    { type: 'structure', sheet: 'a', axis: 'row', kind: 'insert', index: 3, count: 2 },
    { type: 'structure', sheet: 'a', axis: 'row', kind: 'delete', index: 6, count: 2 },
    { type: 'structure', sheet: 'a', axis: 'col', kind: 'insert', index: 0, count: 1 },
    { type: 'structure', sheet: 'a', axis: 'col', kind: 'delete', index: 3, count: 1 },
    { type: 'renameSheet', sheet: 'a', name: 'Renamed' },
    {
      type: 'sort',
      sheet: 'a',
      range: { start: { row: 0, col: 0 }, end: { row: 5, col: 2 } },
      keys: [{ col: 0, direction: 'ascending' }],
      hasHeader: true,
      targets: [1, 2, 3, 4, 5],
      order: [5, 3, 1, 2, 4],
    },
  ];
  const WRITES: LwwOperation[] = [
    { type: 'setCells', sheet: 'a', cells: [{ key: '1:0', value: '=B2+Main!C3', format: { italic: true } }, { key: '4:1', value: '7' }, { key: '2:2', format: null }] },
    { type: 'setCells', sheet: 'b', cells: [{ key: '2:2', value: '=Main!A4:B5' }] },
    { type: 'setColumnWidths', sheet: 'a', columns: [{ col: 0, width: 40 }, { col: 4, width: 70 }] },
    { type: 'setFrozen', sheet: 'a', rows: 4, cols: 1 },
    { type: 'setCells', sheet: 'a', cells: [{ key: '1:0', borders: { top: { style: 'thin' } }, value: 'q' }, { key: '3:1', borders: { left: { style: 'thick' } } }, { key: '0:0', borders: null, format: null }] },
    { type: 'setRowHeights', sheet: 'a', rows: [{ row: 4, height: null }, { row: 7, height: 33 }] },
    { type: 'setHidden', sheet: 'a', axis: 'row', ranges: [[1, 2], [6, 6]] },
    { type: 'setHidden', sheet: 'a', axis: 'col', ranges: [[0, 0], [3, 3]] },
    { type: 'setDefaultSizes', sheet: 'a', rowHeight: 30, colWidth: null },
    { type: 'setObject', sheet: 'a', list: 'merges', object: { id: 'm', range: { start: { row: 0, col: 3 }, end: { row: 0, col: 4 } } } },
    { type: 'setObject', sheet: 'a', list: 'comments', object: { id: 'c2', cell: { row: 3, col: 1 }, author: { name: 'Bo' }, text: 'So', at: '2026-01-05T11:00:00Z' } },
    { type: 'setObject', sheet: 'b', list: 'validations', object: { id: 'v', ranges: [{ start: { row: 1, col: 1 }, end: { row: 6, col: 1 } }], type: 'custom', formula1: '=Main!B4>A2' } },
    { type: 'removeObject', sheet: 'a', list: 'comments', id: 'c' },
    { type: 'setConditionalFormats', sheet: 'b', rules: [{ id: 'x', range: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }, condition: { type: 'formula', formula: '=Main!A5>1' } }] },
  ];
  for (const over of OVERS) {
    for (const op of WRITES) {
      it(`commutes: ${op.type} on ${op.sheet} with ${over.type} ${'kind' in over ? over.kind + ' ' + over.axis : ''}`, () => {
        const writeFirst = applyOperations(base, [lww(op), seq(over)]);
        const transformed = transformOperation(op, over, ctx);
        const overFirst = applyOperations(base, transformed ? [seq(over), lww(transformed)] : [seq(over)]);
        expect(overFirst).toEqual(writeFirst);
      });
    }
  }
});

describe('invertOperation', () => {
  const sheet: WorkbookSheet = base.sheets[0];
  it.each<[string, LwwOperation]>([
    ['setCells', { type: 'setCells', sheet: 'a', cells: [{ key: '0:0', value: 'y' }, { key: '3:1', format: { italic: true } }, { key: '9:5', value: 'new', format: { bold: true } }] }],
    ['setColumnWidths', { type: 'setColumnWidths', sheet: 'a', columns: [{ col: 2, width: null }, { col: 0, width: 33 }] }],
    ['setFrozen', { type: 'setFrozen', sheet: 'a', rows: 0, cols: 3 }],
    ['setConditionalFormats', { type: 'setConditionalFormats', sheet: 'a', rules: [] }],
    ['setCells (borders)', { type: 'setCells', sheet: 'a', cells: [{ key: '0:0', borders: { top: { style: 'thin' } } }, { key: '9:5', borders: { top: { style: 'thin' } } }] }],
    ['setRowHeights', { type: 'setRowHeights', sheet: 'a', rows: [{ row: 4, height: null }, { row: 0, height: 33 }] }],
    ['setHidden (rows)', { type: 'setHidden', sheet: 'a', axis: 'row', ranges: [] }],
    ['setHidden (columns)', { type: 'setHidden', sheet: 'a', axis: 'col', ranges: [[1, 1]] }],
    ['setDefaultSizes', { type: 'setDefaultSizes', sheet: 'a', rowHeight: 40, colWidth: null }],
    ['setObject', { type: 'setObject', sheet: 'a', list: 'merges', object: { id: 'n', range: { start: { row: 0, col: 0 }, end: { row: 0, col: 1 } } } }],
    ['removeObject', { type: 'removeObject', sheet: 'a', list: 'comments', id: 'c' }],
    ['setSheetMeta', { type: 'setSheetMeta', sheet: 'a', meta: { k: 2 } }],
    ['setSheetMeta (removal)', { type: 'setSheetMeta', sheet: 'a', meta: null }],
  ])('%s: applying the op and then its inverse gives the workbook back', (_label, op) => {
    const inverse = invertOperation(op, sheet);
    expect(applyOperations(applyOperations(base, lww(op)), lww(inverse))).toEqual(base);
  });

  it('writes back only the fields the op wrote', () => {
    expect(invertOperation({ type: 'setCells', sheet: 'a', cells: [{ key: '0:0', value: 'y' }, { key: '1:1', format: { bold: true } }] }, sheet)).toEqual({
      type: 'setCells',
      sheet: 'a',
      cells: [{ key: '0:0', value: 'x' }, { key: '1:1', format: null }],
    });
  });

  it('shares nothing with the sheet it read', () => {
    const inverse = invertOperation({ type: 'setCells', sheet: 'a', cells: [{ key: '0:0', format: null }] }, sheet);
    expect(inverse.type === 'setCells' && inverse.cells[0].format).toEqual({ bold: true });
    expect(inverse.type === 'setCells' && inverse.cells[0].format).not.toBe(sheet.cells['0:0'].format);
  });

  it('refuses another sheet', () => {
    expect(() => invertOperation({ type: 'setFrozen', sheet: 'b', rows: 0, cols: 0 }, sheet)).toThrow(RangeError);
  });
});

describe('undoing what is hidden', () => {
  const view = (hiddenRows: Array<[number, number]>) => workbookView({ ...base, sheets: [{ ...base.sheets[0], hiddenRows }] });
  const hide = (ranges: Array<[number, number]>): LwwOperation => ({ type: 'setHidden', sheet: 'a', axis: 'row', ranges });

  it('takes the own rows out of the list as it is now', () => {
    const batch = { next: [hide([[7, 8]])], left: [hide([[2, 3], [7, 8]])] };
    expect(freshOperations(batch, view([[0, 0], [2, 3], [7, 8]]))).toEqual({ ops: [hide([[0, 0], [7, 8]])], stale: [] });
    // Someone showed one of them again, and hid others beside them
    expect(freshOperations(batch, view([[3, 5]])).ops).toEqual([hide([[4, 5]])]);
    expect(freshOperations(batch, view([[7, 8]])).ops).toEqual([]);
  });
});

describe('compactOperations()', () => {
  it('writes the parts of a cell, heights and default sizes of a sheet once', () => {
    const border = { top: { style: 'thin' as const } };
    expect(
      compactOperations([
        { type: 'setRowHeights', sheet: 'a', rows: [{ row: 1, height: 9 }] },
        { type: 'setCells', sheet: 'a', cells: [{ key: '0:0', borders: border }] },
        { type: 'setDefaultSizes', sheet: 'a', rowHeight: 9 },
        { type: 'setRowHeights', sheet: 'a', rows: [{ row: 1, height: 8 }, { row: 2, height: null }] },
        { type: 'setCells', sheet: 'a', cells: [{ key: '0:0', format: null }] },
        { type: 'setDefaultSizes', sheet: 'a', colWidth: null },
      ])
    ).toEqual([
      { type: 'setCells', sheet: 'a', cells: [{ key: '0:0', borders: border, format: null }] },
      { type: 'setRowHeights', sheet: 'a', rows: [{ row: 1, height: 8 }, { row: 2, height: null }] },
      { type: 'setDefaultSizes', sheet: 'a', rowHeight: 9, colWidth: null },
    ]);
  });
});
