// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { WorkbookError, migrateWorkbook, parseWorkbook, type Workbook } from '../workbook.js';

const minimal = (): Record<string, unknown> => ({
  format: 'y11n-workbook',
  version: 1,
  sheets: [{ id: 'a', name: 'Sheet1', rows: 10, cols: 5, cells: { '0:0': { rawValue: '1' } } }],
});

/** The problems parseWorkbook reports for a workbook changed by `edit`. */
function problems(edit: (wb: any) => void, limits?: Parameters<typeof parseWorkbook>[1]): Array<{ path: string; message: string }> {
  const wb = minimal() as any;
  edit(wb);
  try {
    parseWorkbook(wb, limits);
  } catch (e) {
    expect(e).toBeInstanceOf(WorkbookError);
    return (e as WorkbookError).problems;
  }
  return [];
}

const paths = (edit: (wb: any) => void, limits?: Parameters<typeof parseWorkbook>[1]) => problems(edit, limits).map((p) => p.path);

describe('parseWorkbook', () => {
  it('returns a clean copy of a valid workbook, dropping unknown fields', () => {
    const input = {
      ...minimal(),
      unknown: 1,
      names: [{ name: 'Rate', refersTo: '=0.2', sheet: 'a', extra: true }],
      meta: { owner: 'x', nested: { list: [1, 2] } },
      protection: { structure: true },
      calcLocale: 'tr-TR',
      sheets: [
        {
          id: 'a',
          name: 'Sheet1',
          rows: 10,
          cols: 5,
          extra: 'dropped',
          cells: {
            '0:0': { rawValue: '1', displayValue: 'x', type: 'number', spill: { rows: 2, cols: 1 } },
            '1:0': { rawValue: '', format: { bold: true, sparkle: 1, numberFormat: { type: 'percent', decimals: 1, x: 1 } } },
          },
          frozenRows: 1,
          colWidths: { '2': 140 },
          filter: { range: { start: { row: 0, col: 0 }, end: { row: 9, col: 1 } }, columns: [{ col: 1, values: ['x'] }] },
          conditionalFormats: [
            { id: 'r1', range: { start: { row: 0, col: 0 }, end: { row: 5, col: 0 } }, condition: { type: 'blanks' }, format: { bold: true } },
          ],
          protection: null,
          meta: { binding: 'orders' },
        },
      ],
    };
    const wb = parseWorkbook(input);
    expect(wb).toEqual({
      format: 'y11n-workbook',
      version: 1,
      names: [{ name: 'Rate', refersTo: '=0.2', sheet: 'a' }],
      meta: { owner: 'x', nested: { list: [1, 2] } },
      protection: { structure: true },
      calcLocale: 'tr-TR',
      sheets: [
        {
          id: 'a',
          name: 'Sheet1',
          rows: 10,
          cols: 5,
          cells: {
            '0:0': { rawValue: '1' },
            '1:0': { rawValue: '', format: { bold: true, numberFormat: { type: 'percent', decimals: 1 } } },
          },
          frozenRows: 1,
          colWidths: { '2': 140 },
          filter: { range: { start: { row: 0, col: 0 }, end: { row: 9, col: 1 } }, columns: [{ col: 1, values: ['x'] }] },
          conditionalFormats: [
            { id: 'r1', range: { start: { row: 0, col: 0 }, end: { row: 5, col: 0 } }, condition: { type: 'blanks' }, format: { bold: true } },
          ],
          protection: null,
          meta: { binding: 'orders' },
        },
      ],
    } satisfies Workbook);
    // Nothing is shared with the input
    expect(wb.meta).not.toBe(input.meta);
  });

  it('parses JSON text that went through JSON.stringify', () => {
    const wb = parseWorkbook(JSON.parse(JSON.stringify(minimal())));
    expect(wb.sheets[0].cells['0:0']).toEqual({ rawValue: '1' });
  });

  it('reports every problem with its path', () => {
    const found = problems((wb) => {
      wb.sheets[0].rows = 0;
      wb.sheets[0].cells['0:0'].rawValue = 5;
      wb.sheets.push({ id: 'a', name: 'sheet1', rows: 1, cols: 1, cells: {} });
    });
    expect(found.map((p) => p.path)).toEqual(['sheets[0].rows', 'sheets[0].cells["0:0"].rawValue', 'sheets[1].id', 'sheets[1].name']);
    expect(found[3].message).toMatch(/already a sheet named/);
  });

  describe('hostile input', () => {
    it.each<[string, (wb: any) => void, string]>([
      ['not an object', (wb) => Object.assign(wb, { format: 'other' }), 'format'],
      ['a __proto__ cell key', (wb) => Object.defineProperty(wb.sheets[0].cells, '__proto__', { value: { rawValue: 'x' }, enumerable: true }), 'sheets[0].cells["__proto__"]'],
      ['a constructor cell key', (wb) => (wb.sheets[0].cells.constructor = { rawValue: 'x' }), 'sheets[0].cells["constructor"]'],
      ['a cell key with a sign', (wb) => (wb.sheets[0].cells['-1:0'] = { rawValue: 'x' }), 'sheets[0].cells["-1:0"]'],
      ['a cell key past the limits', (wb) => (wb.sheets[0].cells['1048576:0'] = { rawValue: 'x' }), 'sheets[0].cells["1048576:0"]'],
      ['a __proto__ column width', (wb) => (wb.sheets[0].colWidths = JSON.parse('{"__proto__": 50}')), 'sheets[0].colWidths["__proto__"]'],
      ['a huge sheet', (wb) => (wb.sheets[0].rows = 1e9), 'sheets[0].rows'],
      ['a fractional size', (wb) => (wb.sheets[0].cols = 2.5), 'sheets[0].cols'],
      ['too many sheets', (wb) => (wb.sheets = Array.from({ length: 65 }, (_, i) => ({ id: `s${i}`, name: `S${i}`, rows: 1, cols: 1, cells: {} }))), 'sheets'],
      ['no sheets', (wb) => (wb.sheets = []), 'sheets'],
      ['a sheet name with a colon', (wb) => (wb.sheets[0].name = 'a:b'), 'sheets[0].name'],
      ['an empty sheet name', (wb) => (wb.sheets[0].name = ' '), 'sheets[0].name'],
      ['a sheet name of 32 characters', (wb) => (wb.sheets[0].name = 'x'.repeat(32)), 'sheets[0].name'],
      ['a sheet id with a slash', (wb) => (wb.sheets[0].id = 'a/b'), 'sheets[0].id'],
      ['a sheet id of 65 characters', (wb) => (wb.sheets[0].id = 'a'.repeat(65)), 'sheets[0].id'],
      ['a defined name that is a reference', (wb) => (wb.names = [{ name: 'A1', refersTo: '=1', sheet: null }]), 'names[0].name'],
      ['a defined name twice', (wb) => (wb.names = [{ name: 'k', refersTo: '=1', sheet: null }, { name: 'K', refersTo: '=2', sheet: null }]), 'names[1].name'],
      ['a name on an unknown sheet', (wb) => (wb.names = [{ name: 'k', refersTo: '=1', sheet: 'nope' }]), 'names[0].sheet'],
      ['a url() colour', (wb) => (wb.sheets[0].cells['0:0'].format = { backgroundColor: 'url(https://evil/x)' }), 'sheets[0].cells["0:0"].format.backgroundColor'],
      ['a colour with a declaration', (wb) => (wb.sheets[0].cells['0:0'].format = { textColor: 'red; background: url(x)' }), 'sheets[0].cells["0:0"].format.textColor'],
      ['a var() colour', (wb) => (wb.sheets[0].cells['0:0'].format = { textColor: 'var(--x)' }), 'sheets[0].cells["0:0"].format.textColor'],
      ['decimals over 20', (wb) => (wb.sheets[0].cells['0:0'].format = { numberFormat: { type: 'number', decimals: 1000 } }), 'sheets[0].cells["0:0"].format.numberFormat.decimals'],
      ['fractional decimals', (wb) => (wb.sheets[0].cells['0:0'].format = { numberFormat: { type: 'number', decimals: 1.5 } }), 'sheets[0].cells["0:0"].format.numberFormat.decimals'],
      ['negative decimals', (wb) => (wb.sheets[0].cells['0:0'].format = { numberFormat: { type: 'number', decimals: -1 } }), 'sheets[0].cells["0:0"].format.numberFormat.decimals'],
      ['an unknown number format', (wb) => (wb.sheets[0].cells['0:0'].format = { numberFormat: { type: 'roman' } }), 'sheets[0].cells["0:0"].format.numberFormat.type'],
      ['a long currency symbol', (wb) => (wb.sheets[0].cells['0:0'].format = { numberFormat: { type: 'currency', currencySymbol: 'x'.repeat(9) } }), 'sheets[0].cells["0:0"].format.numberFormat.currencySymbol'],
      ['a long date pattern', (wb) => (wb.sheets[0].cells['0:0'].format = { numberFormat: { type: 'date', datePattern: 'Y'.repeat(65) } }), 'sheets[0].cells["0:0"].format.numberFormat.datePattern'],
      ['a tiny font', (wb) => (wb.sheets[0].cells['0:0'].format = { fontSize: 0.5 }), 'sheets[0].cells["0:0"].format.fontSize'],
      ['an oversized raw value', (wb) => (wb.sheets[0].cells['0:0'].rawValue = 'x'.repeat(32_768)), 'sheets[0].cells["0:0"].rawValue'],
      ['an oversized formula', (wb) => (wb.sheets[0].cells['0:0'].rawValue = '=' + '1+'.repeat(16_384) + '1'), 'sheets[0].cells["0:0"].rawValue'],
      ['an oversized name formula', (wb) => (wb.names = [{ name: 'k', refersTo: '=' + 'x'.repeat(33_000), sheet: null }]), 'names[0].refersTo'],
      ['a cell that is not an object', (wb) => (wb.sheets[0].cells['0:0'] = 'x'), 'sheets[0].cells["0:0"]'],
      ['readOnly that is not true', (wb) => (wb.sheets[0].cells['0:0'].readOnly = 'yes'), 'sheets[0].cells["0:0"].readOnly'],
      ['a frozen count past the sheet', (wb) => (wb.sheets[0].frozenRows = 11), 'sheets[0].frozenRows'],
      ['a width that is not a number', (wb) => (wb.sheets[0].colWidths = { '0': 'wide' }), 'sheets[0].colWidths["0"]'],
      ['a width outside the sheet', (wb) => (wb.sheets[0].colWidths = { '5': 100 }), 'sheets[0].colWidths["5"]'],
      ['a filter outside the sheet', (wb) => (wb.sheets[0].filter = { range: { start: { row: 0, col: 0 }, end: { row: 10, col: 0 } }, columns: [] }), 'sheets[0].filter.range'],
      ['a filter column outside its range', (wb) => (wb.sheets[0].filter = { range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }, columns: [{ col: 3, values: [] }] }), 'sheets[0].filter.columns[0].col'],
      ['filter values that are not text', (wb) => (wb.sheets[0].filter = { range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }, columns: [{ col: 0, values: [1] }] }), 'sheets[0].filter.columns[0].values'],
      ['a rule without an id', (wb) => (wb.sheets[0].conditionalFormats = [{ range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, condition: { type: 'blanks' } }]), 'sheets[0].conditionalFormats[0].id'],
      ['an invalid rule', (wb) => (wb.sheets[0].conditionalFormats = [{ id: 'r', range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, condition: { type: 'sparkles' } }]), 'sheets[0].conditionalFormats[0]'],
      ['a rule outside the sheet', (wb) => (wb.sheets[0].conditionalFormats = [{ id: 'r', range: { start: { row: 0, col: 0 }, end: { row: 99, col: 0 } }, condition: { type: 'blanks' } }]), 'sheets[0].conditionalFormats[0].range'],
      ['a rule with a url() colour', (wb) => (wb.sheets[0].conditionalFormats = [{ id: 'r', range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, condition: { type: 'blanks' }, format: { backgroundColor: 'url(x)' } }]), 'sheets[0].conditionalFormats[0].format.backgroundColor'],
      ['a data bar with a url() colour', (wb) => (wb.sheets[0].conditionalFormats = [{ id: 'r', range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, condition: { type: 'dataBar', color: 'url(x)' } }]), 'sheets[0].conditionalFormats[0].condition.color'],
      ['a rule with an oversized formula', (wb) => (wb.sheets[0].conditionalFormats = [{ id: 'r', range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, condition: { type: 'formula', formula: '=' + 'A1+'.repeat(11_000) + '1' } }]), 'sheets[0].conditionalFormats[0]'],
      ['meta that is a list', (wb) => (wb.meta = [1]), 'meta'],
      ['oversized meta', (wb) => (wb.sheets[0].meta = { blob: 'x'.repeat(70_000) }), 'sheets[0].meta'],
      ['meta with a cycle', (wb) => ((wb.meta = { a: {} }), (wb.meta.a.self = wb.meta)), 'meta'],
      ['an unknown version', (wb) => (wb.version = 4), 'version'],
      ['version zero', (wb) => (wb.version = 0), 'version'],
      ['a version given as text', (wb) => (wb.version = '1'), 'version'],
    ])('refuses %s', (_label, edit, path) => {
      expect(paths(edit)).toContain(path);
    });

    it('takes deeply nested rules and meta in its stride', () => {
      let deep: any = { type: 'blanks' };
      for (let i = 0; i < 100_000; i++) deep = { type: 'blanks', nested: deep };
      expect(
        paths((wb) => (wb.sheets[0].conditionalFormats = [{ id: 'r', range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, condition: deep }]))
      ).toEqual([]);
      let meta: any = {};
      for (let i = 0; i < 100_000; i++) meta = { m: meta };
      expect(paths((wb) => (wb.meta = meta))).toEqual(['meta']);
    });

    it('bounds the number of cells per sheet and in the workbook, and names', () => {
      const many = (n: number) => Object.fromEntries(Array.from({ length: n }, (_, i) => [`${i}:0`, { rawValue: 'x' }]));
      expect(paths((wb) => (wb.sheets[0].cells = many(11)), { cellsPerSheet: 10 })).toEqual(['sheets[0].cells']);
      expect(
        paths(
          (wb) => {
            wb.sheets[0].cells = many(6);
            wb.sheets.push({ id: 'b', name: 'B', rows: 10, cols: 1, cells: many(6) });
          },
          { cells: 10 }
        )
      ).toEqual(['sheets[1].cells']);
      expect(paths((wb) => (wb.names = [{ name: 'a', refersTo: '=1', sheet: null }, { name: 'b', refersTo: '=1', sheet: null }]), { names: 1 })).toEqual(['names']);
      expect(paths((wb) => (wb.sheets[0].rows = 101), { rows: 100 })).toEqual(['sheets[0].rows']);
    });

    it('stops at 100 problems', () => {
      const found = problems((wb) => {
        for (let i = 0; i < 500; i++) wb.sheets[0].cells[`x${i}`] = {};
      });
      expect(found).toHaveLength(100);
    });
  });
});

describe('migrateWorkbook', () => {
  it('returns a version 1 workbook as it is and refuses newer ones', () => {
    const wb = minimal();
    expect(migrateWorkbook(wb)).toBe(wb);
    expect(() => migrateWorkbook({ ...wb, version: 4 })).toThrow(/newer than this release reads/);
  });
});
