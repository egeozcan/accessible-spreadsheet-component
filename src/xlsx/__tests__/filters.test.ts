/**
 * The rows a filter shows are those its criterion selects by the values the
 * grid has, whatever the file has as the values of its formulas. Files of
 * openpyxl, XlsxWriter and LibreOffice (`fixtures/generate.py`), each with
 * every kind of criterion, with rows hidden for it and not hidden yet, for
 * the filter of a sheet and those of tables.
 */
import { describe, expect, it } from 'vitest';
import { HeadlessWorkbook } from '../../engine/headless.js';
import { sheetFilters } from '../../engine/sheet-filters.js';
import type { Workbook } from '../../engine/workbook.js';
import { type ReadXlsxOptions, readXlsx, writeXlsx } from '../../xlsx.js';
import { hasLine } from '../../utils/line-ranges.js';
import { type SmallFile, changed, smallFile, withoutMemo } from './files.js';

const FS = 'node:fs/promises';
async function fixture(name: string): Promise<Uint8Array> {
  const { readFile } = (await import(/* @vite-ignore */ FS)) as { readFile(path: URL): Promise<Uint8Array> };
  return readFile(new URL(`./fixtures/filters-${name}.xlsx`, import.meta.url));
}

/** The rows of each filter that it leaves, from 0. The totals are 10, 1000, 12000, 15000, 100, 0, 12000 and -70. */
const ROWS: Record<string, number[]> = {
  list: [2, 3, 6],
  'list of numbers': [2, 6],
  'list of formatted': [0, 2, 6],
  'list and blanks': [0, 1, 4, 5, 7],
  'by hand too': [2, 6],
  greater: [2, 3, 6],
  between: [1, 2, 4, 6],
  either: [3, 7],
  not: [0, 1, 4, 5, 7],
  'begins with': [1, 4],
  blanks: [0, 5, 7],
  'no blanks': [1, 2, 3, 4, 6],
  'top 2': [2, 3, 6],
  'bottom 25%': [5, 7],
  'above average': [2, 3, 6],
  'first quarter': [0, 1, 2, 3],
  'this month': [2],
  dates: [2, 3],
  'two columns': [3],
};
const KINDS = Object.keys(ROWS);
/** The one whose file hides a row that the filter selects */
const BY_HAND = 'by hand too';

/** The rows of each filter that a grid shows, by what the filter is called; tables are in the order of `ROWS`. */
function shown(workbook: Workbook): Record<string, number[]> {
  const computed = HeadlessWorkbook.load(workbook);
  return Object.fromEntries(
    workbook.sheets.flatMap((sheet) => {
      const hidden = computed.hiddenRows(sheet.id);
      return sheetFilters(sheet)
        .sort((a, b) => a.range.start.row - b.range.start.row)
        .map(({ range }, i): [string, number[]] => {
          const { row } = range.start;
          const rows = Array.from({ length: range.end.row - row }, (_, r) => r).filter((r) => !hidden.has(row + 1 + r) && !hasLine(sheet.hiddenRows ?? [], row + 1 + r));
          const [kind, more] = sheet.name.split(',');
          return [`${kind === 'tables' ? `table: ${KINDS[i]}` : kind}${more ? ', all shown' : ''}`, rows];
        });
    })
  );
}
/** What there should be: of every kind, or of those given. */
function expected(kinds: string[], tables: boolean): Record<string, number[]> {
  const of = (prefix: string) => kinds.flatMap((kind) => [[prefix + kind, ROWS[kind]], [`${prefix}${kind}, all shown`, kind === BY_HAND ? ROWS.list : ROWS[kind]]]);
  return Object.fromEntries([...of(''), ...(tables ? of('table: ') : [])]);
}

const noValues = (file: Uint8Array) => changed(file, (name, text) => (name.startsWith('xl/worksheets/') ? text.replace(/<\/f><v>[^<]*<\/v>|<\/f><v ?\/>/g, () => '</f>') : text));
/** Those XlsxWriter has a way to say */
const OF_XLSXWRITER = KINDS.slice(0, KINDS.indexOf('top 2')).concat('two columns');

describe('filters over formulas', { timeout: 60_000 }, () => {
  it.each([
    ['openpyxl, which writes an empty value for each', () => fixture('openpyxl'), KINDS, true],
    ['programs that write no value', async () => noValues(await fixture('openpyxl')), KINDS, true],
    ['XlsxWriter, which writes 0 for each', () => fixture('xlsxwriter'), OF_XLSXWRITER, false],
    ['XlsxWriter with the right values', () => fixture('xlsxwriter-values'), OF_XLSXWRITER, false],
  ])('of %s, show what they select', async (_, file, kinds, tables) => {
    const { workbook, report } = await readXlsx(await file());
    expect(shown(workbook)).toEqual(expected(kinds, tables));
    // One row is hidden by hand; for the others the filter is enough
    expect(workbook.sheets.flatMap((s) => (s.hiddenRows ? [s.name] : []))).toEqual([BY_HAND, ...(tables ? ['tables'] : [])]);
    // A day that is 0 is said to be one before March 1900
    expect(new Set(report.map((e) => e.code).filter((code) => code !== 'dates-1900'))).toEqual(new Set(['filter-criteria']));
    // Written and read again, with the ids and without
    const { bytes } = await writeXlsx(workbook);
    for (const again of [bytes, await withoutMemo(bytes)]) {
      const { workbook: second } = await readXlsx(again);
      expect(shown(second)).toEqual(shown(workbook));
    }
    const { bytes: whole } = await writeXlsx(workbook, { keepDetails: true });
    expect((await readXlsx(whole)).workbook).toEqual(workbook);
  });

  it('of LibreOffice show what the file still says', async () => {
    const { workbook, report } = await readXlsx(await fixture('libreoffice'));
    // Half of "less than 0, or 15000" is not in the file it writes, and of these nothing: the hidden rows tell, where there are some
    const all = [0, 1, 2, 3, 4, 5, 6, 7];
    const lost = Object.fromEntries(
      ['', 'table: '].flatMap((of): Array<[string, number[]]> => [
        [`${of}either`, [3]],
        [`${of}either, all shown`, [3]],
        ...['no blanks', 'above average', 'first quarter', 'this month'].map((kind): [string, number[]] => [`${of}${kind}, all shown`, all]),
        // It has blanks as all there is to them, and there are none
        [`${of}dates, all shown`, []],
      ])
    );
    expect(shown(workbook)).toEqual({ ...expected(KINDS, true), ...lost });
    const said = report.filter((e) => e.code === 'filter-rows').map((e) => [e.sheet, e.cells]);
    expect(said).toEqual(expect.arrayContaining([['either', ['C9']], ['dates, all shown', ['E2:E9']]]));
    expect(shown((await readXlsx((await writeXlsx(workbook)).bytes)).workbook)).toEqual(shown(workbook));
  });
});

describe('a filter of a sheet', () => {
  const STYLES = '<numFmts><numFmt numFmtId="164" formatCode="0.0"/><numFmt numFmtId="165" formatCode="yyyy-mm-dd"/></numFmts><cellXfs><xf/><xf numFmtId="164"/><xf numFmtId="165"/></cellXfs>';
  /** Rows from 2 on as `[cell, hidden]`, below a heading, under a criterion for the first column */
  async function rowsOf(rows: Array<[cell: string, hidden?: boolean]>, criterion: string, options?: ReadXlsxOptions, more: Partial<SmallFile> = {}) {
    const cells = rows.map(([cell, hidden], i) => `<row r="${i + 2}"${hidden ? ' hidden="1"' : ''}>${cell.replace('<c', () => `<c r="A${i + 2}"`)}</row>`).join('');
    const file = await smallFile({
      sheets: [`<sheetData><row r="1"><c r="A1" t="str"><v>What</v></c><c r="C1"><f>SUM(SEQUENCE(400000))</f><v>1</v></c></row>${cells}</sheetData><autoFilter ref="A1:A${rows.length + 1}"><filterColumn colId="0">${criterion}</filterColumn></autoFilter>`],
      styles: STYLES,
      ...more,
    });
    const { workbook, report } = await readXlsx(file, options);
    const { filter, hiddenRows } = workbook.sheets[0];
    return { values: filter!.columns[0]?.values, byHand: hiddenRows, said: report.map((e) => `${e.code}${e.cells ? ` ${e.cells.join(' ')}` : ''}`), workbook };
  }
  const list = (...values: string[]) => `<filters>${values.map((v) => `<filter val="${v}"/>`).join('')}</filters>`;
  const more = (than: number) => `<customFilters><customFilter operator="greaterThan" val="${than}"/></customFilters>`;
  const f = (formula: string, value: string | null, attrs = '') => `<c${attrs}><f>${formula}</f>${value === null ? '' : `<v>${value}</v>`}</c>`;
  const n = (value: number, attrs = '') => `<c${attrs}><v>${value}</v></c>`;

  it('goes by what is computed here, where the file has another value', async () => {
    // The file was filtered by its own values: row 2 is hidden for the filter, and now has a value it selects
    expect(await rowsOf([[f('5*2', '1'), true], [f('5*3', '15')], [f('1+1', '20')]], more(9))).toMatchObject({ values: ['10', '15'], byHand: undefined, said: ['filter-criteria', 'filter-rows A4'] });
    // Without values nobody knows why it is hidden
    expect(await rowsOf([[f('5*2', null), true], [f('5*3', null)], [f('1+1', null), true]], more(9))).toMatchObject({ values: ['10', '15'], byHand: [[1, 1]], said: ['filter-criteria'] });
  });

  it('goes by the values of the file where there is too much to compute, and says so', async () => {
    const limits = { work: 2_000_000 };
    expect(await rowsOf([[f('5*2', '1'), true], [f('5*3', '15')], [n(20)]], more(9), { limits })).toMatchObject({ values: ['15', '20'], byHand: undefined, said: ['filter-criteria', 'filter-values'] });
    // Where they are none, a list is still one, and a comparison is left out for the rows it left
    expect(await rowsOf([[f('5*2', '0'), true], [f('5*3', '0')]], list('15'), { limits })).toMatchObject({ values: ['15'], byHand: undefined, said: ['filter-values'] });
    expect(await rowsOf([[f('5*2', '0'), true], [f('5*30', '0')]], more(90), { limits })).toMatchObject({ values: undefined, byHand: [[1, 1]], said: ['filter-criteria', 'filter-values'] });
  });

  it('keeps nothing of what was too much to compute', async () => {
    const rows = Array.from({ length: 3000 }, (_, i): [string] => [f(`${i}+1`, `${i + 1}`)]);
    // Enough for the file, and not for the 400,000 numbers of C1 beside it
    const { said } = await rowsOf(rows, more(2990), { limits: { memory: 4_000_000 } });
    expect(said).toEqual(['filter-criteria', 'filter-values']);
  });

  it('has the share for computing only: showing what cells have is not part of it', async () => {
    // With what computing leaves of its share, the texts of the column could not be made
    const long = `<numFmts><numFmt numFmtId="164" formatCode="${'0'.repeat(200)}"/></numFmts><cellXfs><xf/><xf numFmtId="164"/></cellXfs>`;
    const rows = Array.from({ length: 3000 }, (_, i): [string] => [f(`${i}+1`, '0', ' s="1"')]);
    const { workbook } = await rowsOf(rows, more(2998), { limits: { work: 12e6 } }, { styles: long });
    expect(workbook.sheets[0].filter!.columns[0].values).toHaveLength(2);
  });

  it('goes by them for a function only the host has', async () => {
    expect(await rowsOf([[f('PRICE_OF(1)', '10')], [f('PRICE_OF(2)', '2'), true], [f('PRICE_OF(3)', null)]], more(9), { functions: ['PRICE_OF'] })).toMatchObject({ values: undefined, byHand: [[2, 2]] });
    expect(await rowsOf([[f('PRICE_OF(1)', '10')], [f('PRICE_OF(2)', '2'), true]], more(9), { functions: ['PRICE_OF'] })).toMatchObject({ values: ['10'], byHand: undefined, said: ['filter-criteria'] });
  });

  it('tells apart numbers that look the same', async () => {
    const one = ' s="1"';
    expect(await rowsOf([[n(1.01, one)], [n(1.04, one)], [n(3, one)]], more(1.02))).toMatchObject({ values: ['1.0', '3.0'], byHand: [[1, 1]], said: ['filter-criteria'] });
  });

  it('goes by the rows for numbers its program writes in another way, and only for those', async () => {
    const one = ' s="1"';
    expect(await rowsOf([[n(1000.5, one)], [n(7, one), true], [n(5, one)]], list('5.0', '1.000,5'))).toMatchObject({ values: ['1000.5', '5.0'], byHand: undefined, said: ['filter-criteria'] });
    // A text would be the same in both
    expect((await rowsOf([['<c t="str"><v>a</v></c>'], ['<c t="str"><v>b</v></c>'], ['<c t="str"><v>c</v></c>', true]], list('b'))).values).toEqual(['b']);
  });

  it('goes by the rows where the criterion selects none of those the file shows', async () => {
    // LibreOffice writes this for dates
    expect(await rowsOf([[n(1)], [n(2), true], [n(3)]], '<filters blank="1"/>')).toMatchObject({ values: ['1', '3'], byHand: undefined, said: ['filter-criteria'] });
    // Not when the file's values are others, or when it has none
    expect(await rowsOf([[f('1+1', '5')], [f('5', '2'), true]], list('5'))).toMatchObject({ values: ['5'], byHand: undefined, said: ['filter-rows A2'] });
    expect(await rowsOf([[f('1+1', null)], [f('2+2', null), true]], list('5'))).toMatchObject({ values: ['5'], said: ['filter-rows A2'] });
  });

  it('goes by the rows for what only they tell: colours and icons, times without a day', async () => {
    const rows: Array<[string, boolean?]> = [[n(1)], [n(2), true], [n(3)]];
    for (const criterion of ['<colorFilter dxfId="0"/>', '<iconFilter iconSet="3Arrows"/>', '<dynamicFilter type="today"/>']) {
      expect(await rowsOf(rows, criterion)).toMatchObject({ values: ['1', '3'], byHand: undefined, said: ['filter-criteria'] });
    }
  });

  it('shares its rows with a filter beside it', async () => {
    // Row 4 is hidden for the first table, row 3 for the second, row 5 by hand
    const rows = [[1, 1], [1, 2], [2, 1], [1, 1], [1, 1]].map(([a, c], i) => `<row r="${i + 2}"${i > 0 && i < 4 ? ' hidden="1"' : ''}><c r="A${i + 2}"><v>${a}</v></c><c r="C${i + 2}"><v>${c}</v></c></row>`);
    const table = (id: number, col: string): [string, string, string] => ['table', `xl/tables/table${id}.xml`, `<table id="${id}" name="Table_${id}" displayName="Table_${id}" ref="${col}1:${col}6"><autoFilter ref="${col}1:${col}6"><filterColumn colId="0">${list('1')}</filterColumn></autoFilter><tableColumns count="1"><tableColumn id="1" name="H${id}"/></tableColumns></table>`];
    const file = await smallFile({
      sheets: [`<sheetData><row r="1"><c r="A1" t="str"><v>H1</v></c><c r="C1" t="str"><v>H2</v></c></row>${rows.join('')}</sheetData><tableParts count="2"><tablePart r:id="rId1"/><tablePart r:id="rId2"/></tableParts>`],
      related: [table(1, 'A'), table(2, 'C')],
    });
    const { tableFilters, hiddenRows } = (await readXlsx(file)).workbook.sheets[0];
    expect(tableFilters!.map((f) => f.columns)).toEqual([[{ col: 0, values: ['1'] }], [{ col: 2, values: ['1'] }]]);
    expect(hiddenRows).toEqual([[4, 4]]);
  });

  it('has days that are counted from 1904 where cells have them', async () => {
    const day = ' s="2"';
    const before = '<workbookPr date1904="1"/>';
    expect(await rowsOf([[n(44565, day)], [n(44566, day)]], more(44565), {}, { before })).toMatchObject({ values: ['2026-01-06'] });
    expect(await rowsOf([[n(44565)], [n(44566)]], more(44565), {}, { before })).toMatchObject({ values: ['44566'] });
  });

  it('is left as it was on a sheet with all its details', async () => {
    const { workbook } = await rowsOf([[f('5*2', '10')], [f('5*3', '15')]], list('15'));
    const [sheet] = workbook.sheets;
    const own = { ...workbook, sheets: [{ ...sheet, filter: { ...sheet.filter!, columns: [{ col: 0, values: ['nothing', '15'] }] } }] };
    expect((await readXlsx((await writeXlsx(own, { keepDetails: true })).bytes)).workbook.sheets[0].filter).toEqual(own.sheets[0].filter);
  });
});
