/** What our own part of a file gives away, and what is found again by it after others changed the file. */
import { describe, expect, it } from 'vitest';
import { type WriteXlsxOptions, readXlsx, writeXlsx } from '../../xlsx.js';
import type { Workbook, WorkbookSheet } from '../../engine/workbook.js';
import { recallIds } from '../read/recall.js';
import { changed, unpack } from './files.js';

const box = (top: number, left: number, bottom: number, right: number) => ({ start: { row: top, col: left }, end: { row: bottom, col: right } });
const book = (sheet: Partial<WorkbookSheet>): Workbook => ({ format: 'y11n-workbook', version: 3, sheets: [{ id: 'a', name: 'One', rows: 30, cols: 12, cells: {}, ...sheet }] });
const SHEET = 'xl/worksheets/sheet1.xml';
/** The sheet that is read from a file after its parts were changed */
async function reread(sheet: Partial<WorkbookSheet>, change: (name: string, text: string) => string | null, options?: WriteXlsxOptions) {
  const { bytes } = await writeXlsx(book(sheet), options);
  const { workbook, report } = await readXlsx(await changed(bytes, change));
  return { sheet: workbook.sheets[0], said: report.map((e) => e.code) };
}
const inSheet = (from: string | RegExp, to: string) => (name: string, text: string) => {
  if (name !== SHEET) return text;
  expect(text).toMatch(from);
  return text.replace(from, to);
};
const ids = (items: ReadonlyArray<{ id: string }> = []) => items.map((i) => i.id);

describe('the part of a file only we read', () => {
  const secrets = (salary: string, word: string): Workbook => {
    const at = '2026-01-05T10:00:00Z';
    return {
      ...book({
        name: word,
        cells: { '0:0': { rawValue: 'Name' }, '0:1': { rawValue: word }, '1:0': { rawValue: word }, '1:1': { rawValue: salary, format: { numberFormat: { type: 'custom', code: `0"${word}"` } } }, '2:1': { rawValue: `=B2*${salary}` } },
        tables: [{ id: 't', name: `T_${word}`, range: box(0, 0, 3, 1), totalsRow: false, style: { name: 'blue', bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false } }],
        tableFilters: [{ table: 't', columns: [{ col: 0, values: [word] }] }],
        hiddenRows: [[3, 3]],
        comments: [{ id: 'c1', cell: { row: 1, col: 1 }, author: { name: word }, text: salary, at }, { id: 'c2', cell: { row: 1, col: 1 }, author: { id: word, name: word }, text: word, at }],
        conditionalFormats: [{ id: 'f', range: box(1, 1, 3, 1), condition: { type: 'cellValue', operator: 'greaterThan', value: Number(salary) }, label: word }],
        validations: [{ id: 'v', ranges: [box(5, 0, 6, 0)], type: 'list', values: [salary, word] }],
        scenarios: [{ id: 's', name: word, cells: [{ cell: { row: 1, col: 1 }, value: salary }] }],
        merges: [{ id: 'm', range: box(8, 0, 8, 1) }],
      } as Partial<WorkbookSheet>),
      names: [{ name: `N_${word}`, refersTo: `=${salary}`, sheet: 'a' }],
    };
  };
  const own = async (workbook: Workbook, options?: WriteXlsxOptions) => (await unpack((await writeXlsx(workbook, options)).bytes))['customXml/item1.xml'];

  it('is the same whatever people wrote, so that nothing in it tells what was deleted', async () => {
    const part = await own(secrets('84250', 'Ann'));
    expect(part).toContain('"comments":["c1","c2"]');
    expect(await own(secrets('84251', 'Bob'))).toBe(part);
    // The host asked for the texts themselves
    expect(await own(secrets('84250', 'Ann'), { keepDetails: true })).not.toBe(await own(secrets('84251', 'Ann'), { keepDetails: true }));
  });

  it('tells ids by where things are, when some were taken out, moved or added', async () => {
    const merges = [0, 1, 2, 3].map((n) => ({ id: `merge${4 - n}`, range: box(n * 2, 0, n * 2, 1) }));
    // The second is gone, the third has moved, one is new
    const { sheet } = await reread({ merges }, inSheet(/<mergeCells.*<\/mergeCells>/, '<mergeCells count="4"><mergeCell ref="D20:E20"/><mergeCell ref="A1:B1"/><mergeCell ref="A9:B9"/><mergeCell ref="A7:B7"/></mergeCells>'));
    expect(Object.fromEntries(sheet.merges!.map((m) => [m.range.start.row, m.id]))).toEqual({ 0: 'merge4', 6: 'merge1', 8: 'merge6', 19: 'merge5' });
  });

  it('gives rules at one place their ids by their order, unless there are more or fewer', async () => {
    const rule = (id: string, value: number) => ({ id, range: box(0, 0, 4, 0), condition: { type: 'cellValue' as const, operator: 'greaterThan' as const, value } });
    const conditionalFormats = [rule('x', 1), rule('y', 2), { ...rule('z', 3), range: box(0, 2, 4, 2) }];
    expect(ids((await reread({ conditionalFormats }, (_, text) => text)).sheet.conditionalFormats)).toEqual(['x', 'y', 'z']);
    const { sheet } = await reread({ conditionalFormats }, inSheet(/<conditionalFormatting .*?<\/conditionalFormatting>/, ''));
    expect(sheet.conditionalFormats!.map((r) => [r.id, r.condition])).toEqual([['cf1', { type: 'cellValue', operator: 'greaterThan', value: 2 }], ['z', { type: 'cellValue', operator: 'greaterThan', value: 3 }]]);
  });

  it('takes nothing for granted that it says', () => {
    const items = [{ id: 'cf1' }, { id: 'cf2' }];
    const places = ['A1', 'B1'];
    const at = (known: unknown) => ids(recallIds(items, known, (i) => places[items.indexOf(i)]));
    for (const known of [undefined, null, 'x', {}, [null, 1, ['a'], [1, 'A1'], [{}, 'B1']]]) expect(at(known)).toEqual(['cf1', 'cf2']);
    expect(at([['same', 'A1'], ['same', 'B1']])).toEqual(['same', 'cf1']);
    expect(at([['cf2', 'Z9'], ['cf1', 'B1']])).toEqual(['cf3', 'cf1']);
    expect(at([['__proto__ x', 'A1'], ['ok', 'B1']])).toEqual(['cf1', 'ok']);
  });

  it('is found again in time with very many things', () => {
    const items = Array.from({ length: 200_000 }, (_, i) => ({ id: `m${i + 1}` }));
    const start = Date.now();
    expect(new Set(ids(recallIds(items, items.map(({ id }) => [id, 'A1']), () => 'B1'))).size).toBe(items.length);
    expect(Date.now() - start).toBeLessThan(3000);
  });

  describe('knows comments by their ids in the file', () => {
    const one = (id: string, more: object = {}) => ({ id, cell: { row: 1, col: 1 }, author: { name: 'Ann' }, text: id, at: '2026-01-05T10:00:00Z', ...more });
    const threads = /^xl\/threadedComments\//;
    const without = (text: string, said: string) => text.replace(new RegExp(`<threadedComment (?:(?!</threadedComment>).)*<text>${said}</text></threadedComment>`), '');

    it('when one is gone, one is new and one says something else', async () => {
      const comments = [one('a'), one('b', { parent: 'a' }), one('c', { parent: 'a' }), one('d', { cell: { row: 4, col: 0 } })];
      const added = '<threadedComment ref="B2" dT="2026-02-01T00:00:00.00" personId="{X}" id="{99999999-2222-4333-8444-555555555555}" parentId="$1"><text>New</text></threadedComment>';
      const { sheet } = await reread({ comments }, (name, text) => (threads.test(name) ? without(text, 'b').replace('<text>c<', '<text>changed<').replace(/(?<=id="(\{[^"]*\})"[^>]*><text>a<\/text><\/threadedComment>)/, added) : text));
      const by = Object.fromEntries(sheet.comments!.map((c) => [c.text, c]));
      expect(sheet.comments).toHaveLength(4);
      expect(by.a).toEqual(comments[0]);
      expect(by.changed).toEqual({ ...comments[2], text: 'changed' });
      expect(by.d).toEqual(comments[3]);
      expect(by.New).toMatchObject({ id: '99999999-2222-4333-8444-555555555555', parent: 'a' });
    });

    it('and believes the file on where they are and whether they are resolved', async () => {
      const comments = [one('a'), one('b', { parent: 'a', at: '2026-01-05T11:00:00Z' }), one('c', { cell: { row: 7, col: 0 }, resolved: true, at: '2026-01-05T12:00:00Z' })];
      const read = async (change: (text: string) => string) => (await reread({ comments }, (name, text) => (threads.test(name) ? change(text) : text))).sheet.comments!;
      expect(await read((text) => text)).toEqual(comments);
      // Somebody closed the thread
      expect((await read((text) => text.replace(/(?=><text>a<)/, ' done="1"'))).map((c) => c.resolved)).toEqual([true, undefined, true]);
      // A row was put in above
      expect((await read((text) => text.replaceAll('ref="B2"', 'ref="B3"'))).map((c) => c.cell)).toEqual([[2, 1], [2, 1], [7, 0]].map(([row, col]) => ({ row, col })));
      // What was answered is gone
      expect((await read((text) => without(text, 'a'))).map((c) => [c.id, c.parent])).toEqual([['b', undefined], ['c', undefined]]);
      // Opened again
      const closed = await reread({ comments: [one('a', { resolved: true })] }, (name, text) => (threads.test(name) ? text.replace(' done="1"', '') : text));
      expect(closed.sheet.comments).toEqual([one('a')]);
    });
  });

  it('knows rows hidden by hand in the range of a filter only on a sheet nobody touched, and then with all details', async () => {
    const cells = Object.fromEntries(['Name', 'b', 'a', 'c', 'b', 'x', 'y'].map((rawValue, row) => [`${row}:0`, { rawValue }]));
    const filtered = { cells, filter: { range: box(0, 0, 5, 0), columns: [{ col: 0, values: ['a'] }] }, hiddenRows: [[3, 3], [9, 9]] } as Partial<WorkbookSheet>;
    const same = (_: string, text: string) => text;
    const edit = inSheet('<c r="A7"', '<c r="B7"><v>1</v></c><c r="A7"');
    expect((await reread(filtered, same)).sheet.hiddenRows).toEqual([[9, 9]]);
    expect((await reread(filtered, same, { keepDetails: true })).sheet.hiddenRows).toEqual([[3, 3], [9, 9]]);
    expect((await reread(filtered, edit, { keepDetails: true })).sheet.hiddenRows).toEqual([[9, 9]]);
    expect((await reread(filtered, inSheet(/<row r="4"[^>]*>/, '<row r="4">'))).sheet.hiddenRows).toEqual([[9, 9]]);
    expect((await reread(filtered, inSheet('<autoFilter ref="A1:A6"', '<autoFilter ref="A1:A5"'))).sheet.hiddenRows).toEqual([[5, 5], [9, 9]]);
  });

  it('takes a sheet for local only when nobody touched it, and then with all details', async () => {
    const local = { local: true as const, merges: [{ id: 'm', range: box(0, 0, 0, 1) }] };
    const same = (_: string, text: string) => text;
    const edit = inSheet(/<sheetData>.*<\/sheetData>|<sheetData\/>/, '<sheetData><row r="3"><c r="A3"><v>1</v></c></row></sheetData>');
    expect((await reread(local, same)).sheet).toMatchObject({ id: 'a', merges: [{ id: 'm' }] });
    expect((await reread(local, same)).sheet.local).toBeUndefined();
    expect((await reread(local, same, { keepDetails: true })).sheet.local).toBe(true);
    const { sheet } = await reread(local, edit, { keepDetails: true });
    expect([sheet.id, sheet.local, sheet.cells['2:0']]).toEqual(['a', undefined, { rawValue: '1' }]);
  });

  it('has the lists as they were only for a sheet nobody touched', async () => {
    const conditionalFormats = [{ id: 'x', range: box(0, 0, 4, 0), condition: { type: 'cellValue' as const, operator: 'greaterThan' as const, value: 1 }, label: 'Mine' }];
    const keep = { keepDetails: true };
    expect((await reread({ conditionalFormats }, (_, text) => text, keep)).sheet.conditionalFormats).toEqual(conditionalFormats);
    const { sheet } = await reread({ conditionalFormats }, inSheet('<formula>1</formula>', '<formula>2</formula>'), keep);
    expect(sheet.conditionalFormats).toEqual([{ id: 'x', range: box(0, 0, 4, 0), condition: { type: 'cellValue', operator: 'greaterThan', value: 2 } }]);
  });
});
