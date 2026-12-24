/** What reading and writing may cost, what they do with what doesn't fit, and how they are stopped. */
import { describe, expect, it } from 'vitest';
import { XlsxError, readXlsx, writeXlsx } from '../../xlsx.js';
import type { Workbook } from '../../engine/workbook.js';
import { Budget } from '../budget.js';
import { checkWorkbook } from '../write/check.js';
import { Pace } from '../pace.js';
import { smallFile } from './files.js';

const book = (cells: Workbook['sheets'][0]['cells'], more: Partial<Workbook['sheets'][0]> = {}): Workbook => ({ format: 'y11n-workbook', version: 1, sheets: [{ id: 'a', name: 'One', rows: 2000, cols: 100, cells, ...more }] });
const problem = (work: Promise<unknown>): Promise<XlsxError> => work.then(() => Promise.reject(new Error('It worked')), (error: unknown) => (error instanceof XlsxError ? error : Promise.reject(error)));
const many = (count: number, make: (i: number) => string) => Array.from({ length: count }, (_, i) => make(i)).join('');

describe('what a file may cost', () => {
  it('is counted, not timed, and told of', async () => {
    const file = await smallFile({ sheets: [`<sheetData>${many(500, (i) => `<row><c><f>A${i + 2}+${'B1+'.repeat(50)}1</f></c></row>`)}</sheetData>`] });
    const { workbook } = await readXlsx(file);
    for (const [limits, name, text] of [
      [{ memory: 100_000 }, 'memory', 'This is too much to convert: it would take more than 0.1 MB of memory'],
      [{ work: 50_000 }, 'work', 'This is too much to convert: it would take too long'],
    ] as const) {
      for (const work of [() => readXlsx(file, { limits }), () => writeXlsx(workbook, { limits })]) {
        const { code, limit, message } = await problem(work());
        expect([code, limit]).toEqual(['too-large', { name, most: Object.values(limits)[0] }]);
        expect(message).toContain(text);
      }
    }
  });

  it('includes computing what is written', async () => {
    const cells = Object.fromEntries(Array.from({ length: 400 }, (_, i) => [`${i}:0`, { rawValue: `=SUM(SEQUENCE(500,500,${i}))` }]));
    expect((await problem(writeXlsx(book(cells), { limits: { work: 2e6 } }))).limit?.name).toBe('work');
    expect((await problem(writeXlsx(book({ '0:0': { rawValue: '=SEQUENCE(1900,99)' }, '0:99': { rawValue: '=LAMBDA(n,n)(SEQUENCE(1000,1000))' } }), { limits: { memory: 5e6 } }))).limit?.name).toBe('memory');
  });

  it('is what rules cost on all of their ranges, with their formulas', async () => {
    const formula = `<formula>${`A1&amp;"${'x'.repeat(250)}"&amp;`.repeat(30)}1</formula>`;
    const rule = (ranges: number) => `<conditionalFormatting sqref="${many(ranges, (i) => `B${2 * i + 1} `)}"><cfRule type="cellIs" operator="between" priority="1">${formula}${formula}</cfRule></conditionalFormatting>`;
    const sheets = Array.from({ length: 4 }, () => `<sheetData/>${rule(500)}`);
    const { code, limit } = await problem(readXlsx(await smallFile({ sheets }), { limits: { ratio: 1e9, memory: 50e6 } }));
    expect([code, limit?.name]).toEqual(['too-large', 'memory']);
    const { workbook } = await readXlsx(await smallFile({ sheets: [`<sheetData/>${rule(3)}`] }));
    expect(workbook.sheets[0].conditionalFormats).toHaveLength(3);
  });

  it('is not multiplied by what is wrong with it: each problem is found once', async () => {
    const steps = async (rules: number) => {
      const pace = new Pace(undefined, undefined, new Budget());
      const { readBook } = await import('../read/book.js');
      const { Report, localization } = await import('../report.js');
      const sheet = `<sheetData>${`<row>${'<c s="1"/>'.repeat(50)}</row>`.repeat(200)}</sheetData><conditionalFormatting sqref="A1:A9">${many(rules, (i) => `<cfRule type="containsText" priority="${i}" operator="containsText" text=""/>`)}</conditionalFormatting>`;
      const file = await smallFile({ sheets: [sheet], styles: '<fonts><font/><font><b/></font></fonts><cellXfs><xf/><xf fontId="1"/></cellXfs>' });
      const report = new Report();
      await readBook(file, { limits: { ratio: 1e9 }, unknownFunctions: 'keep', functions: [], hiddenSheets: 'include', noAuthor: '' }, report, pace);
      expect(report.entries(await localization())).toMatchObject([{ code: 'conditional-formats', count: rules }]);
      return pace.budget.limits.work - pace.budget.stepsLeft;
    };
    const [few, more] = [await steps(10), await steps(400)];
    // 390 rules more, and not once more for each of 10,000 cells
    expect(more - few).toBeLessThan(390 * 500);
  });
});

describe('an abort', () => {
  const relationships = (type: string) => ({ 'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships>${many(60_000, (i) => `<Relationship Id="a${i}" Type="x/${type}" Target="${i}.xml"/>`)}</Relationships>` });

  it.each(['comments', 'pivotTable', 'slicer', 'table', 'drawing'])('is heard among many relationships of %s, with its reason', async (type) => {
    const file = await smallFile({ sheets: ['<sheetData/>'], parts: relationships(type) });
    const pauses: number[] = [];
    // Stop at each of the first pauses, wherever they are
    for (let at = 1; at <= 6; at++) {
      const reason = new Error(`Stop ${at}`);
      let asked = 0;
      const signal = { get aborted() { return ++asked > at; }, reason, addEventListener() {}, removeEventListener() {} };
      await readXlsx(file, { signal, limits: { ratio: 1e9 } }).then(
        () => expect(asked).toBeLessThanOrEqual(at),
        (error: unknown) => expect(error).toBe(reason)
      );
      pauses.push(asked);
    }
    expect(pauses[0]).toBeGreaterThan(1);
  });

  it('is heard while writing, and wins over any other error', async () => {
    const cells = Object.fromEntries(Array.from({ length: 60_000 }, (_, i) => [`${i % 2000}:${Math.floor(i / 2000)}`, { rawValue: `text ${i}` }]));
    const stop = new AbortController();
    const reason = new Error('Enough');
    const written = writeXlsx(book(cells), { signal: stop.signal, onProgress: () => stop.abort(reason) });
    await expect(written).rejects.toBe(reason);
    // The workbook is none, but that is no longer asked
    stop.abort(reason);
    await expect(writeXlsx({} as Workbook, { signal: stop.signal })).rejects.toBe(reason);
  });
});

describe('text that a cell stores as a formula', () => {
  const read = async (text: string) => {
    const { workbook, report } = await readXlsx(await smallFile({ sheets: [`<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>${text.replace(/&/g, '&amp;')}</t></is></c></row></sheetData>`] }));
    return { cell: workbook.sheets[0].cells['0:0'], report };
  };
  const MOST = 8192;

  it.each([
    ['fits', 8000, 8000], ['is a little over', 8300, MOST - 3], ['is over', 10_000, MOST - 3], ['is twice as long', 16_000, MOST - 3], ['is longer still', 17_000, MOST - 3], ['is as long as a cell can have', 32_767, MOST - 3],
  ])('keeps as much as a formula can have when it %s', async (_name, length, kept) => {
    const text = `=${'x'.repeat(length - 1)}`;
    const { cell, report } = await read(text);
    expect(cell.rawValue).toBe(`="${text.slice(0, kept)}"`);
    expect(report).toEqual(length === kept ? [] : [expect.objectContaining({ code: 'long-text', cells: ['A1'], count: 1, characters: length - kept, message: expect.stringContaining(String(length - kept)) })]);
  });

  it('counts each quote twice, and cuts no character in two', async () => {
    const quotes = await read(`="${'"'.repeat(9000)}`);
    expect(quotes.cell.rawValue.length).toBeGreaterThanOrEqual(MOST - 1);
    expect(quotes.report[0].characters).toBe(9002 - (1 + (quotes.cell.rawValue.length - 4) / 2));
    const { cell } = await read(`=${'\u{1f600}'.repeat(5000)}`);
    expect(cell.rawValue.slice(-3)).toBe('\u{1f600}"');
    expect(cell.rawValue.length).toBeGreaterThan(MOST - 4);
  });

  it('is not cut when it is only long', async () => {
    const { cell, report } = await read('x'.repeat(32_000));
    expect([cell.rawValue.length, report]).toEqual([32_000, []]);
  });
});

describe('a workbook that is none', () => {
  const pace = () => new Pace(undefined, undefined, new Budget());

  it('is told as parseWorkbook() does, with the place of what is wrong', async () => {
    const good = book({ '0:0': { rawValue: '1' } });
    const bad = { ...good, sheets: [...good.sheets, { ...good.sheets[0], id: 'b', name: 'Two', cells: { ...Object.fromEntries(Array.from({ length: 6000 }, (_, i) => [`${i % 2000}:${Math.floor(i / 2000)}`, { rawValue: '1' }])), '5000:0': { rawValue: 7 } } }] };
    const { code, detail } = await problem(checkWorkbook(bad, undefined, pace()));
    expect(code).toBe('invalid-workbook');
    expect(detail).toContain('sheets[1].cells["5000:0"]');
    for (const none of [null, [], 'x', {}, { ...good, sheets: 3 }, { ...good, sheets: [null] }, { ...good, version: 99 }]) expect((await problem(checkWorkbook(none, undefined, pace()))).code).toBe('invalid-workbook');
    expect((await problem(checkWorkbook(bad, { cells: 5 }, pace()))).code).toBe('invalid-workbook');
  });

  it('is not one that is good', async () => {
    const good = book({ '0:0': { rawValue: '1', format: { bold: true } }, '1:1': { rawValue: '=A1' } }, { rows: 5, cols: 5 });
    expect(await checkWorkbook(good, undefined, pace())).toEqual(good);
  });
});
