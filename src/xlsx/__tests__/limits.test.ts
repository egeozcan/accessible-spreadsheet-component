/** What reading and writing may cost, what they do with what doesn't fit, and how they are stopped. */
import { describe, expect, it } from 'vitest';
import { XlsxError, readXlsx, writeXlsx } from '../../xlsx.js';
import type { Workbook } from '../../engine/workbook.js';
import { Budget } from '../budget.js';
import { checkWorkbook } from '../write/check.js';
import { Pace } from '../pace.js';
import { smallFile, unpack } from './files.js';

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

  describe('in time', () => {
    const free = { ratio: 1e9, work: Infinity, memory: Infinity };
    /** One step of the engine that takes many seconds, in which nobody else gets a turn */
    const slow = book({ '0:0': { rawValue: '=REDUCE(0,SEQUENCE(9000000),LAMBDA(a,b,a+LEN(REPT("x",b/1000))))' } });
    const long = () => smallFile({ sheets: [`<sheetData>${'<row><c><f>A1+1</f><v>1</v></c></row>'.repeat(200_000)}</sheetData>`] });

    it('ends reading and writing wherever they are, and says so', async () => {
      const file = await long();
      for (const work of [() => readXlsx(file, { limits: { ...free, time: 100 } }), () => writeXlsx(slow, { limits: { ...free, time: 100 } })]) {
        const start = performance.now();
        const { code, limit, message } = await problem(work());
        expect([code, limit, message]).toEqual(['too-large', { name: 'time', most: 100 }, 'This is too much to convert: it takes more than 0.1 seconds']);
        expect(performance.now() - start).toBeLessThan(1600);
      }
      expect((await problem(writeXlsx(slow, { limits: { time: 100 }, locale: 'tr' }))).message).toBe('Bu, dönüştürmek için çok fazla: 0,1 saniyeden uzun sürüyor');
    });

    it('can be left to run on', async () => {
      const file = await smallFile({ sheets: ['<sheetData><row><c><v>1</v></c></row></sheetData>'] });
      for (const time of [0, Infinity]) {
        const { workbook } = await readXlsx(file, { limits: { time } });
        expect((await writeXlsx(workbook, { limits: { time } })).report).toEqual([]);
      }
    });

    it('is the time it takes itself, not that of a file on its way or of others', async () => {
      const bytes = await smallFile({ sheets: [`<sheetData>${'<row><c><v>1</v></c></row>'.repeat(10_000)}</sheetData>`] });
      const wait = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));
      const input = { arrayBuffer: () => wait(700).then(() => bytes.slice().buffer as ArrayBuffer) };
      // Others take 30 ms of every turn
      const busy = setInterval(() => { for (const end = performance.now() + 30; performance.now() < end; ); }, 1);
      try {
        const start = performance.now();
        await readXlsx(input, { limits: { time: 650 } });
        expect(performance.now() - start).toBeGreaterThan(700);
      } finally {
        clearInterval(busy);
      }
    });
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
  const read = async (text: string, limits = {}) => {
    const { workbook, report } = await readXlsx(await smallFile({ sheets: [`<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>${text.replace(/&/g, '&amp;')}</t></is></c></row></sheetData>`] }), { limits });
    return { workbook, cell: workbook.sheets[0].cells['0:0'], report };
  };
  const MOST = 32_768;

  it.each([8000, 10_000, 17_000, 32_765])('is kept whole, %i characters of it, and written as it was', async (length) => {
    const text = `=${'x'.repeat(length - 1)}`;
    const { workbook, cell, report } = await read(text);
    expect([cell.rawValue, report]).toEqual([`="${text}"`, []]);
    const again = await readXlsx((await writeXlsx(workbook)).bytes);
    expect([again.workbook.sheets[0].cells['0:0'], again.report]).toEqual([cell, []]);
  });

  it('is cut only where its quotes, each there twice, make it too long, and the report says by how much', async () => {
    const { cell, report } = await read(`="${'"'.repeat(20_000)}`);
    expect(cell.rawValue.length).toBeGreaterThanOrEqual(MOST - 1);
    const kept = 1 + (cell.rawValue.length - 4) / 2;
    expect(report).toEqual([expect.objectContaining({ code: 'long-text', cells: ['A1'], count: 1, characters: 20_002 - kept, message: expect.stringContaining(String(20_002 - kept)) })]);
  });

  it('cuts no character in two, and keeps to limits of its own', async () => {
    const { cell, report } = await read(`=${'\u{1f600}'.repeat(5000)}`, { formulaLength: 8192 });
    expect(cell.rawValue.slice(-3)).toBe('\u{1f600}"');
    expect(cell.rawValue.length).toBeGreaterThan(8192 - 4);
    expect(report[0].characters).toBe(10_001 - (cell.rawValue.length - 3));
  });

  it('is not cut when it is only long', async () => {
    const { cell, report } = await read('x'.repeat(32_000));
    expect([cell.rawValue.length, report]).toEqual([32_000, []]);
  });
});

describe('formulas longer than Excel takes', () => {
  it('are in no part of the file, and each is reported', async () => {
    const long = `=SUM(${'One!$A$1:$A$2,'.repeat(700)}1)`;
    const place = { row: 0, col: 0 };
    const range = { start: place, end: place };
    const wanted = book({ '0:0': { rawValue: long.replace('One!$A$1', '1') } }, {
      conditionalFormats: [{ id: 'c', range, condition: { type: 'formula', formula: long }, format: { bold: true } }],
      validations: [{ id: 'v', ranges: [range], type: 'custom', formula1: long }],
      charts: [{ id: 'h', type: 'line', source: long, seriesIn: 'auto', headers: 'auto', legend: 'bottom', dataLabels: false, anchor: { row: 1, col: 1, dx: 0, dy: 0, width: 300, height: 200 } }],
    });
    const { bytes, report } = await writeXlsx({ ...wanted, version: 3, names: [{ name: 'Long', refersTo: long, sheet: null }] });
    const formulas = Object.values(await unpack(bytes)).flatMap((xml) => [...xml.matchAll(/<(?:\w+:)?(?:f|formula\d?|definedName)\b[^>]*>([^<]*)/g)].map((m) => m[1].length));
    expect(Math.max(0, ...formulas)).toBeLessThanOrEqual(8192);
    expect(report.map((e) => e.code)).toEqual(expect.arrayContaining(['conditional-formats', 'names', 'unsupported-formulas', 'validations']));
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
    // One that is too large is told as that, with what there can be
    const size = async (limits: object) => (({ code, limit }) => [code, limit])(await problem(checkWorkbook(bad, limits, pace())));
    for (const name of ['cells', 'cellsPerSheet', 'rows', 'cols', 'sheets']) expect(await size({ [name]: 0.5 })).toEqual(['too-large', { name, most: 0.5 }]);
    const { message } = await problem(writeXlsx(book({ '0:0': { rawValue: '1' }, '0:1': { rawValue: '2' } }), { limits: { cellsPerSheet: 1 } }));
    expect(message).toBe('This file is too large: a sheet has more than 1 cell');
  });

  it('is not one that is good', async () => {
    const good = book({ '0:0': { rawValue: '1', format: { bold: true } }, '1:1': { rawValue: '=A1' } }, { rows: 5, cols: 5 });
    expect(await checkWorkbook(good, undefined, pace())).toEqual(good);
  });
});
