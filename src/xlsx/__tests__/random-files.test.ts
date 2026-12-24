/** Random files as other programs write them: they show the same here. */
import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { HeadlessWorkbook } from '../../engine/headless.js';
import { type Workbook, parseWorkbook } from '../../engine/workbook.js';
import { colToLetter } from '../../types.js';
import { readXlsx, writeXlsx } from '../../xlsx.js';
import { changed, smallFile } from './files.js';

const env = (name: string) => Number((globalThis as { process?: { env: Record<string, string | undefined> } }).process?.env[name]);
const run = { numRuns: env('FC_RUNS') || 60, ...(env('FC_SEED') ? { seed: env('FC_SEED') } : {}) };
const check = <T>(arb: fc.Arbitrary<T>, holds: (value: T) => Promise<void>) => fc.assert(fc.asyncProperty(arb, holds), run);

const escape = (text: string) => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
const shown = (workbook: Workbook, sheet = 0) => Object.fromEntries(HeadlessWorkbook.load(workbook).cells(workbook.sheets[sheet].id).map((c) => [c.ref, c.display]));

/** Formats, and whether they show days */
const FORMATS: Array<[format: object | undefined, day: boolean]> = [
  [{ type: 'date', datePattern: 'YYYY-MM-DD' }, true], [{ type: 'date', datePattern: 'DD/MM/YYYY HH:mm' }, true], [{ type: 'custom', code: 'd mmm yyyy' }, true], [{ type: 'custom', code: '[$-41F]mmmm' }, true],
  [{ type: 'custom', code: 'yyyy;[Red]0;"none"' }, true], [{ type: 'date', datePattern: 'HH:mm' }, false], [{ type: 'custom', code: '[h]:mm:ss' }, false], [{ type: 'custom', code: '[mm]:ss' }, false],
  [{ type: 'custom', code: '0.0 "day"' }, false], [{ type: 'number' }, false], [{ type: 'percent' }, false], [undefined, false],
];

describe('random files of other programs', { timeout: 120_000 }, () => {
  it('that count days from 1904 have the same days, durations and numbers', async () => {
    const serial = fc.oneof(fc.integer({ min: 1463, max: 90_000 }), fc.integer({ min: 1463 * 48, max: 4_000_000 }).map((n) => n / 48));
    const cell = fc.record({ value: serial, format: fc.constantFrom(...FORMATS) });
    await check(fc.array(cell, { minLength: 1, maxLength: 30 }), async (list) => {
      const cells = Object.fromEntries(list.map(({ value, format: [numberFormat] }, row) => [`${row}:0`, { rawValue: String(value), ...(numberFormat ? { format: { numberFormat } } : {}) }]));
      const book = parseWorkbook({ format: 'y11n-workbook', version: 2, sheets: [{ id: 'a', name: 'Sheet1', rows: 40, cols: 5, cells }] });
      const file = await changed((await writeXlsx(book)).bytes, (name, text) => {
        if (name === 'xl/workbook.xml') return text.replace('<workbookPr/>', '<workbookPr date1904="1"/>');
        if (name !== 'xl/worksheets/sheet1.xml') return text;
        // The same day has a smaller number there
        return text.replace(/(<c r="A(\d+)"[^>]*><v>)([^<]*)/g, (_, start: string, row: string, value: string) => start + (list[Number(row) - 1].format[1] ? Number(value) - 1462 : value));
      });
      const { workbook } = await readXlsx(file);
      expect(shown(workbook)).toEqual(shown(book));
      list.forEach(({ value }, row) => expect(Number(workbook.sheets[0].cells[`${row}:0`].rawValue)).toBeCloseTo(value, 9));
    });
  });

  it('have formulas that calculate with arrays by themselves', async () => {
    const column = (col: number) => `${colToLetter(col)}1:${colToLetter(col)}5`;
    const one = fc.constantFrom(0, 1, 2).map(column);
    const test = fc.oneof(fc.tuple(one, fc.constantFrom('=', '<>', '>'), fc.integer({ min: 0, max: 3 })).map(([range, op, n]) => `(${range}${op}${n})`), one.map((range) => `(MOD(${range},2)=0)`));
    const array = fc.oneof(fc.tuple(test, test).map(([a, b]) => `${a}*${b}`), fc.tuple(one, test).map(([a, b]) => `${a}*${b}`), fc.tuple(one, test).map(([a, b]) => `${a}/${b}`));
    const formula = fc.oneof(
      array.map((a) => `SUMPRODUCT(${a})`),
      array.map((a) => `MATCH(1,INDEX(${a},0,1),0)`),
      array.map((a) => `SUM(INDEX(${a},0))`),
      fc.tuple(fc.constantFrom(14, 15), array).map(([kind, a]) => `AGGREGATE(${kind},6,${a},1)`),
      fc.tuple(array, one).map(([a, b]) => `LOOKUP(2,1/(${a}),${b})`),
      fc.tuple(array, one).map(([a, b]) => `SUMPRODUCT(MMULT(TRANSPOSE(${b}),${a}))`),
      fc.tuple(array, array).map(([a, b]) => `IFERROR(SUMPRODUCT(${a},${b}),INDEX(${b},2,1))`)
    );
    const data = fc.array(fc.array(fc.integer({ min: 0, max: 3 }), { minLength: 3, maxLength: 3 }), { minLength: 5, maxLength: 5 });
    await check(fc.tuple(data, fc.array(formula, { minLength: 1, maxLength: 6 })), async ([rows, formulas]) => {
      const cells = Object.fromEntries(rows.flatMap((values, r) => values.map((v, c) => [`${r}:${c}`, { rawValue: String(v) }])));
      // From row 10 on, where no row of the data is beside them
      const at = (i: number) => 9 + i;
      const wanted: Workbook = { format: 'y11n-workbook', version: 2, sheets: [{ id: 'a', name: 'Sheet1', rows: 30, cols: 5, cells: { ...cells, ...Object.fromEntries(formulas.map((f, i) => [`${at(i)}:4`, { rawValue: `=${f}` }])) } }] };
      const xml = rows.map((values, r) => `<row r="${r + 1}">${values.map((v, c) => `<c r="${colToLetter(c)}${r + 1}"><v>${v}</v></c>`).join('')}</row>`).join('') + formulas.map((f, i) => `<row r="${at(i) + 1}"><c r="E${at(i) + 1}"><f>${escape(f)}</f><v>0</v></c></row>`).join('');
      const { workbook } = await readXlsx(await smallFile({ sheets: [`<sheetData>${xml}</sheetData>`] }));
      expect(shown(workbook)).toEqual(shown(wanted));
    });
  });

  it('mean the name of the sheet a formula is on, before the one of the workbook', async () => {
    const target = fc.constantFrom('Sheet1!$A$1', 'Sheet1!$A$1:$A$3', '0.25', '{1,2}', undefined);
    await check(fc.tuple(target, fc.array(target, { minLength: 3, maxLength: 3 }), fc.constantFrom('Rate*2', '-Rate', 'Rate&"x"')), async ([global, own, formula]) => {
      const name = (refersTo: string | undefined, sheet?: number) => (refersTo === undefined ? '' : `<definedName name="Rate"${sheet === undefined ? '' : ` localSheetId="${sheet}"`}>${escape(refersTo)}</definedName>`);
      const { workbook } = await readXlsx(
        await smallFile({
          sheets: own.map(() => `<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>${escape(formula)}</f><v>7</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row></sheetData>`),
          workbook: `<definedNames>${name(global)}${own.map(name).join('')}</definedNames>`,
        })
      );
      const value = (n: number) => (formula === '-Rate' ? -n : formula === 'Rate*2' ? n * 2 : `${n}x`);
      own.forEach((mine, i) => {
        const meant = mine ?? global;
        // In the first row, and of an array the first value: never more than one cell
        // A name of another sheet is none here: the file has the value for that
        const wanted = meant === undefined ? (own.some((n) => n !== undefined) ? '7' : '#NAME?') : String(value(meant === '0.25' ? 0.25 : 1));
        const cells = shown(workbook, i);
        expect([cells.B1, cells.B2, cells.C1]).toEqual([wanted, undefined, undefined]);
      });
    });
  });

  it('keep the values of formulas on tables that can not be carried over', async () => {
    const formula = fc.constantFrom('SUM(Gone[Count])', 'ROWS(Gone)', 'COUNTA(Whole)', 'SUM(Kept[Count])', 'SUM(Gone[Count],Kept[Count])', 'Twice+1', 'A2*2', 'INDEX(Gone[],1,1)');
    await check(fc.tuple(fc.array(fc.integer({ min: 1, max: 99 }), { minLength: 3, maxLength: 3 }), fc.array(formula, { minLength: 1, maxLength: 6 })), async ([counts, formulas]) => {
      const cells: Record<string, object> = { '0:0': { rawValue: 'Count' }, '0:2': { rawValue: 'Count' } };
      counts.forEach((n, i) => Object.assign(cells, { [`${i + 1}:0`]: { rawValue: String(n) }, [`${i + 1}:2`]: { rawValue: String(n * 3) } }));
      formulas.forEach((f, i) => (cells[`${i + 6}:4`] = { rawValue: `=${f}` }));
      const style = { name: 'blue', bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false };
      const table = (name: string, col: number) => ({ id: name, name, range: { start: { row: 0, col }, end: { row: 3, col } }, totalsRow: false, style });
      const book = parseWorkbook({
        format: 'y11n-workbook', version: 3, sheets: [{ id: 'a', name: 'Sheet1', rows: 20, cols: 6, cells, tables: [table('Gone', 0), table('Kept', 2)] }],
        names: [{ name: 'Whole', refersTo: '=Gone[#All]', sheet: 'a' }, { name: 'Twice', refersTo: '=SUM(Whole)*2', sheet: 'a' }],
      });
      const file = await changed((await writeXlsx(book)).bytes, (name, text) => (name.startsWith('xl/tables/') ? text.replace(/(displayName="Gone")/, '$1 headerRowCount="0"') : text));
      const { workbook, report } = await readXlsx(file);
      expect(workbook.sheets[0].tables!.map((t) => t.name)).toEqual(['Kept']);
      expect(shown(workbook)).toEqual(shown(book));
      const lost = formulas.flatMap((f, i) => (/Gone|Whole|Twice/.test(f) ? [`${i + 6}:4`] : []));
      formulas.forEach((f, i) => expect(workbook.sheets[0].cells[`${i + 6}:4`].rawValue === `=${f}`).toBe(!lost.includes(`${i + 6}:4`)));
      expect(report.find((e) => e.code === 'unsupported-formulas')?.count ?? 0).toBe(lost.length);
    });
  });
});
