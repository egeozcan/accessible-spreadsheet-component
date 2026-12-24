import { describe, expect, it } from 'vitest';
import { parseWorkbook } from '../../engine/workbook.js';
import { HeadlessWorkbook } from '../../engine/headless.js';
import { type XlsxReportEntry, readXlsx, writeXlsx } from '../../xlsx.js';
import { changed, unpack, withoutMemo } from './files.js';
import { richWorkbook } from './rich.js';

const said = (report: XlsxReportEntry[]) => report.map((e) => `${e.sheet ?? ''}: ${e.code}${e.cells ? ` ${e.cells.join(' ')}` : ''}`);

describe('write and read', () => {
  it('gives the workbook back', async () => {
    const workbook = parseWorkbook(richWorkbook());
    const written = await writeXlsx(workbook, { activeSheet: 'Other sheet' });
    // The label of a rule has no place in the file but the part only we read; who may comment may do more in Excel
    expect(said(written.report)).toEqual(['Main: conditional-details E2', 'Extras: protection-comments']);
    const read = await readXlsx(written.bytes);
    expect(read.workbook).toEqual(workbook);
    expect(read.activeSheet).toBe('Other sheet');
    expect(read.report).toEqual([]);
  });

  it('gives the same file each time', async () => {
    const [a, b] = [await writeXlsx(richWorkbook()), await writeXlsx(richWorkbook())];
    expect(a.bytes).toEqual(b.bytes);
  });

  it('reads what is in the parts every program knows', async () => {
    const workbook = parseWorkbook(richWorkbook());
    const { workbook: read, report } = await readXlsx(await withoutMemo((await writeXlsx(workbook)).bytes));
    expect(said(report)).toEqual(['Extras: protection-options']);
    const [main, other, extras] = read.sheets;
    const [wantedMain, wantedOther, wantedExtras] = workbook.sheets;
    // A number as `1.23e+3` is something only we write
    const { '18:0': scientific, ...cells } = main.cells;
    const { '18:0': written, ...wantedCells } = wantedMain.cells;
    expect(cells).toEqual(wantedCells);
    expect([written.format, scientific.format]).toEqual([{ numberFormat: { type: 'scientific', decimals: 3 } }, { numberFormat: { type: 'custom', code: '0.000E+00' } }]);
    for (const key of ['frozenRows', 'frozenCols', 'colWidths', 'filter', 'protection'] as const) expect(main[key]).toEqual(wantedMain[key]);
    expect(main.tables).toEqual(wantedMain.tables!.map((t) => ({ ...t, id: 'table1' })));
    expect(main.sparklines).toEqual(wantedMain.sparklines!.map((s) => ({ ...s, id: 'spark1', source: '=C2:D2' })));
    expect(main.conditionalFormats).toEqual(
      wantedMain.conditionalFormats!.map(({ label: _, ...rule }, i) => ({ ...rule, id: `cf${i + 1}` }))
    );
    // Without knowing of it, a pivot table is its formula, and its number formats are those of cells
    expect(other.pivots).toBeUndefined();
    expect(other.cells['11:1']).toEqual(wantedOther.cells['11:1']);

    // What only the ids of the file and its size tell apart
    const { rows, cols, ...wantedRest } = JSON.parse(
      JSON.stringify(wantedExtras).replaceAll('"t-stock"', '"table2"').replaceAll('"t-sales"', '"table1"').replaceAll(/"m(\d)"/g, '"merge$1"').replaceAll(/"sl-(\d)"/g, '"slicer$1"').replaceAll(/"(?:v|sc-)(\d)"/g, (id) => (id.startsWith('"v') ? '"rule000' : '"scenario000') + id.slice(-2))
    ) as typeof extras;
    // Threads have ids made of ours where ours are no GUIDs; a column of another table is written as its cells
    const ids = new Map(extras.comments!.map((c, i) => [c.id, wantedExtras.comments![i].id]));
    expect(ids.size).toBe(4);
    expect({ ...extras, comments: extras.comments!.map((c) => ({ ...c, id: ids.get(c.id), ...(c.parent ? { parent: ids.get(c.parent) } : {}) })) }).toEqual({
      ...wantedRest, id: extras.id, rows: extras.rows, cols: extras.cols,
      validations: wantedRest.validations!.map((v) => (v.formula1 === '=Stock[Item]' ? { ...v, formula1: '=$A$4:$A$9' } : v)),
    });
    expect([rows, cols]).toEqual([50, 14]);

    // Charts show the same, from the same cells; the points of a scatter chart have no names in files
    const drawn = (book: HeadlessWorkbook, id: string) => book.charts(id).map(({ chart, data }) => ({ type: chart.type, stacking: chart.stacking, title: chart.title, alt: chart.alt, axes: chart.axes, anchor: chart.anchor, series: data!.series, categories: chart.type === 'scatter' ? [] : data!.categories, x: data!.x }));
    const [before, after] = [HeadlessWorkbook.load(workbook), HeadlessWorkbook.load(read)];
    expect(drawn(after, main.id)).toEqual(drawn(before, wantedMain.id));
    expect(drawn(after, other.id)).toEqual(drawn(before, wantedOther.id));
    expect(main.charts![0].source).toBe('=Main!$A$1:$D$8');
    expect(main.charts![1].series).toEqual([{ type: 'column' }, { type: 'line', axis: 'secondary', color: '#123123', trendline: true }]);
    expect(read.names!.map((n) => [n.name, n.refersTo])).toEqual(workbook.names!.map((n) => [n.name, n.refersTo]));
  });

  it('believes the file where another program changed it', async () => {
    const { bytes } = await writeXlsx(richWorkbook());
    const edited = await changed(bytes, (name, text) => (name === 'xl/worksheets/sheet1.xml' ? text.replace('operator="greaterThan"', 'operator="lessThan"') : text));
    const { workbook } = await readXlsx(edited);
    const [main, other] = workbook.sheets;
    expect(main.conditionalFormats![0]).toMatchObject({ id: 'cf1', condition: { operator: 'lessThan', value: 120 } });
    // What does not depend on it is still known, and so is the other sheet
    expect(main).toMatchObject({ id: 's-main', rows: 60, cols: 20, tables: [{ id: 't-sales' }] });
    expect(other).toEqual(parseWorkbook(richWorkbook()).sheets[1]);
  });

  it('writes values beside formulas, for programs that do not calculate', async () => {
    const parts = await unpack((await writeXlsx(richWorkbook())).bytes);
    const sheet = parts['xl/worksheets/sheet1.xml'];
    expect(sheet).toContain('<c r="A10"><f>SUM(Sales[Sales])</f><v>862.5</v></c>');
    expect(sheet).toContain('<c r="A16" t="e"><f>1/0</f><v>#DIV/0!</v></c>');
    expect(sheet).toContain('<c r="B10" cm="1" t="str"><f t="array" ref="B10:B11">_xlfn._xlws.SORT(_xlfn.UNIQUE(Sales[Region]))</f><v>North</v></c>');
    expect(parts['xl/metadata.xml']).toContain('fDynamic="1"');
    expect(parts['xl/workbook.xml']).toContain('fullCalcOnLoad="1"');
  });
});
