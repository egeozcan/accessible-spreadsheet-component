import { describe, expect, it } from 'vitest';
import { type Workbook, parseWorkbook } from '../../engine/workbook.js';
import { HeadlessWorkbook } from '../../engine/headless.js';
import { type XlsxReportEntry, readXlsx, writeXlsx } from '../../xlsx.js';
import { changed, unpack, withoutMemo } from './files.js';
import { richWorkbook } from './rich.js';

const said = (report: XlsxReportEntry[]) => report.map((e) => `${e.sheet ?? ''}: ${e.code}${e.cells ? ` ${e.cells.join(' ')}` : ''}`);

describe('write and read', () => {
  it('gives the workbook back', async () => {
    const workbook = parseWorkbook(richWorkbook());
    const written = await writeXlsx(workbook, { activeSheet: 'Other sheet' });
    // Labels of rules, what a pivot table is called and looks like and tables as sources have no place in a file; who may comment may do more in Excel
    expect(said(written.report)).toEqual(['Main: conditional-details E2', 'Main: fixed-sources I3', 'Other sheet: pivot-details B12', 'Extras: fixed-sources A13', 'Extras: protection-comments']);
    const read = await readXlsx(written.bytes);
    expect(read.activeSheet).toBe('Other sheet');
    expect(said(read.report)).toEqual(['Extras: protection-options']);
    // Charts come back as other programs read them, with the ids they had
    const charts = (book: Workbook) => book.sheets.map((s) => s.charts?.map((c) => [c.id, c.type, c.title, c.anchor]));
    expect(charts(read.workbook)).toEqual(charts(workbook));
    const rest = (book: Workbook) => ({ ...book, sheets: book.sheets.map(({ charts: _, ...s }) => s) });
    const [main, other, extras] = workbook.sheets;
    // The number formats of a pivot table are those of the cells it fills
    const formatted = Object.fromEntries([12, 13, 14].map((row) => [`${row}:2`, { rawValue: '', format: { numberFormat: { type: 'number' as const, decimals: 1 } } }]));
    expect(rest(read.workbook)).toEqual(rest({
      ...workbook,
      // A name whose references say their sheet is as good on any other
      names: workbook.names!.map((n) => (n.name === 'Rate' ? { ...n, sheet: 'other' } : n)),
      sheets: [
        // How large a sheet is isn't in a file either, and a number as `1.23e+3` is something only we write
        { ...main, rows: 100, cols: 26, cells: { ...main.cells, '18:0': { ...main.cells['18:0'], format: { numberFormat: { type: 'custom', code: '0.000E+00' } } } }, conditionalFormats: main.conditionalFormats!.map(({ label: _, ...rule }) => rule), sparklines: main.sparklines!.map((s) => ({ ...s, source: '=C2:D2' })) },
        { ...other, rows: 100, cols: 26, cells: { ...other.cells, ...formatted }, pivots: other.pivots!.map((p) => ({ ...p, name: 'PivotTable1', valueFormats: [], labelFormats: [] })) },
        { ...extras, rows: 100, cols: 26, validations: extras.validations!.map((v) => (v.id === 'v3' ? { ...v, formula1: '=$A$4:$A$9' } : v)) },
      ],
    }));
  });

  it('gives all of it back when the host wants details kept', async () => {
    const workbook = parseWorkbook(richWorkbook());
    const { bytes } = await writeXlsx(workbook, { keepDetails: true });
    const read = await readXlsx(bytes);
    expect(read.workbook).toEqual(workbook);
    expect(read.report).toEqual([]);
  });

  it('says when details are not kept, as a name is another one in the file', async () => {
    const workbook = parseWorkbook({ format: 'y11n-workbook', version: 1, sheets: [{ id: 'a', name: 'A', rows: 5, cols: 5, cells: {} }], names: [{ name: 'r', refersTo: '=1', sheet: 'a' }] });
    const codes = async (options: { keepDetails?: boolean; locale?: string }) => (await writeXlsx(workbook, options)).report.map((e) => [e.code, e.severity]);
    expect(await codes({ keepDetails: true })).toEqual([['details-not-kept', 'lost'], ['renamed', 'changed']]);
    expect(await codes({})).toEqual([['renamed', 'changed']]);
    const { report } = await writeXlsx(workbook, { keepDetails: true, locale: 'tr' });
    expect(report[0].message).toBe('Saklanması istenen ayrıntılar dosyada yok, çünkü bir ad dosyada farklı');
  });

  it('keeps a second copy of nothing a person wrote', async () => {
    const workbook = parseWorkbook(richWorkbook());
    const memoOf = async (keepDetails?: boolean) => /<workbook[^>]*>(.*)<\/workbook>/s.exec((await unpack((await writeXlsx(workbook, { keepDetails })).bytes))['customXml/item1.xml'])![1];
    const text = await memoOf();
    const texts: string[] = [];
    JSON.stringify(JSON.parse(text), (key, value: unknown) => {
      if (typeof value === 'string') texts.push(value);
      expect(['hash', 'lists', 'names']).not.toContain(key);
      return value;
    });
    const ids = new Set<string>();
    JSON.stringify(workbook, (key, value: unknown) => {
      if (key === 'id' && typeof value === 'string') ids.add(value);
      return value;
    });
    const places = /^[A-Z]+[1-9]\d*(:[A-Z]+[1-9]\d*)?$/;
    // The rest is where something is
    expect(texts.filter((t) => !ids.has(t) && !places.test(t))).toEqual([]);
    expect(text.length).toBeLessThan(2000);
    for (const secret of ['Trend', 'By item', 'Best', 'say \\"three', 'Kinds', 'Counts &amp; prices', 'Other sheet']) {
      expect(text).not.toContain(secret);
      expect(await memoOf(true)).toContain(secret);
    }
  });

  it('knows a sheet that was moved and renamed, and takes none for local', async () => {
    const sheet = (id: string, name: string, more: object = {}) => ({ id, name, rows: 9, cols: 7, cells: { '0:0': { rawValue: name } }, merges: [{ id: `m-${id}`, range: { start: { row: 1, col: 0 }, end: { row: 1, col: 1 } } }], ...more });
    const { bytes } = await writeXlsx({ format: 'y11n-workbook', version: 3, sheets: [sheet('one', 'First'), sheet('two', 'Scratch', { local: true }), sheet('three', 'Third', { local: true })] } as unknown as Workbook);
    const read = async (file: Uint8Array) => (await readXlsx(file)).workbook.sheets.map((s) => [s.id, s.name, s.merges?.[0].id, s.local, s.cells['0:0']?.rawValue]);
    expect(await read(bytes)).toEqual([['one', 'First', 'm-one', undefined, 'First'], ['two', 'Scratch', 'm-two', undefined, undefined], ['three', 'Third', 'm-three', undefined, undefined]]);
    const edited = await changed(bytes, (name, text) => {
      if (name === 'xl/worksheets/sheet2.xml') return text.replace(/<sheetData><\/sheetData>|<sheetData\/>/, '<sheetData><row r="1"><c r="A1"><v>5</v></c></row></sheetData>');
      return name === 'xl/workbook.xml' ? text.replace(/(<sheet [^>]*>)(<sheet [^>]*>)(<sheet [^>]*>)/, '$2$1$3').replace('"First"', '"Renamed"') : text;
    });
    expect(await read(edited)).toEqual([['two', 'Scratch', 'm-two', undefined, '5'], ['one', 'Renamed', 'm-one', undefined, 'First'], ['three', 'Third', 'm-three', undefined, undefined]]);
    // LibreOffice gives sheets new numbers, by their order
    const renumbered = await changed(bytes, (name, text) => (name === 'xl/workbook.xml' ? text.replace('<workbookPr', '<fileVersion appName="Calc"/><workbookPr').replace('name="First" sheetId="1"', 'name="First" sheetId="2"').replace('name="Scratch" sheetId="2"', 'name="Scratch" sheetId="1"') : text));
    expect((await read(renumbered)).map(([id, name]) => [id, name])).toEqual([['sheet1', 'First'], ['sheet2', 'Scratch'], ['sheet3', 'Third']]);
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
    expect(main.conditionalFormats![0]).toMatchObject({ id: 'cf-a', condition: { operator: 'lessThan', value: 120 } });
    // What does not depend on it is still known, and so is the other sheet
    expect(main).toMatchObject({ id: 's-main', tables: [{ id: 't-sales' }] });
    const { charts, pivots } = parseWorkbook(richWorkbook()).sheets[1];
    expect(other).toMatchObject({ id: 'other', pivots: pivots!.map((p) => ({ ...p, name: 'PivotTable1', valueFormats: [], labelFormats: [] })) });
    expect(other.charts!.map((c) => c.id)).toEqual(charts!.map((c) => c.id));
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
