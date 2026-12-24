/** What lies on the cells of a sheet or belongs to them: sizes, merged cells, validation, comments, slicers, scenarios. From XML as Excel writes it, and what a file can't have. */
import { describe, expect, it } from 'vitest';
import { type ReadXlsxOptions, type WriteXlsxOptions, readXlsx, writeXlsx } from '../../xlsx.js';
import type { Workbook, WorkbookSheet } from '../../engine/workbook.js';
import { HeadlessWorkbook } from '../../engine/headless.js';
import { commentThreads } from '../../comments/comment.js';
import { type SmallFile, changed, smallFile, unpack, withoutMemo } from './files.js';

async function read(file: SmallFile, options?: ReadXlsxOptions) {
  const { workbook, report } = await readXlsx(await smallFile(file), options);
  return { workbook, sheet: workbook.sheets[0], report, said: report.map((e) => `${e.code}${e.cells ? ` ${e.cells.join(' ')}` : ''}`) };
}
async function write(sheet: object, more: object = {}, options?: WriteXlsxOptions) {
  const { bytes, report } = await writeXlsx({ format: 'y11n-workbook', version: 3, sheets: [{ id: 'a', name: 'One', rows: 30, cols: 12, cells: {}, ...sheet }], ...more } as Workbook, options);
  return { bytes, said: report.map((e) => `${e.code}${e.cells ? ` ${e.cells.join(' ')}` : ''}`), parts: await unpack(bytes) };
}
const box = (row: number, col: number, toRow = row, toCol = col) => ({ start: { row, col }, end: { row: toRow, col: toCol } });
const column = (values: string[], hidden: number[] = []) =>
  `<sheetData>${values.map((v, i) => `<row r="${i + 1}"${hidden.includes(i + 1) ? ' hidden="1"' : ''}><c r="A${i + 1}" t="str"><v>${v}</v></c></row>`).join('')}</sheetData>`;
const NEW = 'http://schemas.microsoft.com/office/2007/relationships';
const PEOPLE = 'http://schemas.microsoft.com/office/2017/10/relationships';

describe('sizes', () => {
  it('of rows and columns, usual and their own', async () => {
    const { sheet, said } = await read({
      sheets: ['<sheetFormatPr defaultColWidth="20.7109375" defaultRowHeight="24" customHeight="1"/><cols><col min="2" max="3" width="10.7109375" customWidth="1"/><col min="4" max="16384" width="0" hidden="1" customWidth="1"/></cols><sheetData><row r="2" ht="60" customHeight="1"/><row r="3" ht="31.5"/><row r="5" ht="45" customHeight="1" hidden="1"><c r="C5"><v>1</v></c></row></sheetData>'],
    });
    expect(sheet).toMatchObject({ defaultColWidth: 145, defaultRowHeight: 32, colWidths: { 1: 75, 2: 75 }, rowHeights: { 1: 80, 4: 60 }, hiddenRows: [[4, 4]], hiddenCols: [[3, 25]] });
    // A height without a hand that set it follows from the cells
    expect(sheet.rowHeights).not.toHaveProperty('2');
    expect(said).toEqual([]);
  });

  it('where the file hides every row it does not name', async () => {
    const { sheet, said } = await read({ sheets: ['<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/><sheetData><row r="1"/><row r="2"/><row r="4" hidden="1"/></sheetData>'] });
    expect(sheet.hiddenRows).toEqual([[2, sheet.rows - 1]]);
    expect(said).toEqual([]);
  });

  it('are as in Excel where the file leaves out how wide columns are, also when it is written again', async () => {
    const width = async (xml: string) => {
      const { sheet, workbook } = await read({ sheets: [`${xml}<sheetData/>`] });
      const { bytes } = await writeXlsx(workbook);
      expect((await readXlsx(await withoutMemo(bytes))).workbook.sheets[0].defaultColWidth).toBe(sheet.defaultColWidth);
      return [sheet.defaultColWidth, /defaultColWidth="([^"]*)"/.exec((await unpack(bytes))['xl/worksheets/sheet1.xml'])![1]];
    };
    // 64 px, which Excel calls 8.43, and the steps it makes for other numbers of digits
    expect(await width('')).toEqual([64, '9.142857']);
    expect(await width('<sheetFormatPr defaultRowHeight="15"/>')).toEqual([64, '9.142857']);
    expect(await width('<sheetFormatPr baseColWidth="10" defaultRowHeight="15"/>')).toEqual([80, '11.428571']);
    expect(await width('<sheetFormatPr baseColWidth="10" defaultColWidth="20.7109375" defaultRowHeight="15"/>')).toEqual([145, '20.714286']);
    // Ours are 100 px, and say so
    const own = await readXlsx((await write({})).bytes);
    expect(own.workbook.sheets[0].defaultColWidth).toBeUndefined();
  });

  it('are cut where Excel has no larger ones', async () => {
    const { said, parts } = await write({ rowHeights: { 2: 900 }, colWidths: { 1: 5000 } });
    expect(said).toEqual(['column-widths B1', 'row-heights A3']);
    expect(parts['xl/worksheets/sheet1.xml']).toMatch(/ht="409\.5"[^]*/);
  });
});

describe('hidden rows with filters', () => {
  const values = ['Name', 'b', 'a', 'c', 'b', 'x', 'y'];
  it('are told apart where the filter says what it shows', async () => {
    // The filter hides 4; 5 shows in it, and 7 is not in its range
    const filter = '<autoFilter ref="A1:A6"><filterColumn colId="0"><filters><filter val="a"/><filter val="b"/><filter val="x"/></filters></filterColumn></autoFilter>';
    const { sheet, said, workbook } = await read({ sheets: [column(values, [4, 5, 7]) + filter] });
    expect(sheet.filter!.columns).toEqual([{ col: 0, values: ['a', 'b', 'x'] }]);
    expect(sheet.hiddenRows).toEqual([[4, 4], [6, 6]]);
    expect(said).toEqual([]);
    expect((await readXlsx((await writeXlsx(workbook)).bytes)).workbook).toEqual(workbook);
  });

  it('are those a comparison leaves out, whatever else the file shows', async () => {
    // Row 6 has "x", which is not less than "c"
    const { sheet, said } = await read({ sheets: [`${column(values, [4, 7])}<autoFilter ref="A1:A6"><filterColumn colId="0"><customFilters><customFilter operator="lessThan" val="c"/></customFilters></filterColumn></autoFilter>`] });
    expect(sheet.filter!.columns).toEqual([{ col: 0, values: ['b', 'a'] }]);
    expect(sheet.hiddenRows).toEqual([[6, 6]]);
    expect(said).toEqual(['filter-criteria', 'filter-rows A6']);
  });

  describe('over formulas', () => {
    // The rows from 5 on are late
    const list = (value: (row: number) => string, formula: (row: number) => string, hidden = [2, 3, 4], values = ['late']) =>
      `<sheetData>${[1, 2, 3, 4, 5, 6, 7].map((row) => `<row r="${row}"${hidden.includes(row) ? ' hidden="1"' : ''}><c r="A${row}" t="str">${row === 1 ? '<v>State</v>' : `${formula(row)}${value(row)}`}</c></row>`).join('')}</sheetData>` +
      `<autoFilter ref="A1:A7"><filterColumn colId="0"><filters>${values.map((v) => `<filter val="${v}"/>`).join('')}</filters></filterColumn></autoFilter>`;
    const LATE = 'IF(ROW()&gt;4,"late","ok")';
    const plain = () => `<f>${LATE}</f>`;
    const value = (row: number) => `<v>${row > 4 ? 'late' : 'ok'}</v>`;
    /** How many rows the grid shows below the header, and how many of them are late */
    const seen = (workbook: Workbook) => {
      const cells = { ...workbook.sheets[0].cells, '0:5': { rawValue: '=SUBTOTAL(103,A2:A7)' }, '0:6': { rawValue: '=COUNTIFS(A2:A7,"late")' } };
      const computed = HeadlessWorkbook.load({ ...workbook, sheets: [{ ...workbook.sheets[0], cells }] });
      return ['F1', 'G1'].map((ref) => computed.cells(workbook.sheets[0].id).find((c) => c.ref === ref)!.display);
    };

    it.each([
      ['with their values', list(value, plain)],
      ['shared', list(value, (row) => `<f t="shared" si="0"${row === 2 ? ` ref="A2:A7">${LATE}</f>` : '/>'}`)],
      ['of one that fills the cells below', list(value, (row) => (row === 2 ? '<f t="array" ref="A2:A7">IF(ROW(A2:A7)&gt;4,"late","ok")</f>' : ''))],
      ['without values', list(() => '', plain)],
      ['with 0 as the value of each, as XlsxWriter writes it', list(() => '<v>0</v>', plain).replace(/ t="str"(?=><f)/g, '')],
      ['with 0 as the value, and no row hidden yet', list(() => '<v>0</v>', plain, []).replace(/ t="str"(?=><f)/g, '')],
    ])('%s, are those it hides', async (_, xml) => {
      const { workbook, sheet, said } = await read({ sheets: [xml] });
      expect(sheet.filter!.columns).toEqual([{ col: 0, values: ['late'] }]);
      // That an array fills cells by itself here is said, nothing about the filter
      expect([sheet.hiddenRows, said.filter((s) => s !== 'array-formulas A2')]).toEqual([undefined, []]);
      expect(seen(workbook)).toEqual(['3', '3']);
      const again = await writeXlsx(workbook);
      expect(again.report).toEqual([]);
      const rows = [...(await unpack(again.bytes))['xl/worksheets/sheet1.xml'].matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((m) => Number(m[1]));
      expect(rows).toEqual([2, 3, 4]);
      expect((await readXlsx(again.bytes)).workbook).toEqual(workbook);
    });

    it('become the list of the values the file has, where its own is none', async () => {
      const custom = list(value, plain).replace(/<filters>.*<\/filters>/, '<customFilters><customFilter val="l*"/></customFilters>');
      const { sheet, said } = await read({ sheets: [custom] });
      expect(sheet.filter!.columns).toEqual([{ col: 0, values: ['late'] }]);
      expect([sheet.hiddenRows, said]).toEqual([undefined, ['filter-criteria']]);
    });

    it('of a number with a format, seen as it is shown', async () => {
      const styles = '<numFmts><numFmt numFmtId="164" formatCode="0.0&quot; kg&quot;"/></numFmts><cellXfs><xf/><xf numFmtId="164"/></cellXfs>';
      const xml = list((row) => `<v>${row}</v>`, () => '<f>ROW()</f>', [3, 4, 5, 6], ['2.0 kg', '7.0 kg']).replace(/ t="str"(?=><f)/g, ' s="1"');
      const { sheet, said } = await read({ sheets: [xml], styles });
      expect(sheet.filter!.columns).toEqual([{ col: 0, values: ['2.0 kg', '7.0 kg'] }]);
      expect([sheet.hiddenRows, said]).toEqual([undefined, []]);
    });
  });

  it('are those of the filter among its rows, in a file of ours too unless it has all details', async () => {
    const cells = Object.fromEntries(values.map((rawValue, row) => [`${row}:0`, { rawValue }]));
    const own = { cells, filter: { range: box(0, 0, 5, 0), columns: [{ col: 0, values: ['a'] }] }, hiddenRows: [[3, 3], [9, 9]] };
    const { bytes } = await write(own);
    for (const file of [bytes, await withoutMemo(bytes)]) expect((await readXlsx(file)).workbook.sheets[0]).toMatchObject({ filter: own.filter, hiddenRows: [[9, 9]] });
    const { bytes: whole } = await write(own, {}, { keepDetails: true });
    expect((await readXlsx(whole)).workbook.sheets[0].hiddenRows).toEqual([[3, 3], [9, 9]]);
  });
});

describe('merged cells', () => {
  it('keep what is below them', async () => {
    const { sheet, said, workbook } = await read({ sheets: ['<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row></sheetData><mergeCells count="4"><mergeCell ref="A1:B2"/><mergeCell ref="B2:C3"/><mergeCell ref="D4"/><mergeCell ref="Z1:AC1"/></mergeCells>'] });
    expect(sheet.merges).toEqual([{ id: 'merge1', range: box(0, 0, 1, 1) }, { id: 'merge2', range: box(0, 25, 0, 28) }]);
    expect(sheet.cells['0:1'].rawValue).toBe('2');
    expect(said).toEqual(['merges B2 D4']);
    const { bytes } = await writeXlsx(workbook);
    expect((await unpack(bytes))['xl/worksheets/sheet1.xml']).toContain('<c r="B1"><v>2</v></c>');
    expect((await readXlsx(bytes)).workbook).toEqual(workbook);
  });
});

describe('data validation', () => {
  const rules = (...xml: string[]) => `<sheetData/><dataValidations count="${xml.length}">${xml.join('')}</dataValidations>`;

  it('of every kind, with what it says', async () => {
    const { sheet, said } = await read({
      sheets: [
        rules(
          '<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="No" error="Not_x000a_that" promptTitle="Pick" prompt="One" sqref="A1:A9 C1"><formula1>"Red, Blue,, Green"</formula1></dataValidation>',
          '<dataValidation type="whole" operator="notBetween" showErrorMessage="1" errorStyle="warning" sqref="B1"><formula1>1</formula1><formula2>A1+1</formula2></dataValidation>',
          '<dataValidation type="list" allowBlank="1" showDropDown="1" showErrorMessage="1" sqref="D1"><formula1>Sheet2!$A$1:$A$5</formula1></dataValidation>',
          '<dataValidation type="custom" allowBlank="1" showErrorMessage="1" errorStyle="information" sqref="F5:G6 E7"><formula1>F5&gt;$A$1</formula1></dataValidation>',
          '<dataValidation allowBlank="1" showInputMessage="1" promptTitle="Only a title" sqref="H1"/>',
          '<dataValidation allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="I1"/>',
          '<dataValidation type="textLength" operator="lessThanOrEqual" allowBlank="1" sqref="J1"><formula1>5</formula1></dataValidation>',
          '<dataValidation type="sparkle" sqref="K1"/>',
          '<dataValidation type="whole" sqref="L1"/>'
        ),
        '',
      ],
    });
    expect(sheet.validations!.map(({ id: _, ...rule }) => rule)).toEqual([
      { ranges: [box(0, 0, 8, 0), box(0, 2)], type: 'list', values: ['Red', 'Blue', 'Green'], prompt: { title: 'Pick', text: 'One' }, error: { style: 'stop', title: 'No', text: 'Not\nthat' } },
      { ranges: [box(0, 1)], type: 'whole', operator: 'notBetween', formula1: '=1', formula2: '=A1+1', ignoreBlank: false, error: { style: 'warning' } },
      { ranges: [box(0, 3)], type: 'list', formula1: '=Sheet2!$A$1:$A$5', dropdown: false },
      // The formula is for E5, the first cell of all ranges together; the first one here starts a column later
      { ranges: [box(4, 5, 5, 6), box(6, 4)], type: 'custom', formula1: '=G5>$A$1', error: { style: 'information' } },
      { ranges: [box(0, 7)], type: 'any', prompt: { text: 'Only a title' } },
      { ranges: [box(0, 9)], type: 'textLength', operator: 'lessThanOrEqual', formula1: '=5', error: { style: 'information' } },
    ]);
    // One that is not enforced lets everything in here too, but says so
    expect(said).toEqual(['validations K1:L1', 'validation-details J1']);
  });

  it('that Excel writes as an extension, and lists with commas in their values', async () => {
    const { sheet, said, workbook } = await read({
      sheets: [
        '<sheetData/><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="nothing"/></mc:AlternateContent>' +
          '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="A1"><mc:AlternateContent xmlns:x12ac="http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x12ac"><x12ac:list>"a,b",c</x12ac:list></mc:Choice><mc:Fallback><formula1>"a,b,c"</formula1></mc:Fallback></mc:AlternateContent></dataValidation></dataValidations>' +
          '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" count="1"><x14:dataValidation type="decimal" operator="greaterThan" allowBlank="1" showErrorMessage="1"><x14:formula1><xm:f>Sheet2!B2</xm:f></x14:formula1><xm:sqref>B2:B5 C3</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>',
        '',
      ],
    });
    expect(sheet.validations).toEqual([
      { id: 'rule0001', ranges: [box(0, 0)], type: 'list', values: ['a,b', 'c'] },
      { id: 'rule0002', ranges: [box(1, 1, 4, 1), box(2, 2)], type: 'decimal', operator: 'greaterThan', formula1: '=Sheet2!B2' },
    ]);
    expect(said).toEqual([]);
    expect((await readXlsx((await writeXlsx(workbook)).bytes)).workbook).toEqual(workbook);
  });

  it('in a file that counts days from 1904', async () => {
    const { sheet } = await read({ before: '<workbookPr date1904="1"/>', sheets: [rules('<dataValidation type="date" allowBlank="1" showErrorMessage="1" operator="greaterThan" sqref="A1"><formula1>44565</formula1></dataValidation>')] });
    expect(sheet.validations![0].formula1).toBe('=46027');
  });

  it('that a file can not have is told of', async () => {
    const values = Array.from({ length: 100 }, (_, i) => `value ${i}`);
    const { said, parts } = await write({
      validations: [
        { id: 'a', ranges: [box(0, 0)], type: 'list', values },
        { id: 'b', ranges: [box(1, 0)], type: 'list', formula1: '=UNIQUE(C1:C9)' },
        { id: 'c', ranges: [box(2, 0)], type: 'list', formula1: '=C1#' },
        { id: 'd', ranges: [box(3, 0)], type: 'custom', formula1: `=A1="${'x'.repeat(300)}"` },
        { id: 'e', ranges: [box(4, 0)], type: 'list', values: ['x'], error: { style: 'stop', title: 't'.repeat(40), text: 'm'.repeat(300) } },
        { id: 'f', ranges: [box(4, 0, 5, 0)], type: 'any', prompt: { text: 'below' } },
      ],
    });
    expect(said).toEqual(['validations A1:A2 A4', 'validation-details A5']);
    const xml = parts['xl/worksheets/sheet1.xml'];
    expect(xml).toContain('<formula1>_xlfn.ANCHORARRAY(C1)</formula1>');
    expect(xml).toContain(`errorTitle="${'t'.repeat(32)}" error="${'m'.repeat(255)}"`);
    // Of rules that overlap, a file has the one that counts
    expect(xml).toContain('prompt="below" sqref="A6"');
  });
});

describe('comments', () => {
  const NOTES = (...comments: string[]) => `<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Ann</author><author>tc={11111111-2222-4333-8444-555555555555}</author><author/></authors><commentList>${comments.join('')}</commentList></comments>`;
  const PROPERTIES = '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dcterms="http://purl.org/dc/terms/"><dcterms:modified>2025-06-07T08:09:10Z</dcterms:modified></cp:coreProperties>';
  const ROOT = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>';
  const parts = { '_rels/.rels': ROOT, 'docProps/core.xml': PROPERTIES };

  it('of the old kind', async () => {
    const { sheet, report, said } = await read({
      sheets: ['<sheetData/><legacyDrawing r:id="rId2"/>'],
      related: [
        ['comments', 'xl/comments1.xml', NOTES('<comment ref="B2" authorId="0"><text><r><rPr><b/></rPr><t>Ann:</t></r><r><t xml:space="preserve">\nCheck</t></r></text></comment>', '<comment ref="C3" authorId="2"><text><t>Who?</t></text></comment>', '<comment ref="D4" authorId="0"><text><t> </t></text></comment>')],
        ['vmlDrawing', 'xl/drawings/vmlDrawing1.vml', '<xml><x:ClientData ObjectType="Note"><x:Visible/></x:ClientData></xml>'],
      ],
      parts,
    });
    expect(sheet.comments).toEqual([
      { id: 'comment1', cell: { row: 1, col: 1 }, author: { name: 'Ann' }, text: 'Ann:\nCheck', at: '2025-06-07T08:09:10Z' },
      { id: 'comment2', cell: { row: 2, col: 2 }, author: { name: 'Unknown' }, text: 'Who?', at: '2025-06-07T08:09:10Z' },
    ]);
    expect(said).toEqual(['comments D4', 'comment-details B2', 'notes B2 C3']);
    expect(report.find((e) => e.code === 'comment-details')!.count).toBe(2);
    const turkish = await read({ sheets: ['<sheetData/>'], related: [['comments', 'xl/comments1.xml', NOTES('<comment ref="C3" authorId="2"><text><t>Kim?</t></text></comment>')]] }, { locale: 'tr' });
    expect(turkish.sheet.comments![0].author).toEqual({ name: 'Bilinmiyor' });
    expect(turkish.report[0].message).toContain('“Bilinmiyor”');
  });

  it('as threads, with who wrote them', async () => {
    const file: SmallFile = {
      sheets: ['<sheetData/><legacyDrawing r:id="rId3"/>'],
      related: [
        ['comments', 'xl/comments1.xml', NOTES('<comment ref="A1" authorId="1" shapeId="0"><text><t>[Threaded comment] …</t></text></comment>', '<comment ref="B1" authorId="0" shapeId="0"><text><t>A note</t></text></comment>')],
        [
          `${PEOPLE}/threadedComment`, 'xl/threadedComments/threadedComment1.xml',
          '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="A1" dT="2026-01-05T10:11:12.34" personId="{P1}" id="{11111111-2222-4333-8444-555555555555}" done="1"><text>First</text></threadedComment>' +
            '<threadedComment ref="A1" dT="2026-01-05T10:12:12.00" personId="{P2}" id="{21111111-2222-4333-8444-555555555555}" parentId="{11111111-2222-4333-8444-555555555555}"><text>@Ann yes</text><mentions><mention mentionpersonId="{P1}" mentionId="{M}" startIndex="0" length="4"/></mentions></threadedComment>' +
            '<threadedComment ref="A1" dT="2026-01-05T10:13:12.1234567" personId="{P9}" id="{31111111-2222-4333-8444-555555555555}" parentId="{21111111-2222-4333-8444-555555555555}"><text>Reply to a reply</text></threadedComment></ThreadedComments>',
        ],
        ['vmlDrawing', 'xl/drawings/vmlDrawing1.vml', '<xml/>'],
      ],
      parts: { ...parts, 'xl/persons/person.xml': '<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName="Ann" id="{P1}" userId="S::ann@example.com::1" providerId="AD"/><person displayName="Bob" id="{P2}" userId="Bob" providerId="None"/></personList>' },
      relations: [[`${PEOPLE}/person`, 'xl/persons/person.xml']],
    };
    const { sheet, said, workbook } = await read(file);
    const first = '11111111-2222-4333-8444-555555555555';
    const cell = { row: 0, col: 0 };
    expect(sheet.comments).toEqual([
      { id: first, cell, author: { id: 'S::ann@example.com::1', name: 'Ann' }, text: 'First', at: '2026-01-05T10:11:12.340Z', resolved: true },
      { id: '21111111-2222-4333-8444-555555555555', cell, author: { name: 'Bob' }, text: '@Ann yes', at: '2026-01-05T10:12:12Z', parent: first },
      { id: '31111111-2222-4333-8444-555555555555', cell, author: { name: 'Unknown' }, text: 'Reply to a reply', at: '2026-01-05T10:13:12.123Z', parent: first },
      { id: 'comment4', cell: { row: 0, col: 1 }, author: { name: 'Ann' }, text: 'A note', at: '2025-06-07T08:09:10Z' },
    ]);
    expect(said).toEqual(['comment-details A1', 'notes B1']);

    // The threads keep their ids, and the notes for older versions are written anew
    const { bytes } = await writeXlsx(workbook);
    const written = await unpack(bytes);
    expect(written['xl/threadedComments/threadedComment1.xml']).toContain(`id="{${first}}" done="1"`);
    expect(written['xl/comments1.xml']).toContain(`<author>tc={${first}}</author>`);
    expect(written['xl/persons/person.xml']).toContain('displayName="Ann"');
    expect((await readXlsx(bytes)).workbook).toEqual(workbook);
  });

  it('do not outlive their deletion in Excel', async () => {
    const comments = [{ id: 'secret', cell: { row: 0, col: 0 }, author: { id: 'ann@example.com', name: 'Ann' }, text: 'Do not tell', at: '2026-01-05T10:11:12Z', edited: '2026-01-06T10:11:12Z' }];
    const { bytes, parts: written, said } = await write({ comments });
    expect(said).toEqual(['comment-details A1']);
    // When it was changed is one of the details
    const { edited: _, ...kept } = comments[0];
    expect((await readXlsx(bytes)).workbook.sheets[0].comments).toEqual([kept]);
    // Text and author are only in the parts that Excel removes with the comment
    for (const [name, text] of Object.entries(written)) if (!/^xl\/(comments|threadedComments|persons)/.test(name)) expect(text).not.toMatch(/Do not tell|Ann|ann@/);
    const without = await changed(bytes, (name, text) => (/^xl\/(comments|threadedComments|persons|drawings)/.test(name) ? null : name.endsWith('sheet1.xml.rels') ? '<Relationships/>' : name === 'xl/worksheets/sheet1.xml' ? text.replace(/<legacyDrawing[^>]*>/, '') : text));
    expect((await readXlsx(without)).workbook.sheets[0].comments).toBeUndefined();
  });

  it('of several threads at a cell are one thread in the file', async () => {
    const one = (id: string, at: string, more: object = {}) => ({ id, cell: { row: 1, col: 1 }, author: { name: 'Ann' }, text: id, at, ...more });
    const comments = [one('a', '2026-01-05T10:00:00Z', { resolved: true }), one('b', '2026-01-05T11:00:00Z'), one('c', '2026-01-05T12:00:00Z', { parent: 'b' })];
    const { bytes, said } = await write({ comments });
    expect(said).toEqual(['comment-details B2']);
    const merged = (await readXlsx(bytes)).workbook.sheets[0].comments!;
    expect(merged.map((c) => c.id)).toEqual(['a', 'b', 'c']);
    expect((await readXlsx((await write({ comments }, {}, { keepDetails: true })).bytes)).workbook.sheets[0].comments).toEqual(comments);
    const [thread, ...more] = commentThreads(merged);
    expect([thread.first.text, thread.resolved, thread.replies.map((c) => c.text), more]).toEqual(['a', false, ['b', 'c'], []]);
  });
});

describe('slicers', () => {
  const TABLE = '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="7" name="Goods" displayName="Goods" ref="A1:B3"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="4" name="Kind [x]"/></tableColumns></table>';
  const DRAWING = (name: string, size = 'cx="1828800" cy="2381250"') =>
    `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>3</xdr:col><xdr:colOff>9525</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>13</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` +
    `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:sle15="http://schemas.microsoft.com/office/drawing/2012/slicer" Requires="sle15"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="${name}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext ${size}/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer"><sle:slicer xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer" name="${name}"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp/></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`;
  const CACHE = (content: string) => `<slicerCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" name="Slicer_Kind" sourceName="Kind">${content}</slicerCacheDefinition>`;
  const ofTable = CACHE('<extLst><x:ext uri="{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}" xmlns:x="u" xmlns:x15="v"><x15:tableSlicerCache tableId="7" column="4" sortOrder="descending"/></x:ext></extLst>');
  const file = (cache: string, slicer = '<slicer name="Kind" cache="Slicer_Kind" caption="Which kind" columnCount="2" rowHeight="241300"/>'): SmallFile => ({
    sheets: [
      '<sheetData><row r="1"><c r="A1" t="str"><v>Item</v></c><c r="B1" t="str"><v>Kind [x]</v></c></row></sheetData><drawing r:id="rId2"/><tableParts count="1"><tablePart r:id="rId1"/></tableParts><extLst><ext uri="{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}" xmlns:x14="a"><x14:slicerList><x14:slicer r:id="rId3"/></x14:slicerList></ext></extLst>',
    ],
    workbook: '<definedNames><definedName name="Slicer_Kind">#N/A</definedName></definedNames><extLst><ext uri="{46BE6895-7355-4a93-B00E-2C351335B9C9}" xmlns:x15="a"><x15:slicerCaches/></ext></extLst>',
    related: [['table', 'xl/tables/table1.xml', TABLE], ['drawing', 'xl/drawings/drawing1.xml', DRAWING('Kind')], [`${NEW}/slicer`, 'xl/slicers/slicer1.xml', `<slicers xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">${slicer}</slicers>`]],
    parts: { 'xl/slicerCaches/slicerCache1.xml': cache },
    relations: [[`${NEW}/slicerCache`, 'xl/slicerCaches/slicerCache1.xml']],
  });

  it('on tables', async () => {
    const { sheet, said, workbook } = await read(file(ofTable));
    expect(sheet.slicers).toEqual([
      { id: 'slicer1', source: { table: sheet.tables![0].id }, field: "=Goods[Kind '[x']]", title: 'Which kind', anchor: { row: 1, col: 3, dx: 1, dy: 0, width: 192, height: 250 }, columns: 2, sort: 'descending' },
    ]);
    expect(workbook.names).toBeUndefined();
    expect(said).toEqual([]);
    const { bytes } = await writeXlsx(workbook);
    expect((await readXlsx(bytes)).workbook).toEqual(workbook);
    expect((await readXlsx(await withoutMemo(bytes))).workbook.sheets[0].slicers).toEqual(sheet.slicers);
  });

  it('are told of where they are on a pivot table, or look like something else', async () => {
    const { sheet, said } = await read(file(CACHE('<pivotTables><pivotTable tabId="1" name="P"/></pivotTables><data><tabular pivotCacheId="1"/></data>')));
    expect(sheet.slicers).toBeUndefined();
    expect(said).toEqual(['slicers D2']);
    const styled = await read(file(ofTable, '<slicer name="Kind" cache="Slicer_Kind" caption="Kind [x]" style="SlicerStyleDark2" showCaption="0" rowHeight="1"/>'));
    expect(styled.sheet.slicers).toMatchObject([{ columns: 1 }]);
    expect(styled.sheet.slicers![0]).not.toHaveProperty('title');
    expect(styled.said).toEqual(['slicer-details D2']);
  });

  it('share one cache for a column, under names that are free', async () => {
    const table = { id: 't', name: 'Goods', range: box(0, 0, 3, 1), totalsRow: false, style: { name: 'blue', bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false } };
    const slicer = (id: string, more: object) => ({ id, source: { table: 't' }, field: '=Goods[Kind]', anchor: { row: 0, col: 4, dx: 0, dy: 0, width: 100, height: 100 }, columns: 1, sort: 'ascending', ...more });
    const { parts, said, bytes } = await write(
      { cells: { '0:0': { rawValue: 'Item' }, '0:1': { rawValue: 'Kind' } }, tables: [table], slicers: [slicer('a', {}), slicer('b', { sort: 'descending' }), slicer('c', { field: '=Goods[Gone]' }), slicer('d', { source: { pivot: 'p', sheet: 'a' } })] },
      { names: [{ name: 'Slicer_Kind', refersTo: '=1', sheet: null }] }
    );
    expect(Object.keys(parts).filter((name) => name.startsWith('xl/slicerCaches/'))).toEqual(['xl/slicerCaches/slicerCache1.xml']);
    expect(parts['xl/workbook.xml']).toContain('<definedName name="Slicer_Kind1">#N/A</definedName>');
    expect(parts['xl/slicers/slicer1.xml']).toMatch(/name="Kind" cache="Slicer_Kind1".*name="Kind 1" cache="Slicer_Kind1"/);
    // Without a filter a table has none here, but Excel wants one below a slicer
    expect(parts['xl/tables/table1.xml']).toContain('<autoFilter ref="A1:B4"></autoFilter>');
    expect(said).toEqual(['slicers E1', 'slicer-details']);
    const { sheets: [sheet], names } = (await readXlsx(bytes)).workbook;
    expect([sheet.filter, sheet.tableFilters, sheet.slicers!.length, names!.length]).toEqual([{ range: box(0, 0, 3, 1), columns: [] }, undefined, 2, 1]);
  });
});

describe('scenarios', () => {
  it('are values for cells', async () => {
    const { sheet, said, workbook } = await read({
      sheets: ['<sheetData/><scenarios current="0" sqref="C1"><scenario name="Best" locked="1" count="2" user="Ann" comment="Hopes"><inputCells r="A1" val="100"/><inputCells r="B2" val="yes &amp; no" numFmtId="4"/></scenario><scenario name="None"/></scenarios>'],
    });
    expect(sheet.scenarios).toEqual([{ id: 'scenario0001', name: 'Best', comment: 'Hopes', cells: [{ cell: { row: 0, col: 0 }, value: '100' }, { cell: { row: 1, col: 1 }, value: 'yes & no' }] }]);
    expect(said).toEqual(['scenarios', 'scenario-details A1']);
    expect((await readXlsx((await writeXlsx(workbook)).bytes)).workbook).toEqual(workbook);
  });

  it('are written with what their formulas give, each under a name of its own', async () => {
    const at = (value: string) => [{ cell: { row: 1, col: 1 }, value }];
    const { bytes, parts, said } = await write({ cells: { '0:0': { rawValue: '4' } }, scenarios: [{ id: 'a', name: 'Best', cells: at('=A1*2') }, { id: 'b', name: 'best', cells: at('5'), comment: 'c'.repeat(300) }] });
    const xml = parts['xl/worksheets/sheet1.xml'];
    expect(xml).toContain('<scenario name="Best" count="1"><inputCells r="B2" val="8"/></scenario><scenario name="best (2)"');
    expect(xml).toContain(`comment="${'c'.repeat(255)}"`);
    expect(said).toEqual(['scenario-details B2']);
    expect((await readXlsx(bytes)).workbook.sheets[0].scenarios).toMatchObject([{ id: 'a', cells: at('8') }, { id: 'b', name: 'best (2)' }]);
  });
});

describe('protection', () => {
  const guarded = (attrs: string, more = '') => ({ sheets: [`<sheetData/><sheetProtection sheet="1" ${attrs}/>${more}`] });
  it('lets comments be written where it leaves objects alone', async () => {
    expect((await read(guarded('scenarios="1"'))).sheet.protection).toEqual({ allowComments: true });
    expect((await read(guarded('objects="1" autoFilter="0"'))).sheet.protection).toEqual({ allowFilter: true });
    const { said, parts } = await write({ protection: { allowComments: true } } as Partial<WorkbookSheet>);
    expect(parts['xl/worksheets/sheet1.xml']).toContain('<sheetProtection sheet="1" scenarios="1"/>');
    expect(said).toEqual(['protection-comments']);
  });
});
