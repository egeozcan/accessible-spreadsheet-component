/** Single parts, from XML as Excel writes it. */
import { describe, expect, it } from 'vitest';
import { type ReadXlsxOptions, readXlsx, writeXlsx } from '../../xlsx.js';
import { HeadlessWorkbook } from '../../engine/headless.js';
import type { Workbook } from '../../engine/workbook.js';
import { type SmallFile, changed, smallFile, unpack } from './files.js';

async function read(file: SmallFile, options?: ReadXlsxOptions) {
  const { workbook, report, activeSheet } = await readXlsx(await smallFile(file), options);
  return { workbook, activeSheet, sheet: workbook.sheets[0], raw: (key: string) => workbook.sheets[0].cells[key]?.rawValue, said: report.map((e) => `${e.code}${e.cells ? ` ${e.cells.join(' ')}` : ''}`), report };
}
const row = (...cells: string[]) => `<sheetData><row r="1">${cells.join('')}</row></sheetData>`;
const book = (sheet: Partial<Workbook['sheets'][0]>, more: Partial<Workbook> = {}): Workbook => ({ format: 'y11n-workbook', version: 2, sheets: [{ id: 'a', name: 'One', rows: 30, cols: 12, cells: {}, ...sheet }], ...more });

describe('cells', () => {
  it('of every type', async () => {
    const { sheet, said } = await read({
      strings: '<si><t xml:space="preserve"> kept </t></si><si><r><t>two </t></r><r><rPr><b/></rPr><t>parts</t></r><rPh sb="0" eb="1"><t>no</t></rPh></si><si><t>a_x000A_b_x005F_x0041_</t></si>',
      sheets: [
        row('<c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c t="s"><v>2</v></c><c r="E1" t="b"><v>1</v></c><c t="e"><v>#DIV/0!</v></c><c t="str"><v>text</v></c><c t="n"><v>1.5E3</v></c><c t="d"><v>2026-01-05T12:00:00</v></c>') +
          '',
      ],
    });
    expect(Object.fromEntries(Object.entries(sheet.cells).map(([k, c]) => [k, c.rawValue]))).toEqual({ '0:0': ' kept ', '0:1': 'two parts', '0:2': 'a\nb_x0041_', '0:4': 'TRUE', '0:5': '#DIV/0!', '0:6': 'text', '0:7': '1500', '0:8': '46027.5' });
    expect(said).toEqual(['rich-text B1']);
  });

  it('that look like something else stay text', async () => {
    const { raw } = await read({ sheets: [row('<c r="A1" t="inlineStr"><is><t>=1+1</t></is></c><c r="B1" t="str"><v>0012</v></c><c r="C1" t="str"><v>TRUE</v></c>')] });
    expect([raw('0:0'), raw('0:1'), raw('0:2')]).toEqual(['="=1+1"', '="0012"', '="TRUE"']);
  });

  it('with formulas shared, in arrays, dynamic or of data tables', async () => {
    const { workbook, sheet, said } = await read({
      sheets: [
        '<sheetData><row r="1"><c r="A1"><f t="shared" ref="A1:B2" si="0">C1+$D$1</f><v>1</v></c><c r="B1"><f t="shared" si="0"/><v>1</v></c><c r="E1"><f t="array" ref="E1:E2">C1:C2*2</f><v>1</v></c><c r="F1"><f>_xlfn.CONCAT(_xlfn.ANCHORARRAY(E1))</f><v>1</v></c></row>' +
          '<row r="2"><c r="B2"><f t="shared" si="0"/><v>1</v></c><c r="E2"><v>4</v></c><c r="H2"><f t="dataTable" ref="H2:H3" dt2D="0" dtr="0" r1="A1"/><v>5</v></c></row><row r="3"><c r="H3"><v>6</v></c></row></sheetData>',
      ],
    });
    const raw = Object.fromEntries(Object.entries(sheet.cells).map(([k, c]) => [k, c.rawValue]));
    expect(raw).toMatchObject({ '0:0': '=C1+$D$1', '0:1': '=D1+$D$1', '1:1': '=D2+$D$1', '0:4': '=C1:C2*2', '0:5': '=CONCAT(E1#)', '1:7': '=TABLE(,A1,2,1)' });
    expect(raw).not.toHaveProperty('1:4');
    // H3 is stored no more, because it is a result of the table in H2
    expect(raw).not.toHaveProperty('2:7');
    expect(HeadlessWorkbook.load(workbook).cells(sheet.id, 'H2:H3').map((c) => c.spilledFrom)).toEqual([undefined, '1:7']);
    expect(said).toContain('array-formulas E1');
  });

  describe('of data tables', () => {
    const table = (attrs: string, ref = 'B2:C3') =>
      `<sheetData><row r="1"><c r="A1"><f>E1*E2</f><v>6</v></c><c r="B1"><v>1</v></c><c r="C1"><v>2</v></c><c r="E1"><v>2</v></c></row><row r="2"><c r="A2"><v>10</v></c><c r="B2"><f t="dataTable" ref="${ref}" ${attrs}/><v>10</v></c><c r="C2"><v>20</v></c><c r="E2"><v>3</v></c></row><row r="3"><c r="A3"><v>20</v></c><c r="B3"><v>20</v></c><c r="C3"><v>40</v></c></row></sheetData>`;

    it('with one input or two', async () => {
      for (const [attrs, formula] of [['dt2D="1" dtr="1" r1="E1" r2="E2"', '=TABLE(E1,E2)'], ['dt2D="0" dtr="1" r1="E1"', '=TABLE(E1,)'], ['dt2D="0" dtr="0" r1="E1" ca="1"', '=TABLE(,E1)']]) {
        const { workbook, raw, said } = await read({ sheets: [table(attrs)] });
        expect([raw('1:1'), raw('1:2'), raw('2:1'), said]).toEqual([formula, undefined, undefined, []]);
        const { bytes } = await writeXlsx(workbook);
        expect((await unpack(bytes))['xl/worksheets/sheet1.xml']).toContain(`<f t="dataTable" ref="B2:C3" ${attrs.replace(' ca="1"', '')}/>`);
        expect((await readXlsx(bytes)).workbook).toEqual(workbook);
      }
    });

    it('that are calculated as Excel does', async () => {
      const { sheet, workbook } = await read({ sheets: [table('dt2D="1" dtr="1" r1="E1" r2="E2"')] });
      expect(HeadlessWorkbook.load(workbook).cells(sheet.id, 'B2:C3').map((c) => c.value)).toEqual([10, 20, 20, 40]);
    });

    it('with their size where it is not that of what is before them', async () => {
      const smaller = await read({ sheets: [table('dt2D="1" dtr="1" r1="E1" r2="E2"', 'B2:C2')] });
      expect([smaller.raw('1:1'), smaller.raw('2:1')]).toEqual(['=TABLE(E1,E2,1,2)', '20']);
      const xml = (await unpack((await writeXlsx(smaller.workbook)).bytes))['xl/worksheets/sheet1.xml'];
      expect(xml).toContain('<f t="dataTable" ref="B2:C2" dt2D="1" dtr="1" r1="E1" r2="E2"/><v>10</v>');
    });

    it('as values where they can be nothing else', async () => {
      const deleted = await read({ sheets: [table('dt2D="1" dtr="1" r1="E1" r2="E2" del1="1"')] });
      expect([deleted.raw('1:1'), deleted.raw('2:2'), deleted.said]).toEqual(['10', '40', ['data-tables B2']]);
      const cells = { '0:0': { rawValue: '=B1' }, '0:1': { rawValue: '1' }, '1:0': { rawValue: '2' }, '1:1': { rawValue: '=SUM(TABLE(D1,D2))' }, '5:5': { rawValue: '=TABLE(D1,D2)' } };
      const { bytes, report } = await writeXlsx(book({ cells }));
      expect(report.map((e) => [e.code, e.cells])).toEqual([['unsupported-formulas', ['B2']], ['data-tables', ['F6']]]);
      expect((await unpack(bytes))['xl/worksheets/sheet1.xml']).not.toContain('TABLE');
    });
  });

  it('with unknown functions keep the formula, or the value where asked to', async () => {
    const file = { sheets: [row('<c r="A1"><f>NOTYET("x")</f><v>12</v></c><c r="B1"><f>MYFUNC(1)</f><v>13</v></c>')] };
    expect((await read(file)).raw('0:0')).toBe('=NOTYET("x")');
    const values = await read(file, { unknownFunctions: 'values', functions: ['MYFUNC'] });
    expect([values.raw('0:0'), values.raw('0:1')]).toEqual(['12', '=MYFUNC(1)']);
    expect(values.said).toEqual(['unknown-functions A1']);
  });

  it('with names that have unknown functions in them are such formulas too', async () => {
    const file = {
      workbook: '<definedNames><definedName name="Direct">NOTYET(1)</definedName><definedName name="Around">Middle*2</definedName><definedName name="Middle">Direct+1</definedName><definedName name="Fine">2</definedName></definedNames>',
      sheets: [row('<c r="A1"><f>Direct</f><v>1</v></c>', '<c r="B1"><f>SUM(Around,1)</f><v>2</v></c>', '<c r="C1"><f>Fine+1</f><v>3</v></c>')],
    };
    const kept = await read(file);
    expect([kept.raw('0:0'), kept.raw('0:1'), kept.raw('0:2')]).toEqual(['=Direct', '=SUM(Around,1)', '=Fine+1']);
    const values = await read(file, { unknownFunctions: 'values' });
    expect([values.raw('0:0'), values.raw('0:1'), values.raw('0:2')]).toEqual(['1', '2', '=Fine+1']);
    expect(values.said).toEqual(kept.said);
    expect(values.said).toContain('unknown-functions A1:B1');
  });

  it('that ask another program keep their last value, whatever is done with unknown functions', async () => {
    const file = { sheets: [row('<c r="A1"><f>CUBEVALUE("x")</f><v>12</v></c>', '<c r="B1"><f>IF(A1,_xlfn.RTD("p",,"t"),0)</f><v>13</v></c>', '<c r="C1"><f>[1]Data!A1</f><v>14</v></c>')] };
    const { raw, said } = await read(file);
    expect([raw('0:0'), raw('0:1'), raw('0:2')]).toEqual(['12', '13', '14']);
    expect(said).toEqual(['external-links A1:C1']);
    // Unless the host has one of its own
    expect((await read(file, { functions: ['RTD'] })).raw('0:1')).toBe('=IF(A1,RTD("p",,"t"),0)');
  });

  it('that show #VALUE! because a range has no cell in their row are pointed out', async () => {
    const { raw, said } = await read({ sheets: ['<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="9"><c r="C9" t="e"><f>A1:A5+1</f><v>#VALUE!</v></c><c r="D9" t="e"><f>"a"+1</f><v>#VALUE!</v></c></row></sheetData>'] });
    expect(raw('8:2')).toBe('=@A1:A5+1');
    expect(said).toEqual(['range-values C9']);
  });

  it('counts days from 1904 where the file does', async () => {
    const { raw } = await read({ before: '<workbookPr date1904="1"/>', styles: '<cellXfs><xf numFmtId="14"/></cellXfs>', sheets: [row('<c r="A1" s="0"><v>44565</v></c>')] });
    expect(raw('0:0')).toBe('46027');
  });

  describe('of a file that counts days from 1904', () => {
    const before = '<workbookPr date1904="1"/>';
    const styles =
      '<numFmts><numFmt numFmtId="164" formatCode="[h]:mm"/><numFmt numFmtId="165" formatCode="yyyy\\-mm\\-dd;;&quot;-&quot;"/><numFmt numFmtId="166" formatCode="[&gt;1000]d/m/yyyy;0.0"/></numFmts>' +
      `<cellXfs>${[0, 14, 164, 165, 166, 20, 22, 46, 47].map((id) => `<xf numFmtId="${id}"/>`).join('')}</cellXfs>`;

    it('only days are other numbers here, not durations, times or what a format shows no day for', async () => {
      const cells: Array<[s: number, v: number, becomes: number]> = [
        [0, 44565, 44565], [1, 44565, 46027], [1, 0.5, 1462.5], [1, -3, -3], [2, 1.5, 1.5], [3, 44565, 46027], [3, 0, 0], [4, 44565, 46027], [4, 12, 12],
        [5, 0.25, 0.25], [5, 44565.25, 44565.25], [6, 44565.25, 46027.25], [7, 30.5, 30.5], [8, 0.01, 0.01],
      ];
      const { sheet, report } = await read({ before, styles, sheets: [row(...cells.map(([s, v]) => `<c s="${s}"><v>${v}</v></c>`))] });
      expect(Object.values(sheet.cells).map((c) => Number(c.rawValue))).toEqual(cells.map((c) => c[2]));
      expect(report).toMatchObject([{ code: 'dates-1904', count: cells.filter(([, v, now]) => v !== now).length }]);
    });

    it('dates written with the letter d are what they say, and values of formulas count only where they are kept', async () => {
      const { raw, report, said } = await read({
        before,
        styles,
        sheets: ['<sheetData><row r="1"><c r="A1" s="1" t="d"><v>2026-01-05</v></c><c r="B1" s="1"><f>A1+1</f><v>44566</v></c><c r="C1" s="1"><f>[1]Data!A1</f><v>44567</v></c></row></sheetData>'],
      });
      expect([raw('0:0'), raw('0:1'), raw('0:2')]).toEqual(['46027', '=A1+1', '46029']);
      expect(report.find((r) => r.code === 'dates-1904')?.count).toBe(1);
      expect(said).toEqual(expect.arrayContaining(['external-links C1']));
    });

    it('days, times and parts of a second written with the letter d', async () => {
      const texts = ['2026-01-05', '2026-01-05T06:00:00', '12:30:00', 'T18:00', '2026-01-05T00:00:43.2', '2026-01-05T06:00:00.000Z', '2026-01-05 10:00', '2026-01-05 06:00:00', 'soon'];
      for (const start of ['', before]) {
        const { sheet } = await read({ before: start, styles, sheets: [row(...texts.map((t) => `<c s="1" t="d"><v>${t}</v></c>`))] });
        expect(Object.values(sheet.cells).map((c) => c.rawValue)).toEqual(['46027', '46027.25', '0.5208333333333334', '0.75', '46027.0005', '46027.25', '46027.416666666664', '46027.25', 'soon']);
      }
    });

    it('days that texts compare with are pointed out', async () => {
      const f = (text: string) => `<c><f>${text}</f><v>1</v></c>`;
      const { said, raw } = await read({
        before,
        sheets: [
          '<sheetData><row r="1">' + f('COUNTIF(A2:A3,"&gt;43831")') + f('SUMIFS(A2:A3,B2:B3,"&lt;=44000.5",C2:C3,"x")') + f('COUNTIF(A2:A3,"43831")') + f('COUNTIF(A2:A3,"&gt;12")') + f('IF(A2="43831",1,2)') + '</row>' +
            '<row r="2"><c r="A2" t="str"><v>&gt;=43831</v></c><c r="B2" t="inlineStr"><is><t>&gt; 5</t></is></c><c r="C2" t="str"><f>A2</f><v>&gt;=43831</v></c></row></sheetData>',
        ],
      });
      expect(raw('1:0')).toBe('>=43831');
      expect(said).toEqual(['date-formulas B1:C1 A1:A2']);
      expect((await read({ sheets: ['<sheetData><row r="1">' + f('COUNTIF(A2:A3,"&gt;43831")') + '</row></sheetData>'] })).said).toEqual([]);
    });

    it('days in rules, scenarios and filters move with those in cells; days in formulas are pointed out', async () => {
      const rule = (sqref: string, value: string, priority: number) => `<conditionalFormatting sqref="${sqref}"><cfRule type="cellIs" operator="greaterThan" priority="${priority}"><formula>${value}</formula></cfRule></conditionalFormatting>`;
      const { sheet, said } = await read({
        before,
        styles,
        sheets: [
          '<sheetData><row r="1"><c r="A1" t="str"><v>Day</v></c></row><row r="2"><c r="A2" s="1"><v>44565</v></c><c r="B2" s="2"><v>1.5</v></c><c r="C2"><f>A2&gt;44500</f><v>1</v></c><c r="D2"><f>IF(A44500=&quot;44500&quot;,1200,1)</f><v>1</v></c></row>' +
            '<row r="3" hidden="1"><c r="A3" s="1"><v>44566</v></c></row></sheetData>' +
            '<scenarios><scenario name="Later"><inputCells r="A2" val="44600"/><inputCells r="B2" val="2.5"/><inputCells r="E5" val="44600"/></scenario></scenarios>' +
            '<autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="1/5/2026"/></filters></filterColumn></autoFilter>' +
            rule('A1:A9', '44500', 1) + rule('B1:B9', '1.25', 2) + rule('A2', 'A3+44500', 3) +
            '<conditionalFormatting sqref="A2:A3"><cfRule type="colorScale" priority="4"><colorScale><cfvo type="num" val="44500"/><cfvo type="percent" val="50"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/><color rgb="FF0000FF"/></colorScale></cfRule></conditionalFormatting>' +
            '<dataValidations><dataValidation type="date" allowBlank="1" showErrorMessage="1" operator="between" sqref="A2"><formula1>44500</formula1><formula2>A3+2</formula2></dataValidation><dataValidation type="time" allowBlank="1" showErrorMessage="1" operator="lessThan" sqref="B2"><formula1>0.5</formula1></dataValidation><dataValidation type="decimal" allowBlank="1" showErrorMessage="1" operator="greaterThan" sqref="A3"><formula1>44500</formula1></dataValidation></dataValidations>',
        ],
      });
      expect(sheet.conditionalFormats!.map((r) => r.condition)).toMatchObject([{ value: 45962 }, { value: 1.25 }, { value: '=A3+44500' }, { min: { value: 45962 }, mid: { value: 50 } }]);
      expect(sheet.validations!.map((v) => [v.formula1, v.formula2])).toEqual([['=45962', '=A3+2'], ['=0.5', undefined], ['=45962', undefined]]);
      expect(sheet.scenarios![0].cells.map((c) => c.value)).toEqual(['46062', '2.5', '44600']);
      expect([sheet.filter, sheet.hiddenRows]).toEqual([{ range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }, columns: [{ col: 0, values: ['1/5/2026'] }] }, undefined]);
      expect(said.filter((s) => s.startsWith('date'))).toEqual(expect.arrayContaining(['date-formulas A2 C2']));
    });

    it('axes of days move too, and names with days are pointed out', async () => {
      const axis = (kind: string, id: number, other: number, scaling: string, code: string) => `<c:${kind}><c:axId val="${id}"/><c:scaling>${scaling}</c:scaling><c:numFmt formatCode="${code}" sourceLinked="0"/><c:crossAx val="${other}"/></c:${kind}>`;
      const limits = '<c:max val="44600"/><c:min val="44500"/>';
      const series = '<c:ser><c:idx val="0"/><c:xVal><c:numRef><c:f>Sheet1!$A$1:$A$2</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>Sheet1!$B$1:$B$2</c:f></c:numRef></c:yVal></c:ser>';
      const chart = (code: string) => `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:scatterChart>${series}<c:axId val="1"/><c:axId val="2"/></c:scatterChart>${axis('valAx', 1, 2, limits, 'd/m/yyyy')}${axis('valAx', 2, 1, limits, code)}</c:plotArea></c:chart></c:chartSpace>`;
      const drawing = '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:oneCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="4572000" cy="2743200"/><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="C"/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:oneCellAnchor></xdr:wsDr>';
      const file = (code: string): SmallFile => ({
        before,
        styles,
        sheets: ['<sheetData><row r="1"><c r="A1" s="1"><v>44510</v></c><c r="B1"><v>1</v></c></row><row r="2"><c r="A2" s="1"><v>44520</v></c><c r="B2"><v>2</v></c></row></sheetData><drawing r:id="rId1"/>'],
        workbook: '<definedNames><definedName name="Rate">0.25</definedName><definedName name="Start">44500</definedName></definedNames>',
        related: [['drawing', 'xl/drawings/drawing1.xml', drawing]],
        parts: { 'xl/drawings/_rels/drawing1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="/xl/charts/chart1.xml"/></Relationships>', 'xl/charts/chart1.xml': chart(code) },
      });
      const { sheet, report, said } = await read(file('0'));
      expect(sheet.charts![0].axes).toMatchObject({ category: { min: 45962, max: 46062 }, value: { min: 44500, max: 44600 } });
      expect(report.find((e) => e.code === 'date-formulas')).toMatchObject({ count: 1 });
      expect(said).not.toContain('chart-details');
      // An axis without a format has that of its cells
      const general = await read(file('General'));
      expect(general.sheet.charts![0].axes).toMatchObject({ value: { min: 44500, max: 44600 } });
      expect(general.said).toContain('chart-details');
    });
  });

  it('says which days before March 1900 are shown a day early', async () => {
    const styles = '<numFmts><numFmt numFmtId="164" formatCode="[h]:mm"/></numFmts><cellXfs><xf/><xf numFmtId="14"/><xf numFmtId="164"/></cellXfs>';
    const { raw, said } = await read({ styles, sheets: [row('<c s="1"><v>60</v></c>', '<c s="1"><v>61</v></c>', '<c s="2"><v>5</v></c>', '<c><v>5</v></c>', '<c s="1"><v>1</v></c>', '<c s="1"><v>-1</v></c>', '<c s="1"><f>A1</f><v>60</v></c>')] });
    expect(raw('0:0')).toBe('60');
    expect(said).toEqual(['dates-1900 A1 E1 G1']);
    const back = await writeXlsx(book({ cells: { '0:0': { rawValue: '5', format: { numberFormat: { type: 'date' } } }, '0:1': { rawValue: '61', format: { numberFormat: { type: 'date' } } } } }));
    expect(back.report.map((r) => [r.code, r.cells])).toEqual([['dates-1900', ['A1']]]);
  });

  it('that share a formula that can not be carried over keep their values, each of them', async () => {
    const shared = (r: string, si: number, v: number, text = '') => `<c r="${r}"><f t="shared" si="${si}"${text ? ' ref="A1:A3"' : ''}>${text}</f><v>${v}</v></c>`;
    const { sheet, said } = await read({
      sheets: [
        `<sheetData>${[1, 2, 3].map((n) => `<row r="${n}">${shared(`A${n}`, 0, n, n === 1 ? 'SUM(Sheet1:Sheet3!B1)' : '')}${shared(`B${n}`, 1, n, n === 1 ? '[1]Data!A1' : '')}${shared(`C${n}`, 2, n)}${shared(`D${n}`, 3, n, n === 1 ? 'NOTYET(C1)' : '')}</row>`).join('')}</sheetData>`,
      ],
    });
    expect(Object.entries(sheet.cells).map(([key, c]) => `${key} ${c.rawValue}`)).toEqual([1, 2, 3].flatMap((n) => [`${n - 1}:0 ${n}`, `${n - 1}:1 ${n}`, `${n - 1}:2 ${n}`, `${n - 1}:3 =NOTYET(C${n})`]));
    expect(said.sort()).toEqual(['external-links B1:B3', 'unknown-functions D1:D3', 'unsupported-formulas A1:A3 C1:C3']);
  });
});

describe('styles', () => {
  it('resolves theme colours, tints, indexed colours and named styles', async () => {
    const { sheet, said } = await read({
      styles:
        '<numFmts><numFmt numFmtId="164" formatCode="#,##0.000"/></numFmts>' +
        '<fonts><font><sz val="11"/><color theme="1"/></font><font><b/><sz val="11"/><color theme="4" tint="-0.249977111117893"/></font><font><b val="0"/><u val="double"/><sz val="11"/><color indexed="10"/></font></fonts>' +
        '<fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/></patternFill></fill></fills>' +
        '<cellStyleXfs><xf/><xf numFmtId="9" fontId="1" fillId="2"/></cellStyleXfs>' +
        '<cellXfs><xf/><xf fontId="1"/><xf fontId="2" xfId="0"/><xf xfId="1"/><xf numFmtId="164" applyProtection="1"><protection locked="0"/></xf></cellXfs>',
      sheets: [row('<c r="A1" s="1"><v>1</v></c><c r="B1" s="2"><v>1</v></c><c r="C1" s="3"><v>1</v></c><c r="D1" s="4"><v>1</v></c><c r="E1" s="99"><v>1</v></c>')],
    });
    expect(Object.values(sheet.cells)).toEqual([
      { rawValue: '1', format: { bold: true, textColor: '#2f5597' } },
      { rawValue: '1', format: { underline: true, textColor: '#ff0000' } },
      { rawValue: '1', format: { bold: true, textColor: '#2f5597', backgroundColor: '#00ff00', numberFormat: { type: 'percent', decimals: 0 } } },
      { rawValue: '1', format: { numberFormat: { type: 'number', decimals: 3 } }, unlocked: true },
      { rawValue: '1' },
    ]);
    expect(said).toEqual(['font-effects B1']);
  });

  it('reads borders, fonts, indents and number formats, and says what is only near', async () => {
    const styles =
      '<numFmts><numFmt numFmtId="164" formatCode="[Red]0.0;(0.0)"/><numFmt numFmtId="165" formatCode="[bad"/></numFmts>' +
      '<fonts><font><sz val="11"/><name val="Calibri"/></font><font><sz val="11"/><name val="Courier New"/><family val="3"/></font><font><sz val="11"/><name val="a;b"/></font></fonts>' +
      '<borders><border/><border><left style="double"><color rgb="FF112233"/></left><right style="none"/><top style="thin"><color auto="1"/></top></border><border><end style="mediumDashDot"/><diagonal style="thin"/></border></borders>' +
      '<cellXfs><xf/><xf borderId="1" fontId="1"><alignment horizontal="right" indent="3"/></xf><xf borderId="2" fontId="2"><alignment indent="40" textRotation="90"/></xf><xf numFmtId="164"/><xf numFmtId="165"/><xf numFmtId="14"/><xf numFmtId="31"/><xf numFmtId="44"/></cellXfs>';
    const { sheet, said } = await read({ styles, sheets: [row(...[1, 2, 3, 4, 5, 6, 7].map((s) => `<c s="${s}"><v>1</v></c>`))] });
    expect(Object.values(sheet.cells).map((c) => c.format)).toEqual([
      { fontFamily: '"Courier New", monospace', textAlign: 'right', indent: 3, borders: { left: { style: 'double', color: '#112233' }, top: { style: 'thin' } } },
      { indent: 15, borders: { right: { style: 'dashed' } } },
      { numberFormat: { type: 'custom', code: '[Red]0.0;(0.0)' } },
      undefined,
      { numberFormat: { type: 'date', datePattern: 'M/D/YYYY' } },
      { numberFormat: { type: 'date', datePattern: 'M/D/YYYY' } },
      { numberFormat: { type: 'custom', code: expect.stringContaining('_("$"* #,##0.00_)') } },
    ]);
    expect(said.sort()).toEqual(['alignment B1', 'borders B1', 'dates-1900 E1:F1', 'font-family B1', 'number-formats D1 F1']);
  });

  it('writes them as files have them', async () => {
    const cells: Workbook['sheets'][0]['cells'] = {
      '0:0': { rawValue: '1', format: { fontFamily: 'Georgia, "Times New Roman", serif', indent: 2, borders: { bottom: { style: 'hair' }, left: { style: 'thick', color: 'red' } } } },
      '0:1': { rawValue: '1', format: { fontFamily: 'monospace', numberFormat: { type: 'custom', code: '0.00' } } },
      '0:2': { rawValue: '1', format: { numberFormat: { type: 'date', datePattern: 'M/D/YYYY' } } },
    };
    const { bytes, report } = await writeXlsx(book({ cells }));
    const styles = (await unpack(bytes))['xl/styles.xml'];
    expect(styles).toContain('<name val="Georgia"/><family val="1"/></font>');
    expect(styles).toContain('<name val="Courier New"/><family val="3"/></font>');
    expect(styles).toContain('<border><left style="thick"><color rgb="FFFF0000"/></left><right/><top/><bottom style="hair"><color auto="1"/></bottom><diagonal/></border>');
    expect(styles).toContain('<alignment indent="2"/>');
    expect(styles).toContain('<xf numFmtId="2" ');
    // The short date of whoever opens the file, which is what Excel means by this code
    expect(styles).toContain('<xf numFmtId="14" ');
    expect(styles).not.toContain('<numFmts');
    expect(report).toMatchObject([{ code: 'font-family', cells: ['A1:B1'] }, { code: 'dates-1900', cells: ['C1'] }]);
  });

  it('gives dates in the order of the reader back as those', async () => {
    const styles = '<numFmts count="1"><numFmt numFmtId="170" formatCode="d/m/yyyy"/></numFmts><cellXfs count="4"><xf/><xf numFmtId="14"/><xf numFmtId="22"/><xf numFmtId="170"/></cellXfs>';
    const { workbook } = await readXlsx(await smallFile({ sheets: ['<sheetData><row r="1"><c r="A1" s="1"><v>46027</v></c><c r="B1" s="2"><v>46027.5</v></c><c r="C1" s="3"><v>46027</v></c></row></sheetData>'], styles }));
    const { bytes } = await writeXlsx(workbook);
    const written = (await unpack(bytes))['xl/styles.xml'];
    expect([...written.matchAll(/<xf numFmtId="(\d+)"/g)].map((m) => m[1]).slice(2)).toEqual(['14', '22', '164']);
    expect(written).toContain('<numFmts count="1"><numFmt numFmtId="164" formatCode="d/m/yyyy"/></numFmts>');
    expect((await readXlsx(bytes)).workbook).toEqual(workbook);
  });

  it('writes each once', async () => {
    const format = { bold: true, backgroundColor: '#ff0000' };
    const cells = Object.fromEntries(Array.from({ length: 40 }, (_, i) => [`${i % 20}:${i % 2}`, { rawValue: '1', format: { ...format } }]));
    const styles = (await unpack((await writeXlsx(book({ cells }))).bytes))['xl/styles.xml'];
    expect(styles).toContain('<cellXfs count="2">');
    expect(styles).toContain('<fonts count="2">');
    expect(styles).toContain('<fills count="3">');
  });
});

describe('filters', () => {
  const rows = (hidden: number[]) => `<sheetData>${['Name', 'b', 'a', 'c', ''].map((v, i) => `<row r="${i + 1}"${hidden.includes(i + 1) ? ' hidden="1"' : ''}>${v ? `<c r="A${i + 1}" t="str"><v>${v}</v></c>` : ''}<c r="B${i + 1}"><v>${i}</v></c></row>`).join('')}</sheetData>`;

  it('of values, with blanks', async () => {
    const { sheet, said } = await read({ sheets: [`${rows([4])}<autoFilter ref="A1:B5"><filterColumn colId="0"><filters blank="1"><filter val="a"/><filter val="b"/></filters></filterColumn></autoFilter>`] });
    expect(sheet.filter).toEqual({ range: { start: { row: 0, col: 0 }, end: { row: 4, col: 1 } }, columns: [{ col: 0, values: ['a', 'b', ''] }] });
    expect(said).toEqual([]);
  });

  it('of what there is no way to say become the values they select, and other rows the file hides stay hidden', async () => {
    const { sheet, said } = await read({ sheets: [`${rows([2, 5])}<autoFilter ref="A1:B5"><filterColumn colId="1"><top10 val="2"/></filterColumn></autoFilter>`] });
    expect(sheet.filter!.columns).toEqual([{ col: 1, values: ['3', '4'] }]);
    expect(sheet.hiddenRows).toEqual([[4, 4]]);
    expect(said).toEqual(['filter-criteria', 'filter-rows B3']);
  });
});

describe('conditional formats', () => {
  const dxfs = '<cellXfs><xf/></cellXfs><dxfs><dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>';
  const main = 'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"';
  const rules = async (xml: string, after = '') => {
    const { sheet, said } = await read({ styles: dxfs, sheets: [`<sheetData/>${xml}${after}`] });
    return { rules: sheet.conditionalFormats ?? [], said };
  };

  it('without a range are left out', async () => {
    expect(await rules('<conditionalFormatting sqref=""><cfRule type="expression" priority="1"><formula>A1</formula></cfRule></conditionalFormatting><conditionalFormatting><cfRule type="blanks" priority="2"/></conditionalFormatting>')).toEqual({ rules: [], said: ['conditional-formats'] });
  });

  it('keeps the order of the priorities, not of the file', async () => {
    const { rules: list } = await rules(
      '<conditionalFormatting sqref="A1:A9"><cfRule type="cellIs" dxfId="0" priority="3" operator="lessThan"><formula>5</formula></cfRule><cfRule type="duplicateValues" dxfId="0" priority="1"/></conditionalFormatting>' +
        '<conditionalFormatting sqref="B1:B9"><cfRule type="timePeriod" dxfId="0" priority="2" timePeriod="lastWeek"><formula>x</formula></cfRule></conditionalFormatting>'
    );
    expect(list.map((r) => r.condition)).toEqual([{ type: 'duplicates' }, { type: 'date', period: 'lastWeek' }, { type: 'cellValue', operator: 'lessThan', value: 5 }]);
    expect(list[0].format).toEqual({ bold: true, textColor: '#9c0006', backgroundColor: '#ffc7ce' });
  });

  it('reads the newer half of a data bar and rules only the extension has', async () => {
    const { rules: list, said } = await rules(
      '<conditionalFormatting sqref="A1:A5"><cfRule type="dataBar" priority="1"><dataBar showValue="0"><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><id>{A}</id></ext></extLst></cfRule></conditionalFormatting>',
      `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><conditionalFormattings ${main}>` +
        '<conditionalFormatting><cfRule type="dataBar" id="{A}"><dataBar minLength="0" maxLength="100" gradient="0"><cfvo type="num"><xm:f>10</xm:f></cfvo><cfvo type="autoMax"/><negativeFillColor rgb="FF112233"/><axisColor rgb="FF000000"/></dataBar></cfRule><xm:sqref>A1:A5</xm:sqref></conditionalFormatting>' +
        '<conditionalFormatting><cfRule type="iconSet" priority="2" id="{B}"><iconSet iconSet="5Boxes"><cfvo type="percent"><xm:f>0</xm:f></cfvo><cfvo type="percent"><xm:f>20</xm:f></cfvo><cfvo type="percent"><xm:f>40</xm:f></cfvo><cfvo type="percent"><xm:f>60</xm:f></cfvo><cfvo type="percent"><xm:f>80</xm:f></cfvo></iconSet></cfRule><xm:sqref>B1:B5</xm:sqref></conditionalFormatting>' +
        '<conditionalFormatting><cfRule type="expression" priority="3" id="{C}"><xm:f>Sheet1!A1&gt;1</xm:f><dxf><font><i/></font></dxf></cfRule><xm:sqref>C1</xm:sqref></conditionalFormatting>' +
        '</conditionalFormattings></ext></extLst>'
    );
    expect(list.map((r) => r.condition)).toMatchObject([
      { type: 'dataBar', color: '#638ec6', negativeColor: '#112233', min: { type: 'number', value: 10 }, showValue: false },
      { type: 'iconSet', icons: 'bars5' },
      { type: 'formula' },
    ]);
    expect(list[2].format).toEqual({ italic: true });
    expect(said).toEqual(['conditional-details B1']);
  });

  it('says so of a newer half without its older one', async () => {
    const { rules: list, said } = await rules(
      '',
      `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><conditionalFormattings ${main}><conditionalFormatting><cfRule type="dataBar" id="{Z}"><dataBar><cfvo type="autoMin"/><cfvo type="autoMax"/></dataBar></cfRule><xm:sqref>D4:D9</xm:sqref></conditionalFormatting></conditionalFormattings></ext></extLst>`
    );
    expect([list, said]).toEqual([[], ['conditional-formats D4']]);
  });

  it('says which it can not have', async () => {
    const { rules: list, said } = await rules('<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1" dxfId="0"><formula>[1]X!A1</formula></cfRule><cfRule type="somethingNew" priority="2"/></conditionalFormatting>');
    expect(list).toEqual([]);
    expect(said.some((s) => s.startsWith('conditional-formats'))).toBe(true);
  });
});

describe('tables', () => {
  const table = (attrs: string, columns: string, more = '') => `<table id="1" name="T" displayName="T" ${attrs}>${more}<tableColumns count="2">${columns}</tableColumns><tableStyleInfo name="TableStyleLight9" showRowStripes="0" showFirstColumn="1"/></table>`;
  const cells = '<sheetData><row r="1"><c r="A1" t="str"><v>A</v></c><c r="B1" t="str"><v>B b</v></c></row><row r="2"><c r="A2"><v>1</v></c><c r="B2"><f>T[[#This Row],[A]]*2</f><v>2</v></c></row><row r="3"><c r="A3"><f>SUBTOTAL(109,T[A])</f><v>1</v></c></row></sheetData>';

  it('with columns, totals and styles', async () => {
    const { sheet, said } = await read({ sheets: [`${cells}<tableParts count="1"><tablePart r:id="rId1"/></tableParts>`], related: [['table', 'xl/tables/table1.xml', table('ref="A1:B3" totalsRowCount="1"', '<tableColumn id="1" name="A" totalsRowFunction="sum"/><tableColumn id="2" name="B b"/>')]] });
    expect(sheet.tables).toEqual([{ id: 'table1', name: 'T', range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } }, totalsRow: true, style: { name: 'blue', bandedRows: false, bandedColumns: false, firstColumn: true, lastColumn: false } }]);
    expect(sheet.cells['1:1'].rawValue).toBe('=[@A]*2');
    expect(said).toEqual(['table-styles']);
  });

  it('without a header row become cells', async () => {
    const { sheet, said } = await read({ sheets: [`${cells}<tableParts count="1"><tablePart r:id="rId1"/></tableParts>`], related: [['table', 'xl/tables/table1.xml', table('ref="A2:B3" headerRowCount="0"', '<tableColumn id="1" name="A"/><tableColumn id="2" name="B b"/>')]] });
    expect(sheet.tables).toBeUndefined();
    // What formulas ask of it has no answer any more: their values stay
    expect([sheet.cells['1:1'].rawValue, sheet.cells['2:0'].rawValue]).toEqual(['2', '1']);
    expect(said.sort()).toEqual(['tables', 'unsupported-formulas B2 A3']);
  });
});

describe('what Excel would take a file for damaged for', () => {
  const at = (row: number, col: number, toRow = row, toCol = col) => ({ start: { row, col }, end: { row: toRow, col: toCol } });
  const style = { name: 'blue', bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false } as const;

  it('is not written: long column names, tables with the names of rows and columns, sheets that look like cells', async () => {
    const long = `${'x'.repeat(260)}`;
    const wanted = book(
      {
        name: 'R1C1',
        cells: {
          '0:0': { rawValue: `${long}1` }, '0:1': { rawValue: `${long}2` }, '0:2': { rawValue: 'Unit\nprice' }, '0:3': { rawValue: 'Unit price2' },
          '1:0': { rawValue: '1' }, '1:1': { rawValue: '2' }, '1:2': { rawValue: '3' }, '1:3': { rawValue: '=[@[Unit price]]*2' },
          '4:0': { rawValue: `=SUM(R[${long}2])+SUM(r[Unit price])` }, '4:1': { rawValue: '=C+1' }, '4:2': { rawValue: '=ROWS(_R)' }, '4:3': { rawValue: '=SUM(R1C1!A2:B2)' },
        },
        tables: [{ id: 't', name: 'R', range: at(0, 0, 1, 3), totalsRow: false, style }],
        slicers: [{ id: 's', source: { table: 't' }, field: '=R[Unit price]', anchor: { row: 6, col: 0, dx: 0, dy: 0, width: 200, height: 200 }, columns: 1, sort: 'ascending' }],
        filter: { range: at(7, 0, 9, 0), columns: [] },
        conditionalFormats: [{ id: 'c', range: at(0, 0), condition: { type: 'text', operator: 'contains', text: long }, format: { bold: true } }, { id: 'd', range: at(0, 0), condition: { type: 'cellValue', operator: 'equal', value: long }, format: { bold: true } }],
      },
      { version: 3, names: [{ name: 'C', refersTo: '=R1C1!$A$2', sheet: 'a' }, { name: '_R', refersTo: '=R1C1!$A$1:$A$2', sheet: 'a' }] }
    );
    const { bytes, report } = await writeXlsx(wanted);
    const parts = await unpack(bytes);
    const table = parts['xl/tables/table1.xml'];
    expect(table).toContain('name="__R" displayName="__R"');
    const columns = [...table.matchAll(/<tableColumn id="\d" name="([^"]*)"/g)].map((m) => m[1]);
    expect(columns).toEqual(['x'.repeat(255), `${'x'.repeat(254)}2`, 'Unit_x000a_price', 'Unit price2']);
    expect(table).toContain('<calculatedColumnFormula xml:space="preserve">__R[[#This Row],[Unit\nprice]]*2</calculatedColumnFormula>');
    expect(parts['xl/sharedStrings.xml']).toContain(`<t>${'x'.repeat(254)}2</t>`);
    const sheet = parts['xl/worksheets/sheet1.xml'];
    expect(sheet).toContain(`SUM(__R[${'x'.repeat(254)}2])+SUM(__R[Unit\nprice])`);
    expect(sheet).toContain('<f>_C+1</f>');
    expect(sheet).toContain('<f>ROWS(_R)</f>');
    expect(sheet).toContain("<f>SUM('R1C1'!A2:B2)</f>");
    expect(sheet.match(/"x{255}"&amp;"x{5}"/g)).toHaveLength(2);
    expect(parts['xl/workbook.xml']).toContain("'R1C1'!$A$8:$A$10");
    expect(parts['xl/slicerCaches/slicerCache1.xml']).toContain('sourceName="Unit_x000a_price"');
    expect(report.map((r) => [r.code, r.cells ?? r.message])).toEqual([['renamed', expect.stringMatching(/C → _C, R → __R/)], ['long-text', ['A1:B1']]]);

    const back = (await readXlsx(bytes)).workbook.sheets[0];
    expect([back.cells['0:2'].rawValue, back.cells['1:3'].rawValue, back.tables![0].name]).toEqual(['Unit\nprice', '=[@[Unit price]]*2', '__R']);
    expect(back.cells['4:0'].rawValue).toBe(`=SUM(__R[${'x'.repeat(254)}2])+SUM(__R[Unit price])`);
    expect(back.slicers![0].field).toBe('=__R[Unit price]');
  });

  it('is not written: a sheet called History', async () => {
    const history = book({
      name: 'History',
      cells: { '0:0': { rawValue: '1' }, '0:1': { rawValue: '=History!A1+SUM(history!A1:A2)' }, '0:2': { rawValue: '="History!A1"' } },
      conditionalFormats: [{ id: 'c', range: at(0, 0), condition: { type: 'formula', formula: '=History!$A$1=1' }, format: { bold: true } }],
      charts: [{ id: 'h', type: 'line', source: '=History!$A$1:$A$2', seriesIn: 'auto', headers: 'auto', legend: 'bottom', dataLabels: false, anchor: { row: 1, col: 1, dx: 0, dy: 0, width: 300, height: 200 } }],
    }, { names: [{ name: 'Old', refersTo: '=History!$A$1', sheet: 'a' }] });
    const two = { ...history, sheets: [...history.sheets, { id: 'b', name: 'history_', rows: 5, cols: 5, cells: { '0:0': { rawValue: '=History!B1' } } }] };
    const { bytes, report } = await writeXlsx(two);
    expect(report).toMatchObject([{ code: 'renamed', message: expect.stringContaining('History → History_ 2') }]);
    const { workbook } = await readXlsx(bytes);
    expect(workbook.sheets.map((s) => s.name)).toEqual(['History_ 2', 'history_']);
    expect(workbook.sheets[0].cells).toMatchObject({ '0:1': { rawValue: "='History_ 2'!A1+SUM('History_ 2'!A1:A2)" }, '0:2': { rawValue: '="History!A1"' } });
    expect(workbook.sheets[1].cells['0:0'].rawValue).toBe("='History_ 2'!B1");
    expect(workbook.names).toMatchObject([{ name: 'Old', refersTo: "='History_ 2'!$A$1" }]);
    expect(JSON.stringify([workbook.sheets[0].conditionalFormats, workbook.sheets[0].charts])).not.toMatch(/History!/);
  });

  it('is not written: names that say where to print, and others of its own', async () => {
    const own = ['Print_Area', 'print_titles', '_FilterDatabase', 'Criteria', 'Extract', 'Database', 'Consolidate_Area', 'Sheet_Title', 'Print_Areas'];
    const { bytes, report } = await writeXlsx(book({ cells: Object.fromEntries(own.map((name, col) => [`0:${col}`, { rawValue: `=${name}+1` }])) }, { names: own.map((name, i) => ({ name, refersTo: `=One!$A$${i + 2}`, sheet: null })) }));
    expect(report).toMatchObject([{ code: 'renamed', count: 8, message: expect.stringContaining('Print_Area → _Print_Area') }]);
    const names = [...(await unpack(bytes))['xl/workbook.xml'].matchAll(/<definedName name="([^"]*)"/g)].map((m) => m[1]);
    expect(names.sort()).toEqual([...own.slice(0, 8).map((n) => `_${n}`), 'Print_Areas'].sort());
    const { workbook } = await readXlsx(bytes);
    expect(workbook.names).toHaveLength(9);
    expect(own.map((_, col) => workbook.sheets[0].cells[`0:${col}`].rawValue)).toEqual([...own.slice(0, 8).map((n) => `=_${n}+1`), '=Print_Areas+1']);
  });

  it('is not written: a number format twice', async () => {
    const custom = (code: string) => ({ numberFormat: { type: 'custom' as const, code } });
    const { bytes } = await writeXlsx(book({
      cells: Object.fromEntries(['0.000', '0.0"a"', '0.000', '0.0"b"', '0.0"a"'].map((code, col) => [`0:${col}`, { rawValue: '1', format: { ...custom(code), ...(col > 1 ? { bold: true } : {}) } }])),
      conditionalFormats: [{ id: 'c', range: at(0, 0), condition: { type: 'blanks' }, format: { bold: true } }],
    }));
    const formats = [...(await unpack(bytes))['xl/styles.xml'].matchAll(/<numFmt numFmtId="(\d+)" formatCode="([^"]*)"/g)].map((m) => [m[1], m[2]]);
    expect(formats).toEqual([['164', '0.000'], ['165', '0.0&quot;a&quot;'], ['166', '0.0&quot;b&quot;']]);
  });
});

describe('defined names', () => {
  const values = '<sheetData><row r="1"><c r="A1"><v>7</v></c><c r="B1"><f>Rate*2</f><v>14</v></c><c r="C1"><f>Twice+1</f><v>15</v></c></row></sheetData>';
  const names = (...list: string[]) => `<definedNames>${list.join('')}</definedNames>`;

  it('of one sheet are what formulas there mean, also where they stand for several cells', async () => {
    const own = '<definedName name="Rate">Sheet1!$A$1</definedName><definedName name="Rate" localSheetId="1">Sheet2!$A$1:$A$3</definedName><definedName name="Rate_2" localSheetId="0">Sheet1!$A$1:$A$2</definedName>';
    const cells = (...formulas: string[]) => `<sheetData><row r="1">${formulas.map((f) => `<c><f>${f}</f><v>1</v></c>`).join('')}</row></sheetData>`;
    const { workbook } = await read({ sheets: [cells('Rate*2', 'Sheet2!Rate*2', 'Rate_2*2'), cells('Rate*2', 'Sheet1!Rate*2')], workbook: names(own) });
    const raw = workbook.sheets.map((s) => Object.values(s.cells).map((c) => c.rawValue));
    expect(raw).toEqual([['=Rate*2', '=@Rate_2*2', '=@Rate_2_2*2'], ['=@Rate_2*2', '=Rate*2']]);
    expect(workbook.names!.map((n) => [n.name, n.refersTo])).toEqual([['Rate', '=Sheet1!$A$1'], ['Rate_2', '=Sheet2!$A$1:$A$3'], ['Rate_2_2', '=Sheet1!$A$1:$A$2']]);
  });

  it('that cannot be carried over leave the values of the formulas with them', async () => {
    const { sheet, said, workbook } = await read({
      sheets: [values],
      workbook: names('<definedName name="Rate">[1]Data!$A$1</definedName>', '<definedName name="Twice">Later*2</definedName>', '<definedName name="Later">Rate+1</definedName>', '<definedName name="Fine">Sheet1!$A$1</definedName>'),
    });
    expect([sheet.cells['0:1'].rawValue, sheet.cells['0:2'].rawValue]).toEqual(['14', '15']);
    expect(workbook.names!.map((n) => n.name)).toEqual(['Fine']);
    expect(said).toContain('unsupported-formulas B1:C1');
    expect(said.filter((s) => !s.startsWith('unsupported')).sort()).toEqual(['external-links', 'names']);
  });

  it('of a hidden sheet that is left out, and its tables, do so too', async () => {
    const table = '<table id="1" name="Stock" displayName="Stock" ref="A1:A2"><tableColumns count="1"><tableColumn id="1" name="A"/></tableColumns></table>';
    const file = await smallFile({
      sheets: [
        '<sheetData><row r="1"><c r="A1" t="str"><v>A</v></c></row><row r="2"><c r="A2"><v>5</v></c></row></sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
        '<sheetData><row r="1"><c r="A1"><f>SUM(Stock[A])</f><v>5</v></c><c r="B1"><f>Rate*2</f><v>10</v></c><c r="C1"><f>Sheet1!Own</f><v>4</v></c><c r="D1"><f>Sheet1!A2</f><v>5</v></c></row></sheetData>',
      ],
      related: [['table', 'xl/tables/table1.xml', table]],
      workbook: names('<definedName name="Rate">Sheet1!$A$2</definedName>', '<definedName name="Own" localSheetId="0">4</definedName>'),
    });
    const hidden = await changed(file, (name, text) => (name === 'xl/workbook.xml' ? text.replace('name="Sheet1"', 'name="Sheet1" state="hidden"') : text));
    const { workbook, report } = await readXlsx(hidden, { hiddenSheets: 'skip' });
    expect(Object.values(workbook.sheets[0].cells).map((c) => c.rawValue)).toEqual(['5', '10', '4', '5']);
    expect(report.find((r) => r.code === 'unsupported-formulas')).toMatchObject({ cells: ['A1:D1'], count: 4 });
  });
});

describe('pivot tables', () => {
  it('of other programs become values', async () => {
    const { raw, said } = await read({
      sheets: ['<sheetData><row r="3"><c r="A3" t="str"><v>Sum</v></c><c r="B3"><v>5</v></c></row></sheetData>'],
      related: [['pivotTable', 'xl/pivotTables/pivotTable1.xml', '<pivotTableDefinition name="PivotTable1"><location ref="A3:B9"/></pivotTableDefinition>']],
    });
    expect(raw('2:1')).toBe('5');
    expect(said).toEqual(['pivot-tables A3']);
  });

  it('of other programs leave their values to what reads them by their fields, on any sheet', async () => {
    const { raw, said, workbook } = await read({
      sheets: [
        '<sheetData><row r="3"><c r="A3" t="str"><v>Sum</v></c><c r="B3"><v>5</v></c><c r="D3"><f>GETPIVOTDATA("Sum",$A$3)</f><v>5</v></c><c r="E3"><f>Total*2</f><v>10</v></c><c r="F3"><f>B3+1</f><v>6</v></c></row></sheetData>',
        '<sheetData><row r="1"><c r="A1"><f>1+GETPIVOTDATA("Sum",Sheet1!$B$4,"a","b")</f><v>7</v></c><c r="B1"><f>GETPIVOTDATA("Sum",$A$3)</f><v>8</v></c></row></sheetData>',
      ],
      workbook: '<definedNames><definedName name="Total">GETPIVOTDATA("Sum",Sheet1!$A$3)</definedName></definedNames>',
      related: [['pivotTable', 'xl/pivotTables/pivotTable1.xml', '<pivotTableDefinition name="PivotTable1"><location ref="A3:B9"/></pivotTableDefinition>']],
    });
    expect([raw('2:3'), raw('2:4'), raw('2:5')]).toEqual(['5', '10', '=B3+1']);
    // On the other sheet, A3 is no pivot table of the file
    expect([workbook.sheets[1].cells['0:0'].rawValue, workbook.sheets[1].cells['0:1'].rawValue]).toEqual(['7', '=GETPIVOTDATA("Sum",$A$3)']);
    expect(said.sort()).toEqual(['names', 'pivot-formulas A1', 'pivot-formulas D3', 'pivot-tables A3', 'unsupported-formulas E3']);
  });

  it('of ours are formulas in the file', async () => {
    const pivots = [{ id: 'p', name: 'Pivot', cell: { row: 0, col: 3 }, style: 'none' as const }];
    const cells = { '0:0': { rawValue: 'x' }, '0:1': { rawValue: '1' }, '0:3': { rawValue: '=GROUPBY(A1:A1,B1:B1,SUM)' } };
    const workbook = book({ cells, pivots } as unknown as Partial<Workbook['sheets'][0]>);
    const { bytes } = await writeXlsx(workbook);
    expect((await unpack(bytes))['xl/worksheets/sheet1.xml']).toMatch(/<f t="array" ref="D1:E\d">_xlfn\.GROUPBY\(A1:A1,B1:B1,_xleta\.SUM\)<\/f>/);
  });
});

describe('sheets', () => {
  it('that are hidden can stay out', async () => {
    const parts = { sheets: ['<sheetData/>', '<sheetData/>'] };
    const file = await smallFile(parts);
    const hidden = await changed(file, (name, text) => (name === 'xl/workbook.xml' ? text.replace('name="Sheet2"', 'name="Sheet2" state="veryHidden"') : text));
    const shown = await readXlsx(hidden);
    expect([shown.workbook.sheets.length, shown.report.map((e) => e.code)]).toEqual([2, ['hidden-sheets']]);
    const left = await readXlsx(hidden, { hiddenSheets: 'skip' });
    expect(left.workbook.sheets.map((s) => s.name)).toEqual(['Sheet1']);
    expect(left.report).toMatchObject([{ code: 'sheets-skipped' }]);
  });
});

describe('the report', () => {
  it('names whatever is not known', async () => {
    const { report } = await read({
      sheets: ['<sheetData/><sparkles/><extLst><ext uri="{00000000-0000-0000-0000-000000000000}"><futureThing/></ext></extLst>'],
      workbook: '<novelty/>',
      related: [['http://example.com/somethingNew', 'xl/new/new1.xml', '<new/>']],
      parts: { 'xl/orphan.bin': 'x' },
    });
    const text = report.filter((e) => e.code === 'unknown').map((e) => e.message).join('\n');
    for (const name of ['sparkles', 'futureThing', 'novelty', 'xl/new/new1.xml', 'xl/orphan.bin']) expect(text).toContain(name);
    expect(report.every((e) => e.severity === 'lost')).toBe(true);
  });

  it('is in the language asked for, with cells grouped', async () => {
    const file = { sheets: ['<sheetData/><hyperlinks><hyperlink ref="A1"/><hyperlink ref="D1"/></hyperlinks>'] };
    const [en] = (await read(file)).report;
    const [tr] = (await read(file, { locale: 'tr' })).report;
    expect(en).toEqual({ code: 'hyperlinks', severity: 'lost', sheet: 'Sheet1', cells: ['A1', 'D1'], count: 2, message: '2 links were left out; their text is kept' });
    expect(tr).toEqual({ ...en, message: expect.not.stringContaining('links') });
  });

  it('tells what Excel can not have when writing', async () => {
    const cells = { '0:0': { rawValue: '=LISTEMIZ(1)' }, '0:1': { rawValue: 'x', format: { textColor: 'currentColor' } } };
    const { report } = await writeXlsx(book({ name: 'One', cells }), { functions: { LISTEMIZ: () => 1 } });
    expect(report.map((e) => e.code).sort()).toEqual(['colors', 'own-functions']);
  });
});
