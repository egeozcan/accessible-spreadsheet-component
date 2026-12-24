// @vitest-environment jsdom
import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { BORDER_STYLES } from '../../formats/borders.js';
import type { BorderSide, CellFormat } from '../../types.js';
import { classRules, formatToStyle, sanitizeFormat, styleToFormat } from '../clipboard-format.js';
import { ClipboardManager } from '../clipboard-manager.js';

const EXCEL = `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><style><!--
table {mso-displayed-decimal-separator:"\\."; mso-displayed-thousand-separator:"\\,";}
td {mso-style-parent:style0; padding-top:1px; color:black; font-size:11.0pt; font-weight:400; font-family:Aptos, sans-serif; mso-number-format:General; text-align:general; vertical-align:bottom; border:none; white-space:nowrap;}
.xl65 {mso-number-format:"\\0022$\\0022\\#\\,\\#\\#0\\.00";}
.xl66 {mso-number-format:"0\\.0\\0022 \\; kg\\0022\\;\\[Red\\]\\-0\\.0"; border:.5pt solid windowtext;}
.xl67 {mso-number-format:Percent; background:yellow; mso-pattern:black none; border-top:1.0pt solid #FF0000; border-right:none; border-bottom:1.5pt solid windowtext; border-left:.5pt hairline windowtext;}
.xl68 {font-weight:700; font-size:14.0pt; font-family:"Times New Roman", serif; mso-font-charset:0; text-align:left; padding-left:18px; mso-char-indent-count:2;}
.xl69 {border-top:2.0pt double windowtext; border-right:1.0pt dot-dash windowtext; border-bottom:.5pt dotted windowtext; border-left:1.0pt dashed windowtext;}
--></style></head><body><table>
<tr><td class=xl65>$5.00</td><td class=xl66>1.0 ; kg</td><td class=xl67>50.00%</td></tr>
<tr><td class=xl68>a</td><td class=xl69>b</td><td>c</td></tr></table></body></html>`;

describe('formats on the clipboard', () => {
  it('reads those of Excel from its style sheet, without its standard cell', () => {
    const rows = new ClipboardManager().parseHTMLTableWithFormat(EXCEL)!;
    expect(rows.map((row) => row.map((cell) => cell.format))).toEqual([
      [
        { numberFormat: { type: 'currency', decimals: 2, currencySymbol: '$' } },
        {
          numberFormat: { type: 'custom', code: '0.0" ; kg";[Red]-0.0' },
          borders: { top: { style: 'thin' }, right: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' } },
        },
        {
          backgroundColor: 'yellow',
          numberFormat: { type: 'percent', decimals: 2 },
          borders: { top: { style: 'medium', color: '#FF0000' }, bottom: { style: 'thick' }, left: { style: 'hair' } },
        },
      ],
      [
        { bold: true, fontSize: 19, fontFamily: 'Times New Roman', textAlign: 'left', indent: 2 },
        { borders: { top: { style: 'double' }, right: { style: 'dashed' }, bottom: { style: 'dotted' }, left: { style: 'dashed' } } },
        undefined,
      ],
    ]);
  });

  it('leaves out a font that every cell has in its own style, as browsers write the default of the page', () => {
    const table = (...fonts: string[]) =>
      new ClipboardManager()
        .parseHTMLTableWithFormat(`<table><tr>${fonts.map((font) => `<td style="font-family: ${font}">x</td>`).join('')}</tr></table>`)![0]
        .map((cell) => cell.format?.fontFamily);
    expect(table('Aptos', 'Aptos', 'Aptos')).toEqual([undefined, undefined, undefined]);
    expect(table('Aptos', 'Georgia')).toEqual(['Aptos', 'Georgia']);
    expect(table('Georgia')).toEqual(['Georgia']);
  });

  it('writes fonts, indents, lines and number formats for other programs', () => {
    expect(formatToStyle({ fontFamily: 'Georgia', indent: 2 })).toBe('font-family: Georgia; padding-left: 18px; mso-char-indent-count: 2');
    expect(formatToStyle({ borders: { top: { style: 'thin' }, left: { style: 'double', color: '#ff0000' } } })).toBe(
      'border-top: 1px solid windowtext; border-left: 3px double #ff0000'
    );
    expect(formatToStyle({ numberFormat: { type: 'custom', code: '0.0" kg";@' } })).toBe('mso-number-format: "0\\.0\\0022\\ kg\\0022\\;\\@"');
    expect(formatToStyle({ numberFormat: { type: 'percent', decimals: 1 } })).toBe('mso-number-format: "0\\.0%"'.replace('%', '\\%'));
  });

  it('reads back what it writes', () => {
    const edge = fc.record({ style: fc.constantFrom(...BORDER_STYLES.filter((style) => style !== 'hair')), color: fc.constantFrom('#112233', 'red') });
    const sides = fc.dictionary(fc.constantFrom<BorderSide>('top', 'right', 'bottom', 'left'), edge, { minKeys: 1 });
    const code = fc.constantFrom('0.0" kg"', '#,##0;[Red]-#,##0', '[>=1000]0.0,"k";0', 'd mmmm yyyy', '# ?/?', '_-* #,##0.00_-', '"a;b}"0', '\\"0');
    const format = fc.record(
      {
        bold: fc.constant(true),
        textColor: fc.constantFrom('#010203', 'rgb(1, 2, 3)'),
        fontFamily: fc.constantFrom('Georgia', 'Courier New'),
        fontSize: fc.integer({ min: 1, max: 200 }),
        indent: fc.integer({ min: 1, max: 15 }),
        borders: sides,
        numberFormat: code.map((c) => ({ type: 'custom' as const, code: c })),
      },
      { requiredKeys: ['bold'] }
    );
    fc.assert(
      fc.property(format, (f) => {
        expect(styleToFormat(formatToStyle(f as CellFormat))).toEqual(f);
        expect(sanitizeFormat(JSON.parse(JSON.stringify(f)))).toEqual(f);
      })
    );
  });

  it('is left with nothing by what is no format', () => {
    expect(
      sanitizeFormat({
        fontFamily: 'x; background: url(evil)', indent: 99, borders: { top: { style: 'wavy' }, left: { style: 'thin', color: 'red;}' }, constructor: { style: 'thin' } },
      })
    ).toEqual({ borders: { left: { style: 'thin' } } });
    expect(sanitizeFormat({ borders: [], indent: 1.5, fontFamily: 7 })).toBeUndefined();
    expect(styleToFormat('mso-number-format: "[Red"; font-family: inherit; background: url(x.png); border: none; color: windowtext; font-size: 2em')).toBeUndefined();
  });

  it('reads rules for classes only, and braces in quotes', () => {
    expect([...classRules('td {color: red} .a {mso-number-format:"\\;}x"; color:blue} .a{font-weight:700}')]).toEqual([
      ['a', 'mso-number-format:"\\;}x"; color:blue;font-weight:700;'],
    ]);
  });

  it('reads a long text that is no style in no time', () => {
    const start = performance.now();
    for (const text of ['a:"', '\\', '.a{', '.a{"', 'a', '"', ' ', '.a', '.', '}']) {
      styleToFormat(text.repeat(200_000));
      classRules(text.repeat(200_000));
      classRules(`${text.repeat(200_000)}{}`);
    }
    expect(performance.now() - start).toBeLessThan(2000);
  });
});
