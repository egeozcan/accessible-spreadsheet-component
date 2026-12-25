// @vitest-environment jsdom
import fc from 'fast-check';
import { describe, expect, it, vi } from 'vitest';
import { BORDER_STYLES } from '../../formats/borders.js';
import type { BorderSide, CellFormat } from '../../types.js';
import { expectLinear } from '../../__tests__/growth.js';
import { classRules, formatToStyle, sanitizeFormat, styleReader, styleToFormat, takeStyles } from '../clipboard-format.js';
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

  it('reads styles made to take long in the time their length takes', () => {
    const values = [
      (n: number) => `font-size:${'1'.repeat(n)}x`,
      (n: number) => `border:${'1'.repeat(n)}x`,
      (n: number) => `border:${'a('.repeat(n)}`,
      (n: number) => `border:${'rgb(1,'.repeat(n)}`,
      (n: number) => `mso-number-format:"${'\\0022'.repeat(n)}`,
      (n: number) => `font-family:${'a '.repeat(n)};color:${'#'.repeat(n)};background:rgb(${'1'.repeat(n)}`,
    ];
    for (const value of values) {
      // Any number of cells, each with the same class or a style of its own
      expectLinear((n) => {
        const read = styleReader(`.a{${value(n)}}`);
        for (let i = 0; i < 200; i++) read(['a', 'a', 'a'], `width:${i}px;${value(20)}`);
      });
      expectLinear((n) => void styleReader('')([], value(n)));
    }
  });

  it('works a style out once, and gives each cell a format of its own', () => {
    const read = styleReader('.a{font-weight:700;border:1px solid} .b{font-style:italic}');
    const first = read(['a'], '')!;
    expect(first).toEqual({ bold: true, borders: { top: { style: 'thin' }, right: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' } } });
    delete first.bold;
    expect(read(['a'], '')!.bold).toBe(true);
    expect(read(['a', 'b'], 'font-weight:400')).toMatchObject({ italic: true, borders: first.borders });
    expect(read(['toString', 'c'], '')).toBeUndefined();
  });

  it('reads no more of a table than there is room for', () => {
    const table = (rows: string) => new ClipboardManager().parseHTMLTableWithFormat(`<table>${rows}</table>`, false, undefined, [], { rows: 30, cols: 4 })!;
    expect(table('<tr><td colspan=1000>a<td>b</tr><tr><td>c<td>d<td>e<td>f<td>g</tr>').map((row) => row.map((cell) => cell.value))).toEqual([
      ['a', '', '', ''],
      ['c', 'd', 'e', 'f'],
    ]);
    const hostile = table('<tr><td colspan=1000 rowspan=65534>x</tr>'.repeat(3000));
    expect(hostile.length).toBe(30);
    expect(Math.max(...hostile.map((row) => row.length))).toBe(4);
  });

  it('reads what a paste event brought within the same limits as the clipboard', async () => {
    const html = `<style>.a{width:${'1'.repeat(20_000)}x;font-weight:700}</style><table>${'<tr><td class=a>1<td>2<td>3'.repeat(200)}</table>`;
    const refused = { read: () => Promise.reject(new Error('no')), readText: () => Promise.reject(new Error('no')) };
    const item = { types: ['text/html'], getType: async () => ({ text: async () => html }) };
    const paste = async (clipboard: object, given: ClipboardManager['given']) => {
      vi.stubGlobal('navigator', { clipboard });
      const manager = new ClipboardManager();
      const parsed = vi.spyOn(manager, 'parseHTMLTableWithFormat');
      manager.given = given;
      const updates = await manager.paste(1, 1, 5, 3);
      const rows = parsed.mock.results[0].value as unknown[][];
      return { updates, read: [rows.length, rows[0].length] };
    };
    try {
      const event = await paste(refused, { html, text: '1' });
      expect(event.updates).toHaveLength(8);
      expect(event.read).toEqual([5, 2]);
      expect(event).toEqual(await paste({ ...refused, read: async () => [item] }, null));
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it('takes the text of a cell in the time its length takes', () => {
    const read = (html: string) => new ClipboardManager().parseHTMLTableWithFormat(`<table><tr><td>${html}</table>`)![0][0].value;
    expect(read('a \t\n  b  c<br> d')).toBe('a b  c\nd');
    expectLinear((n) => void read(`a${'\t'.repeat(n)}b${' '.repeat(n)}c`));
  });
});

describe('takeStyles()', () => {
  it.each([
    ['one', 'a<style>.x{}</style>b', 'a b', '.x{}'],
    ['two, written differently', '<STYLE type="a>b">.x{}</Style >b<style\n>.y{}</style/>c', ' b c', 'b">.x{}\n.y{}'],
    ['one inside of a tag', '<sty<style></style>le>.a{}', '<sty le>.a{}', ''],
    ['one that is not closed', '<table><style>.a{<style>.b{', '<table> >.a{ >.b{', ''],
    ['a tag that is not closed', 'a<style', 'a<style', ''],
    ['an end that is not closed', 'a<style>.a{}</style ', 'a ', '.a{}'],
    ['something else', '<styles><stylesheet></styles>', '<styles><stylesheet></styles>', ''],
  ])('%s', (_what, html, rest, css) => {
    expect(takeStyles(html)).toEqual({ rest, css });
  });

  it('takes the time the text takes', () => {
    for (const unit of ['<style', '<style ', '<style>', '<style></style>', '<style></style ', '</style>']) expectLinear((n) => void takeStyles(unit.repeat(n)));
  });
});
