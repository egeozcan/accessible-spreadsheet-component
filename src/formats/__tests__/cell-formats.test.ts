import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { DEFAULT_LOCALIZATION, resolveLocalization } from '../../i18n/messages.js';
import type { BorderEdge, CellBorders, CellFormat, NumberFormatOptions } from '../../types.js';
import { BORDER_STYLES, RANGE_EDGES, type RangeBorderChange, bordersOfRange, changeRangeBorders, mergeBorders, presetEdges } from '../borders.js';
import { CURRENCY_SYMBOLS, DATE_CODES, FORMAT_CATEGORIES, FRACTION_CODES, type FormatChoice, NEGATIVE_STYLES, TIME_CODES, choiceOfFormat, codeOfChoice, formatOfChoice } from '../categories.js';
import { colorWord } from '../color-words.js';
import { parseColor } from '../contrast.js';
import { describeFormat } from '../describe.js';
import { mergeFormat, summarizeFormats } from '../merge.js';
import { formatCodeOf } from '../options.js';

const thin: BorderEdge = { style: 'thin' };
const thick: BorderEdge = { style: 'thick', color: '#ff0000' };

describe('mergeFormat', () => {
  it('changes what is named, removes what is undefined and keeps the rest', () => {
    expect(mergeFormat({ bold: true, textColor: 'red' }, { textColor: undefined, italic: true })).toEqual({ bold: true, italic: true });
    expect(mergeFormat({ bold: true }, { bold: undefined })).toBeUndefined();
    expect(mergeFormat(undefined, { bold: false })).toEqual({ bold: false });
  });

  it('merges borders side by side; null removes one or all', () => {
    const format: CellFormat = { bold: true, borders: { top: thin, left: thin } };
    expect(mergeFormat(format, { borders: { bottom: thick, top: null } })).toEqual({ bold: true, borders: { left: thin, bottom: thick } });
    expect(mergeFormat(format, { borders: null })).toEqual({ bold: true });
    expect(mergeFormat({ borders: { top: thin } }, { borders: { top: null } })).toBeUndefined();
    expect(format.borders).toEqual({ top: thin, left: thin });
  });
});

describe('summarizeFormats', () => {
  it('has what all have, and names what they differ in', () => {
    const { shared, mixed } = summarizeFormats([{ bold: true, fontSize: 12, borders: { top: thin } }, { bold: true, borders: { top: { style: 'thin' } } }]);
    expect(shared).toEqual({ bold: true, borders: { top: thin } });
    expect([...mixed]).toEqual(['fontSize']);
  });

  it('a toggle that is off is one that is not set; a difference stays one', () => {
    expect(summarizeFormats([{ bold: false }, undefined]).mixed.size).toBe(0);
    const { shared, mixed } = summarizeFormats([{ bold: true }, undefined, { bold: true }]);
    expect(shared).toEqual({});
    expect([...mixed]).toEqual(['bold']);
    expect(summarizeFormats([]).shared).toEqual({});
  });
});

describe('the lines of a range', () => {
  const range = { start: { row: 1, col: 1 }, end: { row: 2, col: 3 } };
  const size = { rows: 5, cols: 6 };
  const applied = (changes: Map<string, unknown>, before: Array<[number, number, CellBorders]> = []) => {
    const cells = new Map(before.map(([r, c, b]) => [`${r}:${c}`, b]));
    for (const [key, change] of changes) cells.set(key, mergeBorders(cells.get(key), change as never) ?? {});
    return [...cells].map(([key, b]) => [...key.split(':').map(Number), b] as unknown as [number, number, CellBorders]);
  };
  const none = Object.fromEntries(RANGE_EDGES.map((e) => [e, null]));

  it('reads back what was drawn, and nothing after "none", whatever was there', () => {
    const edge = fc.record({ style: fc.constantFrom(...BORDER_STYLES), color: fc.constantFrom('#112233', '#ffffff') });
    const edges = fc.record(Object.fromEntries(RANGE_EDGES.map((e) => [e, fc.option(edge)]))) as fc.Arbitrary<RangeBorderChange>;
    fc.assert(
      fc.property(edges, edges, (first, second) => {
        const once = applied(changeRangeBorders(range, first, size));
        expect(bordersOfRange(range, once)).toEqual(first);
        const twice = applied(changeRangeBorders(range, second, size), once);
        expect(bordersOfRange(range, twice)).toEqual(second);
        expect(bordersOfRange(range, applied(changeRangeBorders(range, presetEdges('none', null), size), twice))).toEqual(none);
      })
    );
  });

  it('is mixed where only some cells have a line, or have others', () => {
    expect(bordersOfRange(range, [[1, 1, { top: thin }]]).top).toBe('mixed');
    expect(bordersOfRange(range, [[1, 1, { top: thin }], [1, 2, { top: thin }], [1, 3, { top: thick }]]).top).toBe('mixed');
    // A line stored on the cell across it is the same line
    expect(bordersOfRange(range, [[0, 1, { bottom: thin }], [1, 2, { top: thin }], [0, 3, { bottom: thin }]]).top).toEqual(thin);
    expect(bordersOfRange(range, [[4, 4, { top: thin, left: thin }]])).toEqual(none);
  });

  it('presets name the lines they set', () => {
    expect(presetEdges('outline', thin)).toEqual({ top: thin, bottom: thin, left: thin, right: thin });
    expect(presetEdges('inside', thin)).toEqual({ insideHorizontal: thin, insideVertical: thin });
    expect(Object.keys(presetEdges('all', thin))).toEqual([...RANGE_EDGES]);
    expect(presetEdges('bottom', thick)).toEqual({ bottom: thick });
    expect(presetEdges('none', thick)).toEqual(none);
  });
});

describe('number format categories', () => {
  it('finds the choice again that made a format', () => {
    const choice = fc.record({
      category: fc.constantFrom('number', 'currency', 'accounting', 'percent', 'scientific', 'text', 'date', 'time', 'fraction'),
      decimals: fc.nat(6),
      thousands: fc.boolean(),
      symbol: fc.constantFrom(...CURRENCY_SYMBOLS),
      negatives: fc.constantFrom(...NEGATIVE_STYLES),
      n: fc.nat(100),
    });
    fc.assert(
      fc.property(choice, ({ n, ...picked }) => {
        const codes = { date: DATE_CODES, time: TIME_CODES, fraction: FRACTION_CODES }[picked.category as 'date'] ?? [''];
        const made: FormatChoice = { ...picked, code: codes[n % codes.length] } as FormatChoice;
        const format = formatOfChoice(made);
        expect(format).not.toBeNull();
        const found = choiceOfFormat(format!);
        expect(found.category).toBe(made.category);
        expect(codeOfChoice(found)).toBe(codeOfChoice(made));
      })
    );
  });

  it.each<[NumberFormatOptions | undefined, string]>([
    [undefined, 'general'],
    [{ type: 'number', decimals: 1 }, 'number'],
    [{ type: 'currency', currencySymbol: 'TL', decimals: 2 }, 'currency'],
    [{ type: 'percent', decimals: 0 }, 'percent'],
    [{ type: 'date', datePattern: 'DD/MM/YYYY' }, 'date'],
    [{ type: 'date', datePattern: 'HH:mm' }, 'time'],
    [{ type: 'custom', code: '0.0"kg"' }, 'custom'],
    [{ type: 'custom', code: '# ?/7' }, 'custom'],
  ])('%j is in %s', (format, category) => {
    const choice = choiceOfFormat(format);
    expect(choice.category).toBe(category);
    if (format) expect(formatCodeOf(formatOfChoice(choice)!)).toBe(formatCodeOf(format));
  });

  it('every category makes a code that can be read', () => {
    for (const category of FORMAT_CATEGORIES) {
      expect(formatOfChoice({ category, decimals: 99, thousands: true, symbol: '', negatives: 'red-brackets', code: 'yyyy' })).not.toBeNull();
    }
  });
});

describe('formats in words', () => {
  it.each([
    ['#c00000', 'red', 'dark'], ['#ff0000', 'red', undefined], ['#ffc7ce', 'red', 'light'], ['#00ff00', 'green', undefined], ['#008000', 'green', undefined],
    ['#1a73e8', 'blue', undefined], ['#000', 'black', undefined], ['#fff', 'white', undefined], ['#808080', 'gray', undefined], ['#7f3f00', 'brown', undefined],
    ['#ffff00', 'yellow', undefined], ['#ffa500', 'orange', undefined], ['#800080', 'purple', 'dark'],
  ])('%s is %s (%s)', (color, word, shade) => {
    expect(colorWord(color)).toEqual(shade ? { word, shade } : { word });
  });

  it('a color that is not one has no word', () => {
    expect(colorWord('var(--x)')).toBeNull();
  });

  it('reads the colors browsers compute from color-mix()', () => {
    expect(parseColor('color(srgb 1 0.5 0)')).toEqual([255, 128, 0]);
    expect(parseColor('color(srgb 0.1 0.2 0.3 / 0.5)')).toEqual([26, 51, 77]);
    expect(parseColor('color(display-p3 1 0 0)')).toBeNull();
  });

  it('says a format as the plan has it', () => {
    const format: CellFormat = { bold: true, textColor: '#ff0000', borders: { bottom: { style: 'thick' } }, numberFormat: { type: 'percent', decimals: 2 } };
    expect(describeFormat(format, DEFAULT_LOCALIZATION).join(', ')).toBe('bold, red text, bottom border thick, format 0.00%');
    expect(describeFormat(format, resolveLocalization('tr')).join(', ')).toBe('kalın, metin rengi kırmızı, alt kenarlık kalın, biçim 0,00%');
    const all = { top: thick, right: thick, bottom: thick, left: thick };
    expect(describeFormat({ borders: all }, DEFAULT_LOCALIZATION)).toEqual(['borders thick red']);
    expect(describeFormat(undefined, DEFAULT_LOCALIZATION)).toEqual([]);
  });
});
