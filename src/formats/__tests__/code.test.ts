import { describe, expect, it } from 'vitest';
import * as fc from 'fast-check';
import { type ParsedFormat, formatCodeProblem, parseFormatCode, readFormatCode } from '../code.js';
import { renderNumber, renderText } from '../render.js';

const kinds = (code: string) => parseFormatCode(code)?.numbers.map((s) => s.kind);
const printed = (parsed: ParsedFormat) =>
  [...parsed.numbers, ...(parsed.text ? [parsed.text] : [])].map((s) => s.tokens.map((t) => t.raw).join('')).join(';');

describe('parseFormatCode', () => {
  it('tells what each section is', () => {
    expect(kinds('0;(0);"-";@')).toEqual(['number', 'number', 'literal']);
    expect(kinds('General;[Red]-General')).toEqual(['general', 'general']);
    expect(kinds('0.00E+00')).toEqual(['scientific']);
    expect(kinds('# ?/?')).toEqual(['fraction']);
    expect(kinds('d/m/yyyy;@')).toEqual(['date']);
    expect(kinds('@')).toEqual([]);
    expect(parseFormatCode('0;"t: "@')?.text?.kind).toBe('text');
    expect(parseFormatCode('0;0;0;')?.text?.kind).toBe('literal');
  });

  it('reads colors, conditions, languages, scaling', () => {
    const [first, second] = parseFormatCode('[Red][<=-1.5]#,##0.0,,;[color10][$€-407]0%')!.numbers;
    expect(first).toMatchObject({ color: { name: 'Red', css: '#ff0000' }, condition: { op: '<=', value: -1.5 }, group: true, shift: -6 });
    expect(second).toMatchObject({ color: { name: 'Color 10', css: '#008000' }, language: 'de', group: false, shift: 2 });
  });

  it('takes m for minutes after hours and before seconds, for months elsewhere', () => {
    const units = (code: string) => parseFormatCode(code)!.numbers[0].tokens.flatMap((t) => (t.t === 'date' ? [t.unit] : []));
    expect(units('m/d/yy h:mm')).toEqual(['month', 'day', 'year', 'hour', 'minute']);
    expect(units('mm:ss')).toEqual(['minute', 'second']);
    expect(units('[h] "h" m')).toEqual(['hour', 'minute']);
    expect(units('h:mmm')).toEqual(['hour', 'month']);
    expect(units('h AM/PM mm')).toEqual(['hour', 'minute']);
    expect(units('d m')).toEqual(['day', 'month']);
  });

  it('gives the same object for the same code', () => {
    expect(parseFormatCode('0.000')).toBe(parseFormatCode('0.000'));
  });

  it.each([
    ['0"kg', 'quote', 1],
    ['0[Red', 'bracket', 1],
    ['0\\', 'escape', 1],
    ['0_', 'escape', 1],
    ['0[Rad]', 'unknown-bracket', 1],
    ['[Color 57]0', 'unknown-bracket', 0],
    ['0;0;[>1]0', 'condition', 4],
    ['[>1][<3]0', 'condition', 4],
    ['#.##0,00', 'comma', 5],
    ['0 kg', 'mixed', 0],
    ['0 @', 'mixed', 2],
    ['General0', 'mixed', 0],
    ['ss.0000', 'mixed', 6],
    ['0;0;0;@;0', 'sections', 7],
    ['@;0', 'text-section', 0],
    ['0'.repeat(256), 'too-long', 255],
  ])('says what is wrong with %s', (code, reason, position) => {
    const problem = formatCodeProblem(code);
    expect(problem).toEqual({ reason, position });
    expect(parseFormatCode(code)).toBeNull();
  });

  it('asks for quotes around a word in a date code only', () => {
    expect(formatCodeProblem('yyyy tok')).toEqual({ reason: 'word', position: 5 });
    expect(formatCodeProblem('0 lux')).toBeNull();
    expect(formatCodeProblem('yyyy-mm-ddThh:mm:ssZ')).toBeNull();
  });
});

/** Codes made of the pieces that mean something, in any order. */
const pieces = [
  '0', '#', '?', '.', ',', '%', 'E+', 'E-', 'e+', '/', '@', 'General', '"a;b"', '"', '\\-', '\\', '_)', '_', '* ', '*', ';', '[Red]', '[Color 3]', '[>5]', '[<=-2.5]',
  '[h]', '[mm]', '[ss]', '[$€-407]', '[$-41F]', '[', ']', 'd', 'dddd', 'm', 'mmm', 'mmmmm', 'yy', 'yyyy', 'h', 'hh', 's', 'ss', '.000', 'AM/PM', 'a/p', 'e', 'b', 'g', '-', ' ', '(', ')',
  ':', '100', '16', '#,##0', '# ?/?', 'x', 'ı', '😀',
];
const codes = fc.oneof(fc.array(fc.constantFrom(...pieces), { maxLength: 24 }).map((p) => p.join('')), fc.string({ maxLength: 40 }), fc.fullUnicodeString({ maxLength: 40 }));
const numbers = fc.oneof(fc.double(), fc.integer(), fc.double({ min: -100_000, max: 3_000_000, noNaN: true }), fc.constantFrom(0, -0, 1e300, -5e-324, 0.5, 1e21));

describe('any code', () => {
  it('is read or refused, prints back, and renders every number and text', () => {
    fc.assert(
      fc.property(codes, numbers, fc.string(), (code, value, text) => {
        const parsed = readFormatCode(code);
        if ('reason' in parsed) {
          expect(parsed.position).toBeGreaterThanOrEqual(0);
          expect(parsed.position).toBeLessThan(Math.max(1, code.length));
          return;
        }
        expect(printed(parsed)).toBe(code);
        const shown = renderNumber(value, parsed);
        expect(typeof shown.text).toBe('string');
        if (Number.isFinite(value) && !/[Nu]/.test(code)) expect(shown.text).not.toMatch(/NaN|undefined|null/);
        if (shown.fill) expect(shown.fill.at).toBeLessThanOrEqual(shown.text.length);
        expect(typeof renderText(text, parsed).text).toBe('string');
      }),
      { numRuns: 20_000 }
    );
  });

  it('is read quickly at its longest', () => {
    const start = performance.now();
    for (const piece of pieces) {
      const code = piece.repeat(255).slice(0, 255);
      const parsed = readFormatCode(code);
      if (!('reason' in parsed)) renderNumber(12345.678, parsed);
    }
    expect(performance.now() - start).toBeLessThan(2000);
  });
});
