import { describe, expect, it } from 'vitest';
import * as fc from 'fast-check';
import { EN_US, TR_TR, defineLocale } from '../../locale/locale.js';
import { formatNumber } from '../../types.js';
import { parseFormatCode } from '../code.js';
import { canonicalizeFormatCode, localizeFormatCode } from '../localize.js';

const { tag: _tag, formatCode: _words, ...withoutWords } = TR_TR;
const german = {
  ...withoutWords,
  formatCode: {
    year: 'j', month: 'M', day: 'T', hour: 'h', minute: 'm', second: 's', general: 'Standard', dayPeriod: 'AM/PM', colors: { Red: 'Rot', Color: 'Farbe' },
  },
};

const PAIRS: [canonical: string, turkish: string][] = [
  ['#,##0.00', '#.##0,00'],
  ['0.0,,', '0,0..'],
  ['General', 'Genel'],
  ['yyyy-mm-dd', 'yyyy-aa-gg'],
  ['dd.mm.yyyy hh:mm:ss.0', 'gg.aa.yyyy ss:dd:nn,0'],
  ['[h]:mm AM/PM', '[s]:dd ÖÖ/ÖS'],
  ['[Red][>=1.5]0.0;[Color 3]0', '[Kırmızı][>=1,5]0,0;[Renk 3]0'],
  ['0.00" kg.m"', '0,00" kg.m"'],
  ['#,##0.00 [$€-407]', '#.##0,00 [$€-407]'],
  ['0;0;0;@', '0;0;0;@'],
];

describe('format codes in a locale', () => {
  it.each(PAIRS)('%s is %s in Turkish', (canonical, turkish) => {
    expect(localizeFormatCode(canonical, TR_TR)).toBe(turkish);
    expect(canonicalizeFormatCode(turkish, TR_TR)).toEqual({ code: canonical, problem: null });
  });

  it('keeps unquoted text that would mean something else on the other side', () => {
    // `a` is a month in Turkish, `T` and `Z` are text in both
    expect(localizeFormatCode('0 a', TR_TR)).toBe('0 \\a');
    expect(localizeFormatCode('yyyy-mm-ddThh:mmZ', TR_TR)).toBe('yyyy-aa-ggTss:ddZ');
    expect(canonicalizeFormatCode('0 h', TR_TR).code).toBe('0 \\h');
    expect(canonicalizeFormatCode('gg.aa', TR_TR).code).toBe('dd.mm');
  });

  it('says where a typed code is wrong, and leaves it as it is', () => {
    expect(canonicalizeFormatCode('#.##0,00"', TR_TR)).toEqual({ code: '#.##0,00"', problem: { reason: 'quote', position: 8 } });
    expect(canonicalizeFormatCode('[Rouge]0', TR_TR).problem).toEqual({ reason: 'unknown-bracket', position: 0 });
    expect(canonicalizeFormatCode('0"', EN_US).problem).toEqual({ reason: 'quote', position: 1 });
  });

  it('is as it is stored in English', () => {
    for (const [canonical] of PAIRS) {
      expect(localizeFormatCode(canonical, EN_US)).toBe(canonical);
      expect(canonicalizeFormatCode(canonical, EN_US)).toEqual({ code: canonical, problem: null });
    }
  });

  it('shows the same after there and back', () => {
    const pieces = ['0', '#,##0', '.00', '%', 'E+00', ';', '[Red]', '[<5.5]', 'yyyy', 'mm', 'dd', 'hh', ':mm', ':ss', 'AM/PM', ' ', '-', '/', '.', 'T', 'a', 'n', 'ö', '"d.m"', '\\y', '_)', '* ', '@', 'General', 'e', 'b'];
    const de = defineLocale('x-german', german);
    fc.assert(
      fc.property(fc.array(fc.constantFrom(...pieces), { maxLength: 12 }).map((p) => p.join('')), fc.constantFrom(TR_TR, de), (code, locale) => {
        fc.pre(parseFormatCode(code) !== null);
        const there = localizeFormatCode(code, locale);
        const { code: back, problem } = canonicalizeFormatCode(there, locale);
        expect(problem, there).toBeNull();
        for (const value of [45000.7654, -3.25, 0]) {
          expect(formatNumber(value, { type: 'custom', code: back }), `${code} ${there} ${back}`).toBe(formatNumber(value, { type: 'custom', code }));
        }
      }),
      { numRuns: 5000 }
    );
  });

  it('uses the English words in a locale that gives none', () => {
    const plain = defineLocale('x-plain', withoutWords);
    expect(localizeFormatCode('dd/mm/yyyy #,##0', plain)).toBe('dd/mm/yyyy #,##0');
    expect(localizeFormatCode('#,##0.0 AM/PM', plain)).toBe('#,##0.0 AM/PM');
    expect(localizeFormatCode('#,##0.0;[Red]0', plain)).toBe('#.##0,0;[Red]0');
  });
});
