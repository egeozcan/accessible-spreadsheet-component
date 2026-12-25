// @vitest-environment node
import { describe, it, expect } from 'vitest';
import { FormulaEngine, RangeValue } from '../formula-engine.js';
import { HeadlessWorkbook } from '../headless.js';
import { calcConventions } from '../values.js';
import { parseWorkbook, type Workbook } from '../workbook.js';
import { applyOperations } from '../../collab/apply.js';
import { type CellData, type GridData, cellKey, dateToSerial, refToCoord } from '../../types.js';

const key = (ref: string): string => {
  const { row, col } = refToCoord(ref);
  return cellKey(row, col);
};

function makeData(entries: Record<string, string>): GridData {
  const data: GridData = new Map();
  for (const [ref, raw] of Object.entries(entries)) data.set(key(ref), { rawValue: raw, displayValue: '', type: 'text' });
  return data;
}

function plain(value: unknown): unknown {
  if (value instanceof RangeValue) return Array.from({ length: value.rows }, (_, r) => value.getRow(r).map(plain));
  return value === undefined ? null : value;
}

const tr = () => new FormulaEngine({ calcLocale: 'tr-TR' });
const en = () => new FormulaEngine();
const valueIn = (engine: FormulaEngine) => (formula: string) => plain(engine.evaluateValue(formula));

const serial = (y: number, m: number, d: number) => dateToSerial(y, m - 1, d);

describe('calcLocale on the engine', () => {
  it('is en-US unless given, and resolves the tag', () => {
    expect(en().calcLocale).toBe('en-US');
    expect(tr().calcLocale).toBe('tr-TR');
    expect(new FormulaEngine({ calcLocale: 'tr' }).calcLocale).toBe('tr-TR');
    expect(new FormulaEngine({ calcLocale: 'xx-YY' }).calcLocale).toBe('en-US');
  });

  it('setCalcLocale drops every cached result, so the next recalculation computes in the new locale', () => {
    const engine = en();
    const data = makeData({ A1: '1.5', B1: '="x"&A1', C1: '=UPPER("istanbul")' });
    engine.setData(data);
    engine.recalculate();
    expect(engine.resultFor(key('B1'), '="x"&A1').displayValue).toBe('x1.5');

    engine.setCalcLocale('tr-TR');
    expect(engine.calcLocale).toBe('tr-TR');
    // Nothing cached survives: even a read before the recalculation computes afresh
    expect(engine.resultFor(key('B1'), '="x"&A1').displayValue).toBe('x1,5');
    const changed = engine.recalculate();
    expect(changed).toEqual(new Set([key('B1'), key('C1')]));
    expect(engine.cellValue(key('C1'))).toBe('İSTANBUL');
    // recalculateAffected after a change of locale still recomputes everything
    engine.setCalcLocale('en-US');
    engine.recalculateAffected([key('A1')]);
    expect(engine.cellValue(key('B1'))).toBe('x1.5');
    expect(engine.cellValue(key('C1'))).toBe('ISTANBUL');
  });

  it('a literal stays canonical in every locale (stored values are en-US)', () => {
    const engine = tr();
    engine.setData(makeData({ A1: '1.5', A2: '1,5', A3: '=A1*2', A4: '=A2&""' }));
    engine.recalculate();
    expect(engine.cellValue(key('A1'))).toBe(1.5);
    expect(engine.cellValue(key('A2'))).toBe('1,5');
    expect(engine.cellValue(key('A3'))).toBe(3);
    // A number result's display value is canonical; only text a formula builds is Turkish
    expect(engine.resultFor(key('A3'), '=A1*2').displayValue).toBe('3');
    expect(engine.evaluate('=A1').displayValue).toBe('1.5');
    expect(engine.evaluate('={{1.5;2}}').displayValue).toBe('1.5, 2');
  });
});

describe('Phase A: casing', () => {
  it('UPPER, LOWER and PROPER use Turkish casing in tr', () => {
    const t = valueIn(tr());
    expect(t('=UPPER("istanbul")')).toBe('İSTANBUL');
    expect(t('=UPPER("ırmak")')).toBe('IRMAK');
    expect(t('=LOWER("IŞIK")')).toBe('ışık');
    expect(t('=LOWER("İZMİR")')).toBe('izmir');
    expect(t('=PROPER("istanbul ırmak İZMİR")')).toBe('İstanbul Irmak İzmir');
  });

  it('and the locale-free casing in en', () => {
    const e = valueIn(en());
    expect(e('=UPPER("istanbul")')).toBe('ISTANBUL');
    expect(e('=LOWER("IŞIK")')).toBe('işik');
    expect(e('=PROPER("istanbul ırmak")')).toBe('Istanbul Irmak');
  });
});

describe('Phase B: text to number', () => {
  it('arithmetic reads Turkish number text; 1.5 is text in tr', () => {
    const t = valueIn(tr());
    expect(t('="1,5"*2')).toBe(3);
    expect(t('="1.234,5"+0')).toBe(1234.5);
    expect(t('="1.500"+0')).toBe(1500);
    expect(t('=",5"+0')).toBe(0.5);
    expect(t('="-1,5E2"+0')).toBe(-150);
    expect(t('="1.5"+0')).toBe('#VALUE!');
    expect(t('="1,234.5"+0')).toBe('#VALUE!');
    expect(t('="1.23"+0')).toBe('#VALUE!');
    expect(t('=ABS("-1,5")')).toBe(1.5);
    expect(t('=SUM("1,5",1)')).toBe(2.5);
    expect(t('="1,5"=1.5')).toBe(true);
  });

  it('en reads only canonical number text, as before', () => {
    const e = valueIn(en());
    expect(e('="1,5"*2')).toBe('#VALUE!');
    expect(e('="1.5"+0')).toBe(1.5);
    expect(e('=SUM("1,5",1)')).toBe(1);
  });

  it('VALUE reads Turkish numbers, percents, currency and dates', () => {
    const t = valueIn(tr());
    expect(t('=VALUE("1,5")')).toBe(1.5);
    expect(t('=VALUE("1.234,56")')).toBe(1234.56);
    expect(t('=VALUE("%15")')).toBe(0.15);
    expect(t('=VALUE("15%")')).toBe(0.15);
    expect(t('=VALUE("₺1.200")')).toBe(1200);
    expect(t('=VALUE("-₺1.200,5")')).toBe(-1200.5);
    expect(t('=VALUE("1.200 TL")')).toBe(1200);
    expect(t('=VALUE("1.200 TL")')).toBe(1200);
    expect(t('=VALUE("(1.234,5)")')).toBe(-1234.5);
    expect(t('=VALUE("30.11.2026")')).toBe(serial(2026, 11, 30));
    expect(t('=VALUE("1.5")')).toBe('#VALUE!');
    expect(t('=VALUE("$1,200.50")')).toBe('#VALUE!');
    const e = valueIn(en());
    expect(e('=VALUE("1,5")')).toBe('#VALUE!');
    expect(e('=VALUE("$1,200.50")')).toBe(1200.5);
  });

  it('NUMBERVALUE keeps its explicit separators', () => {
    for (const engine of [tr(), en()]) {
      const v = valueIn(engine);
      expect(v('=NUMBERVALUE("1.234,5",",",".")')).toBe(1234.5);
      expect(v('=NUMBERVALUE("1,234.5")')).toBe(1234.5);
    }
  });

  it('criteria read Turkish numbers, in every *IF(S) function', () => {
    const engine = tr();
    engine.setData(makeData({ A1: '1', A2: '1.5', A3: '2', A4: '3', B1: '10', B2: '20', B3: '30', B4: '40' }));
    const t = valueIn(engine);
    expect(t('=COUNTIF(A1:A4,">1,5")')).toBe(2);
    expect(t('=COUNTIF(A1:A4,"1,5")')).toBe(1);
    expect(t('=COUNTIF(A1:A4,1.5)')).toBe(1);
    expect(t('=COUNTIF(A1:A4,">="&1.5)')).toBe(3);
    expect(t('=SUMIF(A1:A4,"<=1,5",B1:B4)')).toBe(30);
    expect(t('=AVERAGEIF(A1:A4,">1,5",B1:B4)')).toBe(35);
    expect(t('=COUNTIFS(A1:A4,">1",B1:B4,"<35,5")')).toBe(2);
    expect(t('=SUMIFS(B1:B4,A1:A4,">1,5")')).toBe(70);
    expect(t('=AVERAGEIFS(B1:B4,A1:A4,"<2,5")')).toBe(20);
    expect(t('=MAXIFS(B1:B4,A1:A4,"<2,5")')).toBe(30);
    expect(t('=COUNTIF(A1:A4,">1.5")')).toBe(0);
    const e = valueIn((() => {
      const x = en();
      x.setData(makeData({ A1: '1', A2: '1.5', A3: '2', A4: '3' }));
      return x;
    })());
    expect(e('=COUNTIF(A1:A4,">1.5")')).toBe(2);
    expect(e('=COUNTIF(A1:A4,1.5)')).toBe(1);
    expect(e('=COUNTIF(A1:A4,">1,5")')).toBe(0);
  });
});

describe('Phase B: number to text', () => {
  it('& and text functions write numbers the Turkish way', () => {
    const t = valueIn(tr());
    expect(t('="Toplam: "&1.5')).toBe('Toplam: 1,5');
    expect(t('=1234.5&""')).toBe('1234,5');
    expect(t('=CONCAT("a",0.25)')).toBe('a0,25');
    expect(t('=LEN(1.5)')).toBe(3);
    expect(t('=LEFT(1.5,2)')).toBe('1,');
    // What & writes, arithmetic reads back
    expect(t('=(""&1.5)*2')).toBe(3);
    expect(valueIn(en())('="Toplam: "&1.5')).toBe('Toplam: 1.5');
  });

  it('TEXT takes Turkish format codes and writes Turkish separators', () => {
    const t = valueIn(tr());
    expect(t('=TEXT(1234.5,"#.##0,00")')).toBe('1.234,50');
    expect(t('=TEXT(-1234567.5,"#.##0")')).toBe('-1.234.568');
    expect(t('=TEXT(0.25,"0,0")')).toBe('0,3');
    expect(t('=TEXT(2.5,"0")')).toBe('3');
    expect(t('=TEXT("1,5","0,00")')).toBe('1,50');
    expect(t('=TEXT("abc","0")')).toBe('abc');
    // The canonical code is not one in Turkish
    expect(t('=TEXT(1234.5,"#,##0.00")')).toBe('1234,5');
    expect(valueIn(en())('=TEXT(1234.5,"#,##0.00")')).toBe('1,234.50');
  });

  it('TEXT takes Turkish date codes, conditions and colors', () => {
    const t = valueIn(tr());
    expect(t('=TEXT(45000.75,"GG.AA.YYYY")')).toBe('15.03.2023');
    expect(t('=TEXT(45000.75,"SS:dd:nn")')).toBe('18:00:00');
    expect(t('=TEXT(45000.75,"g aaaa yyyy gggg")')).toBe('15 Mart 2023 Çarşamba');
    expect(t('=TEXT(1.5,"[s]:dd")')).toBe('36:00');
    expect(t('=TEXT(0.75,"s:dd ÖÖ/ÖS")')).toBe('6:00 ÖS');
    expect(t('=TEXT(1500,"[>=999,5][Kırmızı]0,0.""B"";0")')).toBe('1,5B');
    expect(t('=TEXT(0.126,"%0,0")')).toBe('%12,6');
    expect(t('=TEXT("15.03.2023","yyyy")')).toBe('2023');
    // A negative date has no text
    expect(t('=TEXT(-1,"yyyy")')).toBe('#VALUE!');
  });

  it('FIXED and DOLLAR write Turkish separators and the lira', () => {
    const t = valueIn(tr());
    expect(t('=FIXED(1234.567,2)')).toBe('1.234,57');
    expect(t('=FIXED(1234.567,1,TRUE)')).toBe('1234,6');
    expect(t('=FIXED(-1234.5,0)')).toBe('-1.235');
    expect(t('=FIXED("1.234,5",1)')).toBe('1.234,5');
    expect(t('=DOLLAR(1234.5)')).toBe('₺1.234,50');
    expect(t('=DOLLAR(-1234.5)')).toBe('-₺1.234,50');
    const e = valueIn(en());
    expect(e('=FIXED(1234.567,2)')).toBe('1,234.57');
    expect(e('=DOLLAR(-1234.5)')).toBe('($1,234.50)');
  });
});

describe('Phase B: dates', () => {
  it('DATEVALUE reads Turkish dates and month names', () => {
    const t = valueIn(tr());
    const day = serial(2026, 11, 30);
    expect(t('=DATEVALUE("30.11.2026")')).toBe(day);
    expect(t('=DATEVALUE("30/11/2026")')).toBe(day);
    expect(t('=DATEVALUE("30.11.26")')).toBe(day);
    expect(t('=DATEVALUE("30 Kasım 2026")')).toBe(day);
    expect(t('=DATEVALUE("30 KASIM 2026")')).toBe(day);
    expect(t('=DATEVALUE("30 kas 2026")')).toBe(day);
    expect(t('=DATEVALUE("30-Kas-2026")')).toBe(day);
    expect(t('=DATEVALUE("30. Kasım 2026")')).toBe(day);
    expect(t('=DATEVALUE("2026-11-30")')).toBe(day);
    expect(t('=DATEVALUE("1 ŞUBAT 2026")')).toBe(serial(2026, 2, 1));
    expect(t('=DATEVALUE("15 AĞUSTOS 2026")')).toBe(serial(2026, 8, 15));
    expect(t('=DATEVALUE("1.5.2026")')).toBe(serial(2026, 5, 1));
    // US dates and English month names are not Turkish dates
    expect(t('=DATEVALUE("11/30/2026")')).toBe('#VALUE!');
    expect(t('=DATEVALUE("30 November 2026")')).toBe('#VALUE!');
    expect(t('=DATEVALUE("31.11.2026")')).toBe('#VALUE!');
    expect(t('=DATEVALUE("30.11")')).toBe('#VALUE!');
  });

  it('date text coerces in date functions, criteria and arithmetic of times', () => {
    const engine = tr();
    engine.setData(makeData({ A1: '=DATE(2026,10,31)', A2: '=DATE(2026,11,1)', A3: '=DATE(2026,11,30)' }));
    engine.recalculate();
    const t = valueIn(engine);
    expect(t('=HOUR("30.11.2026 14:30")')).toBe(14);
    expect(t('=MINUTE("1 Mart 2026 14:30")')).toBe(30);
    expect(t('=NETWORKDAYS("02.11.2026","30.11.2026")')).toBe(21);
    expect(t('=DAY("45000")')).toBe(15);
    expect(t('=COUNTIF(A1:A3,">=01.11.2026")')).toBe(2);
    const e = valueIn(en());
    expect(e('=DATEVALUE("11/30/2026")')).toBe(serial(2026, 11, 30));
    expect(e('=DATEVALUE("30.11.2026")')).toBe('#VALUE!');
  });
});

describe('Phase B: SORT collation', () => {
  const letters = '{"ı";"i";"h";"j";"Ş";"s";"t";"ç";"c";"d";"İ"}';

  it('SORT and SORTBY order text by the Turkish alphabet in tr', () => {
    const t = valueIn(tr());
    expect(t(`=SORT(${letters})`)).toEqual([['c'], ['ç'], ['d'], ['h'], ['ı'], ['i'], ['İ'], ['j'], ['s'], ['Ş'], ['t']]);
    expect(t(`=SORT(${letters},1,-1)`)).toEqual([['t'], ['Ş'], ['s'], ['j'], ['i'], ['İ'], ['ı'], ['h'], ['d'], ['ç'], ['c']]);
    expect(t('=SORTBY({"a";"b";"c"},{"ş";"s";"t"})')).toEqual([['b'], ['a'], ['c']]);
    // Case is ignored and ties keep their order; numbers, logicals and blanks keep their places
    expect(t('=SORT({"b";"B";"a";2;TRUE})')).toEqual([[2], ['a'], ['b'], ['B'], [true]]);
  });

  it('en keeps its order (folded code units)', () => {
    const e = valueIn(en());
    expect(e(`=SORT(${letters})`)).toEqual([['c'], ['d'], ['h'], ['i'], ['İ'], ['j'], ['s'], ['t'], ['ç'], ['ı'], ['Ş']]);
  });
});

describe('several engines in one process', () => {
  it('interleaved evaluation leaks no conventions', () => {
    const a = tr();
    const b = en();
    for (let i = 0; i < 3; i++) {
      expect(a.evaluateValue('="x"&1.5')).toBe('x1,5');
      expect(b.evaluateValue('="x"&1.5')).toBe('x1.5');
    }
    expect(calcConventions().canonical).toBe(true);
  });

  it('an engine called from another one inside its pass gets its own conventions, and gives them back', () => {
    const outer = tr();
    const inner = en();
    outer.registerFunction('INNER', () => inner.evaluateValue('="y"&2.5'));
    expect(outer.evaluateValue('="x"&1.5&INNER()&1.5')).toBe('x1,5y2.51,5');
    const back = en();
    back.registerFunction('TURKISH', () => outer.evaluateValue('=UPPER("i")&0.5'));
    expect(back.evaluateValue('=0.5&TURKISH()&UPPER("i")')).toBe('0.5İ0,5I');
    expect(calcConventions().canonical).toBe(true);
  });

  it('a throwing evaluation puts the conventions back', () => {
    const engine = tr();
    engine.registerFunction('BOOM', () => {
      throw new TypeError('boom');
    });
    try {
      engine.evaluateValue('=BOOM()');
    } catch {
      // whether the engine reports it or rethrows, the conventions are restored
    }
    expect(calcConventions().canonical).toBe(true);
  });
});

describe('calcLocale in the workbook', () => {
  const WB = (calcLocale?: string): Workbook => ({
    format: 'y11n-workbook',
    version: 1,
    sheets: [
      {
        id: 's1',
        name: 'Satış',
        rows: 20,
        cols: 5,
        cells: {
          '0:0': { rawValue: '1.5' },
          '1:0': { rawValue: '="Toplam: "&A1' },
          '2:0': { rawValue: '=VALUE("1.234,5")' },
          '3:0': { rawValue: '=COUNTIF(A1:A3,">1,5")' },
          '4:0': { rawValue: '=UPPER("istanbul")' },
          '5:0': { rawValue: '=TEXT(A3,"#.##0,00")' },
          '6:0': { rawValue: '=DATEVALUE("30 Kasım 2026")' },
          '7:0': { rawValue: '=SORT({"ş";"s";"t"})' },
          '10:0': { rawValue: '=DOLLAR(-A3)' },
        },
      },
    ],
    ...(calcLocale === undefined ? {} : { calcLocale }),
  });

  it('HeadlessWorkbook and a bare engine with the same calcLocale compute the same values', () => {
    const book = HeadlessWorkbook.load(WB('tr-TR'));
    const engine = new FormulaEngine({ calcLocale: 'tr-TR' });
    const data = new Map<string, CellData>(
      Object.entries(WB().sheets[0].cells).map(([k, c]) => [k, { rawValue: c.rawValue, displayValue: '', type: 'text' }])
    );
    engine.replaceSheets([{ name: 'Satış', data, rows: 20, cols: 5 }]);
    engine.recalculate();
    const rendered = book.cells('s1');
    expect(rendered.length).toBe(11);
    for (const cell of rendered) expect(cell.value, cell.ref).toEqual(engine.cellValue(cell.key));
    expect(book.cell('s1', 'A2')?.value).toBe('Toplam: 1,5');
    expect(book.cell('s1', 'A3')?.value).toBe(1234.5);
    expect(book.cell('s1', 'A4')?.value).toBe(1);
    expect(book.cell('s1', 'A5')?.value).toBe('İSTANBUL');
    expect(book.cell('s1', 'A6')?.value).toBe('1.234,50');
    expect(book.cell('s1', 'A7')?.value).toBe(serial(2026, 11, 30));
    expect(book.cell('s1', 'A11')?.value).toBe('-₺1.234,50');
    expect(book.cells('s1', 'A8:A10').map((c) => c.value)).toEqual(['s', 'ş', 't']);
    // Without calcLocale it is en-US
    const plainBook = HeadlessWorkbook.load(WB());
    expect(plainBook.cell('s1', 'A2')?.value).toBe('Toplam: 1.5');
    expect(plainBook.cell('s1', 'A3')?.value).toEqual({ error: '#VALUE!' });
  });

  it('parseWorkbook keeps a valid calcLocale and leaves it out when absent', () => {
    expect(parseWorkbook(WB('tr-TR')).calcLocale).toBe('tr-TR');
    expect(parseWorkbook(WB('en-US')).calcLocale).toBe('en-US');
    expect('calcLocale' in parseWorkbook(WB())).toBe(false);
  });

  it.each([5, '', 'tr_TR', 'türkçe', 'tr-TR; x', 'x'.repeat(36), 'tr-' + 'a'.repeat(9), null])(
    'parseWorkbook refuses calcLocale %j',
    (bad) => {
      expect(() => parseWorkbook({ ...WB(), calcLocale: bad })).toThrow(/calcLocale: must be a language tag/);
    }
  );

  it('applyOperations carries calcLocale through unchanged', () => {
    const result = applyOperations(WB('tr-TR'), {
      id: 'c:1',
      ops: [{ type: 'setCells', sheet: 's1', cells: [{ key: '9:0', value: 'x' }] }],
      sequenced: true,
      source: 'remote',
      applied: true,
    });
    expect(result.calcLocale).toBe('tr-TR');
    expect(result.sheets[0].cells['9:0']).toEqual({ rawValue: 'x' });
  });
});

describe('Turkish folding of values in a tr workbook', () => {
  it('compares, looks up and matches criteria with I = ı and İ = i', () => {
    const t = valueIn(tr());
    const e = valueIn(en());
    expect(t('="IŞIK"="ışık"')).toBe(true);
    expect(e('="IŞIK"="ışık"')).toBe(false);
    expect(t('="İZMİR"="izmir"')).toBe(true);
    expect(t('="ISPARTA"="isparta"')).toBe(false);
    expect(t('=MATCH("ısparta",{"Ankara","ISPARTA"},0)')).toBe(2);
    expect(t('=COUNTIF({"IŞIK","ışık","isik"},"ışık")')).toBe(2);
    expect(t('=COUNTIF({"IŞIK","ışık","isik"},"I*")')).toBe(2);
    expect(t('=SEARCH("ı","KIRMIZI")')).toBe(2);
    expect(e('=MATCH("istanbul",{"İSTANBUL"},0)')).toBe(1);
  });

  it('keeps names folded the same in every workbook', () => {
    const engine = tr();
    engine.defineName('Işık', '=1');
    expect(plain(engine.evaluateValue('=IŞIK'))).toBe('#NAME?');
    expect(plain(engine.evaluateValue('=işık'))).toBe(1);
  });
});

describe('arrays written as text in a tr workbook', () => {
  it('separate values with ; and use the tr array syntax', () => {
    const t = valueIn(tr());
    expect(t('=ARRAYTOTEXT({1.5,2;3,"a"})')).toBe('1,5; 2; 3; a');
    expect(t('=ARRAYTOTEXT({1.5,2;3,"a"},1)')).toBe('{1,5\\2;3\\"a"}');
    expect(valueIn(en())('=ARRAYTOTEXT({1.5,2;3,"a"})')).toBe('1.5, 2, 3, a');
  });
});

describe('text in a range or reference never counts in aggregates, whatever the calcLocale', () => {
  // A1 holds number text of the locale (a formula result, so it is text in both locales),
  // A2 a number, A3 TRUE. Excel ignores text and booleans that come through a reference
  // in every locale; only direct arguments are coerced.
  const cases = [
    { name: 'en-US', engine: en, text: '1.5' },
    { name: 'tr-TR', engine: tr, text: '1,5' },
  ];
  for (const { name, engine: make, text } of cases) {
    it(`ignores "${text}" in ranges and references in ${name}`, () => {
      const engine = make();
      engine.setData(makeData({ A1: `="${text}"`, A2: '2', A3: '=TRUE' }));
      engine.recalculate();
      expect(engine.cellValue(key('A1'))).toBe(text);
      const v = valueIn(engine);
      for (const range of ['A1:A3', 'A1,A2,A3', 'A1:A2']) {
        expect(v(`=SUM(${range})`), `SUM(${range})`).toBe(2);
        expect(v(`=AVERAGE(${range})`), `AVERAGE(${range})`).toBe(2);
        expect(v(`=MIN(${range})`), `MIN(${range})`).toBe(2);
        expect(v(`=MAX(${range})`), `MAX(${range})`).toBe(2);
        expect(v(`=COUNT(${range})`), `COUNT(${range})`).toBe(1);
        expect(v(`=PRODUCT(${range})`), `PRODUCT(${range})`).toBe(2);
        expect(v(`=MEDIAN(${range})`), `MEDIAN(${range})`).toBe(2);
        expect(v(`=SUMSQ(${range})`), `SUMSQ(${range})`).toBe(4);
        expect(v(`=GEOMEAN(${range})`), `GEOMEAN(${range})`).toBe(2);
        expect(v(`=DEVSQ(${range})`), `DEVSQ(${range})`).toBe(0);
      }
      expect(v('=SUM(A1)')).toBe(0);
      expect(v('=COUNT(A1)')).toBe(0);
      expect(v('=VAR(A1:A3)')).toBe('#DIV/0!');
      expect(v('=STDEV.P(A1:A3)')).toBe(0);
      // The same for text in an array: only direct arguments are coerced
      expect(v(`=SUM({"${text}",2})`)).toBe(2);
      // Criteria functions never matched number text against a number criterion
      expect(v('=SUMIF(A1:A3,">0")')).toBe(2);
      expect(v('=COUNTIF(A1:A3,">0")')).toBe(1);
      expect(v('=AVERAGEIF(A1:A3,">0")')).toBe(2);
      expect(v('=SUMPRODUCT(A1:A3)')).toBe(2);
      // The A-variants count text in a range as 0 and TRUE as 1 (Excel)
      expect(v('=AVERAGEA(A1:A3)')).toBe(1);
      expect(v('=MAXA(A1:A3)')).toBe(2);
      expect(v('=MINA(A1:A3)')).toBe(0);
      expect(v('=COUNTA(A1:A3)')).toBe(3);
    });

    it(`coerces "${text}" given directly in ${name}`, () => {
      const engine = make();
      engine.setData(makeData({ A1: `="${text}"`, A2: '2' }));
      engine.recalculate();
      const v = valueIn(engine);
      expect(v(`=SUM("${text}")`)).toBe(1.5);
      expect(v(`=SUM("${text}",A1:A2)`)).toBe(3.5);
      expect(v(`=AVERAGE("${text}",A2)`)).toBe(1.75);
      expect(v(`=MIN("${text}",A1:A2)`)).toBe(1.5);
      expect(v(`=MAX("${text}",1)`)).toBe(1.5);
      expect(v(`=COUNT("${text}",A1)`)).toBe(1);
      expect(v(`=PRODUCT("${text}",A1:A2)`)).toBe(3);
      // An expression is a direct argument, even when it reads a cell
      expect(v('=SUM(A1&"")')).toBe(1.5);
      expect(v('=SUM(A1:A2*1)')).toBe(3.5);
      expect(v('=SUM(TRUE,A2)')).toBe(3);
    });
  }

  it('in a HeadlessWorkbook with calcLocale tr-TR', () => {
    const book = HeadlessWorkbook.load({
      format: 'y11n-workbook',
      version: 1,
      calcLocale: 'tr-TR',
      sheets: [
        {
          id: 's1',
          name: 'Satış',
          rows: 10,
          cols: 3,
          cells: {
            '0:0': { rawValue: '="1,5"' },
            '1:0': { rawValue: '2' },
            '0:1': { rawValue: '=SUM(A1:A2)' },
            '1:1': { rawValue: '=SUM(A1)' },
            '2:1': { rawValue: '=AVERAGE(A1:A2)' },
            '3:1': { rawValue: '=COUNT(A1:A2)' },
            '4:1': { rawValue: '=SUM("1,5",A2)' },
          },
        },
      ],
    });
    expect(book.cell('s1', 'B1')?.value).toBe(2);
    expect(book.cell('s1', 'B2')?.value).toBe(0);
    expect(book.cell('s1', 'B3')?.value).toBe(2);
    expect(book.cell('s1', 'B4')?.value).toBe(1);
    expect(book.cell('s1', 'B5')?.value).toBe(3.5);
  });
});
