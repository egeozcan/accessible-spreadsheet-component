/// <reference types="vite/client" />
import { describe, it, expect, beforeEach } from 'vitest';
import { FormulaEngine, RangeValue, isValidName, renameSheetInFormula } from '../formula-engine.js';
import { parseFormula, sheetPrefix, tokenizeFormula } from '../parser.js';
import { foldCase } from '../values.js';
import { type GridData, cellKey, refToCoord } from '../../types.js';

const key = (ref: string): string => {
  const { row, col } = refToCoord(ref);
  return cellKey(row, col);
};

function makeData(entries: Record<string, string>): GridData {
  const data: GridData = new Map();
  for (const [ref, raw] of Object.entries(entries)) {
    const isNum = !isNaN(Number(raw)) && raw.trim() !== '';
    data.set(key(ref), { rawValue: raw, displayValue: raw, type: isNum ? 'number' : 'text' });
  }
  return data;
}

function plain(value: unknown): unknown {
  if (value instanceof RangeValue) {
    return Array.from({ length: value.rows }, (_, r) => value.getRow(r).map(plain));
  }
  return value === undefined ? null : value;
}

describe('foldCase', () => {
  it('folds İ to i, as I, keeping the length', () => {
    expect(foldCase('İSTANBUL')).toBe('istanbul');
    expect(foldCase('ISTANBUL')).toBe('istanbul');
    expect(foldCase('İstanbul').length).toBe('İstanbul'.length);
    // "İ".toLowerCase() alone is i + U+0307, two code units
    expect('İ'.toLowerCase()).toBe('i̇');
  });

  it('keeps the dotless ı apart from i', () => {
    expect(foldCase('ıstanbul')).toBe('ıstanbul');
    expect(foldCase('ISTANBUL')).not.toBe(foldCase('ıstanbul'));
  });
});

describe('Turkish İ in comparisons', () => {
  let engine: FormulaEngine;
  const value = (formula: string) => plain(engine.evaluateValue(formula));

  beforeEach(() => {
    engine = new FormulaEngine();
    engine.setData(makeData({ A1: 'İZMİR', A2: 'Ankara', A3: 'izmir', A4: 'ızmir', B1: '1', B2: '2', B3: '4', B4: '8' }));
  });

  it('MATCH and XMATCH find İ by i and the other way round', () => {
    expect(value('=MATCH("istanbul",{"İSTANBUL"},0)')).toBe(1);
    expect(value('=MATCH("İSTANBUL",{"istanbul"},0)')).toBe(1);
    expect(value('=MATCH("ISTANBUL",{"Ankara","İstanbul"},0)')).toBe(2);
    expect(value('=MATCH("ıstanbul",{"istanbul"},0)')).toBe('#N/A');
    expect(value('=XMATCH("istanbul",{"İSTANBUL"})')).toBe(1);
    expect(value('=XMATCH("ISTANBUL",{"ıstanbul","istanbul"})')).toBe(2);
  });

  it('wildcards match İ as one character equal to i', () => {
    expect(value('=MATCH("İst*",{"Ankara","istanbul"},0)')).toBe(2);
    expect(value('=MATCH("ist*",{"Ankara","İSTANBUL"},0)')).toBe(2);
    expect(value('=MATCH("?stanbul",{"İstanbul"},0)')).toBe(1);
    expect(value('=MATCH("*İ?",{"Kayseri","İzmir"},0)')).toBe(2);
    expect(value('=MATCH("*İ",{"Kayseri"},0)')).toBe(1);
    expect(value('=XMATCH("*BUL",{"ankara","İstanbul"},2)')).toBe(2);
    expect(value('=MATCH("ı*",{"izmir","ızmir"},0)')).toBe(2);
  });

  it('VLOOKUP, COUNTIF and SUMIF fold İ', () => {
    expect(value('=VLOOKUP("izmir",{"Ankara",6;"İZMİR",35},2,FALSE)')).toBe(35);
    expect(value('=VLOOKUP("İzmir",{"Ankara",6;"IZMIR",35},2,FALSE)')).toBe(35);
    expect(value('=COUNTIF(A1:A4,"izmir")')).toBe(2);
    expect(value('=COUNTIF(A1:A4,"İZMİR")')).toBe(2);
    expect(value('=COUNTIF(A1:A4,"İz*")')).toBe(2);
    expect(value('=COUNTIF(A1:A4,"ı*")')).toBe(1);
    expect(value('=SUMIF(A1:A4,"İzmir",B1:B4)')).toBe(5);
    expect(value('=SUMIF(A1:A4,"<>izmir",B1:B4)')).toBe(10);
  });

  it('= and <> fold İ; EXACT stays case-sensitive', () => {
    expect(value('="İSTANBUL"="istanbul"')).toBe(true);
    expect(value('="İSTANBUL"<>"istanbul"')).toBe(false);
    expect(value('="ISTANBUL"="ıstanbul"')).toBe(false);
    expect(value('=A1=A3')).toBe(true);
    expect(value('=EXACT("İstanbul","istanbul")')).toBe(false);
    expect(value('=EXACT("İstanbul","İstanbul")')).toBe(true);
  });

  it('SEARCH, SWITCH, UNIQUE, SORT and the text splitters fold İ', () => {
    expect(value('=SEARCH("İst","xistanbul")')).toBe(2);
    expect(value('=SEARCH("ist","XİSTANBUL")')).toBe(2);
    expect(value('=SEARCH("İ?t*","aistanbul")')).toBe(2);
    expect(value('=SWITCH("istanbul","İSTANBUL",1,0)')).toBe(1);
    expect(value('=ROWS(UNIQUE({"İstanbul";"istanbul";"ıstanbul"}))')).toBe(2);
    expect(value('=SORT({"ia";"İ"})')).toEqual([['İ'], ['ia']]);
    expect(value('=TEXTSPLIT("aİbIc","i",,,1)')).toEqual([['a', 'b', 'c']]);
    expect(value('=TEXTBEFORE("Kayseri İL","il",1,1)')).toBe('Kayseri ');
  });

  it('LOWER and UPPER still give their canonical results', () => {
    expect(value('=LOWER("İ")')).toBe('i̇');
    expect(value('=UPPER("ı")')).toBe('I');
  });
});

describe('Turkish sheet names', () => {
  let engine: FormulaEngine;
  const value = (formula: string) => plain(engine.evaluateValue(formula));

  beforeEach(() => {
    engine = new FormulaEngine();
    engine.setData(makeData({ A1: '1' }));
    engine.addSheet('İstanbul', makeData({ A1: '34' }));
    engine.addSheet('ızmir', makeData({ A1: '35' }));
  });

  it('finds a sheet ignoring the case of İ, keeping ı apart', () => {
    expect(value("='İstanbul'!A1")).toBe(34);
    expect(value("='istanbul'!A1")).toBe(34);
    expect(value("='ISTANBUL'!A1")).toBe(34);
    expect(engine.hasSheet('istanbul')).toBe(true);
    expect(engine.hasSheet('izmir')).toBe(false);
    expect(() => engine.addSheet('istanbul')).toThrow();
    engine.addSheet('izmir', makeData({ A1: '9' }));
    expect(value("='IZMIR'!A1")).toBe(9);
    expect(value("='ızmir'!A1")).toBe(35);
  });

  it('reads and writes sheet names of letters without quotes', () => {
    expect(value('=İstanbul!A1+istanbul!A1')).toBe(68);
    expect(value('=ızmir!A1')).toBe(35);
    expect(sheetPrefix('İstanbul')).toBe('İstanbul!');
    expect(sheetPrefix('Satış_2026')).toBe('Satış_2026!');
    expect(sheetPrefix('Satış 2026')).toBe("'Satış 2026'!");
    expect(sheetPrefix('A1')).toBe("'A1'!");
    expect(sheetPrefix('2026')).toBe("'2026'!");
    const { ref } = parseFormula('Satış!B2') as { ref: { sheet: string } };
    expect(ref.sheet).toBe('Satış');
  });

  it('renames references written in any case of İ', () => {
    expect(renameSheetInFormula("='İstanbul'!A1+ISTANBUL!B1+ızmir!A1", 'istanbul', 'Ankara')).toBe(
      '=Ankara!A1+Ankara!B1+ızmir!A1'
    );
    const changed = engine.renameSheet('İstanbul', 'Bursa');
    expect(changed.size).toBe(0);
    expect(value('=Bursa!A1')).toBe(34);
  });
});

describe('Unicode defined names', () => {
  let engine: FormulaEngine;
  const value = (formula: string) => plain(engine.evaluateValue(formula));

  beforeEach(() => {
    engine = new FormulaEngine();
    engine.setData(makeData({ A1: '100', A2: '200' }));
  });

  it('accepts letters beyond ASCII', () => {
    for (const name of ['KDV_Oranı', 'İndirim', 'Ürün.Fiyatı', '_çarpan', 'Şube2', 'σ']) {
      expect(isValidName(name), name).toBe(true);
    }
    for (const name of ['A1', 'TRUE', 'false', 'R1C1', 'r2c', '1abc', '٣x', 'net total', 'a-b', 'KDV%', '']) {
      expect(isValidName(name), name).toBe(false);
    }
  });

  it('tokenizes Unicode names, calls and booleans', () => {
    const types = (f: string) => tokenizeFormula(f).map((t) => `${t.type}:${t.value}`);
    expect(types('KDV_Oranı*A1')).toEqual(['NAME:KDV_Oranı', 'OPERATOR:*', 'REF:A1', 'EOF:']);
    expect(types('İkiKat(2)')).toEqual(['FUNC:IKIKAT', 'LPAREN:(', 'NUMBER:2', 'RPAREN:)', 'EOF:']);
    expect(types('true')).toEqual(['BOOLEAN:TRUE', 'EOF:']);
    // ı is not I: this is no IF, and "falſe" is no FALSE
    expect(types('ıf(1)')[0]).toBe('FUNC:ıF');
    expect(types('falſe')[0]).toBe('NAME:falſe');
  });

  it('looks names up folding İ, keeping ı apart from I', () => {
    engine.defineName('KDV_Oranı', '=0.2');
    engine.defineName('İndirim', '=5');
    expect(value('=A1*KDV_Oranı')).toBe(20);
    expect(value('=A1*kdv_oranı')).toBe(20);
    expect(value('=A1*KDV_ORANI')).toBe('#NAME?');
    expect(value('=indirim')).toBe(5);
    expect(value('=İNDİRİM')).toBe(5);
    expect(value('=INDIRIM')).toBe(5);
    expect(value('=ındırım')).toBe('#NAME?');
    // KDV_Orani is another name
    engine.defineName('KDV_Orani', '=0.1');
    expect(value('=KDV_Oranı+KDV_ORANI')).toBe(0.30000000000000004);
    expect(engine.getNames().map((n) => n.name)).toEqual(['KDV_Oranı', 'İndirim', 'KDV_Orani']);
    expect(engine.removeName('kdv_oranı')).toBe(true);
    expect(engine.setNameFormula('INDIRIM', '=6')).toBe(true);
    expect(engine.getNames().map((n) => `${n.name}${n.formula}`)).toEqual(['İndirim=6', 'KDV_Orani=0.1']);
  });

  it('calls a LAMBDA name and binds LET and LAMBDA variables of any letters', () => {
    engine.defineName('İkiKat', '=LAMBDA(sayı,sayı*2)');
    expect(value('=ikikat(4)')).toBe(8);
    expect(value('=İKİKAT(4)')).toBe(8);
    expect(value('=LET(oranı,2,ORANı*3)')).toBe(6);
    expect(value('=LET(İl,2,il*3)')).toBe(6);
    expect(value('=LET(çarp,LAMBDA(x,x*3),ÇARP(2))')).toBe(6);
    expect(value('=ıf(TRUE,1,2)')).toBe('#NAME?');
  });
});

describe('the engine is locale-free', () => {
  // The calculation locale's casing and collation, with the workbook's fixed tag: the only uses allowed
  const CALC_LOCALE_LINES = [
    "upper: (s: string) => s.toLocaleUpperCase('tr'),",
    "lower: (s: string) => s.toLocaleLowerCase('tr'),",
    'if (Intl.Collator.supportedLocalesOf([tag]).length === 0) return null;',
    "return new Intl.Collator(tag, { sensitivity: 'accent' }).compare;",
  ];

  it('has no toLocale…, Intl. or localeCompare in src/engine outside the calcLocale lines of calc-locale.ts', () => {
    const sources = import.meta.glob<string>('../*.ts', { eager: true, query: '?raw', import: 'default' });
    expect(Object.keys(sources).length).toBeGreaterThan(5);
    const found: string[] = [];
    const allowed: string[] = [];
    for (const [file, text] of Object.entries(sources)) {
      text.split('\n').forEach((line, i) => {
        if (!/toLocale|Intl\.|localeCompare/.test(line)) return;
        if (file === '../calc-locale.ts' && CALC_LOCALE_LINES.includes(line.trim())) allowed.push(line.trim());
        else found.push(`${file}:${i + 1}: ${line.trim()}`);
      });
    }
    expect(found).toEqual([]);
    // Each allowed line once, so the list cannot outlive the code
    expect(allowed).toEqual(CALC_LOCALE_LINES);
  });

  it('TEXT groups thousands as en-US formatting did', () => {
    const engine = new FormulaEngine();
    const text = (formula: string) => engine.evaluateValue(formula);
    expect(text('=TEXT(1234567.891,"#,##0.00")')).toBe('1,234,567.89');
    expect(text('=TEXT(-1234567.5,"#,##0")')).toBe('-1,234,568');
    expect(text('=TEXT(1.005,"#,##0.00")')).toBe('1.01');
    expect(text('=TEXT(999.995,"#,##0.00")')).toBe('1,000.00');
    expect(text('=TEXT(0.0001,"#,##0.00")')).toBe('0.00');
    expect(text('=TEXT(-0.001,"#,##0")')).toBe('-0');
    expect(text('=TEXT(1E+21,"#,##0")')).toBe('1,000,000,000,000,000,000,000');
  });
});
