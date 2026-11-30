/// <reference types="vite/client" />
import { describe, it, expect, beforeEach } from 'vitest';
import { FormulaEngine, RangeValue, renameSheetInFormula } from '../formula-engine.js';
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

  it('renames references written in any case of İ', () => {
    expect(renameSheetInFormula("='İstanbul'!A1+ISTANBUL!B1+'ızmir'!A1", 'istanbul', 'Ankara')).toBe(
      "=Ankara!A1+Ankara!B1+'ızmir'!A1"
    );
    const changed = engine.renameSheet('İstanbul', 'Bursa');
    expect(changed.size).toBe(0);
    expect(value('=Bursa!A1')).toBe(34);
  });
});

describe('the engine is locale-free', () => {
  it('has no toLocale…, Intl. or localeCompare in src/engine', () => {
    const sources = import.meta.glob<string>('../*.ts', { eager: true, query: '?raw', import: 'default' });
    expect(Object.keys(sources).length).toBeGreaterThan(5);
    const found: string[] = [];
    for (const [file, text] of Object.entries(sources)) {
      text.split('\n').forEach((line, i) => {
        if (/toLocale|Intl\.|localeCompare/.test(line)) found.push(`${file}:${i + 1}: ${line.trim()}`);
      });
    }
    expect(found).toEqual([]);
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
