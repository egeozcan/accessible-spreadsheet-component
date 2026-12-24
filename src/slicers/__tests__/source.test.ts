// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { type SlicerItem, chooseValue, columnFormula, columnOfFormula, sameField, slicerOrder } from '../source.js';

const KEYS = ['a', 'b', 'c'];

describe('the field of a slicer', () => {
  it('is a structured reference that reads back, whatever the column is called', () => {
    for (const column of ['Region', 'Net sales', "It's [new] #1", 'Ürün']) {
      expect(columnOfFormula(columnFormula('Sales', column))).toEqual({ table: 'Sales', column });
    }
    expect(columnFormula('Sales', 'Region')).toBe('=Sales[Region]');
  });

  it('is nothing else', () => {
    for (const formula of ['=Data!$B$1', '=Sales', '=Sales[[a]:[b]]', '=#REF!', '=(', '']) expect(columnOfFormula(formula)).toBeNull();
    expect(sameField('REGION', 'region')).toBe(true);
    expect(sameField('Region', 'Regions')).toBe(false);
  });
});

describe('choosing', () => {
  it('takes one value alone, and all of them when it was alone already', () => {
    expect(chooseValue(KEYS, null, 'b', false)).toEqual(new Set(['b']));
    expect(chooseValue(KEYS, new Set(['a', 'b']), 'b', false)).toEqual(new Set(['b']));
    expect(chooseValue(KEYS, new Set(['b']), 'b', false)).toBeNull();
  });

  it('adds and takes out with toggle; none and all are no filter', () => {
    expect(chooseValue(KEYS, null, 'b', true)).toEqual(new Set(['a', 'c']));
    expect(chooseValue(KEYS, new Set(['a']), 'b', true)).toEqual(new Set(['a', 'b']));
    expect(chooseValue(KEYS, new Set(['a', 'c']), 'b', true)).toBeNull();
    expect(chooseValue(KEYS, new Set(['a']), 'a', true)).toBeNull();
    expect(chooseValue(['a'], null, 'a', false)).toBeNull();
  });
});

it('shows values without rows last, and blank cells last of each', () => {
  const item = (text: string, hasRows = true): SlicerItem => ({ key: text, text, hasRows });
  const items = [item('1'), item('2', false), item('3'), item('', true), item('9', false)];
  expect(slicerOrder(items, 'ascending').map((i) => i.text)).toEqual(['1', '3', '', '2', '9']);
  expect(slicerOrder(items, 'descending').map((i) => i.text)).toEqual(['3', '1', '', '9', '2']);
  expect(items.map((i) => i.text)).toEqual(['1', '2', '3', '', '9']);
});
