/**
 * Column names, read from the header cells: a pure function of what is
 * stored (raw value and number format), so the engine, `applyOperations()`
 * and the grid always agree on them without evaluating anything.
 */
import { type CellFormat, formatNumber } from '../types.js';
import { foldCase } from '../engine/values.js';
import { literalFor } from '../utils/literal.js';

export interface HeaderCell {
  rawValue: string;
  format?: CellFormat;
}

/** The text a header cell gives its column, or `''` when it gives none (blank, or a formula that isn't a text constant). */
export function headerText(cell: HeaderCell | undefined): string {
  let raw = cell?.rawValue ?? '';
  if (raw.startsWith('=')) {
    const constant = /^="((?:[^"]|"")*)"$/.exec(raw);
    if (!constant) return '';
    raw = constant[1].replace(/""/g, '"');
  } else {
    const n = Number(raw);
    const format = cell?.format?.numberFormat;
    if (raw.trim() !== '' && Number.isFinite(n) && format) raw = formatNumber(n, format);
    else if (/^(true|false)$/i.test(raw)) raw = raw.toUpperCase();
  }
  return raw.replace(/\r\n?|\n/g, ' ');
}

/**
 * The names of a table's columns, unique ignoring case: a header without a
 * name of its own gives `Column` and its position, a second `Amount` is
 * `Amount2`.
 */
export function columnNames(headers: ReadonlyArray<HeaderCell | undefined>): string[] {
  const texts = headers.map(headerText);
  const taken = new Set<string>();
  const names = new Array<string>(texts.length);
  // Where to go on numbering a name, so that a thousand equal headers don't each count from 2
  const numbers = new Map<string, number>();
  const claim = (i: number, base: string) => {
    const key = foldCase(base);
    let name = base;
    let n = numbers.get(key) ?? 2;
    while (taken.has(foldCase(name))) name = `${base}${n++}`;
    numbers.set(key, n);
    taken.add(foldCase(name));
    names[i] = name;
  };
  // Headers with a name keep it, whatever the blank ones before them would be called
  const written = new Set<string>();
  texts.forEach((text, i) => {
    if (text === '' || written.has(foldCase(text))) return;
    written.add(foldCase(text));
    claim(i, text);
  });
  texts.forEach((text, i) => {
    if (names[i] === undefined) claim(i, text === '' ? `Column${i + 1}` : text);
  });
  return names;
}

/** What to store in a header cell so that its column is called `name`. */
export function headerValue(name: string): string {
  return literalFor(name, 'text');
}
