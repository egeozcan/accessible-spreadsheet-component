/** What was lost or changed between a file and a workbook, one entry for each kind of thing on each sheet. */
import { type XlsxReportStrings, type XlsxStrings, type XlsxWriteStrings, xlsxEn } from '../i18n/ns/xlsx.js';
import { Localization } from '../i18n/localize.js';
import { resolveLocale } from '../locale/locale.js';
import { colToLetter } from '../types.js';

/** The converter's messages in a language. */
export type XlsxLocalization = Localization<XlsxStrings>;

/** What the converter words things with; its Turkish is a file of its own, for who asks for it. */
export async function localization(locale?: string): Promise<XlsxLocalization> {
  const known = resolveLocale(locale || undefined);
  const strings = /^tr\b/i.test(known.tag) ? (await import('../i18n/ns/xlsx-tr.js')).xlsxTr : xlsxEn;
  return new Localization(known, strings, !!locale);
}

export type XlsxReportCode = keyof XlsxReportStrings;

/** `lost`: it is not there any more. `changed`: it is there, but not as it was. `info`: good to know, nothing is missing. */
export type XlsxSeverity = 'lost' | 'changed' | 'info';

export interface XlsxReportEntry {
  /** What it is about, for a program */
  code: XlsxReportCode;
  severity: XlsxSeverity;
  /** The name of the sheet, when it is about one */
  sheet?: string;
  /** Where on the sheet, as in formulas (`B2`, `C4:C90`); at most 100 */
  cells?: string[];
  count: number;
  /** With `long-text`: how many characters are missing, in all of them together */
  characters?: number;
  /** In the language of the `locale` option */
  message: string;
}

const SEVERITY: Partial<Record<XlsxReportCode, XlsxSeverity>> = {
  'number-formats': 'changed',
  borders: 'changed',
  'font-family': 'changed',
  'font-size': 'changed',
  fills: 'changed',
  colors: 'changed',
  alignment: 'changed',
  'rich-text': 'changed',
  'long-text': 'changed',
  'rich-values': 'changed',
  'error-values': 'changed',
  'cell-lists': 'changed',
  'read-only-cells': 'changed',
  'unknown-functions': 'changed',
  'own-functions': 'changed',
  'unsupported-formulas': 'changed',
  'external-links': 'changed',
  'pivot-formulas': 'changed',
  'range-values': 'changed',
  'array-formulas': 'info',
  'data-tables': 'changed',
  iteration: 'changed',
  'dates-1904': 'info',
  'date-formulas': 'changed',
  'dates-1900': 'changed',
  'hidden-rows': 'changed',
  'hidden-columns': 'changed',
  'hidden-formulas': 'changed',
  'column-styles': 'changed',
  'row-heights': 'changed',
  'column-widths': 'changed',
  outline: 'changed',
  'hidden-sheets': 'changed',
  'sheet-names': 'changed',
  'view-options': 'info',
  'print-setup': 'info',
  'protection-options': 'changed',
  'protection-comments': 'info',
  'comment-details': 'changed',
  notes: 'info',
  merges: 'changed',
  'validation-details': 'changed',
  'slicer-details': 'changed',
  'scenario-details': 'info',
  'host-data': 'info',
  'name-scopes': 'changed',
  renamed: 'changed',
  'table-styles': 'info',
  'table-headers': 'changed',
  'filter-criteria': 'changed',
  'filter-rows': 'changed',
  'filter-values': 'changed',
  'sort-state': 'info',
  'conditional-details': 'changed',
  'chart-details': 'changed',
  'sparkline-details': 'changed',
  'pivot-tables': 'changed',
  'pivot-details': 'changed',
  'fixed-sources': 'changed',
  properties: 'info',
};

const MAX_CELLS = 100;
/** Runs of cells kept while collecting, for one entry and for all, so that a file can't make the report larger than itself */
const MAX_RUNS = 5000;
const MAX_ALL_RUNS = 200_000;
const MAX_NAMES = 10;

interface Run {
  col: number;
  from: number;
  to: number;
}

interface Collected {
  code: XlsxReportCode;
  sheet?: string;
  count: number;
  characters: number;
  runs: Run[];
  /** The last run of each column, for the next cell down */
  last: Map<number, Run>;
  names: Set<string>;
}

export interface ReportPlace {
  /** A cell it is about */
  row?: number;
  col?: number;
  /** What it is called; a report names a few */
  name?: string;
  count?: number;
  /** Characters of a text that are missing */
  characters?: number;
}

export class Report {
  private readonly _entries = new Map<string, Collected>();
  private _runs = 0;

  add(code: XlsxReportCode, sheet?: string, place: ReportPlace = {}): void {
    const key = `${code} ${sheet ?? ''}`;
    let entry = this._entries.get(key);
    if (!entry) this._entries.set(key, (entry = { code, sheet, count: 0, characters: 0, runs: [], last: new Map(), names: new Set() }));
    entry.count += place.count ?? 1;
    entry.characters += place.characters ?? 0;
    if (place.name && entry.names.size <= MAX_NAMES) entry.names.add(place.name.slice(0, 100));
    const { row, col } = place;
    if (row === undefined || col === undefined) return;
    const last = entry.last.get(col);
    if (last && (row === last.to || row === last.to + 1)) last.to = row;
    else if (entry.runs.length < MAX_RUNS && this._runs++ < MAX_ALL_RUNS) {
      const run = { col, from: row, to: row };
      entry.runs.push(run);
      entry.last.set(col, run);
    }
  }

  /** Take back what was said of a sheet: it was about something that is known better. */
  forget(sheet: string, codes: readonly XlsxReportCode[]): void {
    for (const code of codes) this._entries.delete(`${code} ${sheet}`);
  }

  /** The entries, what is lost first. `more`: the messages of the half that writes, for a language without them */
  entries(l10n: XlsxLocalization, more?: XlsxWriteStrings): XlsxReportEntry[] {
    const strings = { ...more, ...l10n.strings.report } as XlsxReportStrings;
    const order: XlsxSeverity[] = ['lost', 'changed', 'info'];
    return [...this._entries.values()]
      .map((e): XlsxReportEntry => {
        const names = [...e.names];
        const shown = names.slice(0, MAX_NAMES).join(', ') + (names.length > MAX_NAMES ? ', …' : '');
        return {
          code: e.code,
          severity: SEVERITY[e.code] ?? 'lost',
          ...(e.sheet !== undefined ? { sheet: e.sheet } : {}),
          ...(e.runs.length > 0 ? { cells: rangesOf(e.runs) } : {}),
          count: e.count,
          ...(e.characters > 0 ? { characters: e.characters } : {}),
          message: l10n.t(strings[e.code], { count: e.count, names: shown, characters: e.characters }),
        };
      })
      .sort((a, b) => order.indexOf(a.severity) - order.indexOf(b.severity));
  }
}

/** Runs of cells as references; equal runs in columns side by side are one range. */
function rangesOf(runs: Run[]): string[] {
  const out: Array<Run & { end: number }> = [];
  const sorted = [...runs].sort((a, b) => a.from - b.from || a.to - b.to || a.col - b.col);
  for (const run of sorted) {
    const last = out[out.length - 1];
    if (last && last.from === run.from && last.to === run.to && last.end === run.col - 1) last.end = run.col;
    else out.push({ ...run, end: run.col });
    if (out.length > MAX_CELLS) break;
  }
  return out.slice(0, MAX_CELLS).map(({ col, end, from, to }) => {
    const start = `${colToLetter(col)}${from + 1}`;
    return col === end && from === to ? start : `${start}:${colToLetter(end)}${to + 1}`;
  });
}
