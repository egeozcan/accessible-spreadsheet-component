/**
 * Locale definitions: how numbers, dates and formulas are written for a
 * reader. Everything stored (raw values, formulas, display values) stays
 * canonical (en-US); a locale is only used to show text and to read typed text.
 */

/** Where a currency symbol goes, relative to the number. */
export interface CurrencyPlacement {
  position: 'before' | 'after';
  /** Whether a no-break space separates the symbol from the number */
  space: boolean;
}

/**
 * The characters formulas are written with. Canonical (stored) formulas use
 * `.`, `,`, `,` and `;`; a locale may use others, as Turkish Excel writes
 * `=SUM(A1;1,5)` and `{1\2;3\4}`.
 */
export interface FormulaSyntax {
  /** Decimal separator in number literals */
  decimal: string;
  /** Between function arguments */
  argSep: string;
  /** Between the columns of an array constant */
  arrayCol: string;
  /** Between the rows of an array constant */
  arrayRow: string;
}

/**
 * How a locale's Excel writes number format codes, where it isn't as in
 * English: Turkish `gg.aa.yyyy`, `ss:dd`, `Genel`, `[Kırmızı]`. Each date
 * unit is one letter; decimal and thousands separators are those of `number`.
 */
export interface FormatCodeWords {
  year: string;
  month: string;
  day: string;
  hour: string;
  minute: string;
  second: string;
  general: string;
  /** Stands for the time of day, in place of `AM/PM` */
  dayPeriod: string;
  /** Color names by their English ones (`Red`), and `Color` for the numbered ones (`Color 10`) */
  colors: Readonly<Record<string, string>>;
}

export interface LocaleDefinition {
  /** BCP-47 tag, e.g. `tr-TR` */
  tag: string;
  number: {
    /** Decimal separator */
    decimal: string;
    /** Thousands separator */
    group: string;
  };
  /** Whether the percent sign goes before the number (`%15`) or after it (`15%`) */
  percent: 'prefix' | 'suffix';
  currency: {
    /** Symbol for new currency formats */
    symbol: string;
    /** Symbols typed input recognises */
    symbols: string[];
    /** Placement of a symbol that is a sign (`$`, `₺`) */
    sign: CurrencyPlacement;
    /** Placement of a symbol made of letters (`TL`, `CHF`) */
    alphabetic: CurrencyPlacement;
  };
  date: {
    /**
     * The order typed dates are read in. `YMD` reads only year-first dates
     * (`2026-11-30`); `DMY` and `MDY` read those too.
     */
    order: 'YMD' | 'DMY' | 'MDY';
    /** Separators between the parts of a typed date that is not year-first */
    separators: string[];
    /** Pattern for dates typed in the locale's order (`DD.MM.YYYY`) */
    pattern: string;
    /** Day names, Sunday first */
    days: string[];
    daysShort: string[];
    /** Month names, January first */
    months: string[];
    monthsShort: string[];
    /**
     * What `AM/PM` in a number format code shows, before and after noon.
     * `defineLocale()` asks the runtime (`Intl`) when they are left out
     */
    dayPeriods?: [string, string];
  };
  /** The letters and words of number format codes. Default: the English ones */
  formatCode?: FormatCodeWords;
  formula: FormulaSyntax;
  /** Between the items of a list shown as text (`Ann, Bob`) */
  listSeparator: string;
  /** The words pivot functions label their totals with, in workbooks calculated in this locale. Default: Total, Grand Total */
  totals?: { total: string; grandTotal: string };
}

/** The syntax stored formulas are written in. */
export const CANONICAL_FORMULA_SYNTAX: Readonly<FormulaSyntax> = Object.freeze({
  decimal: '.',
  argSep: ',',
  arrayCol: ',',
  arrayRow: ';',
});

function deepFreeze<T>(value: T): T {
  if (value && typeof value === 'object') {
    for (const v of Object.values(value)) deepFreeze(v);
    Object.freeze(value);
  }
  return value;
}

/** US English: the canonical conventions, so it shows and reads exactly what is stored. */
export const EN_US: LocaleDefinition = deepFreeze({
  tag: 'en-US',
  number: { decimal: '.', group: ',' },
  percent: 'suffix',
  currency: {
    symbol: '$',
    symbols: ['$', '€', '£', '¥'],
    sign: { position: 'before', space: false },
    alphabetic: { position: 'before', space: false },
  },
  date: {
    order: 'YMD',
    separators: ['-', '/'],
    pattern: 'YYYY-MM-DD',
    days: ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
    daysShort: ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'],
    months: ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'],
    monthsShort: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
    dayPeriods: ['AM', 'PM'],
  },
  formula: { ...CANONICAL_FORMULA_SYNTAX },
  listSeparator: ', ',
});

/** Turkish: `1.234,56`, `%15`, `₺1.200` / `1.200 TL`, `30.11.2026`, `=SUM(A1;1,5)` (function names stay English). */
export const TR_TR: LocaleDefinition = deepFreeze({
  tag: 'tr-TR',
  number: { decimal: ',', group: '.' },
  percent: 'prefix',
  currency: {
    symbol: '₺',
    symbols: ['₺', 'TL', '$', '€', '£', '¥'],
    sign: { position: 'before', space: false },
    alphabetic: { position: 'after', space: true },
  },
  date: {
    order: 'DMY',
    separators: ['.', '/'],
    pattern: 'DD.MM.YYYY',
    days: ['Pazar', 'Pazartesi', 'Salı', 'Çarşamba', 'Perşembe', 'Cuma', 'Cumartesi'],
    daysShort: ['Paz', 'Pzt', 'Sal', 'Çar', 'Per', 'Cum', 'Cmt'],
    months: ['Ocak', 'Şubat', 'Mart', 'Nisan', 'Mayıs', 'Haziran', 'Temmuz', 'Ağustos', 'Eylül', 'Ekim', 'Kasım', 'Aralık'],
    monthsShort: ['Oca', 'Şub', 'Mar', 'Nis', 'May', 'Haz', 'Tem', 'Ağu', 'Eyl', 'Eki', 'Kas', 'Ara'],
    dayPeriods: ['ÖÖ', 'ÖS'],
  },
  formatCode: {
    year: 'y',
    month: 'a',
    day: 'g',
    hour: 's',
    minute: 'd',
    second: 'n',
    general: 'Genel',
    dayPeriod: 'ÖÖ/ÖS',
    colors: {
      Black: 'Siyah',
      Blue: 'Mavi',
      Cyan: 'Camgöbeği',
      Green: 'Yeşil',
      Magenta: 'Macenta',
      Red: 'Kırmızı',
      White: 'Beyaz',
      Yellow: 'Sarı',
      Color: 'Renk',
    },
  },
  formula: { decimal: ',', argSep: ';', arrayCol: '\\', arrayRow: ';' },
  listSeparator: '; ',
  totals: { total: 'Toplam', grandTotal: 'Genel Toplam' },
});

const registry = new Map<string, LocaleDefinition>([
  ['en-us', EN_US],
  ['tr-tr', TR_TR],
]);

/** The registered locale for a BCP-47 tag: an exact match (ignoring case), else the first of the same language, else null. */
export function findLocale(tag: string): LocaleDefinition | null {
  const key = tag.toLowerCase();
  const exact = registry.get(key);
  if (exact) return exact;
  const language = key.split(/[-_]/)[0];
  for (const [k, def] of registry) {
    if (k.split('-')[0] === language) return def;
  }
  return null;
}

/**
 * The locale for a BCP-47 tag: an exact match (ignoring case), else the first
 * locale of the same language (`tr` and `tr-CY` → `tr-TR`), else `en-US`.
 */
export function resolveLocale(tag: string | undefined): LocaleDefinition {
  return (tag && findLocale(tag)) || EN_US;
}

/** The runtime's words for before and after noon in a language, or `AM` and `PM` when it has none. */
function runtimeDayPeriods(tag: string): [string, string] {
  try {
    const format = new Intl.DateTimeFormat(tag, { hour: 'numeric', hour12: true, timeZone: 'UTC' });
    const at = (hour: number) => format.formatToParts(Date.UTC(2000, 0, 1, hour)).find((p) => p.type === 'dayPeriod')?.value;
    return [at(9) ?? 'AM', at(21) ?? 'PM'];
  } catch {
    return ['AM', 'PM'];
  }
}

/** Characters a formula separator may not be: they mean something else in a formula. */
const RESERVED_IN_FORMULAS = /[\p{L}\p{N}\s"'(){}+\-*/^&=<>%@#!:$_]/u;

/**
 * Register (or replace) a locale, so `resolveLocale(tag)` finds it.
 *
 * @throws {RangeError} When its formula syntax would be ambiguous: the decimal
 *   separator is the argument or an array separator, a separator is not a
 *   single character, or one is a character formulas already use; or when two
 *   units of its number format codes share a letter
 */
export function defineLocale(tag: string, def: Omit<LocaleDefinition, 'tag'>): LocaleDefinition {
  const f = def.formula;
  for (const [key, ch] of Object.entries(f)) {
    if ([...ch].length !== 1 || RESERVED_IN_FORMULAS.test(ch)) {
      throw new RangeError(`Formula ${key} separator must be one character formulas do not otherwise use: ${JSON.stringify(ch)}`);
    }
  }
  if (f.decimal === f.argSep || f.decimal === f.arrayCol || f.decimal === f.arrayRow) {
    throw new RangeError('The decimal separator must differ from the argument and array separators');
  }
  if (f.arrayCol === f.arrayRow) throw new RangeError('The array column and row separators must differ');
  if (def.number.decimal === def.number.group) throw new RangeError('The decimal and thousands separators must differ');
  const words = def.formatCode;
  if (words) {
    const letters = [words.year, words.month, words.day, words.hour, words.minute, words.second].map((l) => l.toLowerCase());
    // Months and minutes may share theirs, as in English: which one it is follows from what is around it
    const own = letters.filter((_, i) => i !== 4 || letters[4] !== letters[1]);
    if (letters.some((l) => !/^\p{L}$/u.test(l)) || new Set(own).size !== own.length) {
      throw new RangeError('Each date unit of the number format codes must be one letter, and only month and minute may share theirs');
    }
  }
  const copy = JSON.parse(JSON.stringify({ ...def, tag })) as LocaleDefinition;
  copy.date.dayPeriods ??= runtimeDayPeriods(tag);
  const locale = deepFreeze(copy);
  registry.set(tag.toLowerCase(), locale);
  return locale;
}
