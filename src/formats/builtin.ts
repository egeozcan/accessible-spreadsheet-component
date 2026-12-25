/** Number formats `.xlsx` files refer to by id instead of writing their code (ECMA-376 18.8.30, en-US). */
const CODES: Readonly<Record<number, string>> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  5: '"$"#,##0_);\\("$"#,##0\\)',
  6: '"$"#,##0_);[Red]\\("$"#,##0\\)',
  7: '"$"#,##0.00_);\\("$"#,##0.00\\)',
  8: '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  // As an English Excel shows them; ECMA-376 lists mm-dd-yy and m/d/yy h:mm
  14: 'm/d/yyyy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yyyy h:mm',
  37: '#,##0_);\\(#,##0\\)',
  38: '#,##0_);[Red]\\(#,##0\\)',
  39: '#,##0.00_);\\(#,##0.00\\)',
  40: '#,##0.00_);[Red]\\(#,##0.00\\)',
  41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
  42: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
  44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mm:ss.0',
  48: '##0.0E+0',
  49: '@',
};

/**
 * Ids Excel shows by the system's region (its currency, its date order), so
 * a code can't be written as one of them without changing what others see.
 */
const REGIONAL = new Set([5, 6, 7, 8, 14, 15, 16, 17, 22, 37, 38, 39, 40, 41, 42, 43, 44]);

const IDS = new Map(Object.entries(CODES).filter(([id]) => !REGIONAL.has(Number(id))).map(([id, code]) => [code, Number(id)]));

/** The code of a built-in number format, or undefined for an id that is not one (or depends on an East Asian locale). */
export function builtinFormatCode(id: number): string | undefined {
  return CODES[id];
}

/** The id that means exactly this code in every region, or undefined: the code itself has to be written. */
export function builtinFormatId(code: string): number | undefined {
  return IDS.get(code);
}
