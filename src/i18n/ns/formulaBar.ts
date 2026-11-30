/** Messages of `<y11n-formula-bar>`: its Name Box, mode switch and input. */

export interface FormulaBarStrings {
  /** Accessible name of the Name Box */
  nameBox: string;
  /** Tooltip of the Name Box */
  nameBoxTitle: string;
  /** Accessible name of the Raw / Formatted button group */
  modeGroup: string;
  /** Button: show the formula (or value as typed) */
  modeRaw: string;
  /** Button: show the value as the cell displays it */
  modeFormatted: string;
  /** Accessible name of the input that edits the active cell */
  input: string;
}

export const formulaBarEn: FormulaBarStrings = {
  nameBox: 'Name box',
  nameBoxTitle: 'Name box: type a cell, a range or a name and press Enter',
  modeGroup: 'Formula bar mode',
  modeRaw: 'Raw',
  modeFormatted: 'Formatted',
  input: 'Formula bar',
};

export const formulaBarTr: FormulaBarStrings = {
  nameBox: 'Ad Kutusu',
  nameBoxTitle: 'Ad Kutusu: bir hücre, aralık veya ad yazıp Enter tuşuna basın',
  modeGroup: 'Formül çubuğu görünümü',
  modeRaw: 'Ham',
  modeFormatted: 'Biçimli',
  input: 'Formül çubuğu',
};
