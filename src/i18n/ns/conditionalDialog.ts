import type { Message } from '../messages.js';

/** The conditional-format rule manager (`<y11n-conditional-format-dialog>`). */
export interface ConditionalDialogStrings {
  // ─── The rule list ─────────────────────────────────────
  /** The dialog's heading while it lists the rules */
  title: Message;
  noRules: Message;
  orderHint: Message;
  /** Accessible name of the list of rules */
  rulesList: Message;
  /** A rule in the list with the label its author gave it */
  ruleWithLabel: Message;
  /** The checkbox beside a rule in the list */
  stopIfTrue: Message;
  edit: Message;
  moveUp: Message;
  moveDown: Message;
  delete: Message;
  newRule: Message;
  close: Message;

  // ─── The form ──────────────────────────────────────────
  /** The form's heading for a rule being changed */
  editRuleTitle: Message;
  /** The form's heading for a new rule */
  newRuleTitle: Message;
  appliesTo: Message;
  ruleType: Message;
  /** Groups of rule types */
  groupHighlight: Message;
  groupTopBottom: Message;
  groupFormula: Message;
  groupGraphics: Message;
  /** Rule types */
  kindCellValue: Message;
  kindText: Message;
  kindDate: Message;
  kindBlanks: Message;
  kindNotBlanks: Message;
  kindErrors: Message;
  kindNotErrors: Message;
  kindDuplicates: Message;
  kindUnique: Message;
  kindTop: Message;
  kindBottom: Message;
  kindAboveAverage: Message;
  kindBelowAverage: Message;
  kindFormula: Message;
  kindColorScale: Message;
  kindDataBar: Message;
  kindIconSet: Message;

  /** Cell value rule: the comparison select's label and options */
  cellValueIs: Message;
  greaterThan: Message;
  greaterThanOrEqual: Message;
  lessThan: Message;
  lessThanOrEqual: Message;
  equal: Message;
  notEqual: Message;
  between: Message;
  notBetween: Message;
  value: Message;
  firstValue: Message;
  secondValue: Message;
  valueHint: Message;

  /** Text rule: the operator select's label and options */
  cellText: Message;
  contains: Message;
  notContains: Message;
  beginsWith: Message;
  endsWith: Message;
  text: Message;

  dateIs: Message;

  topCount: Message;
  bottomCount: Message;
  percentOfRange: Message;
  includeAverage: Message;

  formulaField: Message;
  /** Hint under the formula field; `{cell}` is the range's first cell */
  formulaHintAt: Message;
  /** The same hint while the range is not a valid range */
  formulaHint: Message;

  useMidpoint: Message;
  lowest: Message;
  midpoint: Message;
  highest: Message;
  scaleHint: Message;

  customBarColor: Message;
  barColor: Message;
  showValueBar: Message;

  icons: Message;
  /** Accessible name of the icon preview; `{icons}` are the icon labels */
  iconOrder: Message;
  reverseIcons: Message;
  showValueIcon: Message;

  /** The format fieldset */
  format: Message;
  style: Message;
  presetRed: Message;
  presetYellow: Message;
  presetGreen: Message;
  presetCustom: Message;
  bold: Message;
  italic: Message;
  underline: Message;
  strikethrough: Message;
  textColor: Message;
  fillColor: Message;
  stopIfTrueLong: Message;

  labelField: Message;
  labelHint: Message;
  /** Added to the label hint: what is read when the label is empty */
  defaultLabelScale: Message;
  defaultLabelBar: Message;
  defaultLabelIcon: Message;
  defaultLabel: Message;

  save: Message;
  addRule: Message;
  cancel: Message;

  // ─── Errors ────────────────────────────────────────────
  errorRange: Message;
  errorOutsideGrid: Message;
  errorValue: Message;
  errorValue2: Message;
  errorText: Message;
  errorPercent: Message;
  errorRank: Message;
  errorFormula: Message;
  /** A formula has the locale's decimal separator where an argument separator belongs */
  errorArgumentSeparator: Message;
}

export const conditionalDialogEn: ConditionalDialogStrings = {
  title: 'Conditional formatting',
  noRules: 'No rules yet.',
  orderHint: 'Rules apply from the top: where two rules set the same thing, the higher one wins.',
  rulesList: 'Rules, highest priority first',
  ruleWithLabel: '{description} ({label})',
  stopIfTrue: 'Stop if true',
  edit: 'Edit',
  moveUp: 'Move up',
  moveDown: 'Move down',
  delete: 'Delete',
  newRule: 'New rule',
  close: 'Close',

  editRuleTitle: 'Edit rule',
  newRuleTitle: 'New rule',
  appliesTo: 'Applies to',
  ruleType: 'Rule type',
  groupHighlight: 'Highlight cells',
  groupTopBottom: 'Top and bottom',
  groupFormula: 'Formula',
  groupGraphics: 'Graphics in the cell',
  kindCellValue: 'Cell value',
  kindText: 'Text',
  kindDate: 'Date',
  kindBlanks: 'Blank cells',
  kindNotBlanks: 'Cells that are not blank',
  kindErrors: 'Errors',
  kindNotErrors: 'Cells without errors',
  kindDuplicates: 'Duplicate values',
  kindUnique: 'Unique values',
  kindTop: 'Top values',
  kindBottom: 'Bottom values',
  kindAboveAverage: 'Above average',
  kindBelowAverage: 'Below average',
  kindFormula: 'Formula is true',
  kindColorScale: 'Color scale',
  kindDataBar: 'Data bar',
  kindIconSet: 'Icon set',

  cellValueIs: 'Cell value is',
  greaterThan: 'greater than',
  greaterThanOrEqual: 'greater than or equal to',
  lessThan: 'less than',
  lessThanOrEqual: 'less than or equal to',
  equal: 'equal to',
  notEqual: 'not equal to',
  between: 'between',
  notBetween: 'not between',
  value: 'Value',
  firstValue: 'First value',
  secondValue: 'Second value',
  valueHint: 'A number, text, or a formula such as =$B$1.',

  cellText: 'Cell text',
  contains: 'contains',
  notContains: 'does not contain',
  beginsWith: 'begins with',
  endsWith: 'ends with',
  text: 'Text',

  dateIs: 'Date is',

  topCount: 'How many of the highest values',
  bottomCount: 'How many of the lowest values',
  percentOfRange: 'Percent of the range',
  includeAverage: 'Include values equal to the average',

  formulaField: 'Format cells where this formula is true',
  formulaHintAt:
    'Write it for the first cell of the range ({cell}). It is adjusted for the other cells like a filled formula.',
  formulaHint: 'Write it for the first cell of the range. It is adjusted for the other cells like a filled formula.',

  useMidpoint: 'Use a midpoint color',
  lowest: 'Lowest',
  midpoint: 'Midpoint',
  highest: 'Highest',
  scaleHint: 'Each cell also says where it is on the scale, as a percentage.',

  customBarColor: 'Custom bar color',
  barColor: 'Bar color',
  showValueBar: 'Show the value beside the bar',

  icons: 'Icons',
  iconOrder: 'Lowest to highest: {icons}',
  reverseIcons: 'Reverse the icon order',
  showValueIcon: 'Show the value beside the icon',

  format: 'Format',
  style: 'Style',
  presetRed: 'Light red fill with dark red text',
  presetYellow: 'Yellow fill with dark yellow text',
  presetGreen: 'Green fill with dark green text',
  presetCustom: 'Custom',
  bold: 'Bold',
  italic: 'Italic',
  underline: 'Underline',
  strikethrough: 'Strikethrough',
  textColor: 'Text color',
  fillColor: 'Fill color',
  stopIfTrueLong: 'Stop if true (skip lower rules for cells that match)',

  labelField: 'Label for screen readers (optional)',
  labelHint: 'Read out with each cell the rule applies to, so its meaning does not depend on color.',
  defaultLabelScale: 'Left empty, it is “{label}” and the cell’s position on it, such as “{example}”.',
  defaultLabelBar: 'Left empty, it is “{label}” and the bar’s position, such as “{example}”.',
  defaultLabelIcon: 'Left empty, the icon’s name is read, such as “{icon}”.',
  defaultLabel: 'Left empty, it is “{description}”.',

  save: 'Save',
  addRule: 'Add rule',
  cancel: 'Cancel',

  errorRange: 'Enter a range such as A1:C10',
  errorOutsideGrid: 'The range is outside the grid',
  errorValue: 'Enter a value to compare with',
  errorValue2: 'Enter the second value',
  errorText: 'Enter the text to look for',
  errorPercent: 'Enter a whole percentage from 1 to 100',
  errorRank: 'Enter a whole number of 1 or more',
  errorFormula: 'Enter a formula',
  errorArgumentSeparator: 'Separate the arguments with {separator}',
};

export const conditionalDialogTr: ConditionalDialogStrings = {
  title: 'Koşullu Biçimlendirme',
  noRules: 'Henüz kural yok.',
  orderHint: 'Kurallar yukarıdan aşağıya uygulanır: iki kural aynı şeyi ayarladığında üstteki geçerli olur.',
  rulesList: 'Kurallar, en yüksek öncelikli önce',
  ruleWithLabel: '{description} ({label})',
  stopIfTrue: 'Doğruysa dur',
  edit: 'Düzenle',
  moveUp: 'Yukarı taşı',
  moveDown: 'Aşağı taşı',
  delete: 'Sil',
  newRule: 'Yeni kural',
  close: 'Kapat',

  editRuleTitle: 'Kuralı düzenle',
  newRuleTitle: 'Yeni kural',
  appliesTo: 'Uygulandığı yer',
  ruleType: 'Kural türü',
  groupHighlight: 'Hücreleri vurgula',
  groupTopBottom: 'İlk ve son',
  groupFormula: 'Formül',
  groupGraphics: 'Hücre içi grafikler',
  kindCellValue: 'Hücre değeri',
  kindText: 'Metin',
  kindDate: 'Tarih',
  kindBlanks: 'Boş hücreler',
  kindNotBlanks: 'Boş olmayan hücreler',
  kindErrors: 'Hatalar',
  kindNotErrors: 'Hata içermeyen hücreler',
  kindDuplicates: 'Yinelenen değerler',
  kindUnique: 'Benzersiz değerler',
  kindTop: 'En yüksek değerler',
  kindBottom: 'En düşük değerler',
  kindAboveAverage: 'Ortalamanın üstünde',
  kindBelowAverage: 'Ortalamanın altında',
  kindFormula: 'Formül doğru olduğunda',
  kindColorScale: 'Renk ölçeği',
  kindDataBar: 'Veri çubuğu',
  kindIconSet: 'Simge kümesi',

  cellValueIs: 'Hücre değeri',
  greaterThan: 'büyüktür',
  greaterThanOrEqual: 'büyük veya eşittir',
  lessThan: 'küçüktür',
  lessThanOrEqual: 'küçük veya eşittir',
  equal: 'eşittir',
  notEqual: 'eşit değildir',
  between: 'arasındadır',
  notBetween: 'arasında değildir',
  value: 'Değer',
  firstValue: 'Birinci değer',
  secondValue: 'İkinci değer',
  valueHint: 'Bir sayı, metin veya =$B$1 gibi bir formül.',

  cellText: 'Hücre metni',
  contains: 'içerir',
  notContains: 'içermez',
  beginsWith: 'ile başlar',
  endsWith: 'ile biter',
  text: 'Metin',

  dateIs: 'Tarih',

  topCount: 'En yüksek kaç değer',
  bottomCount: 'En düşük kaç değer',
  percentOfRange: 'Aralığın yüzdesi olarak',
  includeAverage: 'Ortalamaya eşit değerleri de dahil et',

  formulaField: 'Bu formülün doğru olduğu hücreleri biçimlendir',
  formulaHintAt:
    'Formülü aralığın ilk hücresi ({cell}) için yazın. Diğer hücreler için, doldurulan bir formül gibi uyarlanır.',
  formulaHint: 'Formülü aralığın ilk hücresi için yazın. Diğer hücreler için, doldurulan bir formül gibi uyarlanır.',

  useMidpoint: 'Orta nokta rengi kullan',
  lowest: 'En düşük',
  midpoint: 'Orta nokta',
  highest: 'En yüksek',
  scaleHint: 'Her hücre ölçekteki yerini yüzde olarak da bildirir.',

  customBarColor: 'Özel çubuk rengi',
  barColor: 'Çubuk rengi',
  showValueBar: 'Değeri çubuğun yanında göster',

  icons: 'Simgeler',
  iconOrder: 'En düşükten en yükseğe: {icons}',
  reverseIcons: 'Simge sırasını ters çevir',
  showValueIcon: 'Değeri simgenin yanında göster',

  format: 'Biçim',
  style: 'Stil',
  presetRed: 'Açık kırmızı dolgu ve koyu kırmızı metin',
  presetYellow: 'Sarı dolgu ve koyu sarı metin',
  presetGreen: 'Yeşil dolgu ve koyu yeşil metin',
  presetCustom: 'Özel',
  bold: 'Kalın',
  italic: 'İtalik',
  underline: 'Altı çizili',
  strikethrough: 'Üstü çizili',
  textColor: 'Yazı tipi rengi',
  fillColor: 'Dolgu rengi',
  stopIfTrueLong: 'Doğruysa dur (eşleşen hücrelerde alttaki kuralları atla)',

  labelField: 'Ekran okuyucular için etiket (isteğe bağlı)',
  labelHint: 'Kuralın uygulandığı her hücreyle birlikte okunur; böylece anlamı renge bağlı kalmaz.',
  defaultLabelScale: 'Boş bırakılırsa “{label}” ve hücrenin ölçekteki yeri okunur, örneğin “{example}”.',
  defaultLabelBar: 'Boş bırakılırsa “{label}” ve çubuğun yeri okunur, örneğin “{example}”.',
  defaultLabelIcon: 'Boş bırakılırsa simgenin adı okunur, örneğin “{icon}”.',
  defaultLabel: 'Boş bırakılırsa “{description}” okunur.',

  save: 'Kaydet',
  addRule: 'Kural ekle',
  cancel: 'İptal',

  errorRange: 'A1:C10 gibi bir aralık girin',
  errorOutsideGrid: 'Aralık tablonun dışında',
  errorValue: 'Karşılaştırılacak bir değer girin',
  errorValue2: 'İkinci değeri girin',
  errorText: 'Aranacak metni girin',
  errorPercent: '1 ile 100 arasında tam sayı bir yüzde girin',
  errorRank: '1 veya daha büyük bir tam sayı girin',
  errorFormula: 'Bir formül girin',
  errorArgumentSeparator: 'Bağımsız değişkenleri {separator} ile ayırın',
};
