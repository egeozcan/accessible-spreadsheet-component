import type { Message } from '../messages.js';

/**
 * Conditional-format rule descriptions (`describeCondition`), the labels the
 * evaluator announces with a cell, icon-set names and icon labels, and date
 * periods. Descriptions are lower case: they are read inside sentences and
 * as cell labels.
 */
export interface ConditionalStrings {
  /** Cell value rules; `{value}` is the operand (a number or a formula) */
  greaterThan: Message;
  greaterThanOrEqual: Message;
  lessThan: Message;
  lessThanOrEqual: Message;
  equal: Message;
  notEqual: Message;
  between: Message;
  notBetween: Message;
  /** Text rules; `{text}` is what is looked for */
  contains: Message;
  notContains: Message;
  beginsWith: Message;
  endsWith: Message;
  /** A date rule; `{period}` is one of the period texts below */
  dated: Message;
  blank: Message;
  notBlank: Message;
  error: Message;
  noError: Message;
  duplicate: Message;
  unique: Message;
  /** Top/bottom rules: `{rank}` values, or `{rank}` percent of them */
  top: Message;
  topPercent: Message;
  bottom: Message;
  bottomPercent: Message;
  aboveAverage: Message;
  averageOrAbove: Message;
  belowAverage: Message;
  averageOrBelow: Message;
  /** A formula rule; `{formula}` is its formula */
  formula: Message;
  twoColorScale: Message;
  threeColorScale: Message;
  /** A data bar rule, and the default label read with a cell that has a bar */
  dataBar: Message;
  /** An icon-set rule; `{name}` is the icon set's name */
  iconSet: Message;
  /** The default label read with a cell a color scale colors */
  colorScale: Message;
  /** Read with a cell that has a color scale or data bar: `{label}` and where the cell is on it */
  position: Message;
  /** Read with a cell that has an icon from a rule with a label */
  labeledIcon: Message;

  /** Date periods as read in a sentence */
  periodYesterday: Message;
  periodToday: Message;
  periodTomorrow: Message;
  periodLast7Days: Message;
  periodLastWeek: Message;
  periodThisWeek: Message;
  periodNextWeek: Message;
  periodLastMonth: Message;
  periodThisMonth: Message;
  periodNextMonth: Message;

  /** Icon-set names, for menus and descriptions */
  arrows3: Message;
  arrows5: Message;
  shapes3: Message;
  symbols3: Message;
  bars5: Message;

  /** Icon labels: what is read for each icon */
  downArrow: Message;
  diagonalDownArrow: Message;
  sidewaysArrow: Message;
  diagonalUpArrow: Message;
  upArrow: Message;
  redDiamond: Message;
  yellowTriangle: Message;
  greenCircle: Message;
  cross: Message;
  exclamationMark: Message;
  checkMark: Message;
  /** A bars icon: `{filled}` of its 4 bars are filled */
  bars: Message;
}

export const conditionalEn: ConditionalStrings = {
  greaterThan: 'greater than {value}',
  greaterThanOrEqual: 'greater than or equal to {value}',
  lessThan: 'less than {value}',
  lessThanOrEqual: 'less than or equal to {value}',
  equal: 'equal to {value}',
  notEqual: 'not equal to {value}',
  between: 'between {value} and {value2}',
  notBetween: 'not between {value} and {value2}',
  contains: 'contains "{text}"',
  notContains: 'does not contain "{text}"',
  beginsWith: 'begins with "{text}"',
  endsWith: 'ends with "{text}"',
  dated: 'dated {period}',
  blank: 'blank',
  notBlank: 'not blank',
  error: 'error',
  noError: 'no error',
  duplicate: 'duplicate',
  unique: 'unique',
  top: 'top {rank}',
  topPercent: 'top {rank}%',
  bottom: 'bottom {rank}',
  bottomPercent: 'bottom {rank}%',
  aboveAverage: 'above average',
  averageOrAbove: 'average or above',
  belowAverage: 'below average',
  averageOrBelow: 'average or below',
  formula: 'formula {formula}',
  twoColorScale: '2-color scale',
  threeColorScale: '3-color scale',
  dataBar: 'data bar',
  iconSet: 'icon set, {name}',
  colorScale: 'color scale',
  position: '{label} {percent}%',
  labeledIcon: '{label}: {icon}',

  periodYesterday: 'yesterday',
  periodToday: 'today',
  periodTomorrow: 'tomorrow',
  periodLast7Days: 'in the last 7 days',
  periodLastWeek: 'last week',
  periodThisWeek: 'this week',
  periodNextWeek: 'next week',
  periodLastMonth: 'last month',
  periodThisMonth: 'this month',
  periodNextMonth: 'next month',

  arrows3: '3 arrows',
  arrows5: '5 arrows',
  shapes3: '3 shapes',
  symbols3: '3 symbols',
  bars5: '5 bars',

  downArrow: 'down arrow',
  diagonalDownArrow: 'diagonal down arrow',
  sidewaysArrow: 'sideways arrow',
  diagonalUpArrow: 'diagonal up arrow',
  upArrow: 'up arrow',
  redDiamond: 'red diamond',
  yellowTriangle: 'yellow triangle',
  greenCircle: 'green circle',
  cross: 'cross',
  exclamationMark: 'exclamation mark',
  checkMark: 'check mark',
  bars: '{filled} of 4 bars',
};

export const conditionalTr: ConditionalStrings = {
  greaterThan: '{value} değerinden büyük',
  greaterThanOrEqual: '{value} değerine eşit veya büyük',
  lessThan: '{value} değerinden küçük',
  lessThanOrEqual: '{value} değerine eşit veya küçük',
  equal: '{value} değerine eşit',
  notEqual: '{value} değerine eşit değil',
  between: '{value} ile {value2} arasında',
  notBetween: '{value} ile {value2} arasında değil',
  contains: '"{text}" içeriyor',
  notContains: '"{text}" içermiyor',
  beginsWith: '"{text}" ile başlıyor',
  endsWith: '"{text}" ile bitiyor',
  dated: 'tarihi {period}',
  blank: 'boş',
  notBlank: 'boş değil',
  error: 'hata',
  noError: 'hata yok',
  duplicate: 'yinelenen',
  unique: 'benzersiz',
  top: 'ilk {rank}',
  topPercent: 'ilk %{rank}',
  bottom: 'son {rank}',
  bottomPercent: 'son %{rank}',
  aboveAverage: 'ortalamanın üstünde',
  averageOrAbove: 'ortalamaya eşit veya üstünde',
  belowAverage: 'ortalamanın altında',
  averageOrBelow: 'ortalamaya eşit veya altında',
  formula: 'formül {formula}',
  twoColorScale: '2 renkli ölçek',
  threeColorScale: '3 renkli ölçek',
  dataBar: 'veri çubuğu',
  iconSet: 'simge kümesi, {name}',
  colorScale: 'renk ölçeği',
  position: '{label} %{percent}',
  labeledIcon: '{label}: {icon}',

  periodYesterday: 'dün',
  periodToday: 'bugün',
  periodTomorrow: 'yarın',
  periodLast7Days: 'son 7 gün içinde',
  periodLastWeek: 'geçen hafta',
  periodThisWeek: 'bu hafta',
  periodNextWeek: 'gelecek hafta',
  periodLastMonth: 'geçen ay',
  periodThisMonth: 'bu ay',
  periodNextMonth: 'gelecek ay',

  arrows3: '3 ok',
  arrows5: '5 ok',
  shapes3: '3 şekil',
  symbols3: '3 simge',
  bars5: '5 çubuk',

  downArrow: 'aşağı ok',
  diagonalDownArrow: 'çapraz aşağı ok',
  sidewaysArrow: 'yana ok',
  diagonalUpArrow: 'çapraz yukarı ok',
  upArrow: 'yukarı ok',
  redDiamond: 'kırmızı karo',
  yellowTriangle: 'sarı üçgen',
  greenCircle: 'yeşil daire',
  cross: 'çarpı',
  exclamationMark: 'ünlem işareti',
  checkMark: 'onay işareti',
  bars: '4 çubuktan {filled} tanesi dolu',
};
