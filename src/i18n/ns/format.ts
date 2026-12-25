import type { Message } from '../messages.js';
import type { FormatCategory, NegativeStyle } from '../../formats/categories.js';
import type { FormatCodeReason } from '../../formats/code.js';
import type { ColorWord } from '../../formats/color-words.js';
import type { BorderPreset } from '../../formats/borders.js';
import type { BorderStyle } from '../../types.js';

/**
 * Cell formats: how values are said that show their meaning by color or
 * shape, a format in words ("Describe cell"), and the Format cells dialog.
 * The `said…` messages follow each other in one sentence, with commas.
 */
export interface FormatStrings {
  // ─── Values ───
  /** A negative number shown without a minus sign (red, in brackets): `{value}` is the number without brackets */
  negativeNumber: Message;
  /** A negative date or time, shown as `####` */
  negativeDate: Message;
  /** A value the format has no way to show; `{value}` is the plain number */
  notShowable: Message;

  // ─── Colors ───
  colors: Record<ColorWord, Message>;
  lightColor: Message;
  darkColor: Message;

  // ─── A format in words ───
  bold: Message;
  italic: Message;
  underline: Message;
  strikethrough: Message;
  saidTextColor: Message;
  saidFill: Message;
  saidFont: Message;
  saidFontSize: Message;
  saidLeft: Message;
  saidCenter: Message;
  saidRight: Message;
  saidTop: Message;
  saidMiddle: Message;
  saidBottom: Message;
  saidIndent: Message;
  saidWrap: Message;
  /** Text with line breaks */
  saidLines: Message;
  /** `{line}` is a line style, or `coloredLine` */
  saidAllBorders: Message;
  saidTopBorder: Message;
  saidRightBorder: Message;
  saidBottomBorder: Message;
  saidLeftBorder: Message;
  saidNumberFormat: Message;
  /** A cell with no format at all */
  saidNone: Message;
  /** The cell can be changed while its sheet is protected */
  saidUnlocked: Message;
  lineStyles: Record<BorderStyle, Message>;
  /** `{style}` is a line style, `{color}` a color */
  coloredLine: Message;

  // ─── Outcomes ───
  applied: Message;
  bordersSet: Message;
  bordersRemoved: Message;

  // ─── Dialog ───
  title: Message;
  /** Name of the list of tabs */
  tabs: Message;
  number: Message;
  alignment: Message;
  font: Message;
  border: Message;
  fill: Message;
  protection: Message;
  apply: Message;
  cancel: Message;
  /** A choice for "the selected cells have different ones" */
  mixed: Message;

  category: Message;
  categories: Record<FormatCategory, Message>;
  categoryHints: Record<'general' | 'accounting' | 'text', Message>;
  sample: Message;
  /** `{text}` is the sample, `{color}` its color */
  sampleColored: Message;
  decimals: Message;
  decimalsProblem: Message;
  thousands: Message;
  symbol: Message;
  noSymbol: Message;
  negatives: Message;
  /** After an example of each: how it looks */
  negativeStyles: Record<NegativeStyle, Message>;
  type: Message;
  code: Message;
  codeHint: Message;
  knownCodes: Message;
  pickCode: Message;
  /** For the arrow keys, which only go through them */
  pickCodeHint: Message;
  /** Why a code can't be read; `{position}` in `problemAt` counts from 1 */
  problems: Record<FormatCodeReason, Message>;
  problemAt: Message;

  horizontal: Message;
  vertical: Message;
  alignGeneral: Message;
  alignLeft: Message;
  alignCenter: Message;
  alignRight: Message;
  alignTop: Message;
  alignMiddle: Message;
  alignBottom: Message;
  indent: Message;
  indentHint: Message;
  wrap: Message;

  family: Message;
  familyHint: Message;
  familyProblem: Message;
  size: Message;
  sizeHint: Message;
  sizeProblem: Message;
  styles: Message;
  textColor: Message;
  automatic: Message;
  /** The colour is not set: the grid's own, or no fill */
  noColor: Message;
  /** Accessible name of the button that removes a color; `{field}` is the color's label */
  removeColor: Message;
  /** Sets the color its field starts with */
  startColor: Message;
  fillColor: Message;
  noFill: Message;
  contrast: Message;
  contrastLow: Message;

  presets: Message;
  presetNames: Record<BorderPreset, Message>;
  edges: Message;
  edgesHint: Message;
  lineStyle: Message;
  lineColor: Message;

  locked: Message;
  lockedHint: Message;
  lockedSheet: Message;
}

export const formatEn: FormatStrings = {
  negativeNumber: 'minus {value}',
  negativeDate: "negative time, can't be shown",
  notShowable: "{value}, can't be shown in this format",

  colors: {
    black: 'black', white: 'white', gray: 'gray', red: 'red', orange: 'orange', brown: 'brown',
    yellow: 'yellow', green: 'green', teal: 'teal', blue: 'blue', purple: 'purple', pink: 'pink',
  },
  lightColor: 'light {color}',
  darkColor: 'dark {color}',

  bold: 'bold',
  italic: 'italic',
  underline: 'underlined',
  strikethrough: 'struck through',
  saidTextColor: '{color} text',
  saidFill: '{color} fill',
  saidFont: 'font {font}',
  saidFontSize: 'size {size}',
  saidLeft: 'aligned left',
  saidCenter: 'centered',
  saidRight: 'aligned right',
  saidTop: 'at the top',
  saidMiddle: 'in the middle',
  saidBottom: 'at the bottom',
  saidIndent: { one: 'indented {count} step', other: 'indented {count} steps' },
  saidWrap: 'wrapped',
  saidLines: 'text in {count} lines',
  saidAllBorders: 'borders {line}',
  saidTopBorder: 'top border {line}',
  saidRightBorder: 'right border {line}',
  saidBottomBorder: 'bottom border {line}',
  saidLeftBorder: 'left border {line}',
  saidNumberFormat: 'format {code}',
  saidNone: 'no format',
  saidUnlocked: 'unlocked',
  lineStyles: { thin: 'thin', medium: 'medium', thick: 'thick', dashed: 'dashed', dotted: 'dotted', double: 'double', hair: 'hairline' },
  coloredLine: '{style} {color}',

  applied: { one: 'Format applied to {count} cell', other: 'Format applied to {count} cells' },
  bordersSet: 'Borders set: {borders}',
  bordersRemoved: 'Borders removed',

  title: 'Format cells',
  tabs: 'Kinds of format',
  number: 'Number',
  alignment: 'Alignment',
  font: 'Font',
  border: 'Border',
  fill: 'Fill',
  protection: 'Protection',
  apply: 'Apply',
  cancel: 'Cancel',
  mixed: 'Different values',

  category: 'Category',
  categories: {
    general: 'General', number: 'Number', currency: 'Currency', accounting: 'Accounting', date: 'Date', time: 'Time',
    percent: 'Percentage', fraction: 'Fraction', scientific: 'Scientific', text: 'Text', custom: 'Custom',
  },
  categoryHints: {
    general: 'Shows values as they are, with no particular number format.',
    accounting: 'Lines up currency symbols and decimal points in a column.',
    text: 'Shows what was entered. Values that are numbers stay numbers.',
  },
  sample: 'Sample',
  sampleColored: '{text} ({color})',
  decimals: 'Decimal places',
  decimalsProblem: 'Enter a whole number from 0 to 20',
  thousands: 'Thousands separator',
  symbol: 'Symbol',
  noSymbol: 'None',
  negatives: 'Negative numbers',
  negativeStyles: { minus: 'minus sign', red: 'red, no sign', brackets: 'in brackets', 'red-brackets': 'red, in brackets' },
  type: 'Type',
  code: 'Format code',
  codeHint: 'Up to four parts with ; between them: positive, negative, zero, text.',
  knownCodes: 'Start from',
  pickCode: 'Choose a code…',
  pickCodeHint: 'Press Enter to use the code',
  problems: {
    quote: 'A " is not closed',
    bracket: 'A [ is not closed',
    escape: 'A character is missing after \\, _ or *',
    'unknown-bracket': 'What is in [ ] is not a color, condition, currency or elapsed time',
    condition: 'A condition is not allowed here',
    comma: 'A thousands separator is not allowed among the decimals',
    mixed: 'A date, a number and text (@) cannot be in the same part',
    word: 'Letters need quotes: "text"',
    sections: 'There are more than four parts',
    'text-section': '@ is only allowed in the last part',
    'too-long': 'The code is longer than 255 characters',
  },
  problemAt: '{problem} (character {position})',

  horizontal: 'Horizontal',
  vertical: 'Vertical',
  alignGeneral: 'Default',
  alignLeft: 'Left',
  alignCenter: 'Center',
  alignRight: 'Right',
  alignTop: 'Top',
  alignMiddle: 'Middle',
  alignBottom: 'Bottom',
  indent: 'Indent',
  indentHint: 'Steps from the cell’s edge, 0 to 15',
  wrap: 'Wrap text',

  family: 'Font',
  familyHint: 'Empty for the grid’s own font. A font that is not on the reader’s device is replaced.',
  familyProblem: 'Use font names of letters, digits, spaces and hyphens, with commas between them',
  size: 'Size',
  sizeHint: 'Pixels, 1 to 545. Empty for the grid’s own size',
  sizeProblem: 'Enter a number from 1 to 545',
  styles: 'Style',
  textColor: 'Text color',
  automatic: 'Automatic',
  noColor: 'automatic',
  removeColor: 'Remove {field}',
  startColor: 'Use {color}',
  fillColor: 'Fill color',
  noFill: 'No fill',
  contrast: 'Contrast of text and fill: {ratio} to 1',
  contrastLow: 'Contrast of text and fill: {ratio} to 1, hard to read (4.5 or more is easy)',

  presets: 'Presets',
  presetNames: {
    none: 'No border', all: 'All borders', outline: 'Outline', inside: 'Inside borders', insideHorizontal: 'Inside horizontal border',
    insideVertical: 'Inside vertical border', top: 'Top border', right: 'Right border', bottom: 'Bottom border', left: 'Left border',
  },
  edges: 'Borders',
  edgesHint: 'Choose the line first, then where to draw it.',
  lineStyle: 'Line',
  lineColor: 'Line color',

  locked: 'Locked',
  lockedHint: 'Has an effect once the sheet is protected: locked cells can then not be changed. Undo does not bring this back.',
  lockedSheet: 'The sheet is protected, so this can’t be changed now.',
};

export const formatTr: FormatStrings = {
  negativeNumber: 'eksi {value}',
  negativeDate: 'negatif saat, gösterilemiyor',
  notShowable: '{value}, bu biçimde gösterilemiyor',

  colors: {
    black: 'siyah', white: 'beyaz', gray: 'gri', red: 'kırmızı', orange: 'turuncu', brown: 'kahverengi',
    yellow: 'sarı', green: 'yeşil', teal: 'camgöbeği', blue: 'mavi', purple: 'mor', pink: 'pembe',
  },
  lightColor: 'açık {color}',
  darkColor: 'koyu {color}',

  bold: 'kalın',
  italic: 'italik',
  underline: 'altı çizili',
  strikethrough: 'üstü çizili',
  saidTextColor: 'metin rengi {color}',
  saidFill: 'dolgu {color}',
  saidFont: 'yazı tipi {font}',
  saidFontSize: 'boyut {size}',
  saidLeft: 'sola hizalı',
  saidCenter: 'ortalı',
  saidRight: 'sağa hizalı',
  saidTop: 'üste hizalı',
  saidMiddle: 'dikeyde ortalı',
  saidBottom: 'alta hizalı',
  saidIndent: '{count} adım girintili',
  saidWrap: 'metin kaydırılıyor',
  saidLines: '{count} satırlık metin',
  saidAllBorders: 'kenarlıklar {line}',
  saidTopBorder: 'üst kenarlık {line}',
  saidRightBorder: 'sağ kenarlık {line}',
  saidBottomBorder: 'alt kenarlık {line}',
  saidLeftBorder: 'sol kenarlık {line}',
  saidNumberFormat: 'biçim {code}',
  saidNone: 'biçim yok',
  saidUnlocked: 'kilitli değil',
  lineStyles: { thin: 'ince', medium: 'orta', thick: 'kalın', dashed: 'kesik çizgili', dotted: 'noktalı', double: 'çift', hair: 'kıl çizgi' },
  coloredLine: '{style} {color}',

  applied: 'Biçim {count} hücreye uygulandı',
  bordersSet: 'Kenarlıklar ayarlandı: {borders}',
  bordersRemoved: 'Kenarlıklar kaldırıldı',

  title: 'Hücreleri biçimlendir',
  tabs: 'Biçim türleri',
  number: 'Sayı',
  alignment: 'Hizalama',
  font: 'Yazı tipi',
  border: 'Kenarlık',
  fill: 'Dolgu',
  protection: 'Koruma',
  apply: 'Uygula',
  cancel: 'İptal',
  mixed: 'Farklı değerler',

  category: 'Kategori',
  categories: {
    general: 'Genel', number: 'Sayı', currency: 'Para birimi', accounting: 'Muhasebe', date: 'Tarih', time: 'Saat',
    percent: 'Yüzde', fraction: 'Kesir', scientific: 'Bilimsel', text: 'Metin', custom: 'Özel',
  },
  categoryHints: {
    general: 'Değerleri belirli bir sayı biçimi olmadan, olduğu gibi gösterir.',
    accounting: 'Bir sütundaki para birimi simgelerini ve ondalık ayırıcıları hizalar.',
    text: 'Girileni gösterir. Sayı olan değerler sayı olarak kalır.',
  },
  sample: 'Örnek',
  sampleColored: '{text} ({color})',
  decimals: 'Ondalık basamak',
  decimalsProblem: '0 ile 20 arasında bir tam sayı girin',
  thousands: 'Binlik ayırıcı',
  symbol: 'Simge',
  noSymbol: 'Yok',
  negatives: 'Negatif sayılar',
  negativeStyles: { minus: 'eksi işaretli', red: 'kırmızı, işaretsiz', brackets: 'parantez içinde', 'red-brackets': 'kırmızı, parantez içinde' },
  type: 'Tür',
  code: 'Biçim kodu',
  codeHint: 'Aralarında ; olan en çok dört bölüm: pozitif, negatif, sıfır, metin.',
  knownCodes: 'Başlangıç kodu',
  pickCode: 'Bir kod seçin…',
  pickCodeHint: 'Kodu kullanmak için Enter tuşuna basın',
  problems: {
    quote: 'Bir " kapatılmamış',
    bracket: 'Bir [ kapatılmamış',
    escape: '\\, _ veya * işaretinden sonra bir karakter eksik',
    'unknown-bracket': '[ ] içindeki bir renk, koşul, para birimi veya geçen süre değil',
    condition: 'Burada koşul kullanılamaz',
    comma: 'Ondalık basamaklar arasında binlik ayırıcı kullanılamaz',
    mixed: 'Tarih, sayı ve metin (@) aynı bölümde olamaz',
    word: 'Harfler tırnak içinde olmalı: "metin"',
    sections: 'Dörtten fazla bölüm var',
    'text-section': '@ yalnızca son bölümde kullanılabilir',
    'too-long': 'Kod 255 karakterden uzun',
  },
  problemAt: '{problem} ({position}. karakter)',

  horizontal: 'Yatay',
  vertical: 'Dikey',
  alignGeneral: 'Varsayılan',
  alignLeft: 'Sol',
  alignCenter: 'Orta',
  alignRight: 'Sağ',
  alignTop: 'Üst',
  alignMiddle: 'Orta',
  alignBottom: 'Alt',
  indent: 'Girinti',
  indentHint: 'Hücre kenarından adım sayısı, 0 ile 15 arası',
  wrap: 'Metni kaydır',

  family: 'Yazı tipi',
  familyHint: 'Tablonun kendi yazı tipi için boş bırakın. Okurun aygıtında olmayan yazı tipinin yerine başkası gösterilir.',
  familyProblem: 'Harf, rakam, boşluk ve tireden oluşan yazı tipi adları kullanın, aralarına virgül koyun',
  size: 'Boyut',
  sizeHint: 'Piksel, 1 ile 545 arası. Tablonun kendi boyutu için boş bırakın',
  sizeProblem: '1 ile 545 arasında bir sayı girin',
  styles: 'Stil',
  textColor: 'Metin rengi',
  automatic: 'Otomatik',
  noColor: 'otomatik',
  removeColor: 'Kaldır: {field}',
  startColor: 'Kullan: {color}',
  fillColor: 'Dolgu rengi',
  noFill: 'Dolgu yok',
  contrast: 'Metin ve dolgu kontrastı: {ratio}:1',
  contrastLow: 'Metin ve dolgu kontrastı: {ratio}:1, okunması zor (4,5 ve üzeri kolay okunur)',

  presets: 'Hazır ayarlar',
  presetNames: {
    none: 'Kenarlık yok', all: 'Tüm kenarlıklar', outline: 'Dış kenarlıklar', inside: 'İç kenarlıklar', insideHorizontal: 'Yatay iç kenarlık',
    insideVertical: 'Dikey iç kenarlık', top: 'Üst kenarlık', right: 'Sağ kenarlık', bottom: 'Alt kenarlık', left: 'Sol kenarlık',
  },
  edges: 'Kenarlıklar',
  edgesHint: 'Önce çizgiyi, sonra nereye çizileceğini seçin.',
  lineStyle: 'Çizgi',
  lineColor: 'Çizgi rengi',

  locked: 'Kilitli',
  lockedHint: 'Sayfa korunduğunda etkili olur: kilitli hücreler o zaman değiştirilemez. Bu değişiklik Geri al ile geri alınamaz.',
  lockedSheet: 'Sayfa korumalı olduğu için bu şimdi değiştirilemiyor.',
};
