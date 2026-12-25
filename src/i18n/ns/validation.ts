import type { Message } from '../messages.js';
import type { SheetValidationOperator, SheetValidationType } from '../../types.js';

/** Data validation stored in the workbook: what rules say, the dialog, and values that break them. */
export interface ValidationStrings {
  // ─── What a rule asks for, when it has no message of its own ───
  /** A list whose values are written in the rule; `{values}` are they, few enough to read */
  chooseOneOf: Message;
  chooseFromList: Message;
  /** `{what}` is one of `kinds`; `{min}` and `{max}` are the limits */
  ask: Record<SheetValidationOperator, Message>;
  /** The same for the length of a text */
  askLength: Record<SheetValidationOperator, Message>;
  /** What `ask` asks for */
  kinds: Record<Exclude<SheetValidationType, 'any' | 'list' | 'custom' | 'textLength'>, Message>;
  /** A rule that is a formula */
  notAllowed: Message;

  // ─── Cells ───
  /** On a cell whose value breaks its rule, for screen readers */
  notValid: Message;
  /** A value that breaks a rule that only warns or informs was kept */
  kept: Message;
  /** Several were, by a paste or fill; `{message}` is the first one's */
  keptSeveral: Message;
  /** For "Describe cell" */
  described: Message;
  describedAny: Message;
  /** For "Describe cell": the input message */
  describedPrompt: Message;
  /** A title and the text under it, said in one go */
  titled: Message;
  nextInvalid: Message;
  /** The entry when it isn't known how many there are */
  nextInvalidUncounted: Message;
  noInvalid: Message;
  /** After going to one: `{index}` of `{count}` */
  wentToInvalid: Message;
  tooSlow: Message;
  /** The cells a list is in are empty, or its formula gives an error */
  emptyList: Message;

  // ─── The question about a value that a rule warns of ───
  warningTitle: Message;
  /** What was typed */
  typedValue: Message;
  keep: Message;
  edit: Message;
  cancel: Message;

  // ─── The dialog ───
  title: Message;
  menu: Message;
  /** Which cells the rule is for */
  cells: Message;
  severalRules: Message;
  tabs: Message;
  settings: Message;
  prompt: Message;
  error: Message;
  allow: Message;
  types: Record<SheetValidationType, Message>;
  compare: Message;
  operators: Record<SheetValidationOperator, Message>;
  minimum: Message;
  maximum: Message;
  /** The one limit of `equal`, `notEqual` */
  value: Message;
  limitHint: Message;
  dateHint: Message;
  timeHint: Message;
  source: Message;
  sourceValues: Message;
  sourceCells: Message;
  values: Message;
  valuesHint: Message;
  reference: Message;
  referenceHint: Message;
  formula: Message;
  formulaHint: Message;
  ignoreBlank: Message;
  dropdown: Message;
  everywhere: Message;
  promptHint: Message;
  promptTitle: Message;
  promptText: Message;
  errorStyle: Message;
  errorStyles: Record<'stop' | 'warning' | 'information', Message>;
  errorStyleHints: Record<'stop' | 'warning' | 'information', Message>;
  errorTitle: Message;
  errorText: Message;
  /** `{text}` is what is said without a text of its own */
  errorTextHint: Message;
  save: Message;
  remove: Message;

  // ─── What is wrong with it ───
  needsValue: Message;
  badNumber: Message;
  badDate: Message;
  badTime: Message;
  badFormula: Message;
  /** The formula gives an error, `{error}`, because of what is written in it */
  formulaError: Message;
  limitsSwapped: Message;
  needsValues: Message;
  tooManyValues: Message;
  valueTooLong: Message;
  badSource: Message;
  refused: Message;
  /** The page kept the rules of pasted cells out */
  notPasted: Message;

  // ─── Outcomes ───
  saved: Message;
  savedEverywhere: Message;
  removed: Message;
  nothingToRemove: Message;
  /** "Undone: data validation" */
  undoName: Message;
}

export const validationEn: ValidationStrings = {
  chooseOneOf: 'Choose one of: {values}',
  chooseFromList: 'Choose a value from the list',
  ask: {
    between: 'Enter {what} between {min} and {max}',
    notBetween: 'Enter {what} that is not between {min} and {max}',
    equal: 'Enter {what} equal to {min}',
    notEqual: 'Enter {what} other than {min}',
    greaterThan: 'Enter {what} greater than {min}',
    lessThan: 'Enter {what} less than {min}',
    greaterThanOrEqual: 'Enter {what} of at least {min}',
    lessThanOrEqual: 'Enter {what} of at most {min}',
  },
  askLength: {
    between: 'Enter text with a length between {min} and {max}',
    notBetween: 'Enter text with a length that is not between {min} and {max}',
    equal: 'Enter text with a length equal to {min}',
    notEqual: 'Enter text with a length other than {min}',
    greaterThan: 'Enter text with a length greater than {min}',
    lessThan: 'Enter text with a length less than {min}',
    greaterThanOrEqual: 'Enter text with a length of at least {min}',
    lessThanOrEqual: 'Enter text with a length of at most {min}',
  },
  kinds: {
    whole: 'a whole number',
    decimal: 'a number',
    date: 'a date',
    time: 'a time',
  },
  notAllowed: 'This value is not allowed here',

  notValid: 'not valid: {message}',
  kept: 'Kept, but not valid: {message}',
  keptSeveral: { one: '{count} value kept that is not valid: {message}', other: '{count} values kept that are not valid: {message}' },
  described: 'validation: {rule}',
  describedAny: 'validation: any value',
  describedPrompt: 'input message: {text}',
  titled: '{title}: {text}',
  nextInvalid: 'Next invalid cell ({count})',
  nextInvalidUncounted: 'Next invalid cell',
  noInvalid: 'No invalid cells on this sheet',
  wentToInvalid: 'Invalid cell {index} of {count}',
  tooSlow: 'The rules on this sheet take too long to check',
  emptyList: 'The list for this cell has no values',

  warningTitle: 'Keep this value?',
  typedValue: 'You entered {value} in {ref}.',
  keep: 'Keep',
  edit: 'Edit',
  cancel: 'Cancel',

  title: 'Data validation',
  menu: 'Data validation…',
  cells: 'For {range}',
  severalRules: 'The selected cells have different rules. Saving replaces all of them.',
  tabs: 'Data validation',
  settings: 'Settings',
  prompt: 'Input message',
  error: 'Error alert',
  allow: 'Allow',
  types: {
    any: 'Any value',
    list: 'List',
    whole: 'Whole number',
    decimal: 'Number',
    date: 'Date',
    time: 'Time',
    textLength: 'Text length',
    custom: 'Formula',
  },
  compare: 'Condition',
  operators: {
    between: 'between',
    notBetween: 'not between',
    equal: 'equal to',
    notEqual: 'not equal to',
    greaterThan: 'greater than',
    lessThan: 'less than',
    greaterThanOrEqual: 'at least',
    lessThanOrEqual: 'at most',
  },
  minimum: 'Minimum',
  maximum: 'Maximum',
  value: 'Value',
  limitHint: 'A number, a cell such as B2, or a formula',
  dateHint: 'A date such as {example}, a cell, or a formula',
  timeHint: 'A time such as {example}, a cell, or a formula',
  source: 'Source',
  sourceValues: 'Values typed here',
  sourceCells: 'Cells, a name or a formula',
  values: 'Values',
  valuesHint: 'One on each line',
  reference: 'Cells with the values',
  referenceHint: 'Such as {example}, a defined name, or a formula starting with =',
  formula: 'Formula',
  formulaHint: 'Values are allowed while it is TRUE. Write it for {ref}: in other cells its references move along',
  ignoreBlank: 'Ignore blank cells',
  dropdown: 'Offer the list in the cell',
  everywhere: 'Apply to all cells with this rule',
  promptHint: 'Shown and read out while the cell is active',
  promptTitle: 'Title',
  promptText: 'Message',
  errorStyle: 'When a value is not allowed',
  errorStyles: { stop: 'Stop', warning: 'Warning', information: 'Information' },
  errorStyleHints: {
    stop: 'The value is refused',
    warning: 'Asks whether to keep the value',
    information: 'Keeps the value and shows the message',
  },
  errorTitle: 'Title',
  errorText: 'Message',
  errorTextHint: 'Without one: {text}',
  save: 'Save',
  remove: 'Remove validation',

  needsValue: 'Enter a value',
  badNumber: 'Enter a number, a cell or a formula starting with =',
  badDate: 'Enter a date, a cell or a formula starting with =',
  badTime: 'Enter a time, a cell or a formula starting with =',
  badFormula: 'This formula can’t be read. Check its brackets and separators',
  formulaError: 'This formula gives {error}. Check the names and sheets in it',
  limitsSwapped: 'The maximum is less than the minimum',
  needsValues: 'Enter at least one value',
  tooManyValues: 'A list can have at most {max} values. Put longer ones in cells',
  valueTooLong: 'A value can have at most {max} characters',
  badSource: 'Enter cells such as {example}, a defined name, or a formula starting with =',
  refused: 'The rule could not be saved',
  notPasted: 'Data validation was not pasted',

  saved: 'Data validation set for {range}',
  savedEverywhere: 'Data validation changed for all cells with this rule',
  removed: 'Data validation removed from {range}',
  nothingToRemove: 'There is no data validation in {range}',
  undoName: 'data validation',
};

export const validationTr: ValidationStrings = {
  chooseOneOf: 'Şunlardan birini seçin: {values}',
  chooseFromList: 'Listeden bir değer seçin',
  ask: {
    between: '{min} ile {max} arasında {what} girin',
    notBetween: '{min} ile {max} arasında olmayan {what} girin',
    equal: '{min} değerine eşit {what} girin',
    notEqual: '{min} değerinden farklı {what} girin',
    greaterThan: '{min} değerinden büyük {what} girin',
    lessThan: '{min} değerinden küçük {what} girin',
    greaterThanOrEqual: 'En az {min} olan {what} girin',
    lessThanOrEqual: 'En fazla {min} olan {what} girin',
  },
  askLength: {
    between: 'Uzunluğu {min} ile {max} karakter arasında olan bir metin girin',
    notBetween: 'Uzunluğu {min} ile {max} karakter arasında olmayan bir metin girin',
    equal: 'Tam {min} karakterlik bir metin girin',
    notEqual: 'Uzunluğu {min} karakterden farklı bir metin girin',
    greaterThan: '{min} karakterden uzun bir metin girin',
    lessThan: '{min} karakterden kısa bir metin girin',
    greaterThanOrEqual: 'En az {min} karakterlik bir metin girin',
    lessThanOrEqual: 'En fazla {min} karakterlik bir metin girin',
  },
  kinds: {
    whole: 'bir tam sayı',
    decimal: 'bir sayı',
    date: 'bir tarih',
    time: 'bir saat',
  },
  notAllowed: 'Bu değere burada izin verilmiyor',

  notValid: 'geçerli değil: {message}',
  kept: 'Değer korundu ama geçerli değil: {message}',
  keptSeveral: { one: 'Geçerli olmayan {count} değer korundu: {message}', other: 'Geçerli olmayan {count} değer korundu: {message}' },
  described: 'doğrulama: {rule}',
  describedAny: 'doğrulama: herhangi bir değer',
  describedPrompt: 'giriş iletisi: {text}',
  titled: '{title}: {text}',
  nextInvalid: 'Sonraki geçersiz hücre ({count})',
  nextInvalidUncounted: 'Sonraki geçersiz hücre',
  noInvalid: 'Bu sayfada geçersiz hücre yok',
  wentToInvalid: 'Geçersiz hücre {index} / {count}',
  tooSlow: 'Bu sayfadaki kuralların denetlenmesi çok uzun sürüyor',
  emptyList: 'Bu hücrenin listesinde değer yok',

  warningTitle: 'Bu değer korunsun mu?',
  typedValue: '{ref} hücresine {value} girdiniz.',
  keep: 'Koru',
  edit: 'Düzenle',
  cancel: 'İptal',

  title: 'Veri doğrulama',
  menu: 'Veri doğrulama…',
  cells: '{range} için',
  severalRules: 'Seçili hücrelerin kuralları farklı. Kaydetmek hepsinin yerine geçer.',
  tabs: 'Veri doğrulama',
  settings: 'Ayarlar',
  prompt: 'Giriş iletisi',
  error: 'Hata uyarısı',
  allow: 'İzin verilen',
  types: {
    any: 'Herhangi bir değer',
    list: 'Liste',
    whole: 'Tam sayı',
    decimal: 'Sayı',
    date: 'Tarih',
    time: 'Saat',
    textLength: 'Metin uzunluğu',
    custom: 'Formül',
  },
  compare: 'Koşul',
  operators: {
    between: 'arasında',
    notBetween: 'arasında değil',
    equal: 'eşit',
    notEqual: 'eşit değil',
    greaterThan: 'büyük',
    lessThan: 'küçük',
    greaterThanOrEqual: 'en az',
    lessThanOrEqual: 'en fazla',
  },
  minimum: 'En az',
  maximum: 'En çok',
  value: 'Değer',
  limitHint: 'Bir sayı, B2 gibi bir hücre veya bir formül',
  dateHint: '{example} gibi bir tarih, bir hücre veya bir formül',
  timeHint: '{example} gibi bir saat, bir hücre veya bir formül',
  source: 'Kaynak',
  sourceValues: 'Buraya yazılan değerler',
  sourceCells: 'Hücreler, bir ad veya bir formül',
  values: 'Değerler',
  valuesHint: 'Her satıra bir tane',
  reference: 'Değerlerin olduğu hücreler',
  referenceHint: '{example} gibi hücreler, tanımlı bir ad veya = ile başlayan bir formül',
  formula: 'Formül',
  formulaHint: 'Sonucu TRUE olduğu sürece değere izin verilir. {ref} için yazın: diğer hücrelerde başvuruları birlikte kayar',
  ignoreBlank: 'Boş hücreleri yoksay',
  dropdown: 'Listeyi hücrede sun',
  everywhere: 'Bu kuralın olduğu tüm hücrelere uygula',
  promptHint: 'Hücre etkinken gösterilir ve okunur',
  promptTitle: 'Başlık',
  promptText: 'İleti',
  errorStyle: 'İzin verilmeyen bir değer girilince',
  errorStyles: { stop: 'Durdur', warning: 'Uyar', information: 'Bilgi ver' },
  errorStyleHints: {
    stop: 'Değer reddedilir',
    warning: 'Değerin korunup korunmayacağı sorulur',
    information: 'Değer korunur ve ileti gösterilir',
  },
  errorTitle: 'Başlık',
  errorText: 'İleti',
  errorTextHint: 'Yazılmazsa: {text}',
  save: 'Kaydet',
  remove: 'Doğrulamayı kaldır',

  needsValue: 'Bir değer girin',
  badNumber: 'Bir sayı, bir hücre veya = ile başlayan bir formül girin',
  badDate: 'Bir tarih, bir hücre veya = ile başlayan bir formül girin',
  badTime: 'Bir saat, bir hücre veya = ile başlayan bir formül girin',
  badFormula: 'Bu formül okunamıyor. Parantezlerini ve ayırıcılarını denetleyin',
  formulaError: 'Bu formülün sonucu {error}. İçindeki adları ve sayfaları denetleyin',
  limitsSwapped: 'En çok değeri, en az değerinden küçük',
  needsValues: 'En az bir değer girin',
  tooManyValues: 'Bir listede en fazla {max} değer olabilir. Daha uzun listeleri hücrelere yazın',
  valueTooLong: 'Bir değer en fazla {max} karakter olabilir',
  badSource: '{example} gibi hücreler, tanımlı bir ad veya = ile başlayan bir formül girin',
  refused: 'Kural kaydedilemedi',
  notPasted: 'Veri doğrulama yapıştırılmadı',

  saved: '{range} için veri doğrulama ayarlandı',
  savedEverywhere: 'Bu kuralın olduğu tüm hücrelerde veri doğrulama değiştirildi',
  removed: 'Veri doğrulama kaldırıldı: {range}',
  nothingToRemove: '{range} aralığında veri doğrulama yok',
  undoName: 'veri doğrulama',
};
