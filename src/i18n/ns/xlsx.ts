import type { Message } from '../messages.js';

/**
 * `.xlsx` files (`y11n-spreadsheet/xlsx`): what a file has and the workbook
 * doesn't, or the other way round. The keys are the codes of
 * `XlsxReportEntry`. `{count}` is how many there are; `{names}` what they
 * are called, where that helps to find them. Loaded with the converter
 * only, so it is not part of `SpreadsheetStrings`.
 */
export interface XlsxReportStrings {
  // ─── Cells ───
  'number-formats': Message;
  /** Diagonal lines, and lines of a style there is none of */
  borders: Message;
  /** Names that can't be used, and more fonts than a file has room for */
  'font-family': Message;
  /** Superscript, double underline and the like */
  'font-effects': Message;
  'font-size': Message;
  /** Patterns and gradients */
  fills: Message;
  /** Partly transparent colours, colours a file can't have */
  colors: Message;
  /** Rotation, shrink to fit, justified text */
  alignment: Message;
  'rich-text': Message;
  /** Text longer than a cell can hold */
  /** `{characters}`: how many are missing */
  'long-text': Message;
  hyperlinks: Message;
  comments: Message;
  /** Comments with something left out, such as formats or mentions */
  'comment-details': Message;
  /** Notes of the old kind, which have no time and may have no author */
  notes: Message;
  /** Those that overlap others or a table, or are too many */
  merges: Message;
  validations: Message;
  'validation-details': Message;
  'hidden-formulas': Message;
  /** Pictures in cells, stocks and other linked data */
  'rich-values': Message;
  'error-values': Message;
  /** Formatted cells without content, left out to stay within the limits */
  'blank-cells': Message;
  /** Our cells that hold several values */
  'cell-lists': Message;
  'read-only-cells': Message;

  // ─── Formulas ───
  'unknown-functions': Message;
  /** Functions of ours, or of the host, that Excel doesn't have */
  'own-functions': Message;
  'unsupported-formulas': Message;
  /** Of formulas that read other files, servers or programs */
  'external-links': Message;
  /** Of formulas that read a pivot table by its fields */
  'pivot-formulas': Message;
  /** Formulas for one value of a range that Excel found none for */
  'range-values': Message;
  'array-formulas': Message;
  'data-tables': Message;
  iteration: Message;
  'dates-1904': Message;
  /** Formulas and criteria with numbers that may be days, in a file that counts them from 1904 */
  'date-formulas': Message;
  /** Excel takes 1900 for a leap year */
  'dates-1900': Message;

  // ─── Rows, columns and sheets ───
  'row-heights': Message;
  'hidden-rows': Message;
  'hidden-columns': Message;
  'column-styles': Message;
  'column-widths': Message;
  outline: Message;
  'hidden-sheets': Message;
  'sheets-skipped': Message;
  'sheet-names': Message;
  /** Chart sheets, dialog sheets, macro sheets */
  'other-sheets': Message;
  'view-options': Message;
  'print-setup': Message;
  'sheet-passwords': Message;
  'protection-options': Message;
  /** Comments stay allowed on a protected sheet, and so does what Excel allows with them */
  'protection-comments': Message;
  'local-sheets': Message;
  'host-data': Message;
  /** `keepDetails` was set, but a name is another one in the file (`renamed`) */
  'details-not-kept': Message;

  // ─── What lies on a sheet ───
  names: Message;
  'name-scopes': Message;
  /** Names of cells and tables that Excel doesn't allow */
  renamed: Message;
  tables: Message;
  'table-styles': Message;
  'table-headers': Message;
  filters: Message;
  /** Filters by colour, by comparison, … turned into a list of values */
  'filter-criteria': Message;
  'sort-state': Message;
  'conditional-formats': Message;
  'conditional-details': Message;
  charts: Message;
  'chart-details': Message;
  sparklines: Message;
  'sparkline-details': Message;
  'pivot-tables': Message;
  /** Names of pivot tables, and their number formats with symbols or codes */
  'pivot-details': Message;
  /** Charts, sparklines and rules that went by a table, a name or a formula */
  'fixed-sources': Message;
  slicers: Message;
  'slicer-details': Message;
  scenarios: Message;
  'scenario-details': Message;
  images: Message;
  shapes: Message;
  controls: Message;

  // ─── The workbook ───
  macros: Message;
  /** Connections, queries and the data model */
  queries: Message;
  'custom-data': Message;
  /** Title, subject and other properties of the document */
  properties: Message;
  /** `{names}`: the names of elements or files we know nothing of */
  unknown: Message;
}

/** Why a file can't be read. The keys are the codes of `XlsxError`. */
export interface XlsxErrorStrings {
  'not-a-zip': Message;
  'not-xlsx': Message;
  xls: Message;
  xlsb: Message;
  encrypted: Message;
  damaged: Message;
  'too-large': Message;
  'invalid-workbook': Message;
}

/** Which limit a file is over, where there is one to name. The keys are those of `XlsxLimits`; `{count}` is the limit. */
export interface XlsxLimitStrings {
  sheets: Message;
  rows: Message;
  cols: Message;
  cells: Message;
  cellsPerSheet: Message;
  entries: Message;
  /** `{count}` in megabytes */
  unpackedBytes: Message;
  /** `{count}` in megabytes; also for a workbook to write */
  memory: Message;
  work: Message;
}

export interface XlsxStrings {
  report: XlsxReportStrings;
  error: XlsxErrorStrings;
  limit: XlsxLimitStrings;
  /** The author of a comment made from a note that has none, as the message about notes says */
  noAuthor: Message;
}

export const xlsxEn: XlsxStrings = {
  noAuthor: 'Unknown',
  report: {
    'number-formats': { one: '{count} cell has a number format that is shown as the nearest one there is: {names}', other: '{count} cells have number formats that are shown as the nearest one there is: {names}' },
    borders: { one: 'The borders of {count} cell were simplified: diagonal lines are left out, and some lines have the nearest style there is', other: 'The borders of {count} cells were simplified: diagonal lines are left out, and some lines have the nearest style there is' },
    'font-family': { one: 'The font of {count} cell was replaced by the nearest one there can be ({names})', other: 'The fonts of {count} cells were replaced by the nearest ones there can be ({names})' },
    'font-effects': { one: 'A font effect of {count} cell was left out, such as superscript or a double underline', other: 'Font effects of {count} cells were left out, such as superscript or a double underline' },
    'font-size': { one: 'The font size of {count} cell was changed to the nearest one there is', other: 'The font sizes of {count} cells were changed to the nearest one there is' },
    fills: { one: 'The pattern or gradient of {count} cell became one color', other: 'The patterns or gradients of {count} cells became one color' },
    colors: { one: '{count} color was replaced, as it is transparent or has no value of its own', other: '{count} colors were replaced, as they are transparent or have no value of their own' },
    alignment: { one: 'The alignment of {count} cell was simplified: rotated or justified text and shrinking to fit are left out', other: 'The alignment of {count} cells was simplified: rotated or justified text and shrinking to fit are left out' },
    'rich-text': { one: '{count} cell has parts in different formats, which became plain text', other: '{count} cells have parts in different formats, which became plain text' },
    'long-text': { one: 'The text of {count} cell was cut, as it is too long: {characters} characters are missing', other: 'The texts of {count} cells were cut, as they are too long: {characters} characters are missing' },
    hyperlinks: { one: '{count} link was left out; its text is kept', other: '{count} links were left out; their text is kept' },
    comments: { one: '{count} comment or note was left out', other: '{count} comments and notes were left out' },
    'comment-details': { one: '{count} comment was simplified: text formats, mentions and times of changes are left out, and a cell has one thread', other: '{count} comments were simplified: text formats, mentions and times of changes are left out, and a cell has one thread' },
    notes: { one: '{count} note became a comment. Notes have no time of their own, so it has the time the file was last saved; without an author it says “Unknown”', other: '{count} notes became comments. Notes have no time of their own, so they have the time the file was last saved; those without an author say “Unknown”' },
    merges: { one: '{count} merged cell was split, as it overlaps another one or a table, or is one too many', other: '{count} merged cells were split, as they overlap others or a table, or are too many' },
    validations: { one: '{count} data validation rule was left out', other: '{count} data validation rules were left out' },
    'validation-details': { one: '{count} data validation rule was simplified: its messages, its list, how strict it is, or cells that another rule has too', other: '{count} data validation rules were simplified: their messages, their lists, how strict they are, or cells that another rule has too' },
    'hidden-formulas': { one: 'The formula of {count} cell, hidden in the file, can be seen', other: 'The formulas of {count} cells, hidden in the file, can be seen' },
    'rich-values': { one: '{count} cell holds a picture or linked data, of which only the text is kept', other: '{count} cells hold pictures or linked data, of which only the text is kept' },
    'error-values': { one: '{count} error became the nearest one there is', other: '{count} errors became the nearest one there is' },
    'blank-cells': { one: 'The format of {count} empty cell was left out, as there are too many cells', other: 'The formats of {count} empty cells were left out, as there are too many cells' },
    'cell-lists': { one: '{count} cell that holds several values became text', other: '{count} cells that hold several values became text' },
    'read-only-cells': { one: '{count} read-only cell can be changed in the file, unless its sheet is protected', other: '{count} read-only cells can be changed in the file, unless their sheet is protected' },
    'unknown-functions': { one: '{count} formula uses functions that are not available here: {names}', other: '{count} formulas use functions that are not available here: {names}' },
    'own-functions': { one: '{count} formula uses functions that Excel does not have ({names}) and became its value', other: '{count} formulas use functions that Excel does not have ({names}) and became their values' },
    'unsupported-formulas': { one: '{count} formula could not be carried over and became its last value', other: '{count} formulas could not be carried over and became their last values' },
    'external-links': { one: '{count} formula that reads another file or source became its last value', other: '{count} formulas that read other files or sources became their last values' },
    'pivot-formulas': { one: '{count} formula that reads a pivot table by its fields became its last value', other: '{count} formulas that read a pivot table by its fields became their last values' },
    'range-values': {
      one: '{count} formula shows #VALUE! in the file and may show the first value of a range here, because no cell of the range is in its row or column',
      other: '{count} formulas show #VALUE! in the file and may show the first value of a range here, because no cell of the range is in their row or column',
    },
    'array-formulas': { one: '{count} array formula now takes as many cells as its result needs', other: '{count} array formulas now take as many cells as their results need' },
    'data-tables': { one: '{count} data table became its last values', other: '{count} data tables became their last values' },
    iteration: 'Iterative calculation is not available: formulas that refer to themselves show an error',
    'dates-1904': { one: 'The file counts days from 1904; {count} date was converted', other: 'The file counts days from 1904; {count} dates were converted' },
    'date-formulas': { one: 'The file counts days from 1904, and {count} formula or criterion has a number that may be a date: if it is one, add 1462 to it', other: 'The file counts days from 1904, and {count} formulas or criteria have numbers that may be dates: add 1462 to those that are' },
    'dates-1900': { one: '{count} date before 1 March 1900 is one day earlier here than in Excel, which counts a 29 February 1900', other: '{count} dates before 1 March 1900 are one day earlier here than in Excel, which counts a 29 February 1900' },
    'row-heights': { one: 'The height of {count} row could not be kept as it is', other: 'The heights of {count} rows could not be kept as they are' },
    'hidden-rows': { one: '{count} hidden row is shown', other: '{count} hidden rows are shown' },
    'hidden-columns': { one: '{count} hidden column is shown', other: '{count} hidden columns are shown' },
    'column-styles': { one: 'The format of {count} whole row or column applies only to the cells that were in the file', other: 'The formats of {count} whole rows or columns apply only to the cells that were in the file' },
    'column-widths': { one: 'The width of {count} column became the largest there can be', other: 'The widths of {count} columns became the largest there can be' },
    outline: { one: '{count} grouped row or column is no longer grouped', other: '{count} grouped rows or columns are no longer grouped' },
    'hidden-sheets': { one: '{count} hidden sheet is shown: {names}', other: '{count} hidden sheets are shown: {names}' },
    'sheets-skipped': { one: '{count} hidden sheet was left out: {names}', other: '{count} hidden sheets were left out: {names}' },
    'sheet-names': { one: '{count} sheet was renamed, as its name is not allowed: {names}', other: '{count} sheets were renamed, as their names are not allowed: {names}' },
    'other-sheets': { one: '{count} sheet without cells, such as a chart sheet, was left out: {names}', other: '{count} sheets without cells, such as chart sheets, were left out: {names}' },
    'view-options': 'View options such as zoom, hidden gridlines or a split window were left out',
    'print-setup': 'Page setup, headers, footers and print areas were left out',
    'sheet-passwords': { one: '{count} password was left out: what it protects is protected without one', other: '{count} passwords were left out: what they protect is protected without one' },
    'protection-options': 'Of what the protection of the sheet allows, only filtering and comments are kept',
    'protection-comments': 'In Excel, allowing comments on a protected sheet also allows changes to its charts and slicers',
    'local-sheets': { one: '{count} sheet has cells that are not stored with the workbook, and is empty in the file: {names}', other: '{count} sheets have cells that are not stored with the workbook, and are empty in the file: {names}' },
    'host-data': 'Data the application keeps with the workbook is not written into the file',
    'details-not-kept': 'The details to be kept are not in the file, as a name is another one there',
    names: { one: '{count} defined name was left out: {names}', other: '{count} defined names were left out: {names}' },
    'name-scopes': { one: '{count} name that belonged to one sheet now belongs to the workbook: {names}', other: '{count} names that belonged to one sheet now belong to the workbook: {names}' },
    renamed: { one: '{count} name is another one in the file, as Excel does not allow it: {names}', other: '{count} names are others in the file, as Excel does not allow them: {names}' },
    tables: { one: '{count} table became plain cells: {names}. Formulas that use its name became their last values', other: '{count} tables became plain cells: {names}. Formulas that use their names became their last values' },
    'table-styles': { one: '{count} table has the nearest style there is: {names}', other: '{count} tables have the nearest style there is: {names}' },
    'table-headers': { one: '{count} table heading became plain text, as the file needs it', other: '{count} table headings became plain text, as the file needs it' },
    filters: { one: '{count} filter was left out', other: '{count} filters were left out' },
    'filter-criteria': { one: 'The filter of {count} column became the list of values it shows', other: 'The filters of {count} columns became the lists of values they show' },
    'sort-state': 'The file remembers how the cells were sorted; they stay as they are',
    'conditional-formats': { one: '{count} conditional format was left out', other: '{count} conditional formats were left out' },
    'conditional-details': { one: '{count} conditional format was simplified', other: '{count} conditional formats were simplified' },
    charts: { one: '{count} chart was left out: {names}', other: '{count} charts were left out: {names}' },
    'chart-details': { one: '{count} chart was simplified: {names}', other: '{count} charts were simplified: {names}' },
    sparklines: { one: '{count} sparkline was left out', other: '{count} sparklines were left out' },
    'sparkline-details': { one: '{count} group of sparklines was simplified', other: '{count} groups of sparklines were simplified' },
    'pivot-tables': { one: '{count} pivot table became its values: {names}', other: '{count} pivot tables became their values: {names}' },
    'pivot-details': { one: 'The name of {count} pivot table, its style or its number formats for new cells are not in the file: {names}', other: 'The names of {count} pivot tables, their style or their number formats for new cells are not in the file: {names}' },
    'fixed-sources': { one: '{count} chart, sparkline or rule now refers to cells, where it named a table, a name or a formula', other: '{count} charts, sparklines or rules now refer to cells, where they named a table, a name or a formula' },
    slicers: { one: '{count} slicer or timeline was left out', other: '{count} slicers and timelines were left out' },
    'slicer-details': { one: '{count} slicer was simplified: {names}', other: '{count} slicers were simplified: {names}' },
    scenarios: { one: '{count} scenario was left out: {names}', other: '{count} scenarios were left out: {names}' },
    'scenario-details': { one: '{count} scenario was simplified, such as who made it or whether it is hidden: {names}', other: '{count} scenarios were simplified, such as who made them or whether they are hidden: {names}' },
    images: { one: '{count} image was left out', other: '{count} images were left out' },
    shapes: { one: '{count} shape or text box was left out', other: '{count} shapes and text boxes were left out' },
    controls: { one: '{count} form control or embedded object was left out', other: '{count} form controls and embedded objects were left out' },
    macros: 'Macros were left out',
    queries: 'Data connections, queries and the data model were left out; the data they last brought is kept',
    'custom-data': 'Data that another program keeps in the file was left out',
    properties: 'The properties of the document, such as its title, were left out',
    unknown: { one: '{count} part of the file is not known here and was left out: {names}', other: '{count} parts of the file are not known here and were left out: {names}' },
  },
  error: {
    'not-a-zip': 'This is not an .xlsx file',
    'not-xlsx': 'This file is not an Excel workbook',
    xls: 'This is an old .xls file. Save it as .xlsx in Excel first',
    xlsb: 'This is a binary .xlsb file. Save it as .xlsx in Excel first',
    encrypted: 'This file is protected with a password. Remove the password in Excel first',
    damaged: 'This file is damaged and cannot be read',
    'too-large': 'This file is too large',
    'invalid-workbook': 'This workbook is not valid',
  },
  limit: {
    sheets: { one: 'This file is too large: it has more than {count} sheet', other: 'This file is too large: it has more than {count} sheets' },
    rows: { one: 'This file is too large: a sheet has more than {count} row', other: 'This file is too large: a sheet has more than {count} rows' },
    cols: { one: 'This file is too large: a sheet has more than {count} column', other: 'This file is too large: a sheet has more than {count} columns' },
    cells: { one: 'This file is too large: it has more than {count} cell', other: 'This file is too large: it has more than {count} cells' },
    cellsPerSheet: { one: 'This file is too large: a sheet has more than {count} cell', other: 'This file is too large: a sheet has more than {count} cells' },
    entries: { one: 'This file is too large: it is made of more than {count} part', other: 'This file is too large: it is made of more than {count} parts' },
    unpackedBytes: 'This file is too large: unpacked it takes more than {count} MB',
    memory: 'This is too much to convert: it would take more than {count} MB of memory',
    work: 'This is too much to convert: it would take too long',
  },
};

export const xlsxTr: XlsxStrings = {
  noAuthor: 'Bilinmiyor',
  report: {
    'number-formats': '{count} hücrenin sayı biçimi, bulunan en yakın biçimle gösteriliyor: {names}',
    borders: '{count} hücrenin kenarlıkları basitleştirildi: çapraz çizgiler alınmadı, bazı çizgiler en yakın stille gösteriliyor',
    'font-family': '{count} hücrenin yazı tipi, kullanılabilen en yakın yazı tipiyle değiştirildi ({names})',
    'font-effects': '{count} hücrenin üst simge veya çift alt çizgi gibi yazı tipi efektleri alınmadı',
    'font-size': '{count} hücrenin yazı boyutu, izin verilen en yakın boyuta değiştirildi',
    fills: '{count} hücrenin deseni veya gradyanı tek renk oldu',
    colors: '{count} renk, saydam olduğu veya kendi değeri olmadığı için değiştirildi',
    alignment: '{count} hücrenin hizalaması basitleştirildi: döndürülmüş veya iki yana yaslı metin ve sığdırmak için küçültme alınmadı',
    'rich-text': '{count} hücrenin farklı biçimli bölümleri düz metne dönüştü',
    'long-text': '{count} hücrenin metni çok uzun olduğu için kısaltıldı: {characters} karakter eksik',
    hyperlinks: '{count} bağlantı alınmadı; metinleri korundu',
    comments: '{count} açıklama veya not alınmadı',
    'comment-details': '{count} açıklama basitleştirildi: metin biçimleri, bahsetmeler ve değişiklik zamanları alınmadı, ve bir hücrede tek yazışma var',
    notes: '{count} not açıklamaya dönüştü. Notların kendi zamanı olmadığından dosyanın son kaydedildiği zamanı taşıyorlar; yazarı olmayanlarda “Bilinmiyor” yazar',
    merges: '{count} birleştirilmiş hücre, başka biriyle veya bir tabloyla çakıştığı ya da sayısı çok fazla olduğu için çözüldü',
    validations: '{count} veri doğrulama kuralı alınmadı',
    'validation-details': '{count} veri doğrulama kuralı basitleştirildi: iletileri, listesi, ne kadar katı olduğu veya başka bir kuralın da kapsadığı hücreler',
    'hidden-formulas': 'Dosyada gizli olan {count} hücre formülü artık görülebilir',
    'rich-values': '{count} hücrede resim veya bağlı veri var; yalnızca metni korundu',
    'error-values': '{count} hata, bulunan en yakın hataya dönüştü',
    'blank-cells': 'Çok fazla hücre olduğu için {count} boş hücrenin biçimi alınmadı',
    'cell-lists': 'Birden çok değer içeren {count} hücre metne dönüştü',
    'read-only-cells': '{count} salt okunur hücre, sayfası korunmuyorsa dosyada değiştirilebilir',
    'unknown-functions': '{count} formül burada bulunmayan işlevler kullanıyor: {names}',
    'own-functions': "{count} formül Excel'de bulunmayan işlevler kullanıyor ({names}) ve değerine dönüştü",
    'unsupported-formulas': '{count} formül aktarılamadı ve son değerine dönüştü',
    'external-links': 'Başka bir dosyayı veya kaynağı okuyan {count} formül son değerine dönüştü',
    'pivot-formulas': 'Bir özet tabloyu alanlarıyla okuyan {count} formül son değerine dönüştü',
    'range-values': 'Dosyada #DEĞER! gösteren {count} formül burada bir aralığın ilk değerini gösterebilir, çünkü satırında veya sütununda aralığın hücresi yok',
    'array-formulas': '{count} dizi formülü artık sonucunun gerektirdiği kadar hücre kaplıyor',
    'data-tables': '{count} veri tablosu son değerlerine dönüştü',
    iteration: 'Yinelemeli hesaplama yok: kendine başvuran formüller hata gösterir',
    'dates-1904': 'Dosya günleri 1904 yılından başlayarak sayıyor; {count} tarih dönüştürüldü',
    'date-formulas': 'Dosya günleri 1904 yılından başlayarak sayıyor ve {count} formül veya ölçütte tarih olabilecek bir sayı var: tarih olanlara 1462 ekleyin',
    'dates-1900': "1 Mart 1900'den önceki {count} tarih burada Excel'dekinden bir gün önce, çünkü Excel 29 Şubat 1900 gününü de sayıyor",
    'row-heights': '{count} satırın yüksekliği olduğu gibi korunamadı',
    'hidden-rows': '{count} gizli satır gösteriliyor',
    'hidden-columns': '{count} gizli sütun gösteriliyor',
    'column-styles': '{count} satır veya sütunun tamamına verilen biçim yalnızca dosyadaki hücrelere uygulandı',
    'column-widths': '{count} sütunun genişliği, olabilecek en büyük genişliğe getirildi',
    outline: 'Gruplanmış {count} satır veya sütun artık gruplanmış değil',
    'hidden-sheets': '{count} gizli sayfa gösteriliyor: {names}',
    'sheets-skipped': '{count} gizli sayfa alınmadı: {names}',
    'sheet-names': '{count} sayfanın adı izin verilmediği için değiştirildi: {names}',
    'other-sheets': 'Grafik sayfası gibi hücresi olmayan {count} sayfa alınmadı: {names}',
    'view-options': 'Yakınlaştırma, gizli kılavuz çizgileri veya bölünmüş pencere gibi görünüm seçenekleri alınmadı',
    'print-setup': 'Sayfa yapısı, üst ve alt bilgiler ve yazdırma alanları alınmadı',
    'sheet-passwords': '{count} parola alınmadı: korudukları bölümler parolasız korunuyor',
    'protection-options': 'Sayfa korumasının izin verdiklerinden yalnızca filtreleme ve açıklamalar korundu',
    'protection-comments': "Excel'de korunan bir sayfada açıklamalara izin vermek, grafiklerin ve dilimleyicilerin değiştirilmesine de izin verir",
    'local-sheets': '{count} sayfanın hücreleri çalışma kitabıyla saklanmıyor ve sayfa dosyada boş: {names}',
    'host-data': 'Uygulamanın çalışma kitabıyla sakladığı veriler dosyaya yazılmadı',
    'details-not-kept': 'Saklanması istenen ayrıntılar dosyada yok, çünkü bir ad dosyada farklı',
    names: '{count} tanımlı ad alınmadı: {names}',
    'name-scopes': 'Tek bir sayfaya ait {count} ad artık çalışma kitabına ait: {names}',
    renamed: 'Excel izin vermediği için {count} ad dosyada değiştirildi: {names}',
    tables: '{count} tablo düz hücrelere dönüştü: {names}. Adlarını kullanan formüller son değerlerine dönüştü',
    'table-styles': '{count} tablo, bulunan en yakın stille gösteriliyor: {names}',
    'table-headers': 'Dosya gerektirdiği için {count} tablo başlığı düz metne dönüştü',
    filters: '{count} filtre alınmadı',
    'filter-criteria': '{count} sütunun filtresi, gösterdiği değerlerin listesine dönüştü',
    'sort-state': 'Dosya hücrelerin nasıl sıralandığını hatırlıyor; hücreler oldukları gibi kalıyor',
    'conditional-formats': '{count} koşullu biçim alınmadı',
    'conditional-details': '{count} koşullu biçim basitleştirildi',
    charts: '{count} grafik alınmadı: {names}',
    'chart-details': '{count} grafik basitleştirildi: {names}',
    sparklines: '{count} mini grafik alınmadı',
    'sparkline-details': '{count} mini grafik grubu basitleştirildi',
    'pivot-tables': '{count} özet tablo değerlerine dönüştü: {names}',
    'pivot-details': '{count} özet tablonun adı, stili veya yeni hücreler için sayı biçimleri dosyada yok: {names}',
    'fixed-sources': '{count} grafik, mini grafik veya kural, bir tablonun, bir adın veya bir formülün yerine artık hücrelere başvuruyor',
    slicers: '{count} dilimleyici veya zaman çizelgesi alınmadı',
    'slicer-details': '{count} dilimleyici basitleştirildi: {names}',
    scenarios: '{count} senaryo alınmadı: {names}',
    'scenario-details': '{count} senaryo basitleştirildi (örneğin kimin oluşturduğu veya gizli olup olmadığı alınmadı): {names}',
    images: '{count} resim alınmadı',
    shapes: '{count} şekil veya metin kutusu alınmadı',
    controls: '{count} form denetimi veya katıştırılmış nesne alınmadı',
    macros: 'Makrolar alınmadı',
    queries: 'Veri bağlantıları, sorgular ve veri modeli alınmadı; son getirdikleri veriler korundu',
    'custom-data': 'Başka bir programın dosyada sakladığı veriler alınmadı',
    properties: 'Belgenin başlığı gibi özellikleri alınmadı',
    unknown: 'Dosyanın burada bilinmeyen {count} bölümü alınmadı: {names}',
  },
  error: {
    'not-a-zip': 'Bu bir .xlsx dosyası değil',
    'not-xlsx': 'Bu dosya bir Excel çalışma kitabı değil',
    xls: "Bu eski bir .xls dosyası. Önce Excel'de .xlsx olarak kaydedin",
    xlsb: "Bu ikili bir .xlsb dosyası. Önce Excel'de .xlsx olarak kaydedin",
    encrypted: "Bu dosya parolayla korunuyor. Önce Excel'de parolayı kaldırın",
    damaged: 'Bu dosya bozuk ve okunamıyor',
    'too-large': 'Bu dosya çok büyük',
    'invalid-workbook': 'Bu çalışma kitabı geçerli değil',
  },
  limit: {
    sheets: 'Bu dosya çok büyük: {count} sayfadan fazlası var',
    rows: 'Bu dosya çok büyük: bir sayfada {count} satırdan fazlası var',
    cols: 'Bu dosya çok büyük: bir sayfada {count} sütundan fazlası var',
    cells: 'Bu dosya çok büyük: {count} hücreden fazlası var',
    cellsPerSheet: 'Bu dosya çok büyük: bir sayfada {count} hücreden fazlası var',
    entries: 'Bu dosya çok büyük: {count} parçadan fazlasından oluşuyor',
    unpackedBytes: 'Bu dosya çok büyük: açıldığında {count} MB üzerinde yer kaplıyor',
    memory: 'Bu, dönüştürmek için çok fazla: {count} MB üzerinde bellek gerektirirdi',
    work: 'Bu, dönüştürmek için çok fazla: çok uzun sürerdi',
  },
};
