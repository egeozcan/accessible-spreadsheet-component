import type { Message } from '../messages.js';

type Summary =
  | 'sum' | 'average' | 'count' | 'countNumbers' | 'max' | 'min' | 'product' | 'median'
  | 'stdev' | 'stdevp' | 'var' | 'varp' | 'distinct' | 'shareOfSum' | 'shareOfCount';

/**
 * Pivot tables: what is announced in them, their commands and their dialog.
 * `{name}` is a pivot table's name, `{field}` a field's (a column of the
 * data), `{ref}` a cell or range reference, `{label}` a group's label.
 */
export interface PivotStrings {
  /** Prefix of new pivot tables' names: `PivotTable1` */
  namePrefix: Message;
  /** Name of a new sheet for a pivot table; a number is added when it is taken */
  sheetName: Message;
  /** Name of a new sheet with the rows behind a number */
  detailsSheetName: Message;

  // ─── Announcements ───
  /** `{rows}` and `{columns}` are the two messages below */
  entered: Message;
  enteredUnnamed: Message;
  rowCount: Message;
  columnCount: Message;
  left: Message;
  leftUnnamed: Message;
  commandsHint: Message;
  /** For a group's own total */
  subtotalOf: Message;
  subtotal: Message;
  /** For a blank label */
  blank: Message;
  blocked: Message;

  // ─── Menu ───
  insert: Message;
  menuLabel: Message;
  change: Message;
  showDetails: Message;
  addSpace: Message;
  remove: Message;

  // ─── Outcomes ───
  created: Message;
  changed: Message;
  removed: Message;
  spaceAdded: Message;
  detailsShown: Message;
  noDetails: Message;
  notChanged: Message;

  // ─── Dialog ───
  createTitle: Message;
  editTitle: Message;
  source: Message;
  sourceHint: Message;
  place: Message;
  newSheet: Message;
  inCell: Message;
  cell: Message;
  cellHint: Message;
  name: Message;
  fields: Message;
  /** One field of the data */
  field: Message;
  fieldsHint: Message;
  /** Name of the choice of where a field goes */
  useField: Message;
  areas: Record<'none' | 'rows' | 'columns' | 'values' | 'filters', Message>;
  /** For an area nothing is in */
  areaEmpty: Message;
  moveUp: Message;
  moveDown: Message;
  removeField: Message;
  fieldOptions: Message;
  addValue: Message;
  /** After a field was put somewhere: its place in its area */
  placed: Message;
  moved: Message;
  unused: Message;
  caption: Message;
  groupBy: Message;
  groupings: Record<'none' | 'year' | 'quarter' | 'month' | 'day' | 'size', Message>;
  size: Message;
  descending: Message;
  summarizeBy: Message;
  summaries: Record<Summary, Message>;
  /** Caption of a value field */
  summaryOf: Record<Summary, Message>;
  keep: Message;
  leaveOut: Message;
  filterItems: Message;
  filterSearch: Message;
  all: Message;
  noItems: Message;
  /** `{shown}` of `{count}` values are listed */
  tooManyItems: Message;
  blanks: Message;
  layout: Message;
  rowTotals: Message;
  columnTotals: Message;
  totals: Record<'none' | 'grand' | 'all' | 'grandFirst' | 'allFirst', Message>;
  sortRows: Message;
  sortColumns: Message;
  byLabels: Message;
  byValueUp: Message;
  byValueDown: Message;
  shareOf: Message;
  shares: Record<'column' | 'row' | 'all' | 'parentColumn' | 'parentRow', Message>;
  styled: Message;
  preview: Message;
  previewSize: Message;
  previewPart: Message;
  handmade: Message;
  startAgain: Message;
  create: Message;
  save: Message;
  cancel: Message;
  close: Message;
  /** Problems with what was chosen */
  problems: Record<
    'noRows' | 'noValues' | 'badSize' | 'badSort' | 'nothingKept' | 'unknownField' | 'badSource' | 'emptySource' | 'badCell' | 'noFit' | 'inTheWay' | 'inSource' | 'tooMany' | 'noSheets' | 'nothingLeft' | 'failed',
    Message
  >;
  addSpaceNow: Message;
}

export const pivotEn: PivotStrings = {
  namePrefix: 'PivotTable',
  sheetName: 'Pivot',
  detailsSheetName: 'Details',

  entered: '{name} pivot table, {rows}, {columns}',
  enteredUnnamed: 'Pivot table, {rows}, {columns}',
  rowCount: { one: '{count} row', other: '{count} rows' },
  columnCount: { one: '{count} column', other: '{count} columns' },
  left: 'Left {name} pivot table',
  leftUnnamed: 'Left pivot table',
  commandsHint: 'Shift F10 for its commands',
  subtotalOf: '{label} total',
  subtotal: 'subtotal',
  blank: 'blank',
  blocked: 'Pivot table {name} can’t be shown: {ref} is in its way. Undo, or clear that cell',

  insert: 'Pivot table…',
  menuLabel: 'Pivot table',
  change: 'Change pivot table…',
  showDetails: 'Show details on a new sheet',
  addSpace: 'Add the rows and columns it needs',
  remove: 'Remove pivot table',

  created: 'Pivot table {name} created on {ref}',
  changed: 'Pivot table {name} changed',
  removed: 'Pivot table {name} removed',
  spaceAdded: 'Rows and columns added for the pivot table',
  detailsShown: { one: 'Details on the sheet {sheet}, {count} row', other: 'Details on the sheet {sheet}, {count} rows' },
  noDetails: 'Details can’t be shown here: the active cell is not a number of a pivot table made with the dialog',
  notChanged: 'The pivot table was not changed',

  createTitle: 'Create pivot table',
  editTitle: 'Change pivot table: {name}',
  source: 'Data',
  sourceHint: 'A table’s name, or a range with column names in its first row, like Sheet1!A1:D20',
  place: 'Place it in',
  newSheet: 'A new sheet',
  inCell: 'This cell',
  cell: 'Cell',
  cellHint: 'The pivot table’s first cell, like F1 or Sheet2!A1',
  name: 'Name',
  fields: 'Fields',
  field: 'Field',
  fieldsHint: 'Choose what each column of the data is used for',
  useField: 'Use {field} in',
  areas: { none: 'Not used', rows: 'Rows', columns: 'Columns', values: 'Values', filters: 'Filters' },
  areaEmpty: 'None',
  moveUp: 'Move {field} up',
  moveDown: 'Move {field} down',
  removeField: 'Remove {field}',
  fieldOptions: 'Options for {field}',
  addValue: 'Add another value',
  placed: '{field} in {area}, {position} of {count}',
  moved: '{field}, {position} of {count}',
  unused: '{field} is not used',
  caption: 'Heading',
  groupBy: 'Group by',
  groupings: { none: 'Each value', year: 'Year', quarter: 'Quarter', month: 'Month', day: 'Day of the month', size: 'Ranges of numbers' },
  size: 'Size of a range',
  descending: 'From high to low, Z to A',
  summarizeBy: 'Summarize by',
  summaries: {
    sum: 'Sum',
    average: 'Average',
    count: 'Count',
    countNumbers: 'Count numbers',
    max: 'Max',
    min: 'Min',
    product: 'Product',
    median: 'Median',
    stdev: 'Standard deviation (sample)',
    stdevp: 'Standard deviation (all)',
    var: 'Variance (sample)',
    varp: 'Variance (all)',
    distinct: 'Distinct count',
    shareOfSum: 'Share of the sum',
    shareOfCount: 'Share of the count',
  },
  summaryOf: {
    sum: 'Sum of {field}',
    average: 'Average of {field}',
    count: 'Count of {field}',
    countNumbers: 'Numbers in {field}',
    max: 'Max of {field}',
    min: 'Min of {field}',
    product: 'Product of {field}',
    median: 'Median of {field}',
    stdev: 'StdDev of {field}',
    stdevp: 'StdDevp of {field}',
    var: 'Var of {field}',
    varp: 'Varp of {field}',
    distinct: 'Distinct {field}',
    shareOfSum: 'Share of {field}',
    shareOfCount: 'Share of {field} count',
  },
  keep: 'Keep only what is checked',
  leaveOut: 'Leave out what is checked',
  filterItems: 'Values of {field}',
  filterSearch: 'Search {field}',
  all: 'All shown',
  noItems: 'No values found',
  tooManyItems: '{shown} of {count} values listed; search to see others',
  blanks: '(Blanks)',
  layout: 'Totals and order',
  rowTotals: 'Totals of the rows',
  columnTotals: 'Totals of the columns',
  totals: {
    none: 'None',
    grand: 'Grand total',
    all: 'Grand total and subtotals',
    grandFirst: 'Grand total first',
    allFirst: 'Grand total and subtotals first',
  },
  sortRows: 'Order of the rows',
  sortColumns: 'Order of the columns',
  byLabels: 'By their labels',
  byValueUp: '{value}, low to high',
  byValueDown: '{value}, high to low',
  shareOf: 'Shares are of',
  shares: {
    column: 'The column total',
    row: 'The row total',
    all: 'The grand total',
    parentColumn: 'The outer column group',
    parentRow: 'The outer row group',
  },
  styled: 'Style headings and totals',
  preview: 'Preview',
  previewSize: '{rows}, {columns}',
  previewPart: 'The first of {rows}, {columns}',
  handmade: 'This pivot table was changed by hand, so its fields can’t be shown here. Edit its formula, or start again with the data’s fields; the formula is replaced when you save.',
  startAgain: 'Start again',
  create: 'Create',
  save: 'Save',
  cancel: 'Cancel',
  close: 'Close',
  problems: {
    noRows: 'Put at least one field in Rows',
    noValues: 'Put at least one field in Values',
    badSize: 'The size of a range must be a number above 0',
    badSort: 'Choose an order again: the value it used is gone',
    nothingKept: 'Check at least one value to keep of each filter',
    unknownField: 'The data has no column {field}',
    badSource: 'Type a table’s name or a range of cells, like Sheet1!A1:D20',
    emptySource: 'The data needs a row of column names and at least one row below it',
    badCell: 'Type a cell of a sheet in this workbook, like F1 or Sheet2!A1',
    noFit: 'There is no room for it there: {rows} and {columns} more are needed',
    inTheWay: '{ref} is in the way: it is not empty',
    inSource: 'It can’t be placed on its own data',
    tooMany: 'This sheet has as many pivot tables as it can hold',
    noSheets: 'No sheet can be added to this workbook',
    nothingLeft: 'No rows are left after the filters',
    failed: 'These fields can’t be summarized: the formula gives {error}',
  },
  addSpaceNow: 'Add them',
};

export const pivotTr: PivotStrings = {
  namePrefix: 'PivotTablo',
  sheetName: 'Pivot',
  detailsSheetName: 'Ayrıntılar',

  entered: '{name} pivot tablosu, {rows}, {columns}',
  enteredUnnamed: 'Pivot tablo, {rows}, {columns}',
  rowCount: { one: '{count} satır', other: '{count} satır' },
  columnCount: { one: '{count} sütun', other: '{count} sütun' },
  left: '{name} pivot tablosundan çıkıldı',
  leftUnnamed: 'Pivot tablodan çıkıldı',
  commandsHint: 'Komutları için Shift F10',
  subtotalOf: '{label} toplamı',
  subtotal: 'ara toplam',
  blank: 'boş',
  blocked: '{name} pivot tablosu gösterilemiyor: {ref} engel oluyor. Geri alın ya da o hücreyi temizleyin',

  insert: 'Pivot tablo…',
  menuLabel: 'Pivot tablo',
  change: 'Pivot tabloyu değiştir…',
  showDetails: 'Ayrıntıları yeni sayfada göster',
  addSpace: 'Gereken satır ve sütunları ekle',
  remove: 'Pivot tabloyu kaldır',

  created: '{name} pivot tablosu {ref} üzerinde oluşturuldu',
  changed: '{name} pivot tablosu değişti',
  removed: '{name} pivot tablosu kaldırıldı',
  spaceAdded: 'Pivot tablo için satır ve sütunlar eklendi',
  detailsShown: { one: 'Ayrıntılar {sheet} sayfasında, {count} satır', other: 'Ayrıntılar {sheet} sayfasında, {count} satır' },
  noDetails: 'Burada ayrıntı gösterilemez: etkin hücre, iletişim kutusuyla yapılmış bir pivot tablonun sayısı değil',
  notChanged: 'Pivot tablo değiştirilmedi',

  createTitle: 'Pivot tablo oluştur',
  editTitle: 'Pivot tabloyu değiştir: {name}',
  source: 'Veri',
  sourceHint: 'Bir tablonun adı ya da ilk satırında sütun adları olan bir aralık, örneğin Sheet1!A1:D20',
  place: 'Yeri',
  newSheet: 'Yeni bir sayfa',
  inCell: 'Bu hücre',
  cell: 'Hücre',
  cellHint: 'Pivot tablonun ilk hücresi, örneğin F1 ya da Sheet2!A1',
  name: 'Ad',
  fields: 'Alanlar',
  field: 'Alan',
  fieldsHint: 'Verinin her sütununun ne için kullanılacağını seçin',
  useField: '{field} alanının yeri',
  areas: { none: 'Kullanılmıyor', rows: 'Satırlar', columns: 'Sütunlar', values: 'Değerler', filters: 'Filtreler' },
  areaEmpty: 'Yok',
  moveUp: '{field} alanını yukarı taşı',
  moveDown: '{field} alanını aşağı taşı',
  removeField: '{field} alanını kaldır',
  fieldOptions: '{field} seçenekleri',
  addValue: 'Bir değer daha ekle',
  placed: '{field}, {area}: {position}/{count}',
  moved: '{field}: {position}/{count}',
  unused: '{field} kullanılmıyor',
  caption: 'Başlık',
  groupBy: 'Gruplama',
  groupings: { none: 'Her değer', year: 'Yıl', quarter: 'Çeyrek', month: 'Ay', day: 'Ayın günü', size: 'Sayı aralıkları' },
  size: 'Aralığın boyu',
  descending: 'Büyükten küçüğe, Z’den A’ya',
  summarizeBy: 'Özetleme',
  summaries: {
    sum: 'Toplam',
    average: 'Ortalama',
    count: 'Sayım',
    countNumbers: 'Sayıları say',
    max: 'En büyük',
    min: 'En küçük',
    product: 'Çarpım',
    median: 'Ortanca',
    stdev: 'Standart sapma (örneklem)',
    stdevp: 'Standart sapma (tümü)',
    var: 'Varyans (örneklem)',
    varp: 'Varyans (tümü)',
    distinct: 'Farklı değer sayısı',
    shareOfSum: 'Toplamdaki pay',
    shareOfCount: 'Sayımdaki pay',
  },
  summaryOf: {
    sum: '{field} toplamı',
    average: '{field} ortalaması',
    count: '{field} sayımı',
    countNumbers: '{field} içindeki sayılar',
    max: 'En büyük {field}',
    min: 'En küçük {field}',
    product: '{field} çarpımı',
    median: '{field} ortancası',
    stdev: '{field} standart sapması',
    stdevp: '{field} standart sapması (tümü)',
    var: '{field} varyansı',
    varp: '{field} varyansı (tümü)',
    distinct: 'Farklı {field}',
    shareOfSum: '{field} payı',
    shareOfCount: '{field} sayım payı',
  },
  keep: 'Yalnızca işaretlileri tut',
  leaveOut: 'İşaretlileri çıkar',
  filterItems: '{field} değerleri',
  filterSearch: '{field} içinde ara',
  all: 'Gösterilenlerin tümü',
  noItems: 'Değer bulunamadı',
  tooManyItems: '{count} değerin {shown} tanesi listeleniyor; diğerleri için arayın',
  blanks: '(Boşlar)',
  layout: 'Toplamlar ve sıra',
  rowTotals: 'Satırların toplamları',
  columnTotals: 'Sütunların toplamları',
  totals: {
    none: 'Yok',
    grand: 'Genel toplam',
    all: 'Genel toplam ve ara toplamlar',
    grandFirst: 'Önce genel toplam',
    allFirst: 'Önce genel toplam ve ara toplamlar',
  },
  sortRows: 'Satırların sırası',
  sortColumns: 'Sütunların sırası',
  byLabels: 'Etiketlerine göre',
  byValueUp: '{value}, küçükten büyüğe',
  byValueDown: '{value}, büyükten küçüğe',
  shareOf: 'Payların bütünü',
  shares: {
    column: 'Sütun toplamı',
    row: 'Satır toplamı',
    all: 'Genel toplam',
    parentColumn: 'Üst sütun grubu',
    parentRow: 'Üst satır grubu',
  },
  styled: 'Başlık ve toplamları biçimlendir',
  preview: 'Önizleme',
  previewSize: '{rows}, {columns}',
  previewPart: 'Baştan bir bölüm; tamamı {rows}, {columns}',
  handmade: 'Bu pivot tablo elle değiştirilmiş, bu yüzden alanları burada gösterilemiyor. Formülünü düzenleyin ya da verinin alanlarıyla yeniden başlayın; kaydettiğinizde formül değiştirilir.',
  startAgain: 'Yeniden başla',
  create: 'Oluştur',
  save: 'Kaydet',
  cancel: 'İptal',
  close: 'Kapat',
  problems: {
    noRows: 'Satırlara en az bir alan koyun',
    noValues: 'Değerlere en az bir alan koyun',
    badSize: 'Aralığın boyu 0’dan büyük bir sayı olmalı',
    badSort: 'Sırayı yeniden seçin: kullandığı değer artık yok',
    nothingKept: 'Her filtrede tutulacak en az bir değer işaretleyin',
    unknownField: 'Veride {field} sütunu yok',
    badSource: 'Bir tablonun adını ya da Sheet1!A1:D20 gibi bir hücre aralığını yazın',
    emptySource: 'Veride bir sütun adları satırı ve altında en az bir satır olmalı',
    badCell: 'Bu çalışma kitabındaki bir sayfanın hücresini yazın, örneğin F1 ya da Sheet2!A1',
    noFit: 'Orada yer yok: {rows} ve {columns} daha gerekiyor',
    inTheWay: '{ref} engel oluyor: boş değil',
    inSource: 'Kendi verisinin üzerine yerleştirilemez',
    tooMany: 'Bu sayfada olabilecek en çok sayıda pivot tablo var',
    noSheets: 'Bu çalışma kitabına sayfa eklenemiyor',
    nothingLeft: 'Filtrelerden sonra hiç satır kalmıyor',
    failed: 'Bu alanlar özetlenemiyor: formül {error} veriyor',
  },
  addSpaceNow: 'Ekle',
};
