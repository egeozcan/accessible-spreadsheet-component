import type { Message } from '../messages.js';

/**
 * Tables: what is announced in them, their commands and their dialog.
 * `{name}` is a table's name, `{column}` a column's, `{ref}` a cell or
 * range reference, `{value}` a cell's value, `{total}` the name of a total.
 */
export interface TablesStrings {
  /** Prefix of new tables' names: `Table1`, `Table2`. A valid name in formulas */
  namePrefix: Message;
  /** First cell of a new totals row */
  totalLabel: Message;

  // ─── Announcements ───
  /** `{rows}` and `{columns}` are the two messages below */
  entered: Message;
  rowCount: Message;
  columnCount: Message;
  left: Message;
  /** After the first table entered: how to reach its commands */
  commandsHint: Message;
  columnHeader: Message;
  /** A totals cell that holds one of the offered totals */
  columnTotal: Message;
  /** A totals cell with anything else */
  totalsCell: Message;
  /** Accessible name of a column letter while the table's header row is out of view */
  columnLetter: Message;

  // ─── Menu ───
  insert: Message;
  menuLabel: Message;
  addRow: Message;
  totalsRow: Message;
  filterButtons: Message;
  options: Message;
  convert: Message;

  // ─── Outcomes ───
  created: Message;
  grewRows: Message;
  grewColumns: Message;
  columnFilled: Message;
  rowAdded: Message;
  /** A sheet row was inserted, which also moved what is beside the table */
  rowInserted: Message;
  totalsOn: Message;
  totalsOff: Message;
  totalChanged: Message;
  renamed: Message;
  resized: Message;
  restyled: Message;
  columnRenamed: Message;
  converted: Message;
  filterMoved: Message;
  cannotAddRow: Message;
  cannotDeletePart: Message;
  notChanged: Message;

  // ─── Dialog ───
  createTitle: Message;
  editTitle: Message;
  name: Message;
  nameHint: Message;
  range: Message;
  rangeHint: Message;
  hasHeaders: Message;
  hasHeadersHint: Message;
  style: Message;
  styleOptions: Message;
  styles: Record<'plain' | 'blue' | 'green' | 'orange' | 'purple' | 'grey', Message>;
  bandedRows: Message;
  bandedColumns: Message;
  firstColumn: Message;
  lastColumn: Message;
  totals: Message;
  /** Name of a column's totals choice */
  totalFor: Message;
  totalIs: Message;
  totalNames: Record<'none' | 'sum' | 'average' | 'count' | 'countNumbers' | 'max' | 'min' | 'stdDev' | 'var' | 'custom', Message>;
  create: Message;
  save: Message;
  cancel: Message;
  close: Message;
  /** Problems with what was typed */
  badName: Message;
  nameTaken: Message;
  /** `{conflict}` is what `conflictFormula` and the like of the grid's strings say */
  nameConflict: Message;
  badRange: Message;
  problems: Record<'outside' | 'tooSmall' | 'overlap' | 'merged' | 'spill' | 'tooMany' | 'headerRow' | 'totalsRow', Message>;
}

export const tablesEn: TablesStrings = {
  namePrefix: 'Table',
  totalLabel: 'Total',

  entered: '{name} table, {rows}, {columns}',
  rowCount: { one: '{count} row', other: '{count} rows' },
  columnCount: { one: '{count} column', other: '{count} columns' },
  left: 'Left {name} table',
  commandsHint: 'Shift F10 for its commands',
  columnHeader: 'column header, {name} table',
  columnTotal: '{column} total, {total}',
  totalsCell: '{column}, totals row',
  columnLetter: 'Column {col}, {column}',

  insert: 'Table…',
  menuLabel: '{name} table',
  addRow: 'Add row',
  totalsRow: 'Totals row',
  filterButtons: 'Filter buttons',
  options: 'Table options…',
  convert: 'Convert to range',

  created: 'Table {name} created on {ref}',
  grewRows: { one: '{name} table grew by {count} row', other: '{name} table grew by {count} rows' },
  grewColumns: { one: '{name} table grew by {count} column', other: '{name} table grew by {count} columns' },
  columnFilled: 'Formula filled down the column {column}',
  rowAdded: 'Row {row} added to {name}',
  rowInserted: 'Row {row} inserted for {name}; the cells below moved down, beside the table too',
  totalsOn: 'Totals row added to {name}',
  totalsOff: 'Totals row removed from {name}',
  totalChanged: 'Total of {column}: {total}',
  renamed: 'Table {previous} renamed to {name}',
  resized: '{name} table is now {ref}',
  restyled: 'Style of {name} changed',
  columnRenamed: 'Column {previous} renamed to {name}',
  converted: '{name} is no longer a table; its cells are unchanged',
  filterMoved: 'Filter moved to {name}; the rows it hid elsewhere are shown',
  cannotAddRow: 'A row can’t be inserted here: it would go through the table {name} beside it',
  cannotDeletePart: 'This would delete the header or all rows of the table {name}. Select the whole table, or convert it to a range first',
  notChanged: 'The table was not changed',

  createTitle: 'Create table',
  editTitle: 'Table options: {name}',
  name: 'Name',
  nameHint: 'Used in formulas, like =SUM({name}[{column}])',
  range: 'Cells',
  rangeHint: 'Header row included, like A1:D20',
  hasHeaders: 'The first row has the column names',
  hasHeadersHint: 'Otherwise a row is inserted for them',
  style: 'Style',
  styleOptions: 'Style options',
  styles: { plain: 'Plain', blue: 'Blue', green: 'Green', orange: 'Orange', purple: 'Purple', grey: 'Grey' },
  bandedRows: 'Banded rows',
  bandedColumns: 'Banded columns',
  firstColumn: 'Bold first column',
  lastColumn: 'Bold last column',
  totals: 'Totals',
  totalFor: 'Total of {column}',
  totalIs: 'Total: {total}',
  totalNames: {
    none: 'None',
    sum: 'Sum',
    average: 'Average',
    count: 'Count',
    countNumbers: 'Count numbers',
    max: 'Max',
    min: 'Min',
    stdDev: 'StdDev',
    var: 'Var',
    custom: 'Custom',
  },
  create: 'Create',
  save: 'Save',
  cancel: 'Cancel',
  close: 'Close',
  badName: 'Start with a letter or _, then letters, digits, _ and . only; not a cell reference such as A1',
  nameTaken: '{name} is already used',
  nameConflict: 'With this name, {conflict} would no longer mean the same',
  badRange: 'Type a range of cells, like A1:D20',
  problems: {
    outside: 'These cells are not on the sheet',
    tooSmall: 'A table needs a header row and at least one row of data',
    overlap: 'These cells overlap another table',
    merged: 'There are merged cells here. A table can’t contain them',
    spill: 'These cells hold the results of a formula that spills. A table can’t contain them',
    tooMany: 'This sheet has as many tables as it can hold',
    headerRow: 'The header row must stay where it is, and the range must overlap the table',
    totalsRow: 'Turn off the totals row to change the number of rows',
  },
};

export const tablesTr: TablesStrings = {
  namePrefix: 'Tablo',
  totalLabel: 'Toplam',

  entered: '{name} tablosu, {rows}, {columns}',
  rowCount: { one: '{count} satır', other: '{count} satır' },
  columnCount: { one: '{count} sütun', other: '{count} sütun' },
  left: '{name} tablosundan çıkıldı',
  commandsHint: 'Komutları için Shift F10',
  columnHeader: 'sütun başlığı, {name} tablosu',
  columnTotal: '{column} toplamı, {total}',
  totalsCell: '{column}, toplam satırı',
  columnLetter: '{col} sütunu, {column}',

  insert: 'Tablo…',
  menuLabel: '{name} tablosu',
  addRow: 'Satır ekle',
  totalsRow: 'Toplam satırı',
  filterButtons: 'Filtre düğmeleri',
  options: 'Tablo seçenekleri…',
  convert: 'Aralığa dönüştür',

  created: '{name} tablosu {ref} üzerinde oluşturuldu',
  grewRows: { one: '{name} tablosu {count} satır büyüdü', other: '{name} tablosu {count} satır büyüdü' },
  grewColumns: { one: '{name} tablosu {count} sütun büyüdü', other: '{name} tablosu {count} sütun büyüdü' },
  columnFilled: 'Formül {column} sütununa dolduruldu',
  rowAdded: '{row}. satır {name} tablosuna eklendi',
  rowInserted: '{name} için {row}. satır eklendi; tablonun yanındakiler dahil alttaki hücreler aşağı kaydı',
  totalsOn: '{name} tablosuna toplam satırı eklendi',
  totalsOff: '{name} tablosundan toplam satırı kaldırıldı',
  totalChanged: '{column} toplamı: {total}',
  renamed: '{previous} tablosunun adı {name} oldu',
  resized: '{name} tablosu artık {ref}',
  restyled: '{name} tablosunun stili değişti',
  columnRenamed: '{previous} sütununun adı {name} oldu',
  converted: '{name} artık bir tablo değil; hücreleri değişmedi',
  filterMoved: 'Filtre {name} tablosuna taşındı; başka yerde gizlediği satırlar gösteriliyor',
  cannotAddRow: 'Buraya satır eklenemez: yandaki {name} tablosunun içinden geçer',
  cannotDeletePart: 'Bu işlem {name} tablosunun başlığını ya da bütün satırlarını siler. Tablonun tamamını seçin ya da önce aralığa dönüştürün',
  notChanged: 'Tablo değiştirilmedi',

  createTitle: 'Tablo oluştur',
  editTitle: 'Tablo seçenekleri: {name}',
  name: 'Ad',
  nameHint: 'Formüllerde kullanılır, örneğin =SUM({name}[{column}])',
  range: 'Hücreler',
  rangeHint: 'Başlık satırı dahil, örneğin A1:D20',
  hasHeaders: 'İlk satırda sütun adları var',
  hasHeadersHint: 'Yoksa onlar için bir satır eklenir',
  style: 'Stil',
  styleOptions: 'Stil seçenekleri',
  styles: { plain: 'Sade', blue: 'Mavi', green: 'Yeşil', orange: 'Turuncu', purple: 'Mor', grey: 'Gri' },
  bandedRows: 'Şeritli satırlar',
  bandedColumns: 'Şeritli sütunlar',
  firstColumn: 'İlk sütun kalın',
  lastColumn: 'Son sütun kalın',
  totals: 'Toplamlar',
  totalFor: '{column} toplamı',
  totalIs: 'Toplam: {total}',
  totalNames: {
    none: 'Yok',
    sum: 'Toplam',
    average: 'Ortalama',
    count: 'Sayım',
    countNumbers: 'Sayıları say',
    max: 'En büyük',
    min: 'En küçük',
    stdDev: 'Standart sapma',
    var: 'Varyans',
    custom: 'Özel',
  },
  create: 'Oluştur',
  save: 'Kaydet',
  cancel: 'İptal',
  close: 'Kapat',
  badName: 'Bir harf ya da _ ile başlayın, ardından yalnızca harf, rakam, _ ve . kullanın; A1 gibi bir hücre başvurusu olamaz',
  nameTaken: '{name} zaten kullanılıyor',
  nameConflict: 'Bu adla {conflict} artık aynı anlama gelmezdi',
  badRange: 'A1:D20 gibi bir hücre aralığı yazın',
  problems: {
    outside: 'Bu hücreler sayfada değil',
    tooSmall: 'Bir tablo için başlık satırı ve en az bir veri satırı gerekir',
    overlap: 'Bu hücreler başka bir tabloyla çakışıyor',
    merged: 'Burada birleştirilmiş hücreler var. Bir tablo bunları içeremez',
    spill: 'Bu hücrelerde taşan bir formülün sonuçları var. Bir tablo bunları içeremez',
    tooMany: 'Bu sayfada olabilecek en çok sayıda tablo var',
    headerRow: 'Başlık satırı yerinde kalmalı ve aralık tabloyla örtüşmeli',
    totalsRow: 'Satır sayısını değiştirmek için toplam satırını kapatın',
  },
};
