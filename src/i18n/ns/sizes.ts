import type { Message } from '../messages.js';

/** Row heights, column widths, hidden rows and columns. */
export interface SizesStrings {
  // ─── Menu ───
  rowHeight: Message;
  columnWidth: Message;
  fitContent: Message;
  hideRows: Message;
  hideColumns: Message;
  unhideRows: Message;
  unhideColumns: Message;
  unhideAll: Message;
  /** Why a command can't be used */
  lastRow: Message;
  lastColumn: Message;
  noHiddenRows: Message;
  noHiddenColumns: Message;
  nothingHidden: Message;

  // ─── Announcements ───
  /** What a protected sheet refuses */
  cannotChange: Message;
  rowSet: Message;
  rowsSet: Message;
  everyRowSet: Message;
  rowFitted: Message;
  rowsFitted: Message;
  tooManyRows: Message;
  rowHidden: Message;
  rowsHidden: Message;
  columnHidden: Message;
  columnsHidden: Message;
  rowsShown: Message;
  columnsShown: Message;
  allShown: Message;
  /** A listener refused to hide or show them */
  notChanged: Message;
  clearedHidden: Message;
  filledHidden: Message;

  // ─── Hidden rows and columns, in a sentence: `{gap}` is one of the first four ───
  gapRow: Message;
  gapRows: Message;
  gapColumn: Message;
  gapColumns: Message;
  above: Message;
  below: Message;
  left: Message;
  right: Message;
  showRows: Message;
  showColumns: Message;
  resizeRow: Message;

  // ─── What was undone or redone ───
  undoneHeights: Message;
  undoneHidden: Message;
  undoneDefaults: Message;

  // ─── Dialog ───
  heightTitle: Message;
  widthTitle: Message;
  height: Message;
  width: Message;
  hint: Message;
  different: Message;
  bad: Message;
  save: Message;
  cancel: Message;
}

export const sizesEn: SizesStrings = {
  rowHeight: 'Row height…',
  columnWidth: 'Column width…',
  fitContent: 'Fit to content',
  hideRows: { one: 'Hide row', other: 'Hide {count} rows' },
  hideColumns: { one: 'Hide column', other: 'Hide {count} columns' },
  unhideRows: 'Unhide rows',
  unhideColumns: 'Unhide columns',
  unhideAll: 'Unhide all rows and columns',
  lastRow: 'One row has to stay visible',
  lastColumn: 'One column has to stay visible',
  noHiddenRows: 'No hidden rows here',
  noHiddenColumns: 'No hidden columns here',
  nothingHidden: 'No rows or columns are hidden',

  cannotChange: 'Cannot change row heights, or hide rows and columns',
  rowSet: 'Row {first} height {height} pixels',
  rowsSet: 'Rows {first} to {last} height {height} pixels',
  everyRowSet: 'All rows height {height} pixels',
  rowFitted: 'Row {first} fits its content',
  rowsFitted: 'Rows {first} to {last} fit their content',
  tooManyRows: 'Cannot set the height of more than {max} rows at once, except of all rows',
  rowHidden: 'Row {first} hidden',
  rowsHidden: 'Rows {first} to {last} hidden',
  columnHidden: 'Column {first} hidden',
  columnsHidden: 'Columns {first} to {last} hidden',
  rowsShown: { one: '{count} hidden row shown', other: '{count} hidden rows shown' },
  columnsShown: { one: '{count} hidden column shown', other: '{count} hidden columns shown' },
  allShown: 'All rows and columns shown',
  notChanged: 'Hiding and showing cancelled',
  clearedHidden: { one: 'Cleared {count} cell, {hidden} of them hidden', other: 'Cleared {count} cells, {hidden} of them hidden' },
  filledHidden: { one: 'Filled {count} cell, {hidden} of them hidden', other: 'Filled {count} cells, {hidden} of them hidden' },

  gapRow: 'row {first} hidden',
  gapRows: 'rows {first} to {last} hidden',
  gapColumn: 'column {first} hidden',
  gapColumns: 'columns {first} to {last} hidden',
  above: '{gap} above',
  below: '{gap} below',
  left: '{gap} to the left',
  right: '{gap} to the right',
  showRows: { one: 'Show the hidden row', other: 'Show {count} hidden rows' },
  showColumns: { one: 'Show the hidden column', other: 'Show {count} hidden columns' },
  resizeRow: 'Drag to resize, double-click to fit',

  undoneHeights: 'row heights',
  undoneHidden: 'hidden rows and columns',
  undoneDefaults: 'default sizes',

  heightTitle: 'Row height',
  widthTitle: 'Column width',
  height: 'Height in pixels',
  width: 'Width in pixels',
  hint: '{min} to {max}. The default is {size}.',
  different: 'The selected ones have different sizes.',
  bad: 'Enter a number from {min} to {max}',
  save: 'OK',
  cancel: 'Cancel',
};

export const sizesTr: SizesStrings = {
  rowHeight: 'Satır yüksekliği…',
  columnWidth: 'Sütun genişliği…',
  fitContent: 'İçeriğe sığdır',
  hideRows: { one: 'Satırı gizle', other: '{count} satırı gizle' },
  hideColumns: { one: 'Sütunu gizle', other: '{count} sütunu gizle' },
  unhideRows: 'Gizli satırları göster',
  unhideColumns: 'Gizli sütunları göster',
  unhideAll: 'Tüm satır ve sütunları göster',
  lastRow: 'En az bir satır görünür kalmalı',
  lastColumn: 'En az bir sütun görünür kalmalı',
  noHiddenRows: 'Burada gizli satır yok',
  noHiddenColumns: 'Burada gizli sütun yok',
  nothingHidden: 'Gizli satır veya sütun yok',

  cannotChange: 'Satır yükseklikleri değiştirilemez, satır ve sütunlar gizlenemez',
  rowSet: '{first}. satırın yüksekliği {height} piksel',
  rowsSet: '{first} ile {last} arasındaki satırların yüksekliği {height} piksel',
  everyRowSet: 'Tüm satırların yüksekliği {height} piksel',
  rowFitted: '{first}. satır içeriğine sığdırıldı',
  rowsFitted: '{first} ile {last} arasındaki satırlar içeriklerine sığdırıldı',
  tooManyRows: 'Tüm satırlar dışında, tek seferde {max} satırdan fazlasının yüksekliği ayarlanamaz',
  rowHidden: '{first}. satır gizlendi',
  rowsHidden: '{first} ile {last} arasındaki satırlar gizlendi',
  columnHidden: '{first} sütunu gizlendi',
  columnsHidden: '{first} ile {last} arasındaki sütunlar gizlendi',
  rowsShown: '{count} gizli satır gösterildi',
  columnsShown: '{count} gizli sütun gösterildi',
  allShown: 'Tüm satır ve sütunlar gösterildi',
  notChanged: 'Gizleme ve gösterme iptal edildi',
  clearedHidden: '{count} hücre temizlendi, {hidden} tanesi gizli',
  filledHidden: '{count} hücre dolduruldu, {hidden} tanesi gizli',

  gapRow: '{first}. satır gizli',
  gapRows: '{first} ile {last} arasındaki satırlar gizli',
  gapColumn: '{first} sütunu gizli',
  gapColumns: '{first} ile {last} arasındaki sütunlar gizli',
  above: 'yukarıda {gap}',
  below: 'aşağıda {gap}',
  left: 'solda {gap}',
  right: 'sağda {gap}',
  showRows: '{count} gizli satırı göster',
  showColumns: '{count} gizli sütunu göster',
  resizeRow: 'Boyutlandırmak için sürükleyin, sığdırmak için çift tıklayın',

  undoneHeights: 'satır yükseklikleri',
  undoneHidden: 'gizli satır ve sütunlar',
  undoneDefaults: 'varsayılan boyutlar',

  heightTitle: 'Satır yüksekliği',
  widthTitle: 'Sütun genişliği',
  height: 'Piksel olarak yükseklik',
  width: 'Piksel olarak genişlik',
  hint: '{min} ile {max} arasında. Varsayılan {size}.',
  different: 'Seçilenlerin boyutları farklı.',
  bad: '{min} ile {max} arasında bir sayı girin',
  save: 'Tamam',
  cancel: 'İptal',
};
