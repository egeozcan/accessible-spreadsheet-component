import type { Message } from '../messages.js';

/**
 * Slicers: buttons on a sheet that filter a table or pivot table.
 * `{title}` is a slicer's title, `{name}` a table's or pivot table's name,
 * `{field}` a column's.
 */
export interface SlicersStrings {
  // ─── The slicer itself ───
  /** What a screen reader calls the group */
  group: Message;
  /** Title when even the column's name is gone */
  untitled: Message;
  /** Accessible name of the list of values */
  values: Message;
  blank: Message;
  /** With a value the other filters leave no rows with */
  noRows: Message;
  selectAll: Message;
  /** The toggle for choosing more than one value with plain clicks */
  several: Message;
  search: Message;
  noMatch: Message;
  settings: Message;
  move: Message;
  size: Message;
  delete: Message;
  /** In place of the values */
  sourceDeleted: Message;
  pivotDeleted: Message;
  fieldDeleted: Message;
  /** A pivot table whose formula was changed by hand */
  handmade: Message;

  // ─── Said ───
  /** After a choice; `{rows}` is `rowsShown` or `pivotChanged` */
  picked: Message;
  pickedAll: Message;
  rowsShown: Message;
  pivotChanged: Message;
  /** Entry of the Insert menu for a slicer of the sheet */
  goTo: Message;
  /** The active cell is under a slicer */
  behind: Message;
  /** When a sheet with slicers is shown */
  onSheet: Message;
  created: Message;
  createdMore: Message;
  changed: Message;
  deleted: Message;
  /** After "Undone: " */
  named: Message;
  /** The same for a filter on another sheet than the one shown */
  filterOn: Message;
  tooMany: Message;
  noSources: Message;
  sheetProtected: Message;
  notChanged: Message;

  // ─── Menus and dialog ───
  insert: Message;
  createTitle: Message;
  editTitle: Message;
  source: Message;
  /** An entry of `source` */
  sourceTable: Message;
  sourcePivot: Message;
  fields: Message;
  fieldsProblem: Message;
  title: Message;
  titleHint: Message;
  columns: Message;
  columnsProblem: Message;
  order: Message;
  ascending: Message;
  descending: Message;
  width: Message;
  height: Message;
  sizeProblem: Message;
  create: Message;
  save: Message;
  cancel: Message;
  close: Message;
}

export const slicersEn: SlicersStrings = {
  group: 'Slicer {title}',
  untitled: 'Slicer',
  values: '{title}, values to show',
  blank: '(Blanks)',
  noRows: 'no rows',
  selectAll: 'Select all',
  several: 'Several values',
  search: 'Search values',
  noMatch: 'No matching values',
  settings: 'Slicer settings…',
  move: 'Move',
  size: 'Resize',
  delete: 'Remove slicer',
  sourceDeleted: '{name} was deleted',
  pivotDeleted: 'The pivot table was deleted',
  fieldDeleted: 'The column {field} of {name} was deleted',
  handmade: 'The formula of {name} was written by hand, so it can’t be filtered here',

  picked: '{title}: {selected} of {total} selected, {rows}',
  pickedAll: '{title}: all selected, {rows}',
  rowsShown: { one: '{count} row shown', other: '{count} rows shown' },
  pivotChanged: '{name} updated',
  goTo: 'Go to slicer: {title}',
  behind: 'behind the slicer {title}',
  onSheet: { one: '{count} slicer on this sheet. Alt+Shift+J goes to it.', other: '{count} slicers on this sheet. Alt+Shift+J goes to the next one.' },
  created: 'Slicer {title} added at {ref}. Alt+Shift+J goes to it.',
  createdMore: { one: '{count} slicer added', other: '{count} slicers added. Alt+Shift+J goes to the next one.' },
  changed: 'Slicer {title} changed',
  deleted: 'Slicer {title} removed',
  named: 'slicer {title}',
  filterOn: 'filter on {sheet}',
  tooMany: 'This sheet can’t have more slicers',
  noSources: 'There is no table or pivot table to filter. Create one first',
  sheetProtected: '{sheet} is protected, so {name} can’t be filtered',
  notChanged: 'The slicer was not changed',

  insert: 'Insert slicer…',
  createTitle: 'Insert slicers',
  editTitle: 'Slicer settings',
  source: 'Filters',
  sourceTable: 'Table {name}',
  sourcePivot: 'Pivot table {name}',
  fields: 'Columns, one slicer for each',
  fieldsProblem: 'Choose at least one column',
  title: 'Title',
  titleHint: 'Empty for the name of the column',
  columns: 'Values side by side',
  columnsProblem: 'Enter a whole number from 1 to {max}',
  order: 'Order',
  ascending: 'Ascending',
  descending: 'Descending',
  width: 'Width in pixels',
  height: 'Height in pixels',
  sizeProblem: 'Enter sizes from {min} to {max}',
  create: 'Insert',
  save: 'Save',
  cancel: 'Cancel',
  close: 'Close',
};

export const slicersTr: SlicersStrings = {
  group: 'Dilimleyici {title}',
  untitled: 'Dilimleyici',
  values: '{title}, gösterilecek değerler',
  blank: '(Boşlar)',
  noRows: 'satır yok',
  selectAll: 'Tümünü seç',
  several: 'Birden çok değer',
  search: 'Değerlerde ara',
  noMatch: 'Eşleşen değer yok',
  settings: 'Dilimleyici ayarları…',
  move: 'Taşı',
  size: 'Boyutlandır',
  delete: 'Dilimleyiciyi kaldır',
  sourceDeleted: '{name} silindi',
  pivotDeleted: 'Pivot tablo silindi',
  fieldDeleted: '{name} içindeki {field} sütunu silindi',
  handmade: '{name} formülü elle yazıldığı için burada filtrelenemez',

  picked: '{title}: {total} değerden {selected} tanesi seçili, {rows}',
  pickedAll: '{title}: tümü seçili, {rows}',
  rowsShown: { one: '{count} satır gösteriliyor', other: '{count} satır gösteriliyor' },
  pivotChanged: '{name} güncellendi',
  goTo: 'Dilimleyiciye git: {title}',
  behind: '{title} dilimleyicisinin arkasında',
  onSheet: { one: 'Bu sayfada {count} dilimleyici var. Alt+Shift+J dilimleyiciye gider.', other: 'Bu sayfada {count} dilimleyici var. Alt+Shift+J sonrakine gider.' },
  created: '{title} dilimleyicisi {ref} konumuna eklendi. Alt+Shift+J dilimleyiciye gider.',
  createdMore: { one: '{count} dilimleyici eklendi', other: '{count} dilimleyici eklendi. Alt+Shift+J sonrakine gider.' },
  changed: '{title} dilimleyicisi değiştirildi',
  deleted: '{title} dilimleyicisi kaldırıldı',
  named: '{title} dilimleyicisi',
  filterOn: '{sheet} sayfasındaki filtre',
  tooMany: 'Bu sayfaya daha fazla dilimleyici eklenemez',
  noSources: 'Filtrelenecek tablo veya pivot tablo yok. Önce bir tane oluşturun',
  sheetProtected: '{sheet} korunuyor, bu yüzden {name} filtrelenemez',
  notChanged: 'Dilimleyici değiştirilmedi',

  insert: 'Dilimleyici ekle…',
  createTitle: 'Dilimleyici ekle',
  editTitle: 'Dilimleyici ayarları',
  source: 'Filtrelenecek',
  sourceTable: 'Tablo {name}',
  sourcePivot: 'Pivot tablo {name}',
  fields: 'Sütunlar, her biri için bir dilimleyici',
  fieldsProblem: 'En az bir sütun seçin',
  title: 'Başlık',
  titleHint: 'Sütunun adı için boş bırakın',
  columns: 'Yan yana değer sayısı',
  columnsProblem: '1 ile {max} arasında bir tam sayı yazın',
  order: 'Sıralama',
  ascending: 'Artan',
  descending: 'Azalan',
  width: 'Piksel olarak genişlik',
  height: 'Piksel olarak yükseklik',
  sizeProblem: '{min} ile {max} arasında boyutlar yazın',
  create: 'Ekle',
  save: 'Kaydet',
  cancel: 'Vazgeç',
  close: 'Kapat',
};
