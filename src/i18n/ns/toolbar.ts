import type { Message } from '../messages.js';

/**
 * Messages of `<y11n-toolbar>`: its accessible name, the group names, every
 * control's label (its `aria-label`, and its tooltip) and the menus' items.
 * Keyboard shortcuts are not messages: they name the keys the grid listens to.
 */
export interface ToolbarStrings {
  /** The toolbar's accessible name when its `label` is not set */
  toolbarLabel: Message;
  /** A control's tooltip when it has a shortcut: `{label}` is the control's label, `{shortcut}` the keys (`Ctrl+Z`) */
  withShortcut: Message;

  // Group names (the accessible names of the groups)
  groupHistory: Message;
  groupClipboard: Message;
  groupFont: Message;
  /** The alignment buttons and Wrap text */
  groupAlignment: Message;
  /** Number format and the decimals buttons */
  groupNumber: Message;
  /** Conditional formatting and Clear formatting */
  groupStyles: Message;
  /** Insert, Delete and Fit column width */
  groupCells: Message;
  /** Sorting, filter, lists and AutoSum */
  groupData: Message;
  /** Freeze panes, Find and Name manager */
  groupObjects: Message;
  /** The table button: creates a table, or changes the one the active cell is in */
  table: Message;
  /** Creates a pivot table, or changes the one the active cell is in */
  pivotTable: Message;
  /** Creates a chart */
  chart: Message;
  /** Adds small charts in cells, or changes those of the active cell */
  sparklines: Message;
  /** Inserts buttons that filter a table */
  slicer: Message;
  merge: Message;
  mergeCenter: Message;
  mergeCells: Message;
  mergeAcross: Message;
  unmerge: Message;
  comments: Message;
  /** Opens the menu with goal seek, data tables and scenarios */
  whatIf: Message;
  validation: Message;
  groupView: Message;

  undo: Message;
  redo: Message;
  cut: Message;
  copy: Message;
  paste: Message;
  pasteSpecial: Message;

  bold: Message;
  italic: Message;
  underline: Message;
  strikethrough: Message;
  /** The letter shown on the Bold button (the button is named by `bold`) */
  boldGlyph: Message;
  /** The letter shown on the Italic button */
  italicGlyph: Message;
  /** The letter shown on the Underline button */
  underlineGlyph: Message;
  /** The letter shown on the Strikethrough button */
  strikethroughGlyph: Message;
  fontFamily: Message;
  /** In the Font select: no font of its own */
  defaultFont: Message;
  fontSize: Message;
  /** The font color picker */
  textColor: Message;
  /** The letter above the text color swatch (hidden from screen readers) */
  textColorGlyph: Message;
  /** The fill color picker */
  backgroundColor: Message;

  /** The group of the left / center / right buttons */
  textAlignment: Message;
  /** The group of the top / middle / bottom buttons */
  verticalAlignment: Message;
  alignLeft: Message;
  alignCenter: Message;
  alignRight: Message;
  alignTop: Message;
  alignMiddle: Message;
  alignBottom: Message;
  wrapText: Message;

  /** The Number format select */
  /** The Borders menu button */
  borders: Message;
  /** The button beside it, which draws the borders used last: `{borders}` is "Bottom border" */
  applyBorders: Message;
  moreBorders: Message;
  numberFormat: Message;
  formatGeneral: Message;
  formatNumber: Message;
  formatCurrency: Message;
  formatPercent: Message;
  formatScientific: Message;
  formatDate: Message;
  /** Shown in the Number format select for cells with a number format code */
  formatCustom: Message;
  /** Opens the Format cells dialog */
  moreFormats: Message;
  decreaseDecimals: Message;
  increaseDecimals: Message;

  /** The Conditional formatting menu button */
  conditionalFormatting: Message;
  highlightDuplicates: Message;
  highlightUnique: Message;
  highlightAboveAverage: Message;
  highlightBelowAverage: Message;
  highlightTop10: Message;
  highlightBottom10: Message;
  colorScale: Message;
  dataBars: Message;
  iconSet: Message;
  /** Removes the conditional-format rules from the selected cells */
  clearRules: Message;
  /** Opens the conditional-format rule manager */
  manageRules: Message;
  clearFormatting: Message;

  /** The Insert menu button */
  insertMenu: Message;
  insertRowAbove: Message;
  insertRowBelow: Message;
  insertColumnLeft: Message;
  insertColumnRight: Message;
  /** The Delete menu button */
  deleteMenu: Message;
  deleteRow: Message;
  deleteColumn: Message;
  /** Fits the selected columns' width to their contents */
  autoFit: Message;

  sortAscending: Message;
  sortDescending: Message;
  filter: Message;
  reapplyFilter: Message;
  /** Toggles showing a cell's several values as a list in the cell */
  listInCell: Message;
  autoSum: Message;

  /** The Freeze panes menu button */
  freezePanes: Message;
  freezeAtActiveCell: Message;
  freezeFirstRow: Message;
  freezeFirstColumn: Message;
  unfreezePanes: Message;
  find: Message;
  nameManager: Message;
}

export const toolbarEn: ToolbarStrings = {
  toolbarLabel: 'Spreadsheet toolbar',
  withShortcut: '{label} ({shortcut})',

  groupHistory: 'History',
  groupClipboard: 'Clipboard',
  groupFont: 'Font',
  groupAlignment: 'Alignment',
  groupNumber: 'Numbers',
  groupStyles: 'Styles',
  groupCells: 'Rows and columns',
  groupData: 'Data',
  groupObjects: 'Tables and charts',
  table: 'Table',
  pivotTable: 'Pivot table',
  chart: 'Chart',
  sparklines: 'Sparklines',
  slicer: 'Slicer',
  merge: 'Merge cells',
  mergeCenter: 'Merge & center',
  mergeCells: 'Merge cells',
  mergeAcross: 'Merge across',
  unmerge: 'Unmerge cells',
  comments: 'Comments',
  whatIf: 'What-if analysis',
  validation: 'Data validation',
  groupView: 'View',

  undo: 'Undo',
  redo: 'Redo',
  cut: 'Cut',
  copy: 'Copy',
  paste: 'Paste',
  pasteSpecial: 'Paste Special',

  bold: 'Bold',
  italic: 'Italic',
  underline: 'Underline',
  strikethrough: 'Strikethrough',
  boldGlyph: 'B',
  italicGlyph: 'I',
  underlineGlyph: 'U',
  strikethroughGlyph: 'S',
  fontFamily: 'Font',
  defaultFont: 'Default font',
  fontSize: 'Font size',
  textColor: 'Text color',
  textColorGlyph: 'A',
  backgroundColor: 'Background color',

  textAlignment: 'Text alignment',
  verticalAlignment: 'Vertical alignment',
  alignLeft: 'Align left',
  alignCenter: 'Align center',
  alignRight: 'Align right',
  alignTop: 'Align top',
  alignMiddle: 'Align middle',
  alignBottom: 'Align bottom',
  wrapText: 'Wrap text',

  borders: 'Borders',
  applyBorders: 'Apply borders: {borders}',
  moreBorders: 'More borders…',
  numberFormat: 'Number format',
  formatGeneral: 'General',
  formatNumber: 'Number',
  formatCurrency: 'Currency',
  formatPercent: 'Percent',
  formatScientific: 'Scientific',
  formatDate: 'Date',
  formatCustom: 'Custom',
  moreFormats: 'More formats…',
  decreaseDecimals: 'Decrease decimals',
  increaseDecimals: 'Increase decimals',

  conditionalFormatting: 'Conditional formatting',
  highlightDuplicates: 'Highlight duplicate values',
  highlightUnique: 'Highlight unique values',
  highlightAboveAverage: 'Highlight above average',
  highlightBelowAverage: 'Highlight below average',
  highlightTop10: 'Highlight top 10',
  highlightBottom10: 'Highlight bottom 10',
  colorScale: 'Color scale',
  dataBars: 'Data bars',
  iconSet: 'Icon set',
  clearRules: 'Clear rules from selection',
  manageRules: 'Manage rules…',
  clearFormatting: 'Clear formatting',

  insertMenu: 'Insert rows or columns',
  insertRowAbove: 'Insert row above',
  insertRowBelow: 'Insert row below',
  insertColumnLeft: 'Insert column left',
  insertColumnRight: 'Insert column right',
  deleteMenu: 'Delete rows or columns',
  deleteRow: 'Delete row',
  deleteColumn: 'Delete column',
  autoFit: 'Fit column width',

  sortAscending: 'Sort ascending',
  sortDescending: 'Sort descending',
  filter: 'Filter',
  reapplyFilter: 'Reapply filter',
  listInCell: 'List in cell',
  autoSum: 'AutoSum',

  freezePanes: 'Freeze panes',
  freezeAtActiveCell: 'Freeze up to the active cell',
  freezeFirstRow: 'Freeze first row',
  freezeFirstColumn: 'Freeze first column',
  unfreezePanes: 'Unfreeze panes',
  find: 'Find',
  nameManager: 'Name manager',
};

export const toolbarTr: ToolbarStrings = {
  toolbarLabel: 'Elektronik tablo araç çubuğu',
  withShortcut: '{label} ({shortcut})',

  groupHistory: 'Geçmiş',
  groupClipboard: 'Pano',
  groupFont: 'Yazı tipi',
  groupAlignment: 'Hizalama',
  groupNumber: 'Sayı',
  groupStyles: 'Stiller',
  groupCells: 'Satırlar ve sütunlar',
  groupData: 'Veri',
  groupObjects: 'Tablolar ve grafikler',
  table: 'Tablo',
  pivotTable: 'Pivot tablo',
  chart: 'Grafik',
  sparklines: 'Mini grafikler',
  slicer: 'Dilimleyici',
  merge: 'Hücreleri birleştir',
  mergeCenter: 'Birleştir ve ortala',
  mergeCells: 'Hücreleri birleştir',
  mergeAcross: 'Satır satır birleştir',
  unmerge: 'Hücreleri ayır',
  comments: 'Yorumlar',
  whatIf: 'Durum çözümlemesi',
  validation: 'Veri doğrulama',
  groupView: 'Görünüm',

  undo: 'Geri al',
  redo: 'Yinele',
  cut: 'Kes',
  copy: 'Kopyala',
  paste: 'Yapıştır',
  pasteSpecial: 'Özel Yapıştır',

  bold: 'Kalın',
  italic: 'İtalik',
  underline: 'Altı çizili',
  strikethrough: 'Üstü çizili',
  // Turkish Excel's buttons: K (Kalın), T (İtalik), A (Altı çizili)
  boldGlyph: 'K',
  italicGlyph: 'T',
  underlineGlyph: 'A',
  strikethroughGlyph: 'Ü',
  fontFamily: 'Yazı tipi',
  defaultFont: 'Varsayılan yazı tipi',
  fontSize: 'Yazı tipi boyutu',
  textColor: 'Yazı tipi rengi',
  textColorGlyph: 'A',
  backgroundColor: 'Dolgu rengi',

  textAlignment: 'Yatay hizalama',
  verticalAlignment: 'Dikey hizalama',
  alignLeft: 'Sola hizala',
  alignCenter: 'Ortala',
  alignRight: 'Sağa hizala',
  alignTop: 'Üste hizala',
  alignMiddle: 'Ortaya hizala',
  alignBottom: 'Alta hizala',
  wrapText: 'Metni kaydır',

  borders: 'Kenarlıklar',
  applyBorders: 'Kenarlık uygula: {borders}',
  moreBorders: 'Diğer kenarlıklar…',
  numberFormat: 'Sayı biçimi',
  formatGeneral: 'Genel',
  formatNumber: 'Sayı',
  formatCurrency: 'Para birimi',
  formatPercent: 'Yüzde',
  formatScientific: 'Bilimsel',
  formatDate: 'Tarih',
  formatCustom: 'Özel',
  moreFormats: 'Diğer biçimler…',
  decreaseDecimals: 'Ondalık azalt',
  increaseDecimals: 'Ondalık arttır',

  conditionalFormatting: 'Koşullu Biçimlendirme',
  highlightDuplicates: 'Yinelenen değerleri vurgula',
  highlightUnique: 'Benzersiz değerleri vurgula',
  highlightAboveAverage: 'Ortalamanın üstündekileri vurgula',
  highlightBelowAverage: 'Ortalamanın altındakileri vurgula',
  highlightTop10: 'İlk 10 değeri vurgula',
  highlightBottom10: 'Son 10 değeri vurgula',
  colorScale: 'Renk ölçeği',
  dataBars: 'Veri çubukları',
  iconSet: 'Simge kümesi',
  clearRules: 'Seçili hücrelerden kuralları temizle',
  manageRules: 'Kuralları yönet…',
  clearFormatting: 'Biçimi temizle',

  insertMenu: 'Satır veya sütun ekle',
  insertRowAbove: 'Üste satır ekle',
  insertRowBelow: 'Alta satır ekle',
  insertColumnLeft: 'Sola sütun ekle',
  insertColumnRight: 'Sağa sütun ekle',
  deleteMenu: 'Satır veya sütun sil',
  deleteRow: 'Satırı sil',
  deleteColumn: 'Sütunu sil',
  autoFit: 'Sütun genişliğini sığdır',

  sortAscending: 'Artan sırala',
  sortDescending: 'Azalan sırala',
  filter: 'Filtre',
  reapplyFilter: 'Filtreyi yeniden uygula',
  listInCell: 'Hücrede liste',
  autoSum: 'Otomatik Toplam',

  freezePanes: 'Bölmeleri dondur',
  freezeAtActiveCell: 'Etkin hücreye kadar dondur',
  freezeFirstRow: 'İlk satırı dondur',
  freezeFirstColumn: 'İlk sütunu dondur',
  unfreezePanes: 'Bölmeleri çöz',
  find: 'Bul',
  nameManager: 'Ad Yöneticisi',
};
